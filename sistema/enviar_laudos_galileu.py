"""Envio automático de laudos assinados ao Galileu (SSP-MA).

Percorre "Ocorrências em Andamento" no Painel do Perito. Em cada ocorrência:
  1. lê os dados do caso (ocorrência, documento requisitante, origem, envolvido);
  2. lê o laudo pendente no sistema (ex.: 0118443.1/2026/PO) e procura o PDF
     correspondente (118443-2026_assinado.pdf) nas pastas configuradas (e subpastas);
  3. confere a capa do PDF com os dados do caso e se o PDF tem assinatura digital;
  4. revisa a descrição do material (laudo x requisição x fotos) com o Llama local (Ollama), se instalado;
  5. se tudo bater (e no modo de envio): Editar laudo -> Anexar Documento Gerado ->
     Salvar Documento -> Assinar -> Sim.
Divergências na capa não são enviadas: ficam no relatório do final (tela e planilha CSV).
Divergências no material ficam guardadas e, no final, o perito confirma ou rejeita cada envio.

O login é sempre feito pelo próprio perito na janela que o programa abre; o programa
não lê nem guarda a senha.

Uso (normalmente pelo arquivo "Enviar laudos ao Galileu.bat"):
  python enviar_laudos_galileu.py                      # só confere, não altera nada
  python enviar_laudos_galileu.py --enviar --confirmar # envia, perguntando antes de cada laudo
  python enviar_laudos_galileu.py --enviar             # envia tudo o que estiver conferido
  python enviar_laudos_galileu.py --configurar         # escolhe as pastas dos laudos
  python enviar_laudos_galileu.py --configurar-ia      # instala/configura o Llama local
  python enviar_laudos_galileu.py --pasta "C:\\Laudos"   # usa esta pasta só nesta execução
"""
import argparse
import csv
import json
import os
import re
import subprocess
import sys
import time
import unicodedata
from datetime import datetime
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import pymupdf  # noqa: E402
from playwright.sync_api import Error as PWError  # noqa: E402
from playwright.sync_api import TimeoutError as PWTimeout  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402

import protocolo_entrega  # noqa: E402
import revisao_material as rm  # noqa: E402

URL_PAINEL = "https://galileu.ssp.ma.gov.br/pages/cruds/pericia/moduloPerito.faces"
BASE_LOCAL = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "galileu-automacao"
PERFIL = BASE_LOCAL / "perfil-edge"
CONFIG = BASE_LOCAL / "config.json"
PASTA_PROGRAMA = Path(__file__).resolve().parents[1]

TABELA = "tblSolicitacoesPorPerito"
TABELA_LAUDOS = "tblPericiaLaudo"
LIMIAR_SIMILARIDADE = 0.6


# ----------------------------------------------------------------------------- configuração
def perguntar(msg):
    try:
        return input(msg).replace("\ufeff", "").strip()
    except EOFError:  # sem teclado (execu\u00e7\u00e3o autom\u00e1tica): resposta vazia = "n\u00e3o"
        print()
        return ""


def ler_config():
    try:
        return json.loads(CONFIG.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"pastas": []}


def salvar_config(cfg):
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    CONFIG.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def janela_escolher_pasta():
    """Abre a janela do Windows para escolher uma pasta; devolve o caminho ou ''."""
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms;"
        "[Console]::OutputEncoding=[Text.Encoding]::UTF8;"
        "$f=New-Object System.Windows.Forms.Form -Property @{TopMost=$true};"
        "$d=New-Object System.Windows.Forms.FolderBrowserDialog;"
        "$d.Description='Escolha a pasta onde ficam os laudos ASSINADOS (PDF). As subpastas também serão lidas.';"
        "$d.ShowNewFolderButton=$false;"
        "if($d.ShowDialog($f) -eq 'OK'){$d.SelectedPath}"
    )
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", ps],
                           capture_output=True, text=True, encoding="utf-8", timeout=600)
        return r.stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return ""


def contar_pdfs(pasta):
    return sum(1 for p in Path(pasta).rglob("*.pdf") if PADRAO_ARQUIVO.match(p.name))


def configurar():
    cfg = ler_config()
    while True:
        print("\n=========== PASTAS DOS LAUDOS ASSINADOS ===========")
        print("O programa procura os PDFs nestas pastas e em todas as subpastas delas.\n")
        if cfg["pastas"]:
            for i, p in enumerate(cfg["pastas"], 1):
                existe = "" if Path(p).is_dir() else "   <-- PASTA NÃO ENCONTRADA"
                print(f"  {i}. {p}{existe}")
        else:
            print("  (nenhuma pasta configurada)")
        print("\n  A - Adicionar pasta (abre a janela de escolha)")
        print("  D - Digitar (ou colar) o caminho de uma pasta")
        print("  R - Remover uma pasta da lista")
        print("  S - Salvar e sair")
        op = perguntar("\nEscolha: ").strip().upper()
        if op in ("A", "D"):
            if op == "A":
                print("Abrindo a janela de escolha de pasta (se não aparecer, procure-a na barra de tarefas)...")
                caminho = janela_escolher_pasta()
            else:
                caminho = perguntar("Caminho da pasta: ").strip().strip('"')
            if not caminho:
                print("Nenhuma pasta escolhida.")
                continue
            pasta = Path(caminho)
            if not pasta.is_dir():
                print(f"Pasta não encontrada: {caminho}")
                continue
            if str(pasta) in cfg["pastas"]:
                print("Essa pasta já está na lista.")
                continue
            print("Procurando laudos nessa pasta...")
            n = contar_pdfs(pasta)
            print(f"{n} PDF(s) com nome no padrão NÚMERO-ANO (ex.: 118443-2026_assinado.pdf).")
            if n == 0 and perguntar("Nenhum laudo encontrado. Adicionar mesmo assim? [s/N] ").strip().lower() not in ("s", "sim"):
                continue
            cfg["pastas"].append(str(pasta))
        elif op == "R" and cfg["pastas"]:
            n = perguntar("Número da pasta a remover: ").strip()
            if n.isdigit() and 1 <= int(n) <= len(cfg["pastas"]):
                print("Removida:", cfg["pastas"].pop(int(n) - 1))
        elif op in ("S", ""):
            salvar_config(cfg)
            print("Configuração salva.")
            return cfg


def modelo_llama(cfg):
    return cfg.get("llama_modelo") or rm.MODELO_PADRAO


def situacao_llama(cfg):
    if not cfg.get("revisao_material", True):
        return "revisão DESLIGADA (por escolha sua)"
    if not cfg.get("usar_llama", True):
        return "revisão LIGADA, por regras; Llama desligado (por escolha sua)"
    if not rm.iniciar_ollama():
        return "revisão LIGADA, por regras; Llama não instalado (opcional: tecla I)"
    if not rm.modelo_instalado(modelo_llama(cfg)):
        return f"revisão LIGADA, por regras; modelo {modelo_llama(cfg)} não baixado (opcional: tecla I)"
    return f"revisão LIGADA, por regras + Llama ({modelo_llama(cfg)}) para requisições fora do padrão"


def instalar_llama(modelo):
    script = Path(__file__).with_name("instalar-llama.ps1")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
                        "-Modelo", modelo])
    return r.returncode == 0


def configurar_ia():
    cfg = ler_config()
    for velho in ("gemini_chave", "gemini_modelo"):  # versão 1.1 usava o Gemini (nuvem)
        cfg.pop(velho, None)
    while True:
        print("\n=========== REVISÃO DO MATERIAL (NO PRÓPRIO COMPUTADOR) ===========")
        print("Compara o material do laudo (tipo, quantidade, calibre) com a requisição e as legendas das fotos.")
        print("Requisições escaneadas passam por OCR. Tudo roda neste computador: nada é enviado à internet.")
        print("Opcional: o Llama (Ollama, ~6 GB) lê requisições em formato fora do padrão.\n")
        print("Situação:", situacao_llama(cfg))
        print("\n  I - Instalar/atualizar o Llama (Ollama + modelo " + modelo_llama(cfg) + ")")
        print("  L - Ligar/desligar a revisão do material")
        print("  U - Usar/não usar o Llama")
        print("  M - Trocar o modelo do Llama")
        print("  S - Sair")
        op = perguntar("\nEscolha: ").upper()
        if op == "I":
            instalar_llama(modelo_llama(cfg))
            cfg["revisao_material"] = cfg["usar_llama"] = True
        elif op == "L":
            cfg["revisao_material"] = not cfg.get("revisao_material", True)
            print("Revisão do material", "LIGADA." if cfg["revisao_material"] else "DESLIGADA.")
        elif op == "U":
            cfg["usar_llama"] = not cfg.get("usar_llama", True)
            print("Llama", "em uso." if cfg["usar_llama"] else "desligado.")
        elif op == "M":
            print("Modelos já baixados:", ", ".join(rm.modelos_instalados()) or "(nenhum)")
            modelo = perguntar(f"Nome do modelo (Enter = {rm.MODELO_PADRAO}): ")
            cfg["llama_modelo"] = modelo or rm.MODELO_PADRAO
        else:
            salvar_config(cfg)
            print("Configuração salva.")
            return


# ----------------------------------------------------------------------------- texto
def normalizar(s):
    s = (s or "").replace("º", "o").replace("ª", "a").replace("°", "o")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    return " ".join(re.sub(r"[^a-z0-9]+", " ", s).split())


PALAVRAS_VAZIAS = {"de", "da", "do", "das", "dos", "e", "a", "o", "em", "na", "no", "civil"}
SINONIMOS = {"policial": "policia", "dp": "distrito", "deam": "delegacia"}


def palavras(s):
    return {SINONIMOS.get(t, t) for t in normalizar(s).split() if t not in PALAVRAS_VAZIAS}


def similaridade(do_sistema, do_laudo):
    """Fração das palavras do sistema que aparecem no laudo."""
    ps = palavras(do_sistema)
    return len(ps & palavras(do_laudo)) / len(ps) if ps else 1.0


def numeros(s):
    return set(re.findall(r"\d+", s or ""))


# ----------------------------------------------------------------------------- PDFs
# 118443-2026.pdf, 118443-2026_assinado.pdf, 118443-2026-assinado.pdf, 118443-2026 assinado.pdf
PADRAO_ARQUIVO = re.compile(r"^(\d+)-(\d{4})(?:[\s_-]*assinado)?\.pdf$", re.I)


def varrer(pastas):
    """Uma passada pelas pastas. Devolve:
    {(numero, ano): [PDF]}, {numero: [PDF]} (para apontar erro de ano no nome) e
    {ocorrência: [pasta do caso]} (pastas cujo nome começa com o nº da ocorrência, ex.: '145705')."""
    por_chave, por_numero, pastas_caso = {}, {}, {}
    for raiz in pastas:
        for dirpath, dirnames, filenames in os.walk(raiz):
            d = Path(dirpath)
            m = re.match(r"^(\d{5,7})(?!\d)", d.name)
            if m:
                pastas_caso.setdefault(m.group(1), []).append(d)
            for nome in filenames:
                m = PADRAO_ARQUIVO.match(nome)
                if not m:
                    continue  # erratas, ofícios e outros documentos ficam de fora
                pdf = d / nome
                por_chave.setdefault((int(m.group(1)), m.group(2)), []).append(pdf)
                por_numero.setdefault(int(m.group(1)), []).append(pdf)
    return por_chave, por_numero, pastas_caso


def assinado_digitalmente(pdf):
    try:
        with pymupdf.open(pdf) as d:
            return d.get_sigflags() > 0
    except Exception:
        return False


def escolher_pdf(candidatos):
    """Entre os PDFs do mesmo laudo: o assinado digitalmente; empate -> nome com 'assinado' -> mais recente."""
    assinados = [p for p in candidatos if assinado_digitalmente(p)]
    if not assinados:
        return None
    return max(assinados, key=lambda p: ("assinado" in p.name.lower(), p.stat().st_mtime))


ROTULOS_CAPA = {
    "unidade": r"UNIDADE\s+REQUISITANTE",
    "autoridade": r"AUTORIDADE",
    "requisicoes": r"REQUISI[ÇC](?:[ÕO]ES|[ÃA]O)",
    "envolvido": r"ENVOLVIDO\s*\(\s*S\s*\)",
    "vitima": r"V[ÍI]TIMA\s*\(\s*S\s*\)",
    "investigado": r"INVESTIGADO\s*\(\s*S\s*\)",
    "referencia": r"REFER[ÊE]NCIA",
    "destino": r"UNIDADE\s+DE\s+DESTINO",
    "lacres": r"LACRES",
}
FIM_CAPA = r"Assinado\s+digitalmente"


def ler_capa(pdf):
    with pymupdf.open(pdf) as d:
        t = " ".join(d[0].get_text().split())

    # cada campo vai do seu rótulo até o rótulo seguinte (os modelos antigos e novos variam)
    marcas = []
    for campo, rot in ROTULOS_CAPA.items():
        for m in re.finditer(rf"\b{rot}\s*:", t, re.I):
            marcas.append((m.start(), m.end(), campo))
    for m in re.finditer(FIM_CAPA, t, re.I):
        marcas.append((m.start(), m.start(), None))
    marcas.sort()
    campos = {}
    for (ini, fim, campo), prox in zip(marcas, marcas[1:] + [(len(t), len(t), None)]):
        if campo and campo not in campos:
            campos[campo] = t[fim:prox[0]].strip()

    laudo = re.search(r"LAUDO\s+N[º°o]\s*([\d.]+\s*/\s*\d{4})", t, re.I)
    ocorr = re.search(r"OCORR[ÊE]NCIA\s+N[º°o]\s*:?\s*(\d+)", t, re.I)
    envolvidos = " ".join(campos.get(k, "") for k in ("envolvido", "vitima", "investigado"))
    return {
        "laudo": re.sub(r"\s", "", laudo.group(1)) if laudo else "",
        "ocorrencia": ocorr.group(1) if ocorr else "",
        "unidade": campos.get("unidade", ""),
        "requisicoes": campos.get("requisicoes", ""),
        "envolvido": " ".join(envolvidos.split()),
    }


def numero_laudo_sistema(txt):
    """'0118443.1/2026/PO' -> ('118443.1/2026', 118443, '2026')"""
    m = re.search(r"0*(\d+)(\.\d+)?\s*/\s*(\d{4})", txt or "")
    if not m:
        return None
    return f"{int(m.group(1))}{m.group(2) or ''}/{m.group(3)}", int(m.group(1)), m.group(3)


def conferir(caso, laudo_sis, capa):
    """Lista de divergências entre o caso no Galileu e a capa do laudo."""
    erros = []
    if capa["laudo"] != laudo_sis:
        erros.append(f"nº do laudo: sistema {laudo_sis}, PDF {capa['laudo'] or '(não lido)'}")
    if capa["ocorrencia"] != caso["ocorrencia"]:
        erros.append(f"ocorrência: sistema {caso['ocorrencia']}, PDF {capa['ocorrencia'] or '(não lida)'}")

    num, ano = caso.get("doc_numero", "").strip(), caso.get("doc_ano", "").strip()
    if num.isdigit() and ano:
        if not re.search(rf"(?<!\d)0*{int(num)}\s*/\s*{ano}", capa["requisicoes"]):
            erros.append(f"requisição: sistema {caso.get('doc_tipo', '')} {num}/{ano}, PDF \"{capa['requisicoes']}\"")
    else:
        erros.append("requisição: número/ano não encontrados no sistema")

    origem = caso.get("origem", "")
    if origem:
        # mesmos números (1º, 2º...), a cidade (última palavra) presente e a maior parte do nome igual
        ordem = [SINONIMOS.get(t, t) for t in normalizar(origem).split() if t not in PALAVRAS_VAZIAS]
        cidade_ok = not ordem or ordem[-1] in palavras(capa["unidade"])
        sim = similaridade(origem, capa["unidade"])
        if not numeros(origem) <= numeros(capa["unidade"]) or not cidade_ok or sim < 0.75:
            erros.append(f"unidade requisitante: sistema \"{origem}\", PDF \"{capa['unidade']}\"")

    env = caso.get("envolvido", "").strip()
    if env and similaridade(env, capa["envolvido"]) < LIMIAR_SIMILARIDADE:
        erros.append(f"envolvido: sistema \"{env}\", PDF \"{capa['envolvido'] or '-'}\"")
    return erros


# ----------------------------------------------------------------------------- navegador
def esperar_ajax(page, extra=0.6):
    page.wait_for_function(
        "() => !window.PrimeFaces || !PrimeFaces.ajax || PrimeFaces.ajax.Queue.isEmpty()", timeout=60000)
    time.sleep(extra)


def ir_para_painel(page, tentativas=4):
    """page.goto tolerante: logo após o login o Galileu ainda está redirecionando (net::ERR_ABORTED)
    e, às vezes, a página nunca dispara o evento "load" (fica algum recurso pendurado) — por isso
    espera só o conteúdo (domcontentloaded) e tenta de novo em caso de demora."""
    for i in range(tentativas):
        try:
            page.goto(URL_PAINEL, wait_until="domcontentloaded", timeout=60000)
            return
        except PWError as e:
            msg = str(e)
            if i == tentativas - 1 or not any(x in msg for x in ("ERR_ABORTED", "interrupted", "Timeout")):
                raise
            print("   (o Galileu está lento para abrir; tentando de novo...)")
            time.sleep(2)
            try:
                page.wait_for_load_state("load", timeout=15000)
            except PWError:
                pass


def garantir_login(page):
    if "login" in page.url:
        print("\n>>> Faça o login no Galileu na janela do navegador. O programa continua sozinho depois.\n")
        page.wait_for_url(re.compile(r"/pages/"), timeout=0)
        try:
            page.wait_for_load_state("load", timeout=30000)
        except PWError:
            pass
        ir_para_painel(page)
    page.wait_for_load_state("domcontentloaded")


def abrir_andamento(page):
    ir_para_painel(page)
    garantir_login(page)
    # (no navegador, \w não reconhece letras acentuadas: o padrão evita o "ê" de "Ocorrências")
    bloco = page.locator("a.ui-commandlink", has_text=re.compile(r"em\s+Andamento", re.I)).first
    try:
        bloco.wait_for(state="visible", timeout=10000)
    except PWTimeout:
        # caminho pelo menu, como na navegação manual: Perícia -> Painel de Perícias
        page.get_by_role("link", name="Perícia", exact=True).first.click()
        page.get_by_text("Painel de Perícias", exact=True).first.click()
        page.wait_for_load_state("domcontentloaded")
        bloco.wait_for(state="visible", timeout=30000)
    bloco.click()
    esperar_ajax(page)
    page.locator(f'[id="{TABELA}"]').wait_for()


JS_LINHAS = """(t) => {
  const tab = document.getElementById(t);
  const cab = [...tab.querySelectorAll('thead th')].map(h => h.innerText.trim());
  const col = n => cab.indexOf(n);
  return [...tab.querySelectorAll('tbody tr[data-ri]')].map(r => ({
    ri: r.getAttribute('data-ri'),
    ocorrencia: (r.getAttribute('data-rk') || r.cells[col('Ocorrência')].innerText).trim(),
    caso: r.cells[col('Caso')].innerText.trim(),
    envolvido: r.cells[col('Envolvido')].innerText.trim().replace(/\\s+/g, ' '),
    documento: r.cells[col('Documento')].innerText.trim().replace(/\\s+/g, ' '),
  }));
}"""


def listar_ocorrencias(page):
    abrir_andamento(page)
    linhas, pagina = [], 0
    while True:
        for l in page.evaluate(JS_LINHAS, TABELA):
            l["pagina"] = pagina
            linhas.append(l)
        prox = page.locator(f'[id="{TABELA}_paginator_bottom"] .ui-paginator-next')
        if prox.count() == 0 or "ui-state-disabled" in (prox.first.get_attribute("class") or ""):
            return linhas
        prox.first.click()
        esperar_ajax(page)
        pagina += 1


def ir_para_linha(page, linha):
    """Abre a página da tabela onde a ocorrência está AGORA e atualiza linha["ri"]/["pagina"].
    Depois de um envio a ocorrência assinada sai da lista e as posições das demais mudam;
    por isso a linha é sempre localizada pelo número da ocorrência, nunca pela posição antiga."""
    abrir_andamento(page)
    pagina = 0
    while True:
        for l in page.evaluate(JS_LINHAS, TABELA):
            if l["ocorrencia"] == linha["ocorrencia"]:
                linha["ri"], linha["pagina"] = l["ri"], pagina
                return
        prox = page.locator(f'[id="{TABELA}_paginator_bottom"] .ui-paginator-next')
        if prox.count() == 0 or "ui-state-disabled" in (prox.first.get_attribute("class") or ""):
            raise RuntimeError(f"a ocorrência {linha['ocorrencia']} não está mais em \"Ocorrências em Andamento\"")
        prox.first.click()
        esperar_ajax(page)
        pagina += 1


def botao_linha(page, ri, nome):
    return page.locator(f'[id="{TABELA}:{ri}:{nome}"]')


def widget(page, nome):
    """Seletor do diálogo PrimeFaces pelo widgetVar."""
    return page.evaluate("(w) => PF(w).jq[0].id", nome)


def ler_dados_solicitacao(page, ri, baixar_em=None):
    """Dados do documento requisitante e o texto de "Evidências/Vestígios" (material cadastrado no Galileu).
    Com baixar_em, baixa também o PDF da requisição (botão PDF da janela) e devolve o caminho."""
    botao_linha(page, ri, "cmdInformacaoSolicitacao").click()
    esperar_ajax(page)
    dados = page.evaluate("""() => {
      const d = PF('modalDadosSolicitacaoDlg').jq[0], out = {};
      d.querySelectorAll('label.classBold').forEach(l => {
        const k = l.innerText.trim(), v = l.nextElementSibling;
        if (k && v && !(k in out)) out[k] = v.innerText.trim();
      });
      const txt = d.innerText, i = txt.indexOf('Evidências/Vestígios');
      if (i >= 0) {
        const fim = txt.indexOf('Dados da ocorrência', i);
        out._evidencias = txt.slice(i + 20, fim > 0 ? fim : undefined).replace(/[\\t ]*\\n[\\t ]*/g, '\\n')
                             .replace(/\\n{2,}/g, '\\n').trim().slice(0, 4000);
      }
      return out;
    }""")
    arquivo = None
    if baixar_em is not None:
        botao = page.locator('[id="cmdVisualizarOficio"]')
        if botao.count() and botao.first.is_visible():
            try:
                with page.expect_download(timeout=60000) as dl:
                    botao.first.click()
                d = dl.value
                baixar_em.mkdir(parents=True, exist_ok=True)
                arquivo = baixar_em / (d.suggested_filename or "requisicao.pdf")
                d.save_as(str(arquivo))
            except (PWTimeout, PWError) as e:
                print(f"      (não consegui baixar a requisição do Galileu: {str(e).splitlines()[0][:120]})")
                arquivo = None
    page.evaluate("() => PF('modalDadosSolicitacaoDlg').hide()")
    esperar_ajax(page, 0.3)
    return dados, arquivo


JS_LAUDOS = """(t) => {
  const tab = document.getElementById(t);
  if (!tab) return null;
  const cab = [...tab.querySelectorAll('thead th')].map(h => h.innerText.trim());
  const col = n => cab.indexOf(n);
  return [...tab.querySelectorAll('tbody tr[data-ri], tbody tr')].filter(r => r.querySelector('[id$=":editLaudo"], [id$=":cmdAssinar"]') || r.cells.length >= 5)
    .filter(r => !r.classList.contains('ui-datatable-empty-message'))
    .map((r, i) => ({
      ri: r.getAttribute('data-ri') ?? String(i),
      numero: r.cells[col('Número')]?.innerText.trim() || '',
      gerado: r.cells[col('Gerado em')]?.innerText.trim() || '',
      tipo: r.cells[col('Tipo')]?.innerText.trim() || '',
      situacao: r.cells[col('Situação')]?.innerText.trim() || '',
      editar: !!r.querySelector('[id$=":editLaudo"]'),
      assinar: !!r.querySelector('[id$=":cmdAssinar"]'),
    }));
}"""


def ler_laudos(page):
    return page.evaluate(JS_LAUDOS, TABELA_LAUDOS) or []


def e_laudo(l):
    """O Galileu mostra o laudo como tipo "LAUDO" ou, recém-gerado (antes do anexo), "GERADO".
    Ficam de fora erratas, ofícios e outros documentos."""
    tipo = l["tipo"].upper()
    if re.search(r"ERRATA|OF[IÍ]CIO|INFORMA|DESPACHO|COMPLEMENT|CERTID", tipo):
        return False
    return tipo in ("LAUDO", "GERADO") or bool(numero_laudo_sistema(l["numero"]))


def mensagens_erro(page):
    return page.evaluate("""() => [...document.querySelectorAll(
        '.ui-messages-error, .ui-growl-message-error, .ui-message-error')]
        .filter(e => e.offsetParent !== null).map(e => e.innerText.trim()).filter(Boolean)""")


def enviar_e_assinar(page, laudo_ri, pdf):
    page.locator(f'[id="{TABELA_LAUDOS}:{laudo_ri}:editLaudo"]').click()
    esperar_ajax(page)
    entrada = page.locator('[id="arquivoLaudoAnexo_input"]')
    entrada.wait_for(state="attached", timeout=30000)
    entrada.set_input_files(str(pdf))  # o Galileu envia o arquivo assim que é escolhido
    esperar_ajax(page, 1.5)
    if (e := mensagens_erro(page)):
        page.locator('[id="btnCancelarInclusao"]').click()
        esperar_ajax(page)
        raise RuntimeError("erro ao anexar: " + " | ".join(e))

    page.locator('[id="btnSalvarLaudo"]').click()
    esperar_ajax(page, 1.5)
    if (e := mensagens_erro(page)):
        raise RuntimeError("erro ao salvar: " + " | ".join(e))

    page.locator(f'[id="{TABELA_LAUDOS}:{laudo_ri}:cmdAssinar"]').wait_for(timeout=30000)
    page.locator(f'[id="{TABELA_LAUDOS}:{laudo_ri}:cmdAssinar"]').click()
    esperar_ajax(page)
    dlg = widget(page, "dlgConfirmarAssinaturaRel")
    sim = page.locator(f'[id="{dlg}"] button', has_text=re.compile(r"^\s*Sim\s*$"))
    sim.wait_for(state="visible", timeout=30000)
    sim.click()
    esperar_ajax(page, 2)
    if (e := mensagens_erro(page)):
        raise RuntimeError("erro ao assinar: " + " | ".join(e))


# ----------------------------------------------------------------------------- fluxo


PASTA_REQUISICOES = BASE_LOCAL / "requisicoes-baixadas"


def requisicoes_locais(linha, pastas_caso):
    reqs = []
    for pasta in pastas_caso.get(linha["ocorrencia"], []):
        reqs += rm.requisicoes_na_pasta(pasta, PADRAO_ARQUIVO)
    return reqs


def revisar_material(pdf, reqs, origem, evidencias, revisor):
    """Devolve o dict do Llama (ou None se a revisão estiver desligada)."""
    if revisor is None:
        return None
    try:
        r = revisor.revisar(pdf, reqs, evidencias)
    except RuntimeError as e:
        return {"resultado": "INCONCLUSIVO", "divergencias": [], "observacao": str(e), "requisicao": "",
                "arquivos_requisicao": [str(x) for x in reqs]}
    if not reqs:
        r["resultado"] = "INCONCLUSIVO" if r["resultado"] == "CONFERE" else r["resultado"]
        r["observacao"] = ("requisição não encontrada (nem na pasta do caso nem no Galileu); "
                           + (r.get("observacao") or "")).strip("; ")
    r["arquivos_requisicao"] = [str(x) for x in reqs]
    r["requisicao"] = "; ".join(Path(x).name for x in reqs) + (f" ({origem})" if origem else "")
    return r


def processar(page, linha, pdfs, pdfs_por_numero, pastas_caso, revisor, args):
    """Devolve (situação, detalhe, laudo, pdf, material)."""
    ir_para_linha(page, linha)
    sol, _ = ler_dados_solicitacao(page, linha["ri"])
    caso = {
        "ocorrencia": linha["ocorrencia"],
        "envolvido": linha["envolvido"],
        "doc_tipo": sol.get("Tipo de Solicitação / Documento", ""),
        "doc_numero": sol.get("Número", ""),
        "doc_ano": sol.get("Ano", ""),
        "origem": sol.get("Origem", ""),
    }

    botao_linha(page, linha["ri"], "cmdLaudo").click()
    esperar_ajax(page)
    laudos = [l for l in ler_laudos(page) if e_laudo(l)]
    if not laudos:
        return "SEM LAUDO NO SISTEMA", "nenhum laudo gerado no Galileu (use \"Incluir Laudo\" manualmente)", "", "", None
    pendentes = [l for l in laudos if "PENDENTE" in l["situacao"].upper()]
    if not pendentes:
        situacoes = ", ".join(f"{l['numero']} ({l['situacao']})" for l in laudos)
        return "JÁ ASSINADO", situacoes, laudos[0]["numero"], "", None
    laudo = pendentes[-1]
    num = numero_laudo_sistema(laudo["numero"])
    if not num:
        return "DIVERGÊNCIA", f"número do laudo ilegível no sistema: {laudo['numero']}", laudo["numero"], "", None
    laudo_sis, numero, ano = num

    candidatos = pdfs.get((numero, ano))
    if not candidatos:
        outros = pdfs_por_numero.get(numero)
        if outros:
            return ("DIVERGÊNCIA", "PDF com ano diferente no nome: " + ", ".join(p.name for p in outros),
                    laudo["numero"], str(outros[0]), None)
        return ("SEM PDF", f"{numero}-{ano}_assinado.pdf não foi encontrado nas pastas configuradas",
                laudo["numero"], "", None)
    pdf = escolher_pdf(candidatos)
    if pdf is None:
        return ("SEM ASSINATURA", "PDF encontrado, mas sem assinatura digital: " + ", ".join(p.name for p in candidatos),
                laudo["numero"], str(candidatos[0]), None)

    erros = conferir(caso, laudo_sis, ler_capa(pdf))
    if erros and not args.enviar:
        return "DIVERGÊNCIA", "; ".join(erros), laudo["numero"], str(pdf), None

    material = None
    if revisor:
        # requisição: pasta do caso; senão, a já baixada antes; senão, baixa agora do Galileu
        reqs, origem_req = requisicoes_locais(linha, pastas_caso), "pasta do caso"
        cache = PASTA_REQUISICOES / linha["ocorrencia"]
        if not reqs and cache.is_dir():
            reqs, origem_req = sorted(cache.glob("*.pdf")), "Galileu"
        if not reqs:
            ir_para_linha(page, linha)
            _, baixado = ler_dados_solicitacao(page, linha["ri"], baixar_em=cache)
            reqs, origem_req = ([baixado], "Galileu") if baixado else ([], "")
            botao_linha(page, linha["ri"], "cmdLaudo").click()  # volta à janela do laudo para o envio
            esperar_ajax(page)
        material = revisar_material(pdf, reqs, origem_req, sol.get("_evidencias", ""), revisor)
    if erros:  # só chega aqui no modo envio: o perito decide no final, vendo a capa e o material
        material = dict(material or {"resultado": "", "divergencias": []})
        material["capa"] = erros
        return ("AGUARDANDO REVISÃO", "divergência na capa; você decide no final: " + "; ".join(erros),
                laudo["numero"], str(pdf), material)
    if material and material["resultado"] != "CONFERE":
        if not args.enviar:
            return "REVISAR MATERIAL", rm.resumo(material), laudo["numero"], str(pdf), material
        return ("AGUARDANDO REVISÃO", "material com divergência; você decide no final: " + rm.resumo(material),
                laudo["numero"], str(pdf), material)
    obs = " Material confere." if material else ""
    if not args.enviar:
        return "CONFERIDO", "dados conferem; não enviado (modo de conferência)." + obs, laudo["numero"], str(pdf), material

    if args.confirmar:
        r = perguntar(f"\n   Enviar e assinar {pdf.name} no laudo {laudo['numero']} (ocorrência {linha['ocorrencia']})? [s/N] ")
        if r.lower() not in ("s", "sim"):
            return "PULADO", "você escolheu não enviar", laudo["numero"], str(pdf), material

    sit, det = enviar_e_conferir(page, laudo, pdf)
    return sit, det + obs, laudo["numero"], str(pdf), material


def enviar_e_conferir(page, laudo, pdf):
    enviar_e_assinar(page, laudo["ri"], pdf)
    depois = {l["numero"]: l for l in ler_laudos(page)}.get(laudo["numero"])
    if depois and "PENDENTE" in depois["situacao"].upper():
        return "VERIFICAR", f"enviado, mas a situação continua \"{depois['situacao']}\"; confira no Galileu"
    return "ENVIADO", f"anexado e assinado ({depois['situacao'] if depois else 'situação não lida'})"


def mostrar_material(r, mat):
    print("\n" + "-" * 78)
    print(f"Ocorrência {r['ocorrencia']} | laudo {r['laudo']} | {Path(r['pdf']).name}")
    if mat.get("capa"):
        print("  CAPA DO PDF DIFERENTE DO GALILEU:")
        for e in mat["capa"]:
            print(f"  ! {e}")
        if any(e.startswith(("ocorrência", "nº do laudo")) for e in mat["capa"]):
            print("  ATENÇÃO: confira se este PDF é mesmo o desta ocorrência antes de enviar.")
    if not mat.get("resultado"):
        return
    print(f"  Resultado da revisão: {mat['resultado']}")
    print(f"  Requisição diz : {mat.get('material_requisicao') or '-'}")
    print(f"  Laudo diz      : {mat.get('material_laudo') or '-'}")
    print(f"  Fotos mostram  : {mat.get('material_foto') or '-'}")
    for d in mat.get("divergencias", []):
        print(f"  * [{d.get('tipo', '?')}] {d.get('descricao', '')}")
    if mat.get("observacao"):
        print(f"  Obs.: {mat['observacao']}")
    if mat.get("requisicao"):
        print(f"  Requisição usada: {mat['requisicao']}")


def revisao_final(page, resultados):
    """No fim do envio: o perito confirma ou rejeita cada laudo com divergência no material."""
    aguardando = [r for r in resultados if r["situacao"] == "AGUARDANDO REVISÃO"]
    if not aguardando:
        return
    print("\n" + "=" * 78)
    print(f" REVISÃO FINAL: {len(aguardando)} laudo(s) com divergência aguardando a sua decisão")
    print(" (lembre que a autoridade pode ter usado o nome errado, ex.: \"cartucho\" por \"estojo\")")
    print("=" * 78)
    for r in aguardando:
        mat = r["_material"]
        mostrar_material(r, mat)
        while True:
            op = perguntar("\n  [E] enviar e assinar   [R] rejeitar (não envia)   [A] abrir laudo e requisição: ").upper()
            if op == "A":
                for a in [r["pdf"]] + mat.get("arquivos_requisicao", []):
                    if Path(a).exists():
                        os.startfile(a)
                continue
            if op in ("E", "R"):
                break
        if op == "R":
            r["situacao"], r["detalhe"] = "REJEITADO NA REVISÃO", "não enviado por decisão do perito: " + r["detalhe"]
            print("  -> rejeitado; não foi enviado.")
            continue
        try:
            linhas = listar_ocorrencias(page)
            linha = next((l for l in linhas if l["ocorrencia"] == r["ocorrencia"]), None)
            if linha is None:
                raise RuntimeError("a ocorrência não está mais em \"Ocorrências em Andamento\"")
            ir_para_linha(page, linha)
            botao_linha(page, linha["ri"], "cmdLaudo").click()
            esperar_ajax(page)
            laudo = next((l for l in ler_laudos(page) if l["numero"] == r["laudo"]), None)
            if laudo is None or "PENDENTE" not in laudo["situacao"].upper():
                raise RuntimeError("o laudo não está mais pendente de assinatura")
            sit, det = enviar_e_conferir(page, laudo, Path(r["pdf"]))
            r["situacao"] = sit
            r["enviado_em"] = f"{datetime.now():%d/%m/%Y %H:%M}" if sit == "ENVIADO" else ""
            r["detalhe"] = det + " (confirmado na revisão final: " + r["detalhe"].split("; você decide no final: ", 1)[-1] + ")"
        except (PWTimeout, RuntimeError) as e:
            r["situacao"], r["detalhe"] = "ERRO", "na revisão final: " + str(e).splitlines()[0][:250]
        print(f"  -> {r['situacao']}: {r['detalhe']}")


def pasta_relatorios(nome="Relatorios"):
    for pasta in (PASTA_PROGRAMA / nome, BASE_LOCAL / nome):
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            teste = pasta / ".teste"
            teste.write_text("ok")
            teste.unlink()
            return pasta
        except OSError:
            continue
    return Path.cwd()


def gerar_protocolo(resultados):
    """Protocolo de entrega (custódia) com os laudos enviados nesta execução. Devolve o PDF ou None."""
    itens = protocolo_entrega.itens_enviados(resultados)
    if not itens:
        return None
    try:
        arq = protocolo_entrega.gerar(itens, protocolo_entrega.novo_arquivo(pasta_relatorios("Protocolos")))
    except Exception as e:  # os laudos já foram enviados: uma falha aqui não pode derrubar o resumo
        print(f"\nNão consegui gerar o protocolo de entrega ({e}). Use a opção 9 do menu para refazer.")
        return None
    print(f"\nProtocolo de entrega ({len(itens)} laudo(s)) salvo em: {arq}")
    return arq


def abrir_navegador(p):
    PERFIL.mkdir(parents=True, exist_ok=True)
    try:
        return p.chromium.launch_persistent_context(
            str(PERFIL), channel="msedge", headless=False, no_viewport=True,
            args=["--start-maximized"], accept_downloads=True)
    except PWError as e:
        msg = str(e)
        if "ProcessSingleton" in msg or "already in use" in msg or "lock" in msg.lower():
            sys.exit("\nJá existe uma janela do Edge aberta por este programa. Feche-a e rode de novo.")
        sys.exit("\nNão foi possível abrir o Microsoft Edge. Verifique se ele está instalado.\n"
                 f"Detalhe: {msg.splitlines()[0]}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--enviar", action="store_true", help="anexa, salva e assina (sem isto, só confere)")
    ap.add_argument("--confirmar", action="store_true", help="pergunta antes de enviar cada laudo")
    ap.add_argument("--configurar", action="store_true", help="escolhe as pastas onde ficam os laudos assinados")
    ap.add_argument("--configurar-ia", action="store_true", help="instala/configura o Llama local (revisão do material)")
    ap.add_argument("--sem-revisao", action="store_true", help="não faz a revisão do material nesta execução")
    ap.add_argument("--pasta", type=Path, action="append",
                    help="pasta com os laudos assinados, só nesta execução (pode repetir)")
    args = ap.parse_args()

    if args.configurar:
        configurar()
        return
    if args.configurar_ia:
        configurar_ia()
        return

    cfg = ler_config()
    pastas = args.pasta or cfg["pastas"]
    if not pastas:
        print("Antes de começar, informe onde ficam os seus laudos assinados.")
        pastas = configurar()["pastas"]
        if not pastas:
            sys.exit("Nenhuma pasta configurada. Nada a fazer.")
    faltando = [p for p in pastas if not Path(p).is_dir()]
    for p in faltando:
        print(f"ATENÇÃO: pasta não encontrada e ignorada: {p}")
    pastas = [p for p in pastas if Path(p).is_dir()]
    if not pastas:
        sys.exit("Nenhuma das pastas configuradas existe. Use a opção \"Configurar pastas\".")

    revisor = None
    if args.sem_revisao:
        print("Revisão do material: DESLIGADA nesta execução.")
    elif not cfg.get("revisao_material", True):
        print("Revisão do material: DESLIGADA (ligue no menu, opção 5).")
    else:
        try:
            revisor = rm.Revisor(modelo_llama(cfg), usar_llama=cfg.get("usar_llama", True))
            print("Revisão do material: LIGADA (por regras" +
                  (f"; Llama {revisor.modelo} para requisições fora do padrão)." if revisor.llama else ")."))
        except Exception as e:
            print(f"Revisão do material: DESLIGADA ({str(e).splitlines()[0][:150]}).")

    print("Procurando os PDFs dos laudos em:")
    for p in pastas:
        print("   ", p)
    pdfs, pdfs_por_numero, pastas_caso = varrer(pastas)
    print(f"Laudos (PDF) encontrados: {len(pdfs)} | pastas de caso: {len(pastas_caso)}")
    print("Modo:", "ENVIO" + (" com confirmação" if args.confirmar else "") if args.enviar
          else "CONFERÊNCIA (nada será alterado no Galileu)")

    resultados = []
    with sync_playwright() as p:
        ctx = abrir_navegador(p)
        ctx.set_default_timeout(30000)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        try:
            linhas = listar_ocorrencias(page)
            print(f"\nOcorrências em andamento: {len(linhas)}\n")
            for i, linha in enumerate(linhas, 1):
                print(f"[{i}/{len(linhas)}] Ocorrência {linha['ocorrencia']} – {linha['documento'][:70]}")
                material = None
                try:
                    sit, det, laudo, pdf, material = processar(
                        page, linha, pdfs, pdfs_por_numero, pastas_caso, revisor, args)
                except (PWTimeout, RuntimeError) as e:
                    sit, det, laudo, pdf = "ERRO", str(e).splitlines()[0][:300], "", ""
                print(f"      {sit}: {det}")
                resultados.append({"ocorrencia": linha["ocorrencia"], "caso": linha["caso"], "laudo": laudo,
                                   "situacao": sit, "detalhe": det, "pdf": pdf, "documento": linha["documento"],
                                   "material": rm.resumo(material), "_material": material,
                                   "enviado_em": f"{datetime.now():%d/%m/%Y %H:%M}" if sit == "ENVIADO" else ""})
            if args.enviar:
                revisao_final(page, resultados)
        except PWError as e:
            if not resultados and "closed" in str(e).lower():
                sys.exit("\nA janela do navegador foi fechada antes do fim. Nada foi feito.")
            print(f"\nInterrompido: {str(e).splitlines()[0]}")
        finally:
            try:
                ctx.close()
            except PWError:
                pass

    campos = ["ocorrencia", "caso", "laudo", "situacao", "detalhe", "material", "pdf", "documento", "enviado_em"]
    arq = pasta_relatorios() / f"envio_{datetime.now():%Y-%m-%d_%Hh%M}.csv"
    with open(arq, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(resultados)

    print("\n================ RESUMO ================")
    for sit in ("ENVIADO", "CONFERIDO", "REVISAR MATERIAL", "AGUARDANDO REVISÃO", "REJEITADO NA REVISÃO",
                "DIVERGÊNCIA", "SEM ASSINATURA", "VERIFICAR", "ERRO", "SEM PDF", "SEM LAUDO NO SISTEMA",
                "JÁ ASSINADO", "PULADO"):
        grupo = [r for r in resultados if r["situacao"] == sit]
        if grupo:
            print(f"\n{sit} ({len(grupo)}):")
            for r in grupo:
                print(f"   - ocorrência {r['ocorrencia']} | laudo {r['laudo'] or '-'} | {r['detalhe']}")
    print(f"\nRelatório salvo em: {arq}")
    protocolo = gerar_protocolo(resultados)
    if protocolo and perguntar("Abrir o protocolo para imprimir? [s/N] ").lower() in ("s", "sim"):
        os.startfile(protocolo)
    if resultados and perguntar("Abrir o relatório agora? [s/N] ").lower() in ("s", "sim"):
        os.startfile(arq)


if __name__ == "__main__":
    main()
