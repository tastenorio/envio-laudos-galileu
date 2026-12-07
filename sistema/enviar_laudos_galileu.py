"""Envio automático de laudos assinados ao Galileu (SSP-MA).

Percorre "Ocorrências em Andamento" no Painel do Perito. Em cada ocorrência:
  1. lê os dados do caso (ocorrência, documento requisitante, origem, envolvido);
  2. lê o laudo pendente no sistema (ex.: 0118443.1/2026/PO) e procura o PDF
     correspondente (118443-2026_assinado.pdf) nas pastas configuradas (e subpastas);
  3. confere a capa do PDF com os dados do caso e se o PDF tem assinatura digital;
  4. se tudo bater (e no modo de envio): Editar laudo -> Anexar Documento Gerado ->
     Salvar Documento -> Assinar -> Sim.
Divergências não são enviadas: ficam no relatório do final (tela e planilha CSV).

O login é sempre feito pelo próprio perito na janela que o programa abre; o programa
não lê nem guarda a senha.

Uso (normalmente pelo arquivo "Enviar laudos ao Galileu.bat"):
  python enviar_laudos_galileu.py                      # só confere, não altera nada
  python enviar_laudos_galileu.py --enviar --confirmar # envia, perguntando antes de cada laudo
  python enviar_laudos_galileu.py --enviar             # envia tudo o que estiver conferido
  python enviar_laudos_galileu.py --configurar         # escolhe as pastas dos laudos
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
    return input(msg).replace("\ufeff", "").strip()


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


def indexar_pdfs(pastas):
    """{(numero, ano): [Path]} e {numero: [Path]} (este para apontar erro de ano no nome)."""
    por_chave, por_numero = {}, {}
    for pasta in pastas:
        for pdf in Path(pasta).rglob("*.pdf"):
            m = PADRAO_ARQUIVO.match(pdf.name)
            if not m:
                continue  # erratas, ofícios e outros documentos ficam de fora
            por_chave.setdefault((int(m.group(1)), m.group(2)), []).append(pdf)
            por_numero.setdefault(int(m.group(1)), []).append(pdf)
    return por_chave, por_numero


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


def garantir_login(page):
    if "login" in page.url:
        print("\n>>> Faça o login no Galileu na janela do navegador. O programa continua sozinho depois.\n")
        page.wait_for_url(re.compile(r"/pages/"), timeout=0)
        page.goto(URL_PAINEL)
    page.wait_for_load_state("domcontentloaded")


def abrir_andamento(page):
    page.goto(URL_PAINEL)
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
    abrir_andamento(page)
    for _ in range(linha["pagina"]):
        page.locator(f'[id="{TABELA}_paginator_bottom"] .ui-paginator-next').first.click()
        esperar_ajax(page)


def botao_linha(page, ri, nome):
    return page.locator(f'[id="{TABELA}:{ri}:{nome}"]')


def widget(page, nome):
    """Seletor do diálogo PrimeFaces pelo widgetVar."""
    return page.evaluate("(w) => PF(w).jq[0].id", nome)


def ler_dados_solicitacao(page, ri):
    botao_linha(page, ri, "cmdInformacaoSolicitacao").click()
    esperar_ajax(page)
    dados = page.evaluate("""() => {
      const d = PF('modalDadosSolicitacaoDlg').jq[0], out = {};
      d.querySelectorAll('label.classBold').forEach(l => {
        const k = l.innerText.trim(), v = l.nextElementSibling;
        if (k && v && !(k in out)) out[k] = v.innerText.trim();
      });
      PF('modalDadosSolicitacaoDlg').hide();
      return out;
    }""")
    esperar_ajax(page, 0.3)
    return dados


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
def processar(page, linha, pdfs, pdfs_por_numero, args):
    """Devolve (situação, detalhe, laudo, pdf)."""
    ir_para_linha(page, linha)
    sol = ler_dados_solicitacao(page, linha["ri"])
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
    laudos = [l for l in ler_laudos(page) if l["tipo"].upper() == "LAUDO"]
    if not laudos:
        return "SEM LAUDO NO SISTEMA", "nenhum laudo gerado no Galileu (use \"Incluir Laudo\" manualmente)", "", ""
    pendentes = [l for l in laudos if "PENDENTE" in l["situacao"].upper()]
    if not pendentes:
        situacoes = ", ".join(f"{l['numero']} ({l['situacao']})" for l in laudos)
        return "JÁ ASSINADO", situacoes, laudos[0]["numero"], ""
    laudo = pendentes[-1]
    num = numero_laudo_sistema(laudo["numero"])
    if not num:
        return "DIVERGÊNCIA", f"número do laudo ilegível no sistema: {laudo['numero']}", laudo["numero"], ""
    laudo_sis, numero, ano = num

    candidatos = pdfs.get((numero, ano))
    if not candidatos:
        outros = pdfs_por_numero.get(numero)
        if outros:
            return ("DIVERGÊNCIA", "PDF com ano diferente no nome: " + ", ".join(p.name for p in outros),
                    laudo["numero"], str(outros[0]))
        return ("SEM PDF", f"{numero}-{ano}_assinado.pdf não foi encontrado nas pastas configuradas",
                laudo["numero"], "")
    pdf = escolher_pdf(candidatos)
    if pdf is None:
        return ("SEM ASSINATURA", "PDF encontrado, mas sem assinatura digital: " + ", ".join(p.name for p in candidatos),
                laudo["numero"], str(candidatos[0]))

    erros = conferir(caso, laudo_sis, ler_capa(pdf))
    if erros:
        return "DIVERGÊNCIA", "; ".join(erros), laudo["numero"], str(pdf)
    if not args.enviar:
        return "CONFERIDO", "dados conferem; não enviado (modo de conferência)", laudo["numero"], str(pdf)

    if args.confirmar:
        r = perguntar(f"\n   Enviar e assinar {pdf.name} no laudo {laudo['numero']} (ocorrência {linha['ocorrencia']})? [s/N] ")
        if r.strip().lower() not in ("s", "sim"):
            return "PULADO", "você escolheu não enviar", laudo["numero"], str(pdf)

    enviar_e_assinar(page, laudo["ri"], pdf)
    depois = {l["numero"]: l for l in ler_laudos(page)}.get(laudo["numero"])
    if depois and "PENDENTE" in depois["situacao"].upper():
        return ("VERIFICAR", f"enviado, mas a situação continua \"{depois['situacao']}\"; confira no Galileu",
                laudo["numero"], str(pdf))
    return "ENVIADO", f"anexado e assinado ({depois['situacao'] if depois else 'situação não lida'})", laudo["numero"], str(pdf)


def pasta_relatorios():
    for pasta in (PASTA_PROGRAMA / "Relatorios", BASE_LOCAL / "Relatorios"):
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            teste = pasta / ".teste"
            teste.write_text("ok")
            teste.unlink()
            return pasta
        except OSError:
            continue
    return Path.cwd()


def abrir_navegador(p):
    PERFIL.mkdir(parents=True, exist_ok=True)
    try:
        return p.chromium.launch_persistent_context(
            str(PERFIL), channel="msedge", headless=False, no_viewport=True,
            args=["--start-maximized"], accept_downloads=False)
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
    ap.add_argument("--pasta", type=Path, action="append",
                    help="pasta com os laudos assinados, só nesta execução (pode repetir)")
    args = ap.parse_args()

    if args.configurar:
        configurar()
        return

    pastas = args.pasta or ler_config()["pastas"]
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

    print("Procurando os PDFs dos laudos em:")
    for p in pastas:
        print("   ", p)
    pdfs, pdfs_por_numero = indexar_pdfs(pastas)
    print(f"Laudos (PDF) encontrados: {len(pdfs)}")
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
                try:
                    sit, det, laudo, pdf = processar(page, linha, pdfs, pdfs_por_numero, args)
                except (PWTimeout, RuntimeError) as e:
                    sit, det, laudo, pdf = "ERRO", str(e).splitlines()[0][:300], "", ""
                print(f"      {sit}: {det}")
                resultados.append({"ocorrencia": linha["ocorrencia"], "caso": linha["caso"], "laudo": laudo,
                                   "situacao": sit, "detalhe": det, "pdf": pdf, "documento": linha["documento"]})
        except PWError as e:
            if not resultados and "closed" in str(e).lower():
                sys.exit("\nA janela do navegador foi fechada antes do fim. Nada foi feito.")
            print(f"\nInterrompido: {str(e).splitlines()[0]}")
        finally:
            try:
                ctx.close()
            except PWError:
                pass

    arq = pasta_relatorios() / f"envio_{datetime.now():%Y-%m-%d_%Hh%M}.csv"
    with open(arq, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["ocorrencia", "caso", "laudo", "situacao", "detalhe", "pdf", "documento"],
                           delimiter=";")
        w.writeheader()
        w.writerows(resultados)

    print("\n================ RESUMO ================")
    for sit in ("ENVIADO", "CONFERIDO", "DIVERGÊNCIA", "SEM ASSINATURA", "VERIFICAR", "ERRO", "SEM PDF",
                "SEM LAUDO NO SISTEMA", "JÁ ASSINADO", "PULADO"):
        grupo = [r for r in resultados if r["situacao"] == sit]
        if grupo:
            print(f"\n{sit} ({len(grupo)}):")
            for r in grupo:
                print(f"   - ocorrência {r['ocorrencia']} | laudo {r['laudo'] or '-'} | {r['detalhe']}")
    print(f"\nRelatório salvo em: {arq}")
    if resultados and perguntar("Abrir o relatório agora? [s/N] ").strip().lower() in ("s", "sim"):
        os.startfile(arq)


if __name__ == "__main__":
    main()
