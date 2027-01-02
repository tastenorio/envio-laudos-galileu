"""Recebe ocorrências no Galileu, inicia a perícia, gera o número do laudo e baixa a requisição.

Para cada número de ocorrência informado:
  1. "Ocorrências do Setor": busca rápida pelo número -> receber -> Sim;
  2. "Ocorrências Não Iniciadas": Iniciar Perícia -> Sim;
  3. "Ocorrências em Andamento": baixa o PDF da requisição para a pasta do caso
     (ex.: ...\\2026\\12-2026\\eficiencia\\147493\\) e, na janela LAUDO,
     Incluir Laudo -> modelo "LAUDO EM BRANCO" -> GERAR DOCUMENTO -> Cancelar;
  4. no final, mostra e salva (CSV) a lista ocorrência -> nº do laudo.

Etapas já feitas são puladas (rodar de novo não duplica laudos). Antes de alterar
qualquer coisa, o programa mostra o que encontrou e pede confirmação.

Uso (normalmente pelo menu do "Enviar laudos ao Galileu.bat"):
  python receber_ocorrencias.py                     # pergunta os números
  python receber_ocorrencias.py 147493 147326       # números na linha de comando
  python receber_ocorrencias.py --arquivo lista.txt # números de um arquivo
  python receber_ocorrencias.py --simular 147493    # só mostra o que faria
  python receber_ocorrencias.py --configurar        # pasta onde salvar as requisições
"""
import argparse
import csv
import re
import sys
from datetime import datetime
from pathlib import Path

import enviar_laudos_galileu as g
from playwright.sync_api import Error as PWError
from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

TABELA_SETOR = "tabelaSolicitacoesBalistica"
BLOCOS = {
    "setor": re.compile(r"Ocorr\S*ncias\s+do\s+Setor", re.I),
    "nao_iniciadas": re.compile(r"N\S*o\s+Iniciadas", re.I),
    "andamento": re.compile(r"em\s+Andamento", re.I),
}

JS_LINHAS = """(t) => {
  const tab = document.getElementById(t);
  if (!tab) return [];
  const cab = [...tab.querySelectorAll('thead th')].map(h => h.innerText.trim());
  const col = n => cab.indexOf(n);
  const txt = (r, n) => col(n) >= 0 ? r.cells[col(n)].innerText.trim().replace(/\\s+/g, ' ') : '';
  return [...tab.querySelectorAll('tbody tr[data-ri]')].map(r => ({
    ri: r.getAttribute('data-ri'),
    ocorrencia: (r.getAttribute('data-rk') || txt(r, 'Ocorrência')).trim(),
    caso: txt(r, 'Caso'),
    envolvido: txt(r, 'Envolvido') || txt(r, 'Periciando'),
    documento: txt(r, 'Documento'),
    botoes: [...r.querySelectorAll('a[id], button[id]')].map(b => b.id.split(':').pop()),
  }));
}"""


# ----------------------------------------------------------------------------- configuração
def caminho_valido(modelo):
    """Só aceita caminho completo (C:\\... ou \\\\servidor\\...). Um texto solto, como uma lista
    de números colada no lugar errado, viraria uma pasta relativa dentro do programa."""
    p = Path(modelo)
    return p.is_absolute() and not re.fullmatch(r"[\d\s,;]+", p.name)


def pasta_requisicoes(cfg, ocorrencia, quando=None):
    modelo = cfg.get("pasta_requisicoes")
    if not modelo or not caminho_valido(modelo):
        return None
    quando = quando or datetime.now()
    return Path(modelo.format(ano=f"{quando:%Y}", mes=f"{quando:%m}")) / ocorrencia


def sugerir_modelo(cfg):
    """Procura, nas pastas dos laudos, uma estrutura ANO\\MM-ANO\\eficiencia."""
    raizes = [Path(r) for r in cfg.get("pastas", [])]
    for base in [b for r in raizes for b in (r, r.parent)]:  # primeiro: pasta por ano (muda sozinha na virada)
        if any(a.is_dir() and any(a.glob("[01][0-9]-*/eficiencia")) for a in base.glob("20[0-9][0-9]")):
            return str(base / "{ano}" / "{mes}-{ano}" / "eficiencia")
    for base in raizes:
        if any(base.glob("[01][0-9]-20[0-9][0-9]/eficiencia")):
            return str(base / "{mes}-{ano}" / "eficiencia")
    return ""


def configurar(cfg):
    print("\n=========== PASTA DAS REQUISIÇÕES ===========")
    print("Cada requisição baixada vai para uma subpasta com o número da ocorrência.")
    print("Use {mes} e {ano} para a pasta mudar sozinha a cada mês, ex.:")
    print(r"   C:\Laudos\{ano}\{mes}-{ano}\eficiencia   ->   C:\Laudos\2026\12-2026\eficiencia\147493")
    atual = cfg.get("pasta_requisicoes") or sugerir_modelo(cfg)
    if atual:
        print(f"\nAtual/sugerida: {atual}")
    while True:
        r = g.perguntar("Caminho (Enter = manter; N = não baixar requisições): ").strip().strip('"')
        if r.upper() == "N":
            cfg["pasta_requisicoes"] = ""
        elif r:
            if not caminho_valido(r):
                print("   Isso não é um caminho completo de pasta (ex.: C:\\Laudos\\{ano}\\{mes}-{ano}\\eficiencia).")
                print("   Não cole aqui os números das ocorrências: eles são pedidos depois.")
                continue
            cfg["pasta_requisicoes"] = r
        elif atual:
            cfg["pasta_requisicoes"] = atual
        break
    g.salvar_config(cfg)
    exemplo = pasta_requisicoes(cfg, "147493")
    print("Configuração salva." + (f" Exemplo: {exemplo}" if exemplo else " Requisições não serão baixadas."))
    return cfg


def oferecer_pasta(cfg):
    """Configuração gravada como "não baixar": avisa e oferece a pasta sugerida (antes passava em silêncio)."""
    print("\nATENÇÃO: o programa está configurado para NÃO baixar as requisições.")
    sugestao = sugerir_modelo(cfg)
    if not sugestao:
        print("   Para baixar, informe a pasta na opção 8 do menu.")
        return cfg
    print(f"   Pasta sugerida: {sugestao}")
    if g.perguntar("Baixar as requisições nessa pasta, agora e nas próximas vezes? [s/N] ").lower() in ("s", "sim"):
        cfg["pasta_requisicoes"] = sugestao
        g.salvar_config(cfg)
    return cfg


def ler_numeros(args):
    texto = " ".join(args.numeros)
    if args.arquivo:
        texto += " " + Path(args.arquivo).read_text(encoding="utf-8", errors="replace")
    if not texto.strip():
        print("Digite ou cole os números das ocorrências (espaço, vírgula ou um por linha).")
        print("Linha vazia termina.")
        while True:
            linha = g.perguntar("> ")
            if not linha:
                break
            texto += " " + linha
    vistos = []
    for n in re.findall(r"(?<!\d)\d{5,7}(?!\d)", texto):
        if n not in vistos:
            vistos.append(n)
    return vistos


# ----------------------------------------------------------------------------- Galileu
def abrir_bloco(page, nome):
    g.ir_para_painel(page)
    g.garantir_login(page)
    bloco = page.locator("a.ui-commandlink", has_text=BLOCOS[nome]).first
    try:
        bloco.wait_for(state="visible", timeout=10000)
    except PWTimeout:
        page.get_by_role("link", name="Perícia", exact=True).first.click()
        page.get_by_text("Painel de Perícias", exact=True).first.click()
        page.wait_for_load_state("domcontentloaded")
        bloco.wait_for(state="visible", timeout=30000)
    bloco.click()
    g.esperar_ajax(page)


def linhas_perito(page, nome):
    """Todas as linhas (todas as páginas) de um bloco do perito: {ocorrência: linha}."""
    abrir_bloco(page, nome)
    page.locator(f'[id="{g.TABELA}"]').wait_for()
    linhas, pagina = {}, 0
    while True:
        for l in page.evaluate(JS_LINHAS, g.TABELA):
            l["pagina"] = pagina
            linhas[l["ocorrencia"]] = l
        prox = page.locator(f'[id="{g.TABELA}_paginator_bottom"] .ui-paginator-next')
        if prox.count() == 0 or "ui-state-disabled" in (prox.first.get_attribute("class") or ""):
            return linhas
        prox.first.click()
        g.esperar_ajax(page)
        pagina += 1


def linha_perito(page, nome, ocorrencia):
    """Abre o bloco, vai à página da ocorrência e devolve a linha atual (posições mudam a cada ação)."""
    abrir_bloco(page, nome)
    page.locator(f'[id="{g.TABELA}"]').wait_for()
    while True:
        for l in page.evaluate(JS_LINHAS, g.TABELA):
            if l["ocorrencia"] == ocorrencia:
                return l
        prox = page.locator(f'[id="{g.TABELA}_paginator_bottom"] .ui-paginator-next')
        if prox.count() == 0 or "ui-state-disabled" in (prox.first.get_attribute("class") or ""):
            return None
        prox.first.click()
        g.esperar_ajax(page)


def linha_setor(page, ocorrencia):
    """Busca rápida (campo "Número") em Ocorrências do Setor."""
    abrir_bloco(page, "setor")
    page.locator(f'[id="{TABELA_SETOR}"]').wait_for()
    campo = page.locator('[id$="campoNumeroRapido_input"]').first
    campo.click()
    campo.fill("")
    campo.press_sequentially(ocorrencia)
    campo.press("Enter")
    g.esperar_ajax(page, 1)
    return next((l for l in page.evaluate(JS_LINHAS, TABELA_SETOR) if l["ocorrencia"] == ocorrencia), None)


def confirmar_sim(page):
    sim = page.locator(".ui-confirm-dialog:visible .ui-confirmdialog-yes").first
    sim.wait_for(state="visible", timeout=30000)
    sim.click()
    g.esperar_ajax(page, 1.5)
    if (e := g.mensagens_erro(page)):
        raise RuntimeError(" | ".join(e))


def receber(page, ocorrencia):
    l = linha_setor(page, ocorrencia)
    if l is None or "receberNovaSolicitacao" not in l["botoes"]:
        raise RuntimeError("não está mais disponível para receber em Ocorrências do Setor")
    page.locator(f'[id="{TABELA_SETOR}:{l["ri"]}:receberNovaSolicitacao"]').click()
    confirmar_sim(page)
    return l


def iniciar(page, ocorrencia):
    l = linha_perito(page, "nao_iniciadas", ocorrencia)
    if l is None or "cmdIniciarPericia" not in l["botoes"]:
        raise RuntimeError("não apareceu em Ocorrências Não Iniciadas depois de recebida")
    page.locator(f'[id="{g.TABELA}:{l["ri"]}:cmdIniciarPericia"]').click()
    confirmar_sim(page)


def laudos_da_ocorrencia(page):
    return [l for l in g.ler_laudos(page) if g.e_laudo(l) and "CANCEL" not in l["situacao"].upper()]


def gerar_laudo(page):
    """Na janela LAUDO aberta: Incluir Laudo -> LAUDO EM BRANCO -> GERAR DOCUMENTO -> Cancelar."""
    antes = {l["numero"] for l in g.ler_laudos(page)}
    dlg = page.locator(f'[id="{g.widget(page, "modalPericiaLaudoDlg")}"]')
    dlg.get_by_role("button", name=re.compile(r"^\s*Incluir Laudo\s*$")).click()
    g.esperar_ajax(page)
    page.locator('[id="modeloCadastro_label"]').click()
    page.locator("li.ui-selectonemenu-item:visible", has_text=re.compile(r"^\s*LAUDO EM BRANCO\s*$", re.I)).first.click()
    g.esperar_ajax(page)
    page.locator('[id="btnGerarLaudoModelo"]').click()  # o Galileu também baixa o .doc em branco (ignorado)
    g.esperar_ajax(page, 2)
    if (e := g.mensagens_erro(page)):
        raise RuntimeError("erro ao gerar o laudo: " + " | ".join(e))
    page.locator('[id="btnCancelarInclusao"]').click()
    g.esperar_ajax(page)
    novos = [l for l in laudos_da_ocorrencia(page) if l["numero"] not in antes]
    if not novos:
        raise RuntimeError("o Galileu não mostrou o número do laudo gerado")
    return novos[-1]


def tem_requisicao(pasta):
    return pasta is not None and pasta.is_dir() and any(pasta.glob("*.pdf"))


def finalizar(page, ocorrencia, pasta, gerar=True):
    """Em andamento: baixa a requisição (se faltar) e gera o laudo (se não houver). Devolve (linha, laudo, req, nota)."""
    l = linha_perito(page, "andamento", ocorrencia)
    if l is None:
        raise RuntimeError("não apareceu em Ocorrências em Andamento")
    req, nota = "", []
    if pasta is None:
        nota.append("requisição NÃO baixada: pasta não configurada, use a opção 8")
    else:
        if tem_requisicao(pasta):
            req = "já estava na pasta"
        else:
            _, arq = g.ler_dados_solicitacao(page, l["ri"], baixar_em=pasta)
            req = str(arq) if arq else ""
            if not arq:
                nota.append("requisição não baixada")
    g.botao_linha(page, l["ri"], "cmdLaudo").click()
    g.esperar_ajax(page)
    existentes = laudos_da_ocorrencia(page)
    if existentes:
        laudo, nota = existentes[-1], nota + ["laudo já existia"]
    elif gerar:
        laudo = gerar_laudo(page)
    else:
        laudo = None
    page.evaluate("() => PF('modalPericiaLaudoDlg').hide()")
    g.esperar_ajax(page, 0.3)
    return l, laudo, req, "; ".join(nota)


# ----------------------------------------------------------------------------- fluxo
def levantar(page, numeros):
    """Onde está cada ocorrência agora (nada é alterado)."""
    andamento = linhas_perito(page, "andamento")
    nao_iniciadas = linhas_perito(page, "nao_iniciadas")
    estado = {}
    for n in numeros:
        if n in andamento:
            estado[n] = ("andamento", andamento[n])
        elif n in nao_iniciadas:
            estado[n] = ("recebida", nao_iniciadas[n])
        else:
            l = linha_setor(page, n)
            estado[n] = ("setor", l) if l and "receberNovaSolicitacao" in l["botoes"] else ("ausente", None)
    return estado


PLANO = {
    "setor": "receber -> iniciar -> requisição -> gerar laudo",
    "recebida": "iniciar -> requisição -> gerar laudo (já recebida)",
    "andamento": "requisição -> gerar laudo, se ainda não houver (já iniciada)",
    "ausente": "NÃO ENCONTRADA no Setor nem nas suas listas (nada será feito)",
}


def processar(page, n, onde, cfg):
    pasta = pasta_requisicoes(cfg, n)
    feito = []
    if onde == "setor":
        receber(page, n)
        feito.append("recebida")
        onde = "recebida"
    if onde == "recebida":
        iniciar(page, n)
        feito.append("iniciada")
    l, laudo, req, nota = finalizar(page, n, pasta)
    if req and req != "já estava na pasta":
        feito.append("requisição baixada")
    if laudo and "laudo já existia" not in nota:
        feito.append("laudo gerado")
    return l, laudo, req, ", ".join(feito) + (f" ({nota})" if nota else "")


class _Fim(Exception):
    """Encerra o bloco do navegador depois do modo só-requisições."""


def baixar_so_requisicoes(page, numeros, cfg):
    """Só baixa a requisição das ocorrências já em andamento (nada é alterado no Galileu)."""
    resultados = []
    for i, n in enumerate(numeros, 1):
        print(f"\n[{i}/{len(numeros)}] Ocorrência {n}")
        r = {"ocorrencia": n}
        try:
            l = linha_perito(page, "andamento", n)
            if l is None:
                r.update(situacao="NÃO ENCONTRADA", detalhe="não está em Ocorrências em Andamento (nada feito)")
            else:
                r.update({k: l.get(k, "") for k in ("caso", "documento", "envolvido")})
                pasta = pasta_requisicoes(cfg, n)
                if tem_requisicao(pasta):
                    r.update(situacao="OK", requisicao="já estava na pasta", detalhe="requisição já estava na pasta")
                else:
                    _, arq = g.ler_dados_solicitacao(page, l["ri"], baixar_em=pasta)
                    r.update(situacao="OK" if arq else "ERRO", requisicao=str(arq or ""),
                             detalhe="requisição baixada" if arq else "o Galileu não entregou o PDF da requisição")
        except (PWTimeout, RuntimeError) as e:
            r.update(situacao="ERRO", detalhe=str(e).splitlines()[0][:300])
        print(f"      {r['situacao']}: {r.get('requisicao') or r['detalhe']}")
        resultados.append(r)
    return resultados


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("numeros", nargs="*", help="números das ocorrências")
    ap.add_argument("--arquivo", help="arquivo de texto com os números")
    ap.add_argument("--simular", action="store_true", help="só mostra o que seria feito")
    ap.add_argument("--configurar", action="store_true", help="pasta onde salvar as requisições")
    ap.add_argument("--so-requisicoes", action="store_true",
                    help="só baixa as requisições que faltam das ocorrências em andamento (não altera o Galileu)")
    args = ap.parse_args()

    cfg = g.ler_config()
    if args.configurar:
        configurar(cfg)
        return
    modelo = cfg.get("pasta_requisicoes")
    if modelo is None:
        cfg = configurar(cfg)
    elif modelo and not caminho_valido(modelo):
        print(f"\nATENÇÃO: a pasta das requisições configurada não é um caminho completo: {modelo!r}")
        cfg = configurar(cfg)
    elif not modelo:
        cfg = oferecer_pasta(cfg)

    numeros = ler_numeros(args)
    if not numeros:
        sys.exit("Nenhum número de ocorrência informado.")
    print(f"\nOcorrências: {', '.join(numeros)}")
    exemplo = pasta_requisicoes(cfg, numeros[0])
    print("Requisições em:", exemplo.parent if exemplo else "(não serão baixadas)")
    print(f"   (configuração: {g.CONFIG} -> {cfg.get('pasta_requisicoes')!r})")

    resultados = []
    with sync_playwright() as p:
        ctx = g.abrir_navegador(p)
        ctx.set_default_timeout(30000)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        try:
            if args.so_requisicoes:
                if exemplo is None:
                    sys.exit("A pasta das requisições não está configurada (opção 8).")
                resultados = baixar_so_requisicoes(page, numeros, cfg)
                raise _Fim
            print("\nVerificando onde está cada ocorrência (nada é alterado nesta etapa)...")
            estado = levantar(page, numeros)
            print("\n================ O QUE SERÁ FEITO ================")
            for n in numeros:
                print(f"  {n}: {PLANO[estado[n][0]]}")
            a_fazer = [n for n in numeros if estado[n][0] != "ausente"]
            if args.simular or not a_fazer:
                print("\n(simulação: nada foi alterado)" if args.simular else "\nNada a fazer.")
                resultados = [{"ocorrencia": n, "situacao": "SIMULAÇÃO" if estado[n][0] != "ausente" else "NÃO ENCONTRADA",
                               "detalhe": PLANO[estado[n][0]],
                               **({k: estado[n][1].get(k, "") for k in ("caso", "documento", "envolvido")} if estado[n][1] else {})}
                              for n in numeros]
            elif g.perguntar(f"\nProsseguir com {len(a_fazer)} ocorrência(s)? [s/N] ").lower() not in ("s", "sim"):
                print("Cancelado: nada foi alterado.")
                return
            else:
                for i, n in enumerate(numeros, 1):
                    onde, linha0 = estado[n]
                    print(f"\n[{i}/{len(numeros)}] Ocorrência {n}")
                    r = {"ocorrencia": n, **({k: linha0.get(k, "") for k in ("caso", "documento", "envolvido")} if linha0 else {})}
                    if onde == "ausente":
                        r.update(situacao="NÃO ENCONTRADA", detalhe=PLANO["ausente"])
                    else:
                        try:
                            l, laudo, req, det = processar(page, n, onde, cfg)
                            r.update({k: l.get(k, "") or r.get(k, "") for k in ("caso", "documento", "envolvido")})
                            r.update(situacao="OK", laudo=laudo["numero"] if laudo else "", requisicao=req, detalhe=det)
                        except (PWTimeout, RuntimeError) as e:
                            r.update(situacao="ERRO", detalhe=str(e).splitlines()[0][:300])
                    print(f"      {r['situacao']}: {r.get('laudo', '')} {r.get('detalhe', '')}".rstrip())
                    resultados.append(r)
        except _Fim:
            pass
        except PWError as e:
            if not resultados and "closed" in str(e).lower():
                sys.exit("\nA janela do navegador foi fechada antes do fim.")
            print(f"\nInterrompido: {str(e).splitlines()[0]}")
        finally:
            try:
                ctx.close()
            except PWError:
                pass

    if not resultados:
        return
    campos = ["ocorrencia", "laudo", "situacao", "detalhe", "caso", "documento", "envolvido", "requisicao"]
    arq = g.pasta_relatorios() / f"recebimento_{datetime.now():%Y-%m-%d_%Hh%M}.csv"
    with open(arq, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(resultados)

    print("\n================ OCORRÊNCIA -> LAUDO ================")
    for r in resultados:
        print(f"  {r['ocorrencia']}  ->  {r.get('laudo') or '-':<20} {r['situacao']}"
              + (f"  ({r['detalhe']})" if r["situacao"] != "OK" else ""))
    sem_req = [r["ocorrencia"] for r in resultados if r["situacao"] == "OK" and not r.get("requisicao")]
    if sem_req:
        print(f"\nATENÇÃO: requisição NÃO baixada em {len(sem_req)} ocorrência(s): {', '.join(sem_req)}")
    print(f"\nRelatório salvo em: {arq}")
    if g.perguntar("Abrir o relatório agora? [s/N] ").lower() in ("s", "sim"):
        import os
        os.startfile(arq)


if __name__ == "__main__":
    main()
