"""
Protocolo de entrega do material e laudo ao setor de custódia (PDF A4 paisagem, para imprimir).

É gerado sozinho no fim de cada envio ao Galileu, com os laudos ENVIADOS naquela execução.
Também pode ser refeito a partir dos relatórios de envio já salvos, juntando um ou mais envios:
  python protocolo_entrega.py
"""
import csv
import re
import sys
from datetime import datetime

import pymupdf

LARGURA, ALTURA = 842, 595  # A4 paisagem, em pontos
MARGEM = 36
RODAPE = ALTURA - 30
ALT_LINHA = 34              # altura mínima: precisa caber uma assinatura
COLUNAS = [                 # (título, largura, campo)
    ("Nº", 26, "n"),
    ("Laudo", 112, "laudo"),
    ("Ocorrência", 64, "ocorrencia"),
    ("Destino", 222, "destino"),
    ("Data de envio", 78, "enviado_em"),
    ("Recebido em", 84, "recebido"),
    ("Assinatura (custódia)", 184, "assinatura"),
]


def destino(documento):
    """'Ofício 30/2026 Delegacia de Polícia de Cidelândia' -> 'Delegacia de Polícia de Cidelândia'."""
    m = re.match(r"^.*?\S+/\d{4}\s+(.+)$", documento or "")
    return (m.group(1) if m else documento or "").strip()


def _quebrar(texto, largura, fonte="helv", tam=9):
    linhas, atual = [], ""
    for palavra in str(texto or "").split():
        teste = f"{atual} {palavra}".strip()
        if atual and pymupdf.get_text_length(teste, fonte, tam) > largura:
            linhas.append(atual)
            atual = palavra
        else:
            atual = teste
    return linhas + [atual] if atual else linhas


def _cabecalho(pagina, total, gerado):
    y = MARGEM + 12
    pagina.insert_text((MARGEM, y), "PROTOCOLO DE ENTREGA DE MATERIAL E LAUDO", fontname="hebo", fontsize=14)
    pagina.insert_text((MARGEM, y + 18), "Destinatário: Setor de Custódia", fontname="helv", fontsize=10)
    direita = f"Gerado em {gerado:%d/%m/%Y %H:%M}   |   Laudos: {total}"
    pagina.insert_text((LARGURA - MARGEM - pymupdf.get_text_length(direita, "helv", 10), y + 18),
                       direita, fontname="helv", fontsize=10)
    y += 30
    x = MARGEM
    for titulo, larg, _ in COLUNAS:
        pagina.draw_rect(pymupdf.Rect(x, y, x + larg, y + 20), color=(0, 0, 0), fill=(0.88, 0.88, 0.88), width=0.6)
        pagina.insert_text((x + 4, y + 13.5), titulo, fontname="hebo", fontsize=9)
        x += larg
    return y + 20


def gerar(itens, arquivo, gerado=None):
    """itens: dicts com laudo, ocorrencia, destino e enviado_em (texto). Devolve o caminho do PDF."""
    gerado = gerado or datetime.now()
    doc = pymupdf.open()
    pagina = doc.new_page(width=LARGURA, height=ALTURA)
    y = _cabecalho(pagina, len(itens), gerado)
    for n, item in enumerate(itens, 1):
        celulas = {**item, "n": n, "recebido": "____/____/______", "assinatura": ""}
        textos = [_quebrar(celulas.get(campo), larg - 8) for _, larg, campo in COLUNAS]
        alt = max(ALT_LINHA, 12 * max(len(t) for t in textos) + 10)
        if y + alt > RODAPE - 10:
            pagina = doc.new_page(width=LARGURA, height=ALTURA)
            y = _cabecalho(pagina, len(itens), gerado)
        x = MARGEM
        for (_, larg, _), linhas in zip(COLUNAS, textos):
            pagina.draw_rect(pymupdf.Rect(x, y, x + larg, y + alt), color=(0, 0, 0), width=0.6)
            ty = y + (alt - 12 * len(linhas)) / 2 + 9
            for linha in linhas:
                pagina.insert_text((x + 4, ty), linha, fontname="helv", fontsize=9)
                ty += 12
            x += larg
        y += alt
    if y + 40 > RODAPE - 10:  # "Entregue por" não cabe: vai para mais uma página
        pagina = doc.new_page(width=LARGURA, height=ALTURA)
        y = _cabecalho(pagina, len(itens), gerado)
    pagina.insert_text((MARGEM, y + 36), "Entregue por: " + "_" * 50 + "     Data: ____/____/______",
                       fontname="helv", fontsize=10)
    for i, pg in enumerate(doc, 1):
        texto = f"Página {i} de {len(doc)}"
        pg.insert_text((LARGURA - MARGEM - pymupdf.get_text_length(texto, "helv", 8), RODAPE),
                       texto, fontname="helv", fontsize=8)
    doc.save(str(arquivo))
    doc.close()
    return arquivo


def novo_arquivo(pasta):
    base = f"protocolo_{datetime.now():%Y-%m-%d_%Hh%M}"
    arq, i = pasta / f"{base}.pdf", 2
    while arq.exists():  # nunca sobrescreve um protocolo já gerado
        arq, i = pasta / f"{base}_{i}.pdf", i + 1
    return arq


def itens_enviados(resultados, data_padrao=""):
    """Só o que foi de fato enviado e assinado no Galileu."""
    return [{"laudo": r["laudo"], "ocorrencia": r["ocorrencia"], "destino": destino(r["documento"]),
             "enviado_em": r.get("enviado_em") or data_padrao}
            for r in resultados if r["situacao"] == "ENVIADO"]


def ler_relatorio(arq):
    """Relatórios antigos não têm a hora de cada envio: usa a data do nome do arquivo."""
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", arq.name)
    data = f"{m.group(3)}/{m.group(2)}/{m.group(1)}" if m else ""
    with open(arq, newline="", encoding="utf-8-sig") as f:
        return itens_enviados(csv.DictReader(f, delimiter=";"), data)


def main():
    import os

    import enviar_laudos_galileu as g

    envios = []
    for arq in sorted(g.pasta_relatorios().glob("envio_*.csv"), reverse=True):
        itens = ler_relatorio(arq)
        if itens:
            envios.append((arq, itens))
        if len(envios) == 20:
            break
    if not envios:
        sys.exit("Nenhum relatório com laudos enviados foi encontrado.")
    print("\n=========== PROTOCOLO DE ENTREGA ===========")
    print("Envios com laudos assinados no Galileu (mais recentes primeiro):\n")
    for i, (arq, itens) in enumerate(envios, 1):
        m = re.search(r"(\d{4})-(\d{2})-(\d{2})_(\d{2})h(\d{2})", arq.name)
        quando = "{2}/{1}/{0} {3}:{4}".format(*m.groups()) if m else arq.stem
        print(f"  {i:>2} - {quando}  ({len(itens)} laudo(s))")
    r = g.perguntar("\nQuais envios entram no protocolo? (ex.: 1 ou 1,2,3; Enter = cancelar): ")
    escolhidos = sorted({int(n) for n in re.findall(r"\d+", r) if 1 <= int(n) <= len(envios)}, reverse=True)
    if not escolhidos:
        print("Cancelado: nenhum protocolo gerado.")
        return
    por_laudo = {}
    for n in escolhidos:  # do mais antigo para o mais recente, sem repetir laudo
        for item in envios[n - 1][1]:
            por_laudo[item["laudo"]] = item
    arq = gerar(list(por_laudo.values()), novo_arquivo(g.pasta_relatorios("Protocolos")))
    print(f"\nProtocolo com {len(por_laudo)} laudo(s) salvo em: {arq}")
    if g.perguntar("Abrir para imprimir? [s/N] ").lower() in ("s", "sim"):
        os.startfile(arq)


if __name__ == "__main__":
    main()
