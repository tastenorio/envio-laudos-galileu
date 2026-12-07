"""Revisão da descrição do material do laudo com o Gemini.

Compara três fontes:
  - a requisição (PDF, normalmente escaneado);
  - o item "Descrição do material examinado" do laudo;
  - as fotografias do Apêndice Fotográfico do laudo.
Devolve CONFERE, DIVERGE ou INCONCLUSIVO, com as divergências explicadas. A troca de
nomes pela autoridade requisitante (ex.: "cartucho" por "estojo") é apontada como
divergência de TERMINOLOGIA, para o perito decidir no final.
"""
import json
import re
import time
from pathlib import Path

import pymupdf

MODELO_PADRAO = "gemini-3.5-flash"
LIMITE_PDF_INLINE = 15 * 1024 * 1024  # acima disso, a requisição vai como imagens das páginas

PROMPT = """Você é perito criminal em balística forense e está revisando um laudo antes do envio.

Compare o MATERIAL descrito em três fontes:
1. REQUISIÇÃO: o documento da autoridade que solicitou o exame (anexo em PDF ou imagens), junto com o
   CADASTRO NO GALILEU (lista de evidências que a autoridade registrou no sistema). Se os dois
   discordarem entre si, considere o documento da requisição como principal e cite a diferença.
2. LAUDO: o texto do item "Descrição do material examinado" (abaixo).
3. FOTOS: as páginas do Apêndice Fotográfico do laudo (imagens anexas, com as legendas).

Verifique se é o mesmo material: tipo de objeto, quantidade, calibre, marca/modelo e número de série
(quando constarem). Diferenças de detalhe que a requisição simplesmente não informa NÃO são divergência.

Classifique cada divergência em um tipo:
- "terminologia": a autoridade usou nome técnico errado para o mesmo objeto (ex.: chamou de "cartucho"
  o que é "estojo"; "projétil" por "munição"; "revólver" por "pistola"; "espingarda" por "carabina";
  arma de pressão chamada de arma de fogo). É comum e o laudo, feito pelo perito, costuma estar certo.
- "quantidade": número de itens diferente.
- "identificacao": calibre, marca, modelo ou número de série diferentes.
- "material_diferente": objeto que não corresponde (outro material, item faltando ou sobrando).
- "foto": a foto não mostra o que o laudo descreve (ou mostra outra coisa).

Responda SOMENTE com JSON neste formato:
{
  "resultado": "CONFERE" | "DIVERGE" | "INCONCLUSIVO",
  "material_requisicao": "resumo curto do material segundo a requisição",
  "material_laudo": "resumo curto do material segundo o laudo",
  "material_foto": "resumo curto do que as fotos mostram",
  "divergencias": [{"tipo": "...", "descricao": "explicação curta e objetiva"}],
  "observacao": "comentário curto, se necessário"
}
Se houver QUALQUER divergência listada (inclusive de terminologia), o resultado é "DIVERGE".
Use "INCONCLUSIVO" quando não for possível ler alguma das fontes.

TEXTO DO LAUDO (item Descrição do material examinado):
---
{texto_laudo}
---
"""

LIXO_PAGINA = re.compile(
    r"^(Assinado digitalmente|ND: C=BR|Certificado|Raz[ãa]o:|Localiza[çc][ãa]o:|Data: \d|Foxit|"
    r"A forma eletr[ôo]nica|da Medida Provis[óo]ria|Per[íi]cia Oficial de Natureza|P[áa]gina \d+ de \d+|"
    r"LAUDO N[º°o]|[A-ZÀ-Ú ]+:\d{11}$|ESTADO DO MARANH|SECRETARIA DE ESTADO|DEPARTAMENTO DE PER|"
    r"DIRE[ÇC][ÃA]O REGIONAL|INSTITUTO DE CRIMINAL)", re.I)


# ----------------------------------------------------------------------------- laudo
def texto_material_laudo(pdf):
    """Trecho 'Descrição do material examinado' (até o item seguinte); se não achar, o laudo todo."""
    with pymupdf.open(pdf) as d:
        linhas = [l for p in d for l in p.get_text().splitlines()]
    limpo = "\n".join(l for l in (x.strip() for x in linhas) if l and not LIXO_PAGINA.match(l))
    m = re.search(r"Descri[çc][ãa]o\s+do\s+material\s+examinado(.*?)(?=\n\s*\d+\.\d+\.\d+\s+\S|\n\s*\d+\s+RESPOSTA|\Z)",
                  limpo, re.I | re.S)
    trecho = m.group(1).strip() if m else limpo
    return trecho[:12000]


def imagens_apendice(pdf, dpi=100, max_paginas=6):
    """JPEGs das páginas do Apêndice Fotográfico (com as legendas)."""
    with pymupdf.open(pdf) as d:
        # o título da seção é em maiúsculas; o texto do laudo cita "Apêndice Fotográfico" em minúsculas
        inicio = next((i for i, p in enumerate(d) if re.search(r"AP[ÊE]NDICE\s+FOTOGR[ÁA]FICO", p.get_text())), None)
        if inicio is None:
            # sem o título: páginas com imagens grandes depois da capa
            paginas = [i for i, p in enumerate(d) if i > 0 and any(
                d.extract_image(x[0]).get("width", 0) > 500 for x in p.get_images())]
        else:
            paginas = list(range(inicio, len(d)))
        return [d[i].get_pixmap(dpi=dpi).tobytes("jpeg") for i in paginas[:max_paginas]]


# ----------------------------------------------------------------------------- requisição
def indexar_pastas_caso(pastas):
    """{ocorrência: [pasta]} para pastas cujo nome começa com o número da ocorrência (ex.: '145705')."""
    idx = {}
    for raiz in pastas:
        for d in Path(raiz).rglob("*"):
            if d.is_dir():
                m = re.match(r"^(\d{5,7})(?!\d)", d.name)
                if m:
                    idx.setdefault(m.group(1), []).append(d)
    return idx


def requisicoes_na_pasta(pasta, padrao_laudo):
    """PDFs da pasta do caso que não são laudos (normalmente o ofício/requisição)."""
    return [p for p in sorted(pasta.glob("*.pdf"))
            if not padrao_laudo.match(p.name) and "laudo" not in p.name.lower()][:3]


def partes_requisicao(arquivos, types):
    partes = []
    for arq in arquivos:
        dados = Path(arq).read_bytes()
        if len(dados) <= LIMITE_PDF_INLINE:
            partes.append(types.Part.from_bytes(data=dados, mime_type="application/pdf"))
        else:
            with pymupdf.open(arq) as d:
                for p in list(d)[:4]:
                    partes.append(types.Part.from_bytes(data=p.get_pixmap(dpi=120).tobytes("jpeg"),
                                                        mime_type="image/jpeg"))
    return partes


# ----------------------------------------------------------------------------- Gemini
class Revisor:
    def __init__(self, chave, modelo=None):
        from google import genai
        from google.genai import types
        self.types = types
        self.cliente = genai.Client(api_key=chave)
        self.modelo = modelo or MODELO_PADRAO

    def revisar(self, pdf_laudo, arquivos_requisicao, cadastro_galileu=""):
        t = self.types
        partes = [t.Part.from_text(text="REQUISIÇÃO:")]
        partes += partes_requisicao(arquivos_requisicao, t)
        if not arquivos_requisicao:
            partes.append(t.Part.from_text(text="(documento da requisição não disponível)"))
        partes.append(t.Part.from_text(
            text="CADASTRO NO GALILEU (evidências registradas pela autoridade; complementa a requisição):\n"
                 + (cadastro_galileu.strip() or "(não informado)")))
        partes.append(t.Part.from_text(text="FOTOS (Apêndice Fotográfico do laudo):"))
        fotos = imagens_apendice(pdf_laudo)
        partes += [t.Part.from_bytes(data=b, mime_type="image/jpeg") for b in fotos]
        if not fotos:
            partes.append(t.Part.from_text(text="(o laudo não tem apêndice fotográfico)"))
        partes.append(t.Part.from_text(text=PROMPT.replace("{texto_laudo}", texto_material_laudo(pdf_laudo))))

        ultimo_erro = None
        for tentativa in range(3):
            try:
                resp = self.cliente.models.generate_content(
                    model=self.modelo, contents=[t.Content(role="user", parts=partes)],
                    config=t.GenerateContentConfig(response_mime_type="application/json", temperature=0))
                r = json.loads(resp.text)
                r.setdefault("divergencias", [])
                r["resultado"] = str(r.get("resultado", "INCONCLUSIVO")).upper()
                if r["divergencias"] and r["resultado"] == "CONFERE":
                    r["resultado"] = "DIVERGE"  # qualquer divergência (inclusive de nome) vai para o perito decidir
                if r["resultado"] not in ("CONFERE", "DIVERGE", "INCONCLUSIVO"):
                    r["resultado"] = "INCONCLUSIVO"
                return r
            except Exception as e:  # rede, cota, JSON inválido
                ultimo_erro = e
                time.sleep(5 * (tentativa + 1))
        raise RuntimeError(f"Gemini indisponível: {str(ultimo_erro).splitlines()[0][:200]}")


def resumo(r):
    """Uma linha para a tela/relatório."""
    if not r:
        return ""
    div = "; ".join(f"[{d.get('tipo', '?')}] {d.get('descricao', '')}" for d in r.get("divergencias", []))
    return f"{r['resultado']}" + (f": {div}" if div else "") + (f" ({r['observacao']})" if r.get("observacao") else "")
