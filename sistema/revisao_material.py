"""Revisão da descrição do material do laudo com o Llama, rodando no próprio computador (Ollama).

Como funciona:
  1. Texto da requisição: direto do PDF ou, se escaneada, por OCR em português (embutido no PyMuPDF).
  2. O Llama EXTRAI, da requisição e do item "Descrição do material examinado" do laudo, a lista de
     itens (categoria, quantidade, calibre e o termo usado no documento).
  3. O programa COMPARA as duas listas por regras fixas (categoria, quantidade, calibre) e aponta:
     terminologia (ex.: a autoridade chamou de "cartucho" o que é "estojo"), quantidade,
     identificação (calibre) e material diferente.
  4. O Llama com visão descreve as fotos do Apêndice Fotográfico (informativo, para o perito).
Devolve CONFERE, DIVERGE ou INCONCLUSIVO. Nada sai do computador.
"""
import base64
import json
import os
import re
import shutil
import subprocess
import time
import unicodedata
import urllib.error
import urllib.request
from collections import Counter
from pathlib import Path

import pymupdf

MODELO_PADRAO = "llava-llama3"   # Llama 3 8B com visão (LLaVA): extrai os itens e descreve as fotos
TESSDATA = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "galileu-automacao" / "tessdata"
URL_OLLAMA = os.environ.get("OLLAMA_HOST", "http://127.0.0.1:11434").rstrip("/")
if not URL_OLLAMA.startswith("http"):
    URL_OLLAMA = "http://" + URL_OLLAMA
MAX_PAGINAS_REQ = 4      # páginas da requisição lidas (com OCR se escaneadas)
MAX_FOTOS = 2            # páginas do apêndice fotográfico descritas pelo modelo (~1 min cada)
TEMPO_LIMITE = 900       # segundos por chamada (o modelo é lento sem placa de vídeo)

CATEGORIAS = ["arma", "cartucho", "estojo", "projetil", "carregador", "outro"]

PROMPT_EXTRAIR = """Você é perito em balística. Leia o texto abaixo ({fonte}) e liste o MATERIAL enviado para exame.
Para cada item (ou grupo de itens iguais), informe:
- "categoria", uma destas:
  "arma" (revólver, pistola, espingarda, carabina, fuzil, garrucha, arma artesanal, arma de pressão),
  "cartucho" (munição INTACTA, não disparada),
  "estojo" (munição já DEFLAGRADA/disparada, cápsula vazia),
  "projetil" (bala, projétil, fragmento de chumbo),
  "carregador" (carregador, pente),
  "outro" (qualquer outro objeto);
- "quantidade": número inteiro (ex.: "03 (três)" = 3; se não informar, 1);
- "calibre": como escrito (ex.: ".38", "12", "9mm"), ou "" se não informar;
- "termo": a palavra que o documento usou para o item (ex.: "munição", "cápsula", "cartucho", "revólver").
Classifique pela condição descrita: "munições deflagradas" ou "cápsulas deflagradas" são "estojo";
"munições intactas" são "cartucho". Liste só o material a examinar, não os quesitos.
Responda SOMENTE com JSON: {{"itens": [{{"categoria": "...", "quantidade": 1, "calibre": "...", "termo": "..."}}]}}

TEXTO:
---
{texto}
---"""

ESQUEMA_ITENS = {
    "type": "object",
    "properties": {"itens": {"type": "array", "items": {
        "type": "object",
        "properties": {"categoria": {"type": "string", "enum": CATEGORIAS},
                       "quantidade": {"type": "integer"},
                       "calibre": {"type": "string"},
                       "termo": {"type": "string"}},
        "required": ["categoria", "quantidade", "calibre", "termo"]}}},
    "required": ["itens"],
}

PROMPT_FOTO = (
    "Esta é uma página do apêndice fotográfico de um laudo de balística. Descreva em português, em uma "
    "ou duas frases, os objetos que aparecem nas fotos (armas, cartuchos, estojos, projéteis, carregadores) "
    "e a quantidade aproximada. Não invente o que não estiver visível.")

LIXO_PAGINA = re.compile(
    r"^(Assinado digitalmente|ND: C=BR|Certificado|Raz[ãa]o:|Localiza[çc][ãa]o:|Data: \d|Foxit|"
    r"A forma eletr[ôo]nica|da Medida Provis[óo]ria|\d{4} da Per[íi]cia Oficial|Per[íi]cia Oficial de Natureza|"
    r"P[áa]gina \d+ de \d+|LAUDO N[º°o]|[A-ZÀ-Ú ]+:\d{11}$|ESTADO DO MARANH|SECRETARIA DE ESTADO|"
    r"DEPARTAMENTO DE PER|DIRE[ÇC][ÃA]O REGIONAL|INSTITUTO DE CRIMINAL)", re.I)


def _limpar(linhas):
    return "\n".join(l for l in (x.strip() for x in linhas) if l and not LIXO_PAGINA.match(l))


def _sem_acento(s):
    s = unicodedata.normalize("NFKD", s or "")
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


# ----------------------------------------------------------------------------- laudo
def texto_material_laudo(pdf):
    """Trecho 'Descrição do material examinado' (até o item seguinte); se não achar, o laudo todo."""
    with pymupdf.open(pdf) as d:
        limpo = _limpar(l for p in d for l in p.get_text().splitlines())
    m = re.search(r"Descri[çc][ãa]o\s+do\s+material\s+examinado(.*?)(?=\n\s*\d+\.\d+\.\d+\s+\S|\n\s*\d+\s+RESPOSTA|\Z)",
                  limpo, re.I | re.S)
    trecho = m.group(1).strip() if m else limpo
    return trecho[:8000]


CHAVE_LAUDO = re.compile(
    r"^([a-z]\)|\d+\)|Tipo|Natureza|Quantidade|Calibre|Marca|Modelo|C[óo]digo de s[ée]rie|N[úu]mero de s[ée]rie|"
    r"Estado da\(s\) espoleta|Esp[ée]cie|Arma|Cartucho|Estojo|Proj[ée]til|Carregador)", re.I)


def resumo_material_laudo(pdf):
    """Só as linhas que identificam os itens (o resto do laudo atrapalha o modelo e demora)."""
    linhas = [l.strip(" -;") for l in texto_material_laudo(pdf).splitlines()]
    chave = [l for l in linhas if CHAVE_LAUDO.match(l)]
    return "\n".join(chave)[:3000] if len(chave) >= 2 else "\n".join(linhas)[:4000]


def paginas_apendice(d):
    # o título da seção é em maiúsculas; o texto do laudo cita "Apêndice Fotográfico" em minúsculas
    inicio = next((i for i, p in enumerate(d) if re.search(r"AP[ÊE]NDICE\s+FOTOGR[ÁA]FICO", p.get_text())), None)
    if inicio is None:  # sem o título: páginas com imagens grandes depois da capa
        return [i for i, p in enumerate(d) if i > 0 and any(
            d.extract_image(x[0]).get("width", 0) > 500 for x in p.get_images())]
    return list(range(inicio, len(d)))


def fotos_e_legendas(pdf, dpi=110):
    """(JPEGs das páginas do Apêndice Fotográfico, texto das legendas)."""
    with pymupdf.open(pdf) as d:
        pags = paginas_apendice(d)
        legendas = _limpar(l for i in pags for l in d[i].get_text().splitlines())
        imgs = [d[i].get_pixmap(dpi=dpi).tobytes("jpeg") for i in pags[:MAX_FOTOS]]
    return imgs, legendas[:3000]


# ----------------------------------------------------------------------------- requisição
def requisicoes_na_pasta(pasta, padrao_laudo):
    """PDFs da pasta do caso que não são laudos (normalmente o ofício/requisição)."""
    return [p for p in sorted(pasta.glob("*.pdf"))
            if not padrao_laudo.match(p.name) and "laudo" not in p.name.lower()][:3]


URL_OCR_POR = "https://github.com/tesseract-ocr/tessdata_fast/raw/main/por.traineddata"


def ocr_disponivel():
    arq = TESSDATA / "por.traineddata"
    return arq.is_file() and arq.stat().st_size > 1_000_000


def baixar_ocr():
    """Baixa o OCR em português (2 MB). Devolve True se ficou disponível."""
    if ocr_disponivel():
        return True
    TESSDATA.mkdir(parents=True, exist_ok=True)
    tmp = TESSDATA / "por.traineddata.baixando"
    try:
        with urllib.request.urlopen(URL_OCR_POR, timeout=120) as r:
            tmp.write_bytes(r.read())
        tmp.replace(TESSDATA / "por.traineddata")
    except (urllib.error.URLError, OSError):
        tmp.unlink(missing_ok=True)
    return ocr_disponivel()


def texto_pagina(p):
    """Texto da página; se for escaneada (sem texto), faz OCR em português."""
    t = p.get_text()
    if len(t.strip()) >= 80 or not ocr_disponivel():
        return t
    tp = p.get_textpage_ocr(language="por", dpi=200, full=True, tessdata=str(TESSDATA))
    return p.get_text(textpage=tp)


def texto_requisicao(arquivos):
    partes = []
    for arq in arquivos:
        with pymupdf.open(arq) as d:
            texto = _limpar(l for p in list(d)[:MAX_PAGINAS_REQ] for l in texto_pagina(p).splitlines()
                            if len(l.strip()) > 2)  # o OCR deixa fragmentos soltos ("|", "E", "-")
        # só o trecho do material: do pedido de exame até os quesitos (quando der para achar)
        m = re.search(r"(Requisitamos|Solicit[oa]|encaminh|material).*?(?=QUESITOS|Quesitos|\Z)", texto, re.S | re.I)
        partes.append(f"[{Path(arq).name}]\n" + ((m.group(0) if m and len(m.group(0)) > 60 else texto)[:5000]
                                                 or "(ilegível: escaneado e sem OCR)"))
    return "\n\n".join(partes)


# ----------------------------------------------------------------------------- extração por regras
NUMEROS = {"um": 1, "uma": 1, "dois": 2, "duas": 2, "tres": 3, "quatro": 4, "cinco": 5, "seis": 6, "sete": 7,
           "oito": 8, "nove": 9, "dez": 10, "onze": 11, "doze": 12, "treze": 13, "quatorze": 14, "catorze": 14,
           "quinze": 15, "dezesseis": 16, "dezessete": 17, "dezoito": 18, "dezenove": 19, "vinte": 20}

# substantivo -> categoria (texto já sem acento e em minúsculas)
OBJETOS = [
    (r"armas? de (?:fogo|pressao)|pistolas?|revolver(?:es)?|espingardas?|carabinas?|rifles?|fuzis|fuzil|"
     r"garruchas?|metralhadoras?|submetralhadoras?|arma artesanal|simulacros?|garruchoes", "arma"),
    (r"municoes|municao|cartuchos?", "cartucho"),
    (r"estojos?|capsulas?", "estojo"),
    (r"projeteis|projetil|projetis|balas?|fragmentos? de projetil", "projetil"),
    (r"carregadores?|pentes?", "carregador"),
]
RE_OBJETO = "|".join(f"(?P<c{i}>{p})" for i, (p, _) in enumerate(OBJETOS))
RE_CALIBRE = re.compile(r"(?:calibre|cal\.?)\s*(?:nominal)?\s*:?\s*(\.?\d+(?:[.,]\d+)?\s*(?:mm|auto|spl|acp)?)|"
                        r"(?<![\d,])(\.\d{2,3})\b|\b(\d{1,2}(?:[.,]\d)?\s*mm)\b", re.I)


def _categoria(nome, contexto):
    nome = _sem_acento(nome)
    for p, cat in OBJETOS:
        if re.fullmatch(p, nome):
            if cat == "cartucho" and re.search(r"deflagrad|percutid[ao]s? e deflagr|vazi[ao]s?\b|disparad", contexto):
                return "estojo"
            return cat
    return "outro"


def _calibre(txt):
    m = RE_CALIBRE.search(txt or "")
    return next((g for g in m.groups() if g), "").strip() if m else ""


def _qtd(txt):
    """Quantidade escrita no texto: '03 (três)', '05 munições', 'Quantidade: 2', 'uma arma'. None se não houver."""
    sem = _sem_acento(txt)
    m = (re.search(r"\b0*(\d{1,3})\s*\(", sem) or re.search(r"quantidade\s*:?\s*0*(\d{1,3})\b", sem)
         or re.search(r"\b0*(\d{1,3})\s+(?:\w+\s+)?(?:" + RE_OBJETO + r")", sem))
    if m:
        return int(m.group(1))
    m = re.search(r"\b(" + "|".join(NUMEROS) + r")\s+(?:\w+\s+)?(?:" + RE_OBJETO + r")", sem)
    return NUMEROS[m.group(1)] if m else None


def _item(cat, qtd, calibre, termo):
    return {"categoria": cat, "quantidade": qtd, "calibre": calibre, "termo": termo}


def _itens_ppe(texto):
    """Formato do PPe: 'Quantidade: N' + 'Tipo, Descrição: ...' (ou itens com '*')."""
    t = re.sub(r"Quantidade\s*:\s*(\d*)\s*", lambda m: "\n@@" + (m.group(1) or "?") + "@@", texto)
    blocos = re.split(r"\n(?=@@)|\n(?=\*\s)|\n(?=[A-ZÀ-Ú][\wÀ-ú ]{2,40},\s*(?:Descri|Fabrica|Calibre|N[úu]mero))", "\n" + t)
    itens = []
    for b in blocos:
        q = re.match(r"@@(\d+|\?)@@", b)
        resto = b[q.end():] if q else b
        resto = resto.strip().lstrip("*").strip()
        m = re.match(r"([A-ZÀ-Ú][\wÀ-ú ]{2,40}?)\s*(?:[,.]|$)", resto)
        if not m or not (q or b.lstrip().startswith("*") or re.match(r"\s*,\s*(?:Descri|Fabrica|Calibre|N[úu]mero)", resto[m.end() - 1:])):
            continue
        tipo = m.group(1).strip()
        desc = resto[m.end():]
        sem_tipo, sem_desc = _sem_acento(tipo), _sem_acento(desc)
        achado = re.search(RE_OBJETO, sem_tipo) or re.search(RE_OBJETO, sem_desc)
        if "arma" in sem_tipo or re.search(r"espingard|revolver|pistol|garruch|carabin|rifle|fuzil", sem_tipo):
            cat = "arma"
        elif achado:
            cat = _categoria(achado.group(0), sem_desc)
        else:
            continue
        qtd = int(q.group(1)) if q and q.group(1).isdigit() else _qtd(desc)
        if qtd is None and cat == "arma":
            qtd = 1  # arma listada sem quantidade: uma
        cal = _calibre(desc) or _calibre(tipo)
        if not cal:  # "Munição, Descrição: 32."
            so_num = re.search(r"Descri\w*\s*:\s*(\.?\d{1,3}(?:[.,]\d+)?)\s*\.?\s*$", desc.strip())
            cal = so_num.group(1) if so_num else ""
        # nome que a autoridade usou na descrição (ex.: "7 ESTOJOS INTACTOS" com tipo Munição)
        nome = re.search(r"\b\d*\s*\(?[a-z ]*\)?\s*(" + RE_OBJETO + r")", sem_desc)
        termo = tipo.lower() + (f" / {nome.group(1)}" if nome and cat != "arma" else "")
        # "05 munições ..., sendo 03 (três) intactas e 02 (duas) deflagradas"
        partes = re.findall(r"0*(\d{1,3})\s*(?:\([a-z ]+\)\s*)?(intact\w*|deflagrad\w*|percutid\w*)", sem_desc)
        if cat in ("cartucho", "estojo") and len(partes) >= 2:
            for n, estado in partes:
                c = "cartucho" if estado.startswith("intact") else "estojo"
                itens.append(_item(c, int(n), cal, termo + f" {estado}"))
            continue
        itens.append(_item(cat, qtd, cal, termo))
    return itens


def itens_requisicao_regras(texto):
    """Itens do material na requisição: formato do PPe ("Quantidade: N / Tipo, Descrição") ou texto livre
    ("01 (uma) arma de fogo ... calibre 9mm", "18 (dezoito) munições ... intactas")."""
    corte = re.search(r"\bquesitos?\b", texto, re.I)
    if corte and corte.start() > 150:
        texto = texto[:corte.start()]
    itens = _itens_ppe(texto)
    if itens:
        return itens
    # texto livre: número (por extenso entre parênteses, ou "uma", "duas"...) + objeto
    sem = _sem_acento(texto)
    padrao = (r"\b(?:0*(\d{1,3})\s*\([a-z\s]+\)|(" + "|".join(NUMEROS) + r"))\s+(?:\w+\s+){0,2}?(" + RE_OBJETO + r")")
    for m in re.finditer(padrao, sem):
        qtd = int(m.group(1)) if m.group(1) else NUMEROS[m.group(2)]
        resto = sem[m.end():m.end() + 160]
        resto = re.split(r"\b0*\d{1,3}\s*\(|\b(?:acompanhad|juntamente|bem como|alem de)", resto)[0]
        cat = _categoria(m.group(3), sem[m.start():m.end()] + resto)
        itens.append(_item(cat, qtd, _calibre(resto) if cat != "carregador" else "", m.group(3)))
    if not itens:  # OCR ruim no corpo: usa o assunto ("Encaminhamento de arma de fogo artesanal ...")
        m = re.search(r"(?:encaminhamento|apresentacao|envio|remessa) de (?:uma? |\d+ )?(" + RE_OBJETO + r")", sem)
        if m:
            cat = _categoria(m.group(1), sem[m.end():m.end() + 80])
            itens.append(_item(cat, 1 if cat == "arma" else None, "", m.group(1)))
    return itens


def itens_cadastro_galileu(texto):
    """Linhas do cadastro "Evidências/Vestígios": 'Tipo: Arma | Tipo arma: Revólver | Calibre: .38'."""
    itens = []
    for linha in texto.splitlines():
        m = re.search(r"Tipo\s*:\s*([^|]+)", linha)
        if not m:
            continue
        tipo = _sem_acento(m.group(1).strip())
        sub = re.search(r"Tipo arma\s*:\s*([^|]+)", linha)
        achado = re.search(RE_OBJETO, tipo)
        cat = "arma" if tipo.startswith("arma") else (_categoria(achado.group(0), _sem_acento(linha)) if achado else "outro")
        if cat == "outro":
            continue
        q = re.search(r"Quantidade\s*:\s*(\d+)", linha)
        c = re.search(r"Calibre\s*:\s*([^|]+)", linha)
        itens.append(_item(cat, int(q.group(1)) if q else (1 if cat == "arma" else None),
                           c.group(1).strip() if c else "", (sub.group(1) if sub else m.group(1)).strip().lower()))
    return itens


RE_CALIBRE_LAUDO = re.compile(r"calibre[^:\n]{0,30}:\s*([^;\n(]+)", re.I)


def _item_laudo(cab, bloco):
    sem_cab, sem = _sem_acento(cab), _sem_acento(bloco)
    achado = re.search(RE_OBJETO, sem_cab)
    if not achado:
        nat = re.search(r"(?:natureza|tipo)\s*:\s*(.+)", sem)
        achado = re.search(RE_OBJETO, nat.group(1)) if nat else re.search(RE_OBJETO, sem)
    if achado:
        cat = _categoria(achado.group(0), sem_cab)
    elif re.search(r"arma|espingard|airgun", sem):
        cat = "arma"
    else:
        return None
    if cat == "cartucho" and re.search(r"natureza\s*:\s*estojo", sem):
        cat = "estojo"
    q = re.search(r"quantidade\s*:\s*0*(\d+)", sem)
    c = RE_CALIBRE_LAUDO.search(bloco)
    return _item(cat, int(q.group(1)) if q else 1, c.group(1).strip() if c else "", cab.strip())


def itens_laudo_regras(pdf):
    """Itens do laudo no modelo do ICRIM: 'a) Arma de fogo 1 / Tipo / Natureza / Quantidade / Calibre nominal'.
    Laudo de item único (sem 'a)') vira um item só."""
    texto = resumo_material_laudo(pdf)
    blocos = [b.strip() for b in re.split(r"\n(?=[a-z]\)\s)", "\n" + texto) if re.match(r"\s*[a-z]\)\s", b)]
    if not blocos:
        linhas = texto.splitlines()
        cab = next((l for l in linhas if re.match(r"(?:Tipo|Arma|Natureza)", l, re.I)), linhas[0] if linhas else "")
        it = _item_laudo(cab, texto)
        return [it] if it else []
    itens = []
    for b in blocos:
        it = _item_laudo(re.match(r"[a-z]\)\s*(.+)", b).group(1), b)
        if it:
            itens.append(it)
    return itens


def legendas_sem_categoria(itens_laudo, legendas):
    """Categorias do laudo que nenhuma legenda de foto menciona."""
    leg = _sem_acento(legendas)
    if "fotografia" not in leg:
        return []
    faltam = []
    for cat in sorted({i["categoria"] for i in itens_laudo} - {"outro"}):
        padrao = dict((c, p) for p, c in OBJETOS)[cat]
        if not re.search(padrao, leg) and not (cat == "arma" and re.search(r"\barma|espingard|revolver|pistol", leg)):
            faltam.append(cat)
    return faltam


# ----------------------------------------------------------------------------- comparação por regras
def familia_calibre(c):
    """'.38 SPL' -> '38'; '.32 S&WL' -> '32'; '9mm' -> '9'; '28GA' -> '28'; '5,5 mm' -> '5'; '' -> ''."""
    m = re.search(r"\d+", c or "")
    return (m.group(0).lstrip("0") or "0") if m else ""


TERMOS_CATEGORIA = {  # palavras que, no nome usado pela requisição, indicam outra categoria
    "cartucho": r"estojo|capsula|deflagr|projetil|bala",
    "estojo": r"cartucho|munic|projetil|bala",
    "projetil": r"cartucho|munic|estojo|capsula",
}


def _resumo_itens(itens):
    return "; ".join(f"{i['quantidade'] if i.get('quantidade') else '?'} {i['categoria']}"
                     + (f" {i['calibre']}" if i.get("calibre") else "") for i in itens) or "-"


def comparar(req, laudo):
    """Lista de divergências entre os itens da requisição e os do laudo."""
    div = []
    for i in req:
        padrao = TERMOS_CATEGORIA.get(i["categoria"])
        if padrao and re.search(padrao, _sem_acento(i.get("termo"))):
            div.append({"tipo": "terminologia",
                        "descricao": f"a requisição chama de \"{i.get('termo')}\" o que é {i['categoria']}"})
    cats = [c for c in CATEGORIAS if c != "outro"]
    for c in cats:
        r_itens = [i for i in req if i["categoria"] == c]
        l_itens = [i for i in laudo if i["categoria"] == c]
        a = sum(i["quantidade"] or 0 for i in r_itens)
        b = sum(i["quantidade"] or 0 for i in l_itens)
        if r_itens and not l_itens:
            div.append({"tipo": "material_diferente", "descricao": f"requisição cita {a or '?'} {c}(s); o laudo não descreve"})
        elif l_itens and not r_itens:
            div.append({"tipo": "material_diferente", "descricao": f"laudo descreve {b} {c}(s) que a requisição não cita"})
        elif r_itens and all(i["quantidade"] for i in r_itens) and a != b:
            div.append({"tipo": "quantidade", "descricao": f"{c}: requisição {a}, laudo {b}"})
        fam_r = {familia_calibre(i["calibre"]) for i in r_itens} - {""}
        fam_l = {familia_calibre(i["calibre"]) for i in l_itens} - {""}
        if fam_r and fam_l and not fam_r <= fam_l:
            div.append({"tipo": "identificacao", "descricao": f"{c}: calibre {', '.join(sorted(fam_r))} na requisição; "
                                                              f"{', '.join(sorted(fam_l))} no laudo"})
    return div

# ----------------------------------------------------------------------------- Ollama
def _post(caminho, corpo, tempo=TEMPO_LIMITE):
    req = urllib.request.Request(URL_OLLAMA + caminho, data=json.dumps(corpo).encode("utf-8"),
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=tempo) as r:
        return json.loads(r.read().decode("utf-8"))


def ollama_no_ar():
    try:
        with urllib.request.urlopen(URL_OLLAMA + "/api/version", timeout=3):
            return True
    except (urllib.error.URLError, OSError):
        return False


def executavel_ollama():
    exe = shutil.which("ollama")
    if exe:
        return exe
    padrao = Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Ollama" / "ollama.exe"
    return str(padrao) if padrao.is_file() else None


def iniciar_ollama():
    """Garante o serviço do Ollama no ar (abre 'ollama serve' em segundo plano se preciso)."""
    if ollama_no_ar():
        return True
    exe = executavel_ollama()
    if not exe:
        return False
    subprocess.Popen([exe, "serve"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                     creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    for _ in range(30):
        time.sleep(1)
        if ollama_no_ar():
            return True
    return False


def modelos_instalados():
    try:
        with urllib.request.urlopen(URL_OLLAMA + "/api/tags", timeout=5) as r:
            return [m["name"] for m in json.loads(r.read().decode("utf-8")).get("models", [])]
    except (urllib.error.URLError, OSError, ValueError):
        return []


def modelo_instalado(modelo):
    nomes = modelos_instalados()
    return any(n == modelo or n == modelo + ":latest" or n.split(":")[0] == modelo for n in nomes)


class Revisor:
    """Revisão por regras (laudo, requisição e cadastro do Galileu). O Llama local (Ollama), se instalado,
    só é usado para requisições em formato que as regras não entendem."""

    def __init__(self, modelo=None, usar_llama=True):
        self.modelo = modelo or MODELO_PADRAO
        if not baixar_ocr():
            raise RuntimeError("não consegui baixar o OCR em português (precisa de internet uma vez)")
        self.llama = bool(usar_llama and iniciar_ollama() and modelo_instalado(self.modelo))

    def _chat(self, texto, esquema=None):
        t0 = time.time()
        corpo = {"model": self.modelo, "messages": [{"role": "user", "content": texto}], "stream": False,
                 "keep_alive": "5m", "options": {"temperature": 0, "num_ctx": 4096, "num_predict": 600}}
        if esquema:
            corpo["format"] = esquema
        resp = _post("/api/chat", corpo)["message"]["content"].strip()
        if os.environ.get("REVISAO_DEBUG"):
            print(f"      [llama {time.time() - t0:.0f}s] {resp[:300]!r}", flush=True)
        return resp

    def extrair_llama(self, texto, fonte):
        try:
            r = json.loads(self._chat(PROMPT_EXTRAIR.format(fonte=fonte, texto=texto[:3000]), ESQUEMA_ITENS))
        except (urllib.error.URLError, OSError, KeyError, ValueError):
            return []
        vistos, itens = set(), []
        for i in r.get("itens", []):  # modelos pequenos repetem o mesmo item várias vezes
            if not isinstance(i, dict) or i.get("categoria") not in CATEGORIAS:
                continue
            chave = json.dumps(i, sort_keys=True)
            if chave not in vistos:
                vistos.add(chave)
                itens.append(i)
        return itens

    def revisar(self, pdf_laudo, arquivos_requisicao, cadastro_galileu=""):
        obs = []
        texto_req = texto_requisicao(arquivos_requisicao) if arquivos_requisicao else ""
        itens_req, origem = itens_requisicao_regras(texto_req), "requisição"
        if not itens_req and texto_req.strip() and self.llama:
            itens_req, origem = self.extrair_llama(texto_req, "requisição de exame pericial"), "requisição, lida pelo Llama"
        if not itens_req and cadastro_galileu.strip():
            itens_req, origem = itens_cadastro_galileu(cadastro_galileu), "cadastro do Galileu"
        itens_laudo = itens_laudo_regras(pdf_laudo)
        _, legendas = fotos_e_legendas(pdf_laudo)

        r = {"material_requisicao": f"{_resumo_itens(itens_req)} ({origem})" if itens_req else "-",
             "material_laudo": _resumo_itens(itens_laudo),
             "material_foto": "legendas: " + " ".join(legendas.split())[:400] if legendas else "(sem apêndice fotográfico)",
             "divergencias": [], "observacao": ""}
        if not itens_req or not itens_laudo:
            r["resultado"] = "INCONCLUSIVO"
            r["observacao"] = "não consegui listar o material da " + ("requisição" if not itens_req else "descrição do laudo")
            return r
        r["divergencias"] = comparar(itens_req, itens_laudo)
        if origem == "cadastro do Galileu":
            obs.append("comparado com o cadastro do Galileu (requisição não lida)")
        faltam = legendas_sem_categoria(itens_laudo, legendas)
        if faltam:
            r["divergencias"].append({"tipo": "foto", "descricao": "nenhuma legenda de foto cita: " + ", ".join(faltam)})
        r["observacao"] = "; ".join(obs)
        r["resultado"] = "DIVERGE" if r["divergencias"] else "CONFERE"
        return r

def resumo(r):
    """Uma linha para a tela/relatório."""
    if not r:
        return ""
    div = "; ".join(f"[{d.get('tipo', '?')}] {d.get('descricao', '')}" for d in r.get("divergencias", []))
    return f"{r['resultado']}" + (f": {div}" if div else "") + (f" ({r['observacao']})" if r.get("observacao") else "")
