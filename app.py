"""Buscador de bibliografia em várias fontes, com exportação para Word.

Executar:  streamlit run app.py
"""
from __future__ import annotations

import base64
import copy
import html
import io
import re
import time
import unicodedata
from urllib.parse import urlencode
from dataclasses import dataclass, field
from datetime import date

import bibtexparser
import requests
import streamlit as st
from bibtexparser.bparser import BibTexParser
from bibtexparser.customization import convert_to_unicode
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from PIL import Image, ImageDraw

TIMEOUT = 30
MAX_CLAUSES = 6  # limite de alternativas (OU) enviadas às fontes sem parênteses


SEM_RESUMO = "Resumo não disponível na fonte."


class ErroBusca(Exception):
    """Erro com mensagem que pode ser mostrada ao usuário."""


# ---------------------------------------------------------------------------
# 1. Operadores booleanos
# ---------------------------------------------------------------------------
# A expressão vira uma árvore de tuplas:
#   ("termo", texto) | ("nao", nó) | ("e", [nós]) | ("ou", [nós])

TOKEN = re.compile(r'"([^"]*)"|(\()|(\))|(?<![^\s(])(-)(?=[^\s-])|([^\s()"]+)')
OPERADORES = {"e": "E", "and": "E", "ou": "OU", "or": "OU",
              "não": "NAO", "nao": "NAO", "not": "NAO"}


def tokenizar(texto: str) -> list[tuple[str, str]]:
    texto = texto.replace("“", '"').replace("”", '"')
    if texto.count('"') % 2:
        raise ErroBusca("Há aspas sem fechamento.")
    tokens = []
    for m in TOKEN.finditer(texto):
        frase, abre, fecha, menos, palavra = m.groups()
        if frase is not None:
            if frase.strip():
                tokens.append(("TERMO", " ".join(frase.split())))
        elif abre:
            tokens.append(("(", "("))
        elif fecha:
            tokens.append((")", ")"))
        elif menos:
            tokens.append(("NAO", "-"))
        else:
            tipo = OPERADORES.get(unicodedata.normalize("NFC", palavra.lower()))
            tokens.append((tipo or "TERMO", palavra))
    return tokens


def analisar(texto: str):
    """Precedência: NÃO, depois E, depois OU. Termos lado a lado equivalem a E."""
    tokens = tokenizar(texto)
    pos = 0

    def atual():
        return tokens[pos][0] if pos < len(tokens) else None

    def avancar():
        nonlocal pos
        pos += 1
        return tokens[pos - 1]

    def ou():
        nos = [e()]
        while atual() == "OU":
            avancar()
            nos.append(e())
        return nos[0] if len(nos) == 1 else ("ou", nos)

    def e():
        nos = [unario()]
        while atual() in ("E", "NAO", "TERMO", "("):
            if atual() == "E":
                avancar()
            nos.append(unario())
        return nos[0] if len(nos) == 1 else ("e", nos)

    def unario():
        if atual() == "NAO":
            avancar()
            return ("nao", unario())
        if atual() == "TERMO":
            return ("termo", avancar()[1])
        if atual() == "(":
            avancar()
            no = ou()
            if atual() != ")":
                raise ErroBusca("Há um parêntese sem fechamento.")
            avancar()
            return no
        raise ErroBusca("Expressão incompleta: verifique os operadores e parênteses.")

    if not tokens:
        raise ErroBusca("Digite um tema para a busca.")
    arvore = ou()
    if pos < len(tokens):
        raise ErroBusca("Há um parêntese ou operador sobrando na expressão.")
    return arvore


def clausulas(no, negado=False) -> list[tuple[frozenset, frozenset]]:
    """Forma normal disjuntiva: lista de alternativas (incluir, excluir)."""
    tipo, valor = no
    if tipo == "termo":
        t = frozenset([valor])
        return [(frozenset(), t)] if negado else [(t, frozenset())]
    if tipo == "nao":
        return clausulas(valor, not negado)
    partes = [clausulas(n, negado) for n in valor]
    if (tipo == "ou") != negado:
        resultado = [c for parte in partes for c in parte]
    else:
        resultado = [(frozenset(), frozenset())]
        for parte in partes:
            resultado = [(a | c, b | d) for a, b in resultado for c, d in parte]
            if len(resultado) > 64:
                raise ErroBusca("Expressão muito complexa. Reduza o número de OU.")
    return list(dict.fromkeys(resultado))


def validar(arvore):
    cl = clausulas(arvore)
    if any(not incluir for incluir, _ in cl):
        raise ErroBusca("Cada alternativa precisa de ao menos um termo que não seja negado.")
    if len(cl) > MAX_CLAUSES:
        raise ErroBusca(f"A expressão gera {len(cl)} combinações; o máximo é {MAX_CLAUSES}.")
    return cl


def aspas(termo: str) -> str:
    return f'"{termo}"' if re.search(r"[^\w]", termo) else termo


def montar(no, op_e: str, op_ou: str, op_nao: str) -> str:
    """Escreve a árvore na sintaxe de uma fonte que aceita parênteses."""
    tipo, valor = no
    if tipo == "termo":
        # Palavras reservadas entre aspas não são lidas como operadores.
        return f'"{valor}"' if valor.upper() in ("AND", "OR", "NOT") else aspas(valor)
    if tipo == "nao":
        return f"{op_nao}{montar(valor, op_e, op_ou, op_nao)}"
    sep = op_e if tipo == "e" else op_ou
    return "(" + sep.join(montar(n, op_e, op_ou, op_nao) for n in valor) + ")"


def normalizar(texto: str) -> str:
    sem_acento = unicodedata.normalize("NFKD", texto or "").encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^a-z0-9]+", " ", sem_acento.lower()).split())


def atende(no, texto_norm: str) -> bool:
    tipo, valor = no
    if tipo == "termo":
        return f" {normalizar(valor)} " in f" {texto_norm} "
    if tipo == "nao":
        return not atende(valor, texto_norm)
    teste = all if tipo == "e" else any
    return teste(atende(n, texto_norm) for n in valor)


# ---------------------------------------------------------------------------
# 2. Fontes
# ---------------------------------------------------------------------------
@dataclass
class Obra:
    titulo: str
    autores: list[str] = field(default_factory=list)
    resumo: str = ""
    link: str = ""
    ano: int | None = None
    veiculo: str = ""
    tipo: str = ""
    doi: str = ""
    fontes: list[str] = field(default_factory=list)
    resumo_e_trecho: bool = False  # Google Scholar/Books podem trazer só um trecho
    link_busca: bool = False  # link é uma busca pelo título, não o texto em si


def limpar(texto) -> str:
    """Remove marcações HTML/XML, espaços repetidos e caracteres inválidos no Word."""
    texto = html.unescape(re.sub(r"<[^>]+>", " ", str(texto or "")))
    texto = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff￾￿]", "", texto)
    return " ".join(texto.split())


def extrair_ano(valor) -> int | None:
    anos = re.findall(r"\b(1[5-9]\d\d|20\d\d)\b", str(valor or ""))
    return int(anos[-1]) if anos else None


def limpar_doi(valor) -> str:
    return re.sub(r"^https?://(dx\.)?doi\.org/", "", str(valor or "").strip().lower())


def obter_json(url: str, params: dict, headers: dict | None = None) -> dict:
    # As mensagens de erro nunca incluem a URL, pois ela pode conter a chave de API.
    for tentativa in range(3):
        try:
            r = requests.get(url, params=params, headers=headers, timeout=TIMEOUT)
        except requests.RequestException as exc:
            raise ErroBusca(f"Falha de conexão ({type(exc).__name__}).") from None
        if r.status_code == 429 and tentativa < 2:
            time.sleep(2 * (tentativa + 1))
            continue
        if r.status_code in (401, 403):
            raise ErroBusca("Acesso negado: verifique a chave de API.")
        if r.status_code == 429:
            raise ErroBusca("Limite de consultas atingido. Tente mais tarde ou informe uma chave.")
        if not r.ok:
            raise ErroBusca(f"A fonte respondeu com erro HTTP {r.status_code}.")
        try:
            return r.json()
        except ValueError:
            raise ErroBusca("A fonte devolveu uma resposta inválida.") from None
    raise ErroBusca("A fonte não respondeu.")


def intercalar(listas: list[list[Obra]]) -> list[Obra]:
    saida = []
    for i in range(max(map(len, listas), default=0)):
        saida += [lista[i] for lista in listas if i < len(lista)]
    return saida


def buscar_scholar(arvore, ini, fim, n, chave) -> list[Obra]:
    """Google Scholar via SerpApi (o Google não oferece API oficial)."""
    listas = []
    for incluir, excluir in validar(arvore):
        q = " ".join([aspas(t) for t in sorted(incluir)] + ["-" + aspas(t) for t in sorted(excluir)])
        obras = []
        for inicio in range(0, n, 20):
            dados = obter_json("https://serpapi.com/search.json", {
                "engine": "google_scholar", "q": q, "as_ylo": ini, "as_yhi": fim,
                "start": inicio, "num": min(20, n - inicio), "hl": "pt-BR", "api_key": chave,
            })
            erro = dados.get("error", "")
            if erro and "hasn't returned any results" not in erro:
                raise ErroBusca(f"SerpApi: {limpar(erro)}")
            itens = dados.get("organic_results", [])
            for it in itens:
                info = it.get("publication_info", {})
                resumo_pub = info.get("summary", "")
                partes = resumo_pub.split(" - ")
                # Formato usual: "A Silva, B Souza - Revista, 2020 - site.com"
                autores = [a.strip(" …") for a in partes[0].split(",")] if len(partes) > 1 else []
                veiculo = partes[1] if len(partes) > 2 else ""
                recursos = it.get("resources") or [{}]
                obras.append(Obra(
                    titulo=limpar(it.get("title")),
                    autores=[limpar(a) for a in autores if a],
                    resumo=limpar(it.get("snippet")),
                    link=it.get("link") or recursos[0].get("link", ""),
                    ano=extrair_ano(partes[1] if len(partes) > 1 else ""),
                    veiculo=limpar(re.sub(r"(,\s*)?\b(1[5-9]|20)\d\d$", "", veiculo)),
                    tipo="Livro" if it.get("type") == "Book" else "",
                    fontes=["Google Scholar"],
                    resumo_e_trecho=True,
                ))
            if len(itens) < 20:
                break
        listas.append(obras)
    return intercalar(listas)


def texto_do_indice(indice: dict | None) -> str:
    """O OpenAlex entrega o resumo como índice invertido {palavra: [posições]}."""
    if not indice:
        return ""
    posicoes = sorted((p, palavra) for palavra, ps in indice.items() for p in ps)
    return " ".join(palavra for _, palavra in posicoes)


def buscar_openalex(arvore, ini, fim, n, chave) -> list[Obra]:
    dados = obter_json("https://api.openalex.org/works", {
        "search": montar(arvore, " AND ", " OR ", "NOT "),
        "filter": f"publication_year:{ini}-{fim}",
        "per_page": min(n, 100), "api_key": chave,
    })
    obras = []
    for it in dados.get("results", []):
        local = it.get("primary_location") or {}
        doi = limpar_doi(it.get("doi"))
        obras.append(Obra(
            titulo=limpar(it.get("title")),
            autores=[limpar((a.get("author") or {}).get("display_name"))
                     for a in it.get("authorships", [])],
            resumo=limpar(texto_do_indice(it.get("abstract_inverted_index"))),
            link=it.get("doi") or local.get("landing_page_url") or it.get("id", ""),
            ano=it.get("publication_year"),
            veiculo=limpar((local.get("source") or {}).get("display_name")),
            tipo="Livro" if it.get("type") == "book" else "",
            doi=doi,
            fontes=["OpenAlex"],
        ))
    return obras


def buscar_semantic(arvore, ini, fim, n, chave) -> list[Obra]:
    # A busca "bulk" é a que aceita operadores; ordenamos pelas mais citadas.
    dados = obter_json(
        "https://api.semanticscholar.org/graph/v1/paper/search/bulk",
        {"query": montar(arvore, " + ", " | ", "-"), "year": f"{ini}-{fim}",
         "sort": "citationCount:desc",
         "fields": "title,abstract,authors,year,url,venue,externalIds,openAccessPdf"},
        headers={"x-api-key": chave} if chave else None,
    )
    obras = []
    for it in (dados.get("data") or [])[:n]:
        doi = limpar_doi((it.get("externalIds") or {}).get("DOI"))
        pdf = (it.get("openAccessPdf") or {}).get("url")
        obras.append(Obra(
            titulo=limpar(it.get("title")),
            autores=[limpar(a.get("name")) for a in it.get("authors") or []],
            resumo=limpar(it.get("abstract")),
            link=pdf or (f"https://doi.org/{doi}" if doi else it.get("url", "")),
            ano=it.get("year"),
            veiculo=limpar(it.get("venue")),
            doi=doi,
            fontes=["Semantic Scholar"],
        ))
    return obras


def buscar_crossref(arvore, ini, fim, n, email, prefixo="", fonte="Crossref") -> list[Obra]:
    listas = []
    for incluir, excluir in validar(arvore):
        # O Crossref não aceita operadores: busca os termos e filtra as exclusões aqui.
        params = {
            "query.bibliographic": " ".join(sorted(incluir)),
            "filter": f"from-pub-date:{ini},until-pub-date:{fim}"
                      + (f",prefix:{prefixo}" if prefixo else ""),
            "rows": min(n, 100),
        }
        if email:
            params["mailto"] = email
        dados = obter_json("https://api.crossref.org/works", params)
        obras = []
        for it in dados.get("message", {}).get("items", []):
            partes = (it.get("issued") or {}).get("date-parts") or [[None]]
            autores = [limpar(a.get("name") or f"{a.get('given', '')} {a.get('family', '')}")
                       for a in it.get("author", [])]
            resumo = limpar(it.get("abstract"))
            obra = Obra(
                titulo=limpar(": ".join((it.get("title") or [])[:1] + (it.get("subtitle") or [])[:1])),
                autores=autores,
                resumo=re.sub(r"^(Abstract|Resumo)\b[:.]?\s*", "", resumo),
                link=it.get("URL", ""),
                ano=partes[0][0],
                veiculo=limpar((it.get("container-title") or [""])[0]),
                tipo="Livro" if "book" in it.get("type", "") else "",
                doi=limpar_doi(it.get("DOI")),
                fontes=[fonte],
            )
            texto = normalizar(f"{obra.titulo} {obra.resumo}")
            if not any(atende(("termo", t), texto) for t in excluir):
                obras.append(obra)
        listas.append(obras)
    return intercalar(listas)


def buscar_scielo(arvore, ini, fim, n, email) -> list[Obra]:
    """Artigos com DOI da SciELO (prefixo 10.1590), consultados pelo Crossref, sem chave."""
    return buscar_crossref(arvore, ini, fim, n, email, prefixo="10.1590", fonte="SciELO")


def link_scielo(expressao: str) -> str:
    """Abre a mesma expressão no buscador do próprio site da SciELO."""
    q = montar(analisar(expressao), " AND ", " OR ", "NOT ")
    return "https://search.scielo.org/?" + urlencode({"q": q, "lang": "pt"})


def buscar_livros(arvore, ini, fim, n, chave) -> list[Obra]:
    listas = []
    for incluir, excluir in validar(arvore):
        q = " ".join([aspas(t) for t in sorted(incluir)] + ["-" + aspas(t) for t in sorted(excluir)])
        obras = []
        # A API não filtra por ano: lemos algumas páginas e filtramos aqui.
        for inicio in range(0, 120, 40):
            params = {"q": q, "startIndex": inicio, "maxResults": 40}
            if chave:
                params["key"] = chave
            itens = obter_json("https://www.googleapis.com/books/v1/volumes", params).get("items", [])
            for it in itens:
                v = it.get("volumeInfo", {})
                ano = extrair_ano(str(v.get("publishedDate", ""))[:4])
                if ano is None or not ini <= ano <= fim:
                    continue
                descricao = limpar(v.get("description"))
                trecho = limpar((it.get("searchInfo") or {}).get("textSnippet"))
                obras.append(Obra(
                    titulo=limpar(": ".join(filter(None, [v.get("title"), v.get("subtitle")]))),
                    autores=[limpar(a) for a in v.get("authors", [])],
                    resumo=descricao or trecho,
                    link=v.get("canonicalVolumeLink") or v.get("infoLink", ""),
                    ano=ano,
                    veiculo=limpar(v.get("publisher")),
                    tipo="Livro",
                    fontes=["Google Books"],
                    resumo_e_trecho=not descricao and bool(trecho),
                ))
            if len(obras) >= n or len(itens) < 40:
                break
        listas.append(obras[:n])
    return intercalar(listas)


# nome: (função, nome da credencial, credencial obrigatória?)
FONTES = {
    "Google Scholar": (buscar_scholar, "SERPAPI_KEY", True),
    "OpenAlex": (buscar_openalex, "OPENALEX_KEY", True),
    "Crossref": (buscar_crossref, "CROSSREF_EMAIL", False),
    "SciELO": (buscar_scielo, "CROSSREF_EMAIL", False),
    "Semantic Scholar": (buscar_semantic, "SEMANTIC_SCHOLAR_KEY", False),
    "Google Books": (buscar_livros, "GOOGLE_BOOKS_KEY", False),
}


# ---------------------------------------------------------------------------
# 3. Reunião dos resultados
# ---------------------------------------------------------------------------
def mesclar(base: Obra, nova: Obra) -> None:
    """Completa um registro com os dados de outra fonte."""
    base_scholar = base.fontes == ["Google Scholar"]
    # Um resumo de verdade tem prioridade sobre um trecho.
    if nova.resumo and (not base.resumo
                        or (base.resumo_e_trecho and not nova.resumo_e_trecho)
                        or (base.resumo_e_trecho == nova.resumo_e_trecho
                            and len(nova.resumo) > len(base.resumo))):
        base.resumo, base.resumo_e_trecho = nova.resumo, nova.resumo_e_trecho
    # O Scholar abrevia e corta a lista de autores; preferimos a de outra fonte.
    if nova.autores and "et al." not in nova.autores and (not base.autores or base_scholar or "et al." in base.autores
                         or (nova.fontes != ["Google Scholar"] and len(nova.autores) > len(base.autores))):
        base.autores = nova.autores
    if nova.link and (not base.link or (base.link_busca and not nova.link_busca)):
        base.link, base.link_busca = nova.link, nova.link_busca
    base.doi = base.doi or nova.doi
    base.ano = base.ano or nova.ano
    base.veiculo = base.veiculo or nova.veiculo
    base.tipo = base.tipo or nova.tipo
    base.fontes += [f for f in nova.fontes if f not in base.fontes]


def deduplicar(obras: list[Obra]) -> list[Obra]:
    unicas: list[Obra] = []
    por_doi: dict[str, Obra] = {}
    por_titulo: dict[str, list[Obra]] = {}
    for obra in obras:
        if not obra.titulo:
            continue
        titulo = normalizar(obra.titulo) or obra.titulo.lower()
        igual = por_doi.get(obra.doi) if obra.doi else None
        if igual is None:
            for outra in por_titulo.get(titulo, []):
                anos_ok = not (obra.ano and outra.ano) or abs(obra.ano - outra.ano) <= 1
                dois_ok = not (obra.doi and outra.doi) or obra.doi == outra.doi
                if anos_ok and dois_ok:
                    igual = outra
                    break
        if igual is None:
            unicas.append(obra)
            por_titulo.setdefault(titulo, []).append(obra)
            igual = obra
        else:
            mesclar(igual, obra)
        if igual.doi:
            por_doi[igual.doi] = igual
    return unicas


def pesquisar(expressao, nomes, ini, fim, n, credenciais, estrito=False):
    arvore = analisar(expressao)
    validar(arvore)
    listas, avisos = [], []
    for nome in nomes:
        funcao, nome_chave, obrigatoria = FONTES[nome]
        chave = credenciais.get(nome_chave, "")
        if obrigatoria and not chave:
            avisos.append(f"{nome}: ignorada, pois falta a credencial {nome_chave}.")
            continue
        try:
            obras = funcao(arvore, ini, fim, n, chave)
        except ErroBusca as exc:
            avisos.append(f"{nome}: {exc}")
            continue
        except Exception as exc:  # uma fonte com problema não derruba as demais
            avisos.append(f"{nome}: erro inesperado ({type(exc).__name__}).")
            continue
        obras = [o for o in obras if o.ano is None or ini <= o.ano <= fim]
        # O Scholar só fornece um trecho; o filtro rigoroso o descartaria indevidamente.
        if estrito and nome != "Google Scholar":
            obras = [o for o in obras if atende(arvore, normalizar(f"{o.titulo} {o.resumo}"))]
        listas.append(obras)
    return deduplicar(intercalar(listas)), avisos


# ---------------------------------------------------------------------------
# Google Scholar sem chave: link para o navegador e importação de BibTeX
# ---------------------------------------------------------------------------
IMPORTADO = "Importado (BibTeX)"


def links_scholar(expressao: str, ini: int, fim: int) -> list[tuple[str, str]]:
    """Um link por alternativa (OU), já com o período. Quem abre é o usuário."""
    links = []
    for incluir, excluir in validar(analisar(expressao)):
        q = " ".join([aspas(t) for t in sorted(incluir)] + ["-" + aspas(t) for t in sorted(excluir)])
        params = {"q": q, "as_ylo": ini, "as_yhi": fim, "hl": "pt-BR"}
        links.append((q, "https://scholar.google.com/scholar?" + urlencode(params)))
    return links


def importar_bibtex(texto: str) -> list[Obra]:
    parser = BibTexParser(common_strings=True, ignore_nonstandard_types=False)
    parser.customization = convert_to_unicode
    try:
        entradas = bibtexparser.loads(texto, parser=parser).entries
    except Exception:
        raise ErroBusca("Não foi possível ler o BibTeX.") from None

    def valor(entrada, chave):
        return limpar(str(entrada.get(chave, "")).replace("{", "").replace("}", ""))

    obras = []
    for en in entradas:
        titulo = valor(en, "title")
        if not titulo:
            continue
        autores = []
        for nome in re.split(r"\s+and\s+", valor(en, "author")):
            if nome == "others":
                autores.append("et al.")
            elif nome:
                partes = [p.strip() for p in nome.split(",", 1)]
                autores.append(" ".join(reversed(partes)).strip())
        doi = limpar_doi(valor(en, "doi"))
        link = str(en.get("url", "")).strip() or (f"https://doi.org/{doi}" if doi else "")
        link_busca = not link_valido(link)
        if link_busca:
            link = "https://scholar.google.com/scholar?" + urlencode({"q": f'"{titulo}"'})
        veiculo = next((valor(en, c) for c in ("journal", "booktitle", "publisher", "school")
                        if en.get(c)), "")
        obras.append(Obra(
            titulo=titulo, autores=autores, link=link, link_busca=link_busca,
            ano=extrair_ano(en.get("year")), veiculo=veiculo, doi=doi,
            tipo="Livro" if en.get("ENTRYTYPE") == "book" else "", fontes=[IMPORTADO],
            resumo=valor(en, "abstract"),
        ))
    if texto.strip() and not obras:
        raise ErroBusca("Nenhuma referência encontrada. Confira se o conteúdo está em BibTeX.")
    return obras


# ---------------------------------------------------------------------------
# 4. Documento Word
# ---------------------------------------------------------------------------
def link_valido(url: str) -> bool:
    return bool(re.match(r"https?://[^\s<>\"]+$", url or ""))


def adicionar_link(paragrafo, url: str) -> None:
    rid = paragrafo.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    props = OxmlElement("w:rPr")
    for tag, valor in (("w:color", "0563C1"), ("w:u", "single")):
        el = OxmlElement(tag)
        el.set(qn("w:val"), valor)
        props.append(el)
    texto = OxmlElement("w:t")
    texto.text = url
    run.append(props)
    run.append(texto)
    hyperlink.append(run)
    paragrafo._p.append(hyperlink)


def gerar_word(obras: list[Obra], expressao: str, periodo: str) -> bytes:
    doc = Document()
    estilo = doc.styles["Normal"]
    estilo.font.name = "Calibri"
    estilo.font.size = Pt(11)
    for nome in ("Title", "Heading 1"):
        doc.styles[nome].font.color.rgb = RGBColor(0, 0, 0)
    doc.add_heading("eBIBLIO", level=0)
    doc.add_paragraph().add_run("Levantamento bibliográfico").bold = True
    doc.add_paragraph(f"Expressão de busca: {limpar(expressao)}\n"
                      f"Período de publicação: {periodo}\n"
                      f"Data da consulta: {date.today():%d/%m/%Y}\n"
                      f"Total de registros: {len(obras)}")

    def campo(rotulo, valor):
        p = doc.add_paragraph()
        p.add_run(f"{rotulo}: ").bold = True
        p.add_run(valor)
        return p

    for i, o in enumerate(obras, 1):
        doc.add_heading(f"{i}. {o.titulo}", level=1)
        campo("Autor(es)", "; ".join(filter(None, o.autores)) or "Não informado")
        detalhes = [str(o.ano) if o.ano else "ano não informado", o.veiculo, o.tipo]
        campo("Publicação", ", ".join(filter(None, detalhes)))
        p = campo("Link (busca pelo título)" if o.link_busca else "Link", "")
        if link_valido(o.link):
            adicionar_link(p, o.link)
        else:
            p.add_run("Não disponível")
        rotulo = "Trecho (não é o resumo completo)" if o.resumo_e_trecho and o.resumo else "Resumo"
        campo(rotulo, o.resumo or SEM_RESUMO)
        campo("Fonte(s) da busca", ", ".join(o.fontes))

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# 5. Identidade visual eBIBLIO
# ---------------------------------------------------------------------------
VERMELHO = "#D6002A"

LOGO_SVG = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 430 100">
<rect x="4" y="10" width="80" height="80" rx="22" fill="#D6002A"/>
<path d="M44 34 C37 28 27 28 20 31 V68 C27 65 37 65 44 71 Z" fill="#FFFFFF"/>
<path d="M44 34 C51 28 61 28 68 31 V68 C61 65 51 65 44 71 Z" fill="#FFFFFF" opacity="0.82"/>
<text x="102" y="72" font-family="Poppins, 'Segoe UI', Helvetica, Arial, sans-serif"
 font-size="62" letter-spacing="1"><tspan fill="#D6002A" font-weight="300">e</tspan><tspan
 fill="#1C1C1E" font-weight="800">BIBLIO</tspan></text>
</svg>"""

def ondas(desloc_x: int, desloc_y: int, giro: int) -> str:
    """Desenha um feixe de linhas finas e devolve como imagem para o CSS."""
    linhas = "".join(
        f'<path d="M{i * 22} 0 C {i * 22 + 40} 170, {330 + i * 6} {190 + i * 14}, 600 {250 + i * 22}"/>'
        for i in range(12))
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" width="600" height="600" viewBox="0 0 600 600">'
           f'<g transform="rotate({giro} 300 300) translate({desloc_x} {desloc_y})" fill="none" '
           f'stroke="#D6002A" stroke-opacity="0.13" stroke-width="1">{linhas}</g></svg>')
    return 'url("data:image/svg+xml;base64,' + base64.b64encode(svg.encode()).decode() + '")'


FUNDO = f"""
<style>
.stApp {{
    background-color: #FFFFFF;
    background-image: {ondas(0, 0, 0)},
        {ondas(0, 0, 180)},
        radial-gradient(circle at 100% 0%, rgba(214, 0, 42, .07), transparent 38%),
        radial-gradient(circle at 0% 100%, rgba(214, 0, 42, .05), transparent 35%);
    background-position: right top, left bottom, 0 0, 0 0;
    background-repeat: no-repeat;
    background-attachment: fixed;
}}
</style>
"""

CSS = """
<style>
header[data-testid="stHeader"] { background: transparent; }
.block-container { max-width: 980px; padding-top: 2.5rem; }
.topo { text-align: center; padding: .5rem 0 1.6rem; }
.topo img { width: min(360px, 85%); }
.topo p { margin: .4rem 0 0; color: #6E6E73; letter-spacing: .22em;
          text-transform: uppercase; font-size: .78rem; }
.topo .traco { width: 64px; height: 4px; border-radius: 4px; margin: 1rem auto 0;
               background: #D6002A; }
h2, h3 { color: #1C1C1E; letter-spacing: -.01em; }
h3 { border-left: 5px solid #D6002A; padding-left: .7rem !important; }
section[data-testid="stSidebar"] { background: #FFFFFF; border-right: 3px solid #D6002A; }
div[data-baseweb="input"], div[data-baseweb="textarea"], div[data-testid="stNumberInputContainer"],
section[data-testid="stFileUploaderDropzone"] { background: #FFFFFF; border: 1px solid #E9B8C0; }
div[data-testid="stNumberInputContainer"] div[data-baseweb="input"] { border: none; }
div[data-testid="stAlertContainer"] { background: #FFFFFF; border: 1px solid #F1D3D8;
    border-left: 5px solid #D6002A; }
div[data-testid="stAlertContainer"] * { color: #1C1C1E !important; }
div[data-testid="stForm"] { border: 1px solid #F1D3D8; border-radius: 22px; padding: 1.5rem;
                            box-shadow: 0 12px 36px rgba(214, 0, 42, .09); }
.stButton button, .stDownloadButton button, .stLinkButton a,
div[data-testid="stFormSubmitButton"] button {
    border-radius: 999px; font-weight: 600; padding-left: 1.4rem; padding-right: 1.4rem;
    border: 1.5px solid #D6002A; color: #D6002A; background: #FFFFFF; transition: all .18s; }
.stButton button:hover, .stDownloadButton button:hover, .stLinkButton a:hover,
div[data-testid="stFormSubmitButton"] button:hover {
    background: #D6002A; color: #FFFFFF; border-color: #D6002A; transform: translateY(-1px); }
.stDownloadButton button, div[data-testid="stFormSubmitButton"] button {
    background: #D6002A; color: #FFFFFF; }
.stDownloadButton button:hover, div[data-testid="stFormSubmitButton"] button:hover {
    background: #A80021; border-color: #A80021; }
.stButton button:hover *, .stDownloadButton button *, .stLinkButton a:hover *,
div[data-testid="stFormSubmitButton"] button * { color: #FFFFFF !important; }
div[data-testid="stExpander"] details { border-radius: 14px; border-color: #F1D3D8; }
a, div[data-testid="stMarkdownContainer"] a { color: #D6002A; }
h3 { border-left: none !important; padding-left: 0 !important; font-weight: 700; }
h3::after { content: ""; display: block; width: 42px; height: 3px; margin-top: .45rem;
            border-radius: 3px; background: #D6002A; }
div[data-testid="stForm"] { background: rgba(255, 255, 255, .93); border-top: 4px solid #D6002A; }
div[data-testid="stExpander"] details { background: #FFFFFF; }
section[data-testid="stSidebar"] { border-right: 1px solid #F1D3D8;
                                   box-shadow: 6px 0 28px rgba(214, 0, 42, .05); }
[class*="st-key-card_"] { background: #FFFFFF; border-radius: 18px; border-color: #F1D3D8;
    transition: box-shadow .2s, transform .2s; }
[class*="st-key-card_"]:hover { transform: translateY(-2px);
    box-shadow: 0 10px 28px rgba(214, 0, 42, .10); }
.rodape { text-align: center; color: #9A9AA0; font-size: .75rem; letter-spacing: .2em;
          padding-top: 2.5rem; }
</style>
"""


def icone() -> Image.Image:
    """Ícone da aba do navegador: o mesmo livro aberto da logo."""
    img = Image.new("RGBA", (128, 128), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, 127, 127), radius=30, fill=VERMELHO)
    d.polygon([(61, 40), (45, 31), (23, 34), (23, 93), (45, 90), (61, 100)], fill="white")
    d.polygon([(67, 40), (83, 31), (105, 34), (105, 93), (83, 90), (67, 100)], fill="white")
    return img


def cabecalho() -> None:
    logo = base64.b64encode(LOGO_SVG.encode()).decode()
    st.markdown(FUNDO + CSS, unsafe_allow_html=True)
    st.markdown(
        f'<div class="topo"><img src="data:image/svg+xml;base64,{logo}" alt="eBIBLIO">'
        '<p>Sua bibliografia em poucos cliques</p><div class="traco"></div></div>',
        unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# 6. Interface
# ---------------------------------------------------------------------------
def segredo(nome: str) -> str:
    try:
        return str(st.secrets.get(nome, ""))
    except Exception:  # não há arquivo secrets.toml
        return ""


def escapar_md(texto: str) -> str:
    return re.sub(r"([\\`*_{}\[\]()<>#+\-.!|~$:])", r"\\\1", texto)


def chaves_selecao(obras: list[Obra]) -> list[str]:
    """Chave estável por obra, para a marcação não se perder quando a lista muda."""
    vistas: dict[str, int] = {}
    chaves = []
    for o in obras:
        base = f"sel_{normalizar(o.titulo) or o.titulo}_{o.ano}_{o.doi}"
        vistas[base] = vistas.get(base, 0) + 1
        chaves.append(f"{base}_{vistas[base]}")
    return chaves


def marcar_todos(chaves: list[str], valor: bool) -> None:
    for chave in chaves:
        st.session_state[chave] = valor


def main() -> None:
    st.set_page_config(page_title="eBIBLIO", page_icon=icone(), layout="centered")
    cabecalho()

    with st.sidebar:
        st.header("Fontes")
        st.caption("Buscas automáticas (o Scholar também está disponível por link e importação).")
        rotulos = {"Google Scholar": "Google Scholar automático (exige SerpApi)"}
        nomes = [n for n, (_, chave, obrigatoria) in FONTES.items() if st.checkbox(
            rotulos.get(n, n),
            value=n in ("Crossref", "SciELO") or (obrigatoria and bool(segredo(chave))))]
        por_fonte = st.slider("Resultados por fonte (e por alternativa OU)", 5, 60, 20, step=5)
        estrito = st.checkbox(
            "Filtro rigoroso",
            help="Nas fontes complementares, mantém só os registros cujo texto disponível "
                 "satisfaz a expressão. Reduz bastante os resultados.")
        credenciais = {}
        with st.expander("Chaves de acesso"):
            st.caption("Deixe em branco para usar o que estiver em secrets.toml.")
            campos = {chave: obrigatoria for _, chave, obrigatoria in FONTES.values()}
            for chave, obrigatoria in campos.items():
                digitado = st.text_input(
                    f"{chave} ({'necessária para essa fonte' if obrigatoria else 'opcional'})",
                    type="default" if chave == "CROSSREF_EMAIL" else "password")
                credenciais[chave] = digitado.strip() or segredo(chave)

    ano_atual = date.today().year
    with st.form("busca"):
        expressao = st.text_input(
            "Tema da busca",
            placeholder='("mudança climática" OU "aquecimento global") E agricultura NÃO pecuária')
        c1, c2 = st.columns(2)
        ini = c1.number_input("Publicado de (ano)", 1500, ano_atual + 1, ano_atual - 10)
        fim = c2.number_input("Até (ano)", 1500, ano_atual + 1, ano_atual)
        enviar = st.form_submit_button("🔎 Pesquisar", type="primary")

    with st.expander("Como usar os operadores"):
        st.markdown(
            "- **E** / AND: os dois termos (um espaço entre palavras também vale como E)\n"
            "- **OU** / OR: um termo ou outro\n"
            "- **NÃO** / NOT / `-`: exclui o termo\n"
            '- **"aspas"**: expressão exata (use também para buscar literalmente "e", "ou", "não")\n'
            "- **( )**: agrupa. Sem parênteses, a ordem é NÃO, E, OU\n\n"
            "Cada base aplica os termos à sua maneira. Para buscas internacionais, "
            "inclua o equivalente em inglês com OU.")

    if enviar:
        st.session_state.pop("resultado", None)
        try:
            if ini > fim:
                raise ErroBusca("O ano inicial não pode ser maior que o final.")
            links = links_scholar(expressao, int(ini), int(fim))
            with st.spinner("Pesquisando..."):
                obras, avisos = pesquisar(expressao, nomes, int(ini), int(fim),
                                          por_fonte, credenciais, estrito)
            st.session_state["resultado"] = {
                "obras": obras, "avisos": avisos, "links": links, "scielo": link_scielo(expressao),
                "expressao": expressao, "ini": int(ini), "fim": int(fim)}
        except ErroBusca as exc:
            st.error(str(exc))

    resultado = st.session_state.get("resultado")
    if resultado:
        st.subheader("Abrir a busca nos sites")
        for q, url in resultado["links"]:
            st.link_button(f"Abrir no Google Scholar: {escapar_md(q)}", url)
        st.link_button("Abrir na SciELO", resultado["scielo"])
        for aviso in resultado["avisos"]:
            st.warning(aviso)

    st.subheader("Importar referências (Google Scholar ou SciELO)")
    st.markdown(
        "- **Sem login:** em cada resultado, clique em **Citar** e em **BibTeX**, "
        "copie o texto e cole abaixo (pode colar vários, um após o outro).\n"
        "- **Com conta Google:** salve os itens na sua biblioteca, exporte em **BibTeX** "
        "e envie o arquivo.")
    arquivos = st.file_uploader("Arquivos BibTeX", type=["bib", "txt"], accept_multiple_files=True)
    colado = st.text_area("Ou cole o BibTeX aqui", height=150)

    importadas = []
    conteudos = [("Texto colado", colado)] + [
        (a.name, a.getvalue().decode("utf-8-sig", errors="replace")) for a in arquivos or []]
    for origem, conteudo in conteudos:
        if conteudo.strip():
            try:
                importadas += importar_bibtex(conteudo)
            except ErroBusca as exc:
                st.error(f"{origem}: {exc}")

    # O período da última pesquisa também vale para o que for importado.
    if resultado:
        total = len(importadas)
        importadas = [o for o in importadas
                      if o.ano is None or resultado["ini"] <= o.ano <= resultado["fim"]]
        if total > len(importadas):
            st.info(f"{total - len(importadas)} referência(s) importada(s) fora do período foram omitidas.")

    # Cópias, para a mesclagem não alterar os resultados guardados na sessão.
    automaticas = copy.deepcopy(resultado["obras"]) if resultado else []
    obras = deduplicar(importadas + automaticas)
    if not obras:
        if resultado:
            st.info("Ainda não há registros. Importe referências do Scholar ou ajuste a busca.")
        return

    if resultado:
        expressao_doc = resultado["expressao"]
        periodo = f"{resultado['ini']} a {resultado['fim']}"
    else:
        expressao_doc, periodo = "(somente importação)", "sem filtro"

    st.subheader("Resultados")
    st.success(f"{len(obras)} registro(s), com duplicados reunidos.")
    st.caption("Marque os itens que devem entrar no Word e depois baixe o arquivo.")
    chaves = chaves_selecao(obras)
    c1, c2 = st.columns(2)
    c1.button("Selecionar todos", on_click=marcar_todos, args=(chaves, True))
    c2.button("Limpar seleção", on_click=marcar_todos, args=(chaves, False))
    selecionadas = [o for o, chave in zip(obras, chaves) if st.session_state.get(chave, False)]
    st.markdown(f"**{len(selecionadas)} de {len(obras)} selecionado(s)**")
    st.download_button(
        "⬇️ Baixar selecionados em Word (.docx)",
        gerar_word(selecionadas, expressao_doc, periodo),
        file_name=f"bibliografia_{date.today():%Y%m%d}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        disabled=not selecionadas)

    for i, o in enumerate(obras, 1):
        with st.container(border=True, key=f"card_{i}"):
            st.checkbox("Incluir no Word", key=chaves[i - 1])
            st.markdown(f"**{i}\\. {escapar_md(o.titulo)}**")
            st.caption(escapar_md(" · ".join(filter(None, [
                "; ".join(o.autores) or "Autor não informado",
                str(o.ano or ""), o.veiculo, ", ".join(o.fontes)]))))
            if link_valido(o.link):
                rotulo = "Buscar pelo título" if o.link_busca else "Abrir"
                url = o.link.replace("(", "%28").replace(")", "%29")
                st.markdown(f"[{rotulo}]({url})")
            nome_resumo = "Ver trecho" if o.resumo_e_trecho and o.resumo else "Ver resumo"
            if o.resumo:
                with st.expander(nome_resumo):
                    st.markdown(escapar_md(o.resumo))
            else:
                st.caption(SEM_RESUMO)


if __name__ == "__main__":
    main()
    st.markdown('<div class="rodape">eBIBLIO</div>', unsafe_allow_html=True)
