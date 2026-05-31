#!/usr/bin/env python3
"""
Extrator do Srimad Bhagavatam (prabhupadabooks.com) para .docx.

Uso:
    python extract_sb.py <BOOK>             # extrai um canto (ex.: 1)
    python extract_sb.py <BOOK> --chapters 1-5
    python extract_sb.py all                # extrai todos os 12 cantos

Saída:
    ./<BOOK>.docx  (ex.: 1.docx, 2.docx, ...)

Estrutura do documento:
    H1  Srimad Bhagavatam <BOOK>
    H2  .chapnum            (título do capítulo)
    H3  .Chapter-Desc       (descrição do capítulo)
    H4  .Textnum            (TEXT N)
    H5  Verse-Section       (rótulo de seção do verso)
        Sanskrit transliterado (do .Verse-Text / .Uvaca-line — preservado do HTML)
    H5  Synonyms-Section    (rótulo de seção dos synonyms)
        .Synonyms           (palavra-por-palavra)
    P   Translation         (tradução)
    P   Purport             (comentário, parágrafos preservados)

HTML é cacheado em ./_cache/ para permitir retomadas sem rebaixar.
"""

from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path
from typing import Iterable, Iterator

import requests
from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.shared import Pt

BASE = "https://prabhupadabooks.com"
USER_AGENT = "Mozilla/5.0 (compatible; SB-extractor/1.0; monastery study use)"
REQUEST_DELAY = 1.0  # seconds between HTTP requests (be polite)
CACHE_DIR = Path("_cache")
CANTO_NAMES = {
    1: "Canto 1 - Creation",
    2: "Canto 2 - The Cosmic Manifestation",
    3: "Canto 3 - The Status Quo",
    4: "Canto 4 - The Creation of the Fourth Order",
    5: "Canto 5 - The Creative Impetus",
    6: "Canto 6 - Prescribed Duties for Mankind",
    7: "Canto 7 - The Science of God",
    8: "Canto 8 - Withdrawal of the Cosmic Creations",
    9: "Canto 9 - Liberation",
    10: "Canto 10 - The Summum Bonum",
    11: "Canto 11 - General History",
    12: "Canto 12 - The Age of Deterioration",
}

# Classes que delimitam unidades estruturais no documento.
STRUCT_CLASSES = {
    "chapnum",
    "Chapter-Desc",
    "Textnum",
    "Uvaca-line",
    "Verse-Text",
    "Verse-Section",
    "Synonyms-Section",
    "Synonyms",
    "Translation",
    "Purport",
    "Thus-end",
}


# ---------------------------------------------------------------------------
# HTTP / cache
# ---------------------------------------------------------------------------

def fetch_chapter_html(book: int, chapter: int, session: requests.Session) -> str | None:
    """Baixa (ou lê do cache) o HTML completo de um capítulo (?d=1 retorna o capítulo inteiro)."""
    CACHE_DIR.mkdir(exist_ok=True)
    cache_file = CACHE_DIR / f"sb_{book}_{chapter}.html"
    if cache_file.exists() and cache_file.stat().st_size > 1000:
        return cache_file.read_text(encoding="utf-8")

    url = f"{BASE}/sb/{book}/{chapter}?d=1"
    print(f"  GET {url}", flush=True)
    try:
        r = session.get(url, timeout=30)
    except requests.RequestException as e:
        print(f"    ERRO: {e}", file=sys.stderr)
        return None
    time.sleep(REQUEST_DELAY)
    if r.status_code != 200:
        print(f"    HTTP {r.status_code}", file=sys.stderr)
        return None
    html = r.text
    if 'class="chapnum"' not in html:
        # Página não contém capítulo válido — fim do canto.
        return None
    cache_file.write_text(html, encoding="utf-8")
    return html


# ---------------------------------------------------------------------------
# Parsing
# ---------------------------------------------------------------------------

def get_classes(tag: Tag) -> list[str]:
    raw = tag.get("class") or []
    if isinstance(raw, str):
        return [raw]
    return list(raw)


def first_class(tag: Tag) -> str | None:
    """Retorna a primeira classe estrutural relevante presente em `tag`."""
    for c in get_classes(tag):
        if c in STRUCT_CLASSES:
            return c
    return None


def clean_text(s: str) -> str:
    """Normaliza espaços em branco preservando quebras de linha intencionais."""
    # Substitui NBSP por espaço comum, depois colapsa espaços (mas mantém \n)
    s = s.replace("\xa0", " ")
    # mantém \n simples, colapsa apenas tabs e espaços múltiplos
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in s.split("\n")]
    return "\n".join(ln for ln in lines if ln)


def extract_sanskrit_lines(div: Tag) -> list[str]:
    """
    Extrai o sânscrito transliterado de um <div class="Verse-Text"> ou "Uvaca-line",
    preservando as quebras de linha como aparecem no HTML.

    O HTML usa entidades como &#257; (ā). BeautifulSoup já converte para Unicode.
    Quebras de linha vêm de <br> ou de quebras nativas no texto.
    """
    # Substitui <br> e <br/> por \n antes de extrair texto
    for br in div.find_all("br"):
        br.replace_with("\n")
    raw = div.get_text(separator="", strip=False)
    text = clean_text(raw)
    return [ln for ln in text.split("\n") if ln]


def iter_chapter_units(soup: BeautifulSoup) -> Iterator[tuple[str, Tag]]:
    """
    Percorre o capítulo na ordem do documento, emitindo (classe_estrutural, tag)
    para cada div estrutural. Permite ao gerador do .docx renderizar em ordem.
    """
    for div in soup.find_all("div"):
        cls = first_class(div)
        if cls is None:
            continue
        # Ignora wrappers aninhados que apenas contêm outros divs estruturais.
        # (Acontece quando dois divs compartilham o mesmo conteúdo.)
        if cls in {"Verse-Text", "Uvaca-line", "Synonyms", "Translation", "Purport"}:
            # Aceita somente se o próprio div tem texto direto (não é puramente container)
            text = div.get_text(strip=True)
            if not text:
                continue
        yield cls, div


# ---------------------------------------------------------------------------
# Docx generation
# ---------------------------------------------------------------------------

def add_heading(doc: Document, text: str, level: int) -> None:
    h = doc.add_heading(text, level=level)
    # python-docx às vezes deixa o run vazio em headings; força tamanho legível
    for run in h.runs:
        run.font.size = Pt({1: 22, 2: 18, 3: 15, 4: 13, 5: 12}.get(level, 11))


def add_paragraph(doc: Document, text: str, italic: bool = False) -> None:
    if not text:
        return
    p = doc.add_paragraph()
    run = p.add_run(text)
    if italic:
        run.italic = True


def add_sanskrit_block(doc: Document, lines: Iterable[str]) -> None:
    """Cada linha de sânscrito vira um parágrafo em itálico."""
    for ln in lines:
        p = doc.add_paragraph()
        run = p.add_run(ln)
        run.italic = True


def _inline_text(node: Tag) -> str:
    """
    Extrai texto preservando o fluxo inline (sem injetar quebras entre tags
    como <span> ou <a>). Converte apenas <br> e <p> em quebras explícitas.
    """
    # Clona seguro: substitui <br> por \n e separa <p> com \n\n
    for br in node.find_all("br"):
        br.replace_with("\n")
    for p in node.find_all("p"):
        p.insert_before("\n\n")
        p.insert_after("\n\n")
        p.unwrap()
    raw = node.get_text(separator="", strip=False)
    return raw


def add_purport_block(doc: Document, div: Tag) -> None:
    """
    Renderiza o purport. O texto inline é preservado sem quebras espúrias;
    parágrafos vêm de <p>/<br><br> ou de múltiplos divs Purport consecutivos.
    """
    raw = _inline_text(div)
    # Agora podemos dividir por linhas em branco (parágrafos reais)
    paragraphs = [clean_text(chunk) for chunk in re.split(r"\n\s*\n", raw)]
    paragraphs = [p for p in paragraphs if p]

    for para in paragraphs:
        # quebras simples (de <br>) viram quebras de linha dentro do parágrafo
        lines = para.split("\n")
        p = doc.add_paragraph()
        for i, ln in enumerate(lines):
            if i:
                p.add_run().add_break()
            p.add_run(ln)


def render_chapter(doc: Document, soup: BeautifulSoup) -> None:
    """
    Renderiza um capítulo dentro do documento já aberto.
    Percorre os divs estruturais em ordem e emite headings/parágrafos.
    """
    for cls, div in iter_chapter_units(soup):
        if cls == "chapnum":
            add_heading(doc, clean_text(_inline_text(div)), level=2)
        elif cls == "Chapter-Desc":
            add_heading(doc, clean_text(_inline_text(div)), level=3)
        elif cls == "Textnum":
            add_heading(doc, clean_text(_inline_text(div)), level=4)
        elif cls == "Verse-Section":
            label = clean_text(_inline_text(div))
            if label:
                add_heading(doc, label, level=5)
        elif cls == "Synonyms-Section":
            label = clean_text(_inline_text(div)) or "SYNONYMS"
            add_heading(doc, label, level=5)
        elif cls in ("Verse-Text", "Uvaca-line"):
            lines = extract_sanskrit_lines(div)
            add_sanskrit_block(doc, lines)
        elif cls == "Synonyms":
            add_paragraph(doc, clean_text(_inline_text(div)))
        elif cls == "Translation":
            t = clean_text(_inline_text(div))
            if t:
                add_heading(doc, "TRANSLATION", level=5)
                add_paragraph(doc, t)
        elif cls == "Purport":
            text = clean_text(_inline_text(div))
            if not text:
                continue
            if text.upper() == "PURPORT":
                add_heading(doc, "PURPORT", level=5)
            else:
                add_purport_block(doc, div)
        elif cls == "Thus-end":
            add_paragraph(doc, clean_text(_inline_text(div)), italic=True)


# ---------------------------------------------------------------------------
# Driver
# ---------------------------------------------------------------------------

def parse_chapter_arg(arg: str | None) -> Iterable[int] | None:
    if not arg:
        return None
    out: list[int] = []
    for piece in arg.split(","):
        piece = piece.strip()
        if "-" in piece:
            a, b = piece.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        elif piece:
            out.append(int(piece))
    return out


def extract_canto(book: int, chapters: Iterable[int] | None = None) -> Path:
    print(f"\n=== Canto {book} ===", flush=True)
    doc = Document()
    add_heading(doc, f"Srimad Bhagavatam {book}", level=1)
    if book in CANTO_NAMES:
        p = doc.add_paragraph()
        run = p.add_run(CANTO_NAMES[book])
        run.italic = True

    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})

    if chapters is None:
        # Itera até não encontrar mais capítulo válido (max 100 como guard-rail)
        chapters_iter: Iterable[int] = range(1, 101)
    else:
        chapters_iter = chapters

    extracted = 0
    for ch in chapters_iter:
        print(f"Capítulo {ch}...", flush=True)
        html = fetch_chapter_html(book, ch, session)
        if html is None:
            print(f"  (fim do canto detectado em capítulo {ch})", flush=True)
            break
        soup = BeautifulSoup(html, "html5lib")
        render_chapter(doc, soup)
        extracted += 1

    out_path = Path(f"{book}.docx")
    doc.save(out_path)
    print(f"=> {out_path} ({extracted} capítulos)\n", flush=True)
    return out_path


def main() -> int:
    global REQUEST_DELAY
    ap = argparse.ArgumentParser(description="Extrai Srimad Bhagavatam para .docx")
    ap.add_argument("book", help="número do canto (1..12) ou 'all'")
    ap.add_argument(
        "--chapters",
        help="lista de capítulos: '1-5' ou '1,3,7' (default: descobrir tudo)",
    )
    ap.add_argument(
        "--delay",
        type=float,
        default=REQUEST_DELAY,
        help=f"atraso entre requisições em segundos (default: {REQUEST_DELAY})",
    )
    args = ap.parse_args()
    REQUEST_DELAY = args.delay

    chapters = parse_chapter_arg(args.chapters)

    if args.book == "all":
        for b in range(1, 13):
            extract_canto(b, chapters)
    else:
        extract_canto(int(args.book), chapters)
    return 0


if __name__ == "__main__":
    sys.exit(main())
