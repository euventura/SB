# Extrator do Srimad Bhagavatam

Script para gerar arquivos `.docx` do Srimad Bhagavatam a partir de
`prabhupadabooks.com`, para uso em aulas no monastério.

## Instalação

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Uso

```bash
# Extrai um canto inteiro -> 1.docx
python extract_sb.py 1

# Apenas capítulos 1 a 3 do Canto 2 -> 2.docx
python extract_sb.py 2 --chapters 1-3

# Capítulos esparsos
python extract_sb.py 3 --chapters 1,5,9

# Todos os 12 cantos -> 1.docx, 2.docx, ..., 12.docx
python extract_sb.py all

# Aumenta delay entre requisições (default 1.0s)
python extract_sb.py 1 --delay 2.0
```

## Estrutura do `.docx`

| Heading | Origem (classe HTML) |
|---------|----------------------|
| H1 | `Srimad Bhagavatam <BOOK>` (fixo) |
| H2 | `.chapnum` |
| H3 | `.Chapter-Desc` |
| H4 | `.Textnum` |
| H5 | `.Verse-Section`, `.Synonyms-Section`, e rótulos `TRANSLATION` / `PURPORT` |

Sob cada texto:
- Sânscrito transliterado de `.Verse-Text` / `.Uvaca-line` em itálico, com
  quebras de linha preservadas como vêm do HTML (entidades `&#257;` etc. já
  resolvidas para Unicode pelo parser).
- `.Synonyms` (palavra-por-palavra).
- `.Translation` (tradução).
- `.Purport` (comentário, com parágrafos preservados).

## Cache

O HTML baixado é salvo em `_cache/sb_<book>_<chapter>.html`. Reexecuções não
rebaixam capítulos já em cache. Para forçar rebaixamento, apague o cache:

```bash
rm -rf _cache/
```

## Notas

- O script respeita um delay de 1s entre requisições por padrão.
- O script para automaticamente quando encontra um capítulo inexistente.
- A descoberta de capítulos é feita iterando `?d=1` em cada capítulo até
  receber página sem `chapnum` (típico do site quando o capítulo não existe).
