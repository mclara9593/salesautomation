import argparse
import re
import sys
import unicodedata
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
import pdfplumber


def normalize_text(value) -> str:
    """Normaliza texto para comparação de cabeçalhos (sem acentos, maiúsculo, espaços simples)."""
    if value is None:
        return ""
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", text).strip().upper()


def clean_cell_text(value) -> str:
    """Remove quebras de linha e espaços extras de uma célula."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def _score_codigo_fabrica(header: str) -> int:
    if not header:
        return 0
    if any(
        term in header
        for term in (
            "CODIGO DE FABRICA",
            "CODIGO FABRICA",
            "COD. FABRICA",
            "COD FABRICA",
            "COD.FAB",
            "COD FAB",
            "REF. FABRICA",
            "REF FABRICA",
        )
    ):
        return 100
    if "FABRICA" in header:
        return 80
    return 0


def _score_produto(header: str, has_descricao: bool = False) -> int:
    if not header:
        return 0
    if "DESCRICAO" in header or "DESC." in header:
        return 0
    if header in {
        "CODIGO DO PRODUTO",
        "CODIGO PRODUTO",
        "COD. PRODUTO",
        "COD PRODUTO",
        "COD. PROD",
        "COD PROD",
        "COD FABRICA"
    }:
        return 80
    if header == "PRODUTO":
        return 80 if has_descricao else 60
    if header in {"CODIGO", "COD.", "COD"}:
        return 70
    if "PRODUTO" in header:
        return 40
    if (
        ("COD" in header or "REF" in header)
        and not any(
            bad in header
            for bad in ("BARRA", "EAN", "GTIN", "NCM", "CFOP", "CST", "FORNECEDOR", "CLIENTE", "PEDIDO")
        )
    ):
        return 30
    return 0


def _score_quantidade(header: str) -> int:
    if not header:
        return 0
    if "COMPRA" in header and any(term in header for term in ("QUANT", "QTD", "QTDE")):
        return 100
    if header in {"QUANTIDADE", "QTDE", "QTD.", "QTD", "QUANT.", "QUANT"}:
        return 60
    if (
        any(term in header for term in ("QUANT", "QTD", "QTDE"))
        and not any(bad in header for bad in ("ESTOQUE", "ATUAL", "MIN", "MAX", "EMB", "DISPONIVEL"))
    ):
        return 40
    return 0


def _score_valor_unitario(header: str) -> int:
    if not header:
        return 0
    if any(term in header for term in ("VALOR", "VLR", "VL", "PRECO")) and "UNIT" in header:
        return 100
    if "UNITARIO" in header or header.endswith("UNIT.") or header.endswith("UNIT"):
        return 80
    if (
        header in {"VALOR", "VLR", "VL", "PRECO"}
        and not any(bad in header for bad in ("TOTAL", "DESCONTO", "IPI", "ICMS", "FRETE", "ST"))
    ):
        return 30
    return 0


def _pick_best_column(headers: list[str], scorer, excluded: set[int] | None = None) -> int | None:
    excluded = excluded or set()
    best_idx = None
    best_score = 0
    for idx, header in enumerate(headers):
        if idx in excluded:
            continue
        score = scorer(header)
        if score > best_score:
            best_score = score
            best_idx = idx
    return best_idx


def detect_column_mapping(row: list) -> dict[str, int | None] | None:
    """Detecta os índices das colunas desejadas em uma linha de cabeçalho."""
    headers = [normalize_text(cell) for cell in row]
    has_descricao = any("DESCRICAO" in h or "DESC." in h for h in headers)

    idx_fabrica = _pick_best_column(headers, _score_codigo_fabrica)
    idx_produto = _pick_best_column(
        headers,
        lambda h: _score_produto(h, has_descricao=has_descricao),
        excluded={idx_fabrica} if idx_fabrica is not None else set(),
    )

    idx_codigo_principal = idx_fabrica if idx_fabrica is not None else idx_produto
    used = {i for i in (idx_fabrica, idx_produto) if i is not None}

    idx_qtd = _pick_best_column(headers, _score_quantidade, excluded=used)
    if idx_qtd is not None:
        used.add(idx_qtd)

    idx_valor = _pick_best_column(headers, _score_valor_unitario, excluded=used)

    if idx_codigo_principal is None or idx_qtd is None or idx_valor is None:
        return None

    return {
        "codigo_fabrica": idx_fabrica,
        "produto": idx_produto,
        "quantidade": idx_qtd,
        "valor_unitario": idx_valor,
    }


def _is_header_like_row(row: list, mapping: dict[str, int | None]) -> bool:
    """Verifica se uma linha é repetição do cabeçalho em páginas seguintes."""
    qtd_idx = mapping["quantidade"]
    val_idx = mapping["valor_unitario"]
    if qtd_idx is None or val_idx is None or max(qtd_idx, val_idx) >= len(row):
        return False
    qtd_norm = normalize_text(row[qtd_idx])
    val_norm = normalize_text(row[val_idx])
    return _score_quantidade(qtd_norm) > 0 and _score_valor_unitario(val_norm) > 0


def parse_clean_number(value: str, prefer_br_thousands: bool):
    """Remove formatação monetária/numérica (R$, espaços, separadores) e converte para número quando possível."""
    text = clean_cell_text(value)
    if not text:
        return ""

    text = re.sub(r"(?i)R\$\s*|\$\s*", "", text).strip()
    compact = re.sub(r"\s+", "", text)

    if not re.fullmatch(r"-?[\d.,]+", compact):
        return text

    if "," in compact and "." in compact:
        if compact.rfind(",") > compact.rfind("."):
            normalized = compact.replace(".", "").replace(",", ".")
        else:
            normalized = compact.replace(",", "")
    elif "," in compact:
        if compact.count(",") > 1:
            normalized = compact.replace(",", "")
        else:
            normalized = compact.replace(",", ".")
    elif "." in compact:
        if compact.count(".") > 1:
            normalized = compact.replace(".", "")
        elif prefer_br_thousands and re.fullmatch(r"-?\d{1,3}\.\d{3}", compact):
            normalized = compact.replace(".", "")
        else:
            normalized = compact
    else:
        normalized = compact

    try:
        num = float(normalized)
    except ValueError:
        return text

    return int(num) if num.is_integer() else num


def _group_words_into_lines(words: list[dict], y_tolerance: float = 4.0) -> list[list[dict]]:
    if not words:
        return []
    sorted_words = sorted(words, key=lambda w: (w["top"], w["x0"]))
    lines: list[list[dict]] = []
    current_line: list[dict] = [sorted_words[0]]
    current_top = sorted_words[0]["top"]

    for word in sorted_words[1:]:
        if abs(word["top"] - current_top) <= y_tolerance:
            current_line.append(word)
        else:
            lines.append(sorted(current_line, key=lambda w: w["x0"]))
            current_line = [word]
            current_top = word["top"]
    if current_line:
        lines.append(sorted(current_line, key=lambda w: w["x0"]))
    return lines


def _cluster_line_cells(line_words: list[dict], gap_threshold: float = 12.0) -> list[tuple[float, float, str]]:
    """Agrupa palavras próximas na mesma linha em células (x0, x1, texto)."""
    if not line_words:
        return []
    cells: list[tuple[float, float, str]] = []
    cur_x0 = line_words[0]["x0"]
    cur_x1 = line_words[0]["x1"]
    cur_parts = [line_words[0]["text"]]

    for word in line_words[1:]:
        if word["x0"] - cur_x1 <= gap_threshold:
            cur_x1 = max(cur_x1, word["x1"])
            cur_parts.append(word["text"])
        else:
            cells.append((cur_x0, cur_x1, " ".join(cur_parts)))
            cur_x0 = word["x0"]
            cur_x1 = word["x1"]
            cur_parts = [word["text"]]

    cells.append((cur_x0, cur_x1, " ".join(cur_parts)))
    return cells


def _extract_borderless_rows(pdf_path: Path) -> list[tuple[str, str, str]]:
    """Fallback para PDFs sem linhas/bordas usando coordenadas das palavras."""
    extracted: list[tuple[str, str, str]] = []
    active_mapping: dict[str, int | None] | None = None
    active_bounds: list[tuple[float, float]] | None = None

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            lines = _group_words_into_lines(page.extract_words(x_tolerance=3, y_tolerance=3))
            for line_words in lines:
                cells = _cluster_line_cells(line_words)
                header_texts = [text for _, _, text in cells]
                mapping = detect_column_mapping(header_texts)
                if mapping is not None:
                    active_mapping = mapping
                    active_bounds = []
                    for i, (x0, x1, _) in enumerate(cells):
                        left = 0.0 if i == 0 else (cells[i - 1][1] + x0) / 2.0
                        right = float(page.width) if i == len(cells) - 1 else (x1 + cells[i + 1][0]) / 2.0
                        active_bounds.append((left, right))
                    continue

                if active_mapping is None or active_bounds is None:
                    continue

                row = [""] * len(active_bounds)
                for word in line_words:
                    center_x = (word["x0"] + word["x1"]) / 2.0
                    for col_idx, (left, right) in enumerate(active_bounds):
                        if left <= center_x < right:
                            row[col_idx] = f"{row[col_idx]} {word['text']}".strip() if row[col_idx] else word["text"]
                            break

                if _is_header_like_row(row, active_mapping):
                    continue

                item = _row_to_extracted_tuple(row, active_mapping)
                if item is not None:
                    extracted.append(item)

    return extracted


def _row_to_extracted_tuple(row: list, mapping: dict[str, int | None]) -> tuple[str, str, str] | None:
    fab_idx = mapping["codigo_fabrica"]
    prod_idx = mapping["produto"]
    codigo = clean_cell_text(row[fab_idx]) if fab_idx is not None else ""
    if not codigo and prod_idx is not None:
        codigo = clean_cell_text(row[prod_idx])

    qtd_raw = clean_cell_text(row[mapping["quantidade"]])
    val_raw = clean_cell_text(row[mapping["valor_unitario"]])

    if not codigo or (not qtd_raw and not val_raw):
        return None
    if normalize_text(codigo).startswith(("TOTAL", "SUBTOTAL")):
        return None
    return (codigo, qtd_raw, val_raw)


def _extract_raw_rows_with_settings(pdf_path: Path, table_settings: dict | None) -> list[tuple[str, str, str]]:
    extracted: list[tuple[str, str, str]] = []
    active_mapping: dict[str, int | None] | None = None

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables(table_settings) if table_settings else page.extract_tables()
            for table in tables or []:
                if not table:
                    continue

                data_start_idx = 0
                found_mapping = None
                for row_idx, row in enumerate(table):
                    mapping = detect_column_mapping(row)
                    if mapping is not None:
                        found_mapping = mapping
                        active_mapping = mapping
                        data_start_idx = row_idx + 1
                        break

                current_mapping = found_mapping or active_mapping
                if current_mapping is None:
                    continue

                required_indices = [
                    idx
                    for key in ("codigo_fabrica", "produto", "quantidade", "valor_unitario")
                    if (idx := current_mapping[key]) is not None
                ]
                max_idx = max(required_indices)

                for row in table[data_start_idx:]:
                    if not row or len(row) <= max_idx:
                        continue
                    if _is_header_like_row(row, current_mapping):
                        continue
                    item = _row_to_extracted_tuple(row, current_mapping)
                    if item is not None:
                        extracted.append(item)

    return extracted


def extract_pdf_rows(pdf_path: Path) -> list[tuple[str, int | float | str, int | float | str]]:
    """Extrai (código, quantidade, valor_unitário) de um PDF sem cabeçalho e sem formatação."""
    raw_rows = _extract_raw_rows_with_settings(pdf_path, None)
    if not raw_rows:
        raw_rows = _extract_borderless_rows(pdf_path)

    if not raw_rows:
        raise ValueError(
            "Não foi possível encontrar as colunas 'CÓDIGO DE FÁBRICA' (ou 'PRODUTO'), "
            "'QUANTIDADE PARA COMPRA' e 'VALOR UNITÁRIO' no PDF."
        )

    prefer_br_thousands = any("," in q or "," in v for _, q, v in raw_rows)

    cleaned_rows = []
    for codigo, qtd_raw, val_raw in raw_rows:
        qtd = parse_clean_number(qtd_raw, prefer_br_thousands)
        val = parse_clean_number(val_raw, prefer_br_thousands)
        cleaned_rows.append((codigo, qtd, val))

    return cleaned_rows


def save_to_xlsx(rows: list[tuple], output_path: Path) -> None:
    """Salva os dados em .xlsx sem cabeçalho e sem formatação visual."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pedido"

    for row in rows:
        ws.append(list(row))

    wb.save(output_path)


def save_to_excel_xml(rows: list[tuple], output_path: Path) -> None:
    """Salva os dados em XML do Excel (SpreadsheetML) sem cabeçalho e sem formatação."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<?mso-application progid="Excel.Sheet"?>',
        '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"',
        ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">',
        ' <Worksheet ss:Name="Pedido">',
        '  <Table>',
    ]

    for row in rows:
        lines.append("   <Row>")
        for idx, value in enumerate(row):
            data_type = "Number" if (idx > 0 and isinstance(value, (int, float))) else "String"
            escaped_val = escape(str(value))
            lines.append(f'    <Cell><Data ss:Type="{data_type}">{escaped_val}</Data></Cell>')
        lines.append("   </Row>")

    lines.extend([
        "  </Table>",
        " </Worksheet>",
        "</Workbook>",
        "",
    ])
    output_path.write_text("\n".join(lines), encoding="utf-8")


def save_output(rows: list[tuple], output_path: Path) -> None:
    suffix = output_path.suffix.lower()
    if suffix == ".xml":
        save_to_excel_xml(rows, output_path)
    elif suffix == ".xlsx":
        save_to_xlsx(rows, output_path)
    else:
        raise ValueError(f"Formato de saída não suportado: '{output_path.suffix}'. Use .xlsx ou .xml.")


DEFAULT_PDF_DIR = Path(r"C:\Users\vendas5\Desktop\ClaraUtils\downloadsClara\orcamentos")
DEFAULT_OUTPUT_DIR = Path(r"C:\Users\vendas5\Desktop\ClaraUtils\downloadsClara\pedidos")


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extrai Código de Fábrica/Produto, Quantidade para Compra e Valor Unitário de um PDF."
    )
    parser.add_argument(
        "pdf",
        nargs="?",
        help=f"Nome (em {DEFAULT_PDF_DIR}) ou caminho completo do arquivo PDF de entrada",
    )
    parser.add_argument(
        "output",
        nargs="?",
        help=f"Nome (em {DEFAULT_OUTPUT_DIR}) ou caminho completo do arquivo de saída (.xlsx ou .xml)",
    )
    parser.add_argument(
        "-f",
        "--formato",
        choices=["xlsx", "xml"],
        default=None,
        help="Formato da planilha de saída (padrão: xlsx)",
    )
    return parser.parse_args(argv)


def resolve_pdf_path(raw_input: str, default_dir: Path = DEFAULT_PDF_DIR) -> Path:
    cleaned = raw_input.strip().strip('"').strip("'")
    candidate = Path(cleaned)
    if candidate.is_file():
        return candidate

    if not candidate.is_absolute():
        in_default = default_dir / candidate
        if in_default.is_file():
            return in_default
        if in_default.suffix.lower() != ".pdf":
            with_ext = in_default.with_suffix(".pdf")
            if with_ext.is_file():
                return with_ext
        return in_default

    return candidate


def resolve_output_path(
    pdf_path: Path,
    raw_output: str | None,
    fmt: str,
    default_dir: Path = DEFAULT_OUTPUT_DIR,
) -> Path:
    if raw_output:
        cleaned = raw_output.strip().strip('"').strip("'")
        out = Path(cleaned)
        if not out.is_absolute() and out.parent == Path("."):
            out = default_dir / out
        if not out.suffix:
            out = out.with_suffix(f".{fmt}")
        return out

    return default_dir / f"{pdf_path.stem}.{fmt}"


def _prompt_pdf_input(default_dir: Path = DEFAULT_PDF_DIR) -> str:
    pdfs = sorted(default_dir.glob("*.pdf")) if default_dir.is_dir() else []
    if pdfs:
        print(f"PDFs encontrados em '{default_dir}':")
        for idx, path in enumerate(pdfs, start=1):
            print(f"  [{idx}] {path.name}")
        raw = input("Digite o número, nome ou caminho completo do PDF: ").strip()
        if raw.isdigit():
            pos = int(raw)
            if 1 <= pos <= len(pdfs):
                return str(pdfs[pos - 1])
        return raw

    return input(f"Digite o nome (em '{default_dir}') ou caminho completo do PDF: ").strip()


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv if argv is not None else sys.argv[1:])

    if args.pdf:
        pdf_input = args.pdf
    else:
        pdf_input = _prompt_pdf_input()

    if not pdf_input or not pdf_input.strip():
        print("Nenhum arquivo PDF informado.")
        return 1

    pdf_path = resolve_pdf_path(pdf_input)
    if not pdf_path.is_file():
        print(f"Arquivo não encontrado: {pdf_path}")
        return 1

    fmt = args.formato
    if fmt is None and not args.output and not args.pdf:
        choice = input("Formato de saída [1 = .xlsx (Excel), 2 = .xml (Excel XML)] (padrão 1): ").strip()
        fmt = "xml" if choice == "2" else "xlsx"
    fmt = fmt or "xlsx"

    output_path = resolve_output_path(pdf_path, args.output, fmt)

    rows = extract_pdf_rows(pdf_path)
    save_output(rows, output_path)
    print(f"Extração concluída: {len(rows)} linha(s) salva(s) em '{output_path}'.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
