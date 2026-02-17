"""
Convierte un archivo .docx a Markdown (.md).
- Extrae imágenes al subdirectorio img/ junto al archivo original.
- Genera el .md en el mismo directorio del .docx.
"""

import os
import re
import sys
import uuid
from pathlib import Path

try:
    from docx import Document
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
except ImportError:
    sys.exit("Falta python-docx. Instálalo con:  pip install python-docx")

try:
    from PIL import Image
except ImportError:
    Image = None  # Solo se usa para convertir EMF/WMF si está disponible


# ── Utilidades ───────────────────────────────────────────────────────────────

def sanitize_filename(name: str) -> str:
    """Elimina caracteres no válidos para nombres de archivo."""
    return re.sub(r'[<>:"/\\|?*]', "_", name)


def save_image(blob: bytes, suggested_name: str, img_dir: Path, suffix: str = "") -> str:
    """Guarda la imagen en img_dir y devuelve el nombre de archivo final.

    Args:
        suffix: texto que se añade al nombre base de cada imagen para
                hacerlas únicas (p.ej. un UUID corto o un prefijo de proyecto).
    """
    img_dir.mkdir(parents=True, exist_ok=True)
    ext = Path(suggested_name).suffix.lower()

    # Convertir formatos no web a PNG si Pillow está disponible
    if ext in (".emf", ".wmf", ".tiff", ".bmp") and Image:
        from io import BytesIO
        try:
            img = Image.open(BytesIO(blob))
            suggested_name = Path(suggested_name).stem + ".png"
            ext = ".png"
            buf = BytesIO()
            img.save(buf, format="PNG")
            blob = buf.getvalue()
        except Exception:
            pass  # Guardar tal cual si falla la conversión

    stem = sanitize_filename(Path(suggested_name).stem)
    if suffix:
        stem = f"{stem}_{suffix}"
    safe_name = f"{stem}{ext}"
    dest = img_dir / safe_name

    # Evitar sobreescrituras
    counter = 1
    while dest.exists():
        dest = img_dir / f"{stem}_{counter}{ext}"
        counter += 1

    dest.write_bytes(blob)
    return dest.name


# ── Extracción de imágenes del documento ─────────────────────────────────────

def extract_images(doc: Document, img_dir: Path, suffix: str = "") -> dict:
    """
    Extrae todas las imágenes embebidas del .docx.
    Devuelve un dict  {rId: 'img/nombre_archivo'}.

    Args:
        suffix: texto añadido al nombre de cada imagen para unicidad.
    """
    mapping: dict[str, str] = {}
    image_counter = 0

    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            image_counter += 1
            part = rel.target_part
            original_name = Path(part.partname).name
            if not original_name or original_name == "." :
                ext = part.content_type.split("/")[-1]
                original_name = f"image{image_counter}.{ext}"

            saved_name = save_image(part.blob, original_name, img_dir, suffix)
            mapping[rel.rId] = f"img/{saved_name}"

    return mapping


# ── Conversión de párrafos ───────────────────────────────────────────────────

def run_to_md(run) -> str:
    """Convierte un Run individual a Markdown inline."""
    text = run.text or ""
    if not text.strip() and not text:
        return text

    if run.bold:
        text = f"**{text}**"
    if run.italic:
        text = f"*{text}*"
    if run.underline:
        text = f"<u>{text}</u>"
    if run.font.strike:
        text = f"~~{text}~~"
    if run.font.superscript:
        text = f"<sup>{text}</sup>"
    if run.font.subscript:
        text = f"<sub>{text}</sub>"

    return text


def get_paragraph_images(paragraph, image_map: dict) -> list[str]:
    """Devuelve las referencias Markdown de imágenes dentro del párrafo."""
    images = []
    # Buscar blip (imágenes embebidas) dentro del XML del párrafo
    nsmap = {
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    }
    for blip in paragraph._element.findall(".//a:blip", nsmap):
        embed = blip.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
        )
        if embed and embed in image_map:
            img_path = image_map[embed]
            images.append(f"![imagen]({img_path})")
    return images


def paragraph_to_md(paragraph, image_map: dict) -> str:
    """Convierte un párrafo de python-docx a una línea Markdown."""
    style_name = (paragraph.style.name or "").lower()

    # Encabezados
    heading_match = re.match(r"heading\s*(\d+)", style_name)
    prefix = ""
    if heading_match:
        level = int(heading_match.group(1))
        prefix = "#" * level + " "

    # Texto de los runs
    text = "".join(run_to_md(r) for r in paragraph.runs)

    # Imágenes dentro del párrafo
    imgs = get_paragraph_images(paragraph, image_map)

    # Listas (detección básica por estilo)
    if "list bullet" in style_name or "list paragraph" in style_name:
        if paragraph.paragraph_format.left_indent:
            text = "  - " + text  # sub-item
        else:
            text = "- " + text
    elif "list number" in style_name:
        text = "1. " + text

    line = prefix + text
    if imgs:
        line = line + "\n" + "\n".join(imgs) if line.strip() else "\n".join(imgs)

    return line


# ── Tablas ───────────────────────────────────────────────────────────────────

def table_to_md(table, image_map: dict) -> str:
    """Convierte una tabla de python-docx a Markdown."""
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            # Contenido de cada celda (puede tener múltiples párrafos)
            cell_text = " ".join(
                paragraph_to_md(p, image_map).strip() for p in cell.paragraphs
            ).replace("|", "\\|")
            cells.append(cell_text)
        rows.append("| " + " | ".join(cells) + " |")

    if len(rows) >= 1:
        # Insertar línea separadora después del encabezado
        sep = "| " + " | ".join("---" for _ in table.rows[0].cells) + " |"
        rows.insert(1, sep)

    return "\n".join(rows)


# ── Iteración del cuerpo del documento (párrafos + tablas en orden) ──────────

def iter_block_items(doc: Document):
    """
    Itera los elementos del body en el orden en que aparecen,
    devolviendo párrafos y tablas intercalados.
    """
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn

    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


# ── Función principal de conversión ──────────────────────────────────────────

def convert_docx_to_md(
    docx_path: str,
    image_suffix: str | None = None,
    output_dir: Path | None = None,
) -> str:
    """Lee el .docx y devuelve la ruta del .md generado.

    Args:
        image_suffix: sufijo que se añade al nombre de cada imagen.
                      Si es None se genera automáticamente un UUID corto
                      para garantizar unicidad.
        output_dir:   directorio donde se escriben el .md y la carpeta img/.
                      Si es None se usa el mismo directorio del .docx.
    """
    docx_path = Path(docx_path).resolve()
    if not docx_path.exists():
        raise FileNotFoundError(f"No se encontró el archivo: {docx_path}")
    if docx_path.suffix.lower() != ".docx":
        raise ValueError("El archivo debe tener extensión .docx")

    if output_dir is None:
        output_dir = docx_path.parent
    else:
        output_dir = Path(output_dir).resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

    img_dir = output_dir / "img"
    md_path = output_dir / (docx_path.stem + ".md")

    doc = Document(str(docx_path))

    # Resolver sufijo de imágenes
    if image_suffix is None:
        suffix = uuid.uuid4().hex[:8]  # 8 chars hex únicos
    else:
        suffix = image_suffix  # puede ser "" para no añadir nada

    # 1. Extraer imágenes
    image_map = extract_images(doc, img_dir, suffix)
    print(f"  Imágenes extraídas: {len(image_map)}")

    # 2. Recorrer el documento en orden
    md_lines: list[str] = []
    for block in iter_block_items(doc):
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        if isinstance(block, Paragraph):
            line = paragraph_to_md(block, image_map)
            md_lines.append(line)
        elif isinstance(block, Table):
            md_lines.append("")  # línea en blanco antes de tabla
            md_lines.append(table_to_md(block, image_map))
            md_lines.append("")  # línea en blanco después de tabla

    # 3. Limpiar líneas en blanco excesivas
    md_text = "\n".join(md_lines)
    md_text = re.sub(r"\n{3,}", "\n\n", md_text).strip() + "\n"

    # 4. Escribir archivo .md
    md_path.write_text(md_text, encoding="utf-8")
    print(f"  Archivo generado: {md_path}")
    return str(md_path)


def convert_folder(folder_path: str, image_suffix: str | None = None) -> list[str]:
    """Convierte todos los .docx de un directorio a Markdown.

    Las imágenes de todos los documentos se guardan en una única carpeta
    img/ dentro del directorio indicado, y cada .md las referencia
    correctamente.

    Args:
        folder_path:   ruta del directorio que contiene los .docx.
        image_suffix:  sufijo para las imágenes. Si es None, cada documento
                       recibe un sufijo automático basado en su nombre de
                       archivo para evitar colisiones entre documentos.
    Returns:
        Lista de rutas de los .md generados.
    """
    folder = Path(folder_path).resolve()
    if not folder.is_dir():
        raise NotADirectoryError(f"No es un directorio válido: {folder}")

    docx_files = sorted(folder.glob("*.docx"))
    if not docx_files:
        print(f"No se encontraron archivos .docx en {folder}")
        return []

    print(f"Encontrados {len(docx_files)} archivo(s) .docx en {folder}\n")
    results: list[str] = []

    for docx_file in docx_files:
        print(f"── Procesando: {docx_file.name}")
        # Sufijo por documento: nombre del archivo sin extensión
        doc_suffix = image_suffix if image_suffix is not None else docx_file.stem
        try:
            md = convert_docx_to_md(
                str(docx_file),
                image_suffix=doc_suffix,
                output_dir=folder,
            )
            results.append(md)
        except Exception as e:
            print(f"  ✘ Error procesando {docx_file.name}: {e}")

    return results


# ── Punto de entrada ─────────────────────────────────────────────────────────

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="Convierte archivos .docx a Markdown."
    )
    parser.add_argument(
        "path",
        nargs="?",
        help="Ruta de un archivo .docx o de un directorio con varios .docx",
    )
    parser.add_argument(
        "--image-suffix",
        default=None,
        help=(
            "Sufijo para los nombres de imagen (ej: 'proyecto1'). "
            "En modo carpeta, si no se indica se usa el nombre de cada "
            "archivo como sufijo. Usa '' (vacío) para no añadir sufijo."
        ),
    )
    args = parser.parse_args()

    path = args.path or input(
        "Ruta del archivo .docx o carpeta: "
    ).strip().strip('"')

    target = Path(path).resolve()

    try:
        if target.is_dir():
            results = convert_folder(str(target), image_suffix=args.image_suffix)
            print(f"\n✔ {len(results)} archivo(s) convertido(s).")
        else:
            result = convert_docx_to_md(str(target), image_suffix=args.image_suffix)
            print(f"\n✔ Conversión completada: {result}")
    except Exception as e:
        print(f"\n✘ Error: {e}")
        sys.exit(1)
