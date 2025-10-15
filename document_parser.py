import zipfile
from lxml import etree
from docx import Document
from docx.oxml.ns import qn
import pandas as pd
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

def _nsmap_from(elem):
    # Ensure 'w' is present in the namespace map
    ns = dict(elem.nsmap) if elem is not None and hasattr(elem, "nsmap") and elem.nsmap else {}
    if "w" not in ns:
        ns["w"] = W_NS
    return ns

def load_footnotes_from_zip(docx_path):
    """
    Reads word/footnotes.xml from the .docx and returns {id:int -> text:str}.
    Works even when python-docx doesn't expose footnotes_part.
    """
    fn_map = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        # Some docs may not have footnotes at all
        if "word/footnotes.xml" not in zf.namelist():
            return fn_map

        xml_bytes = zf.read("word/footnotes.xml")
        root = etree.fromstring(xml_bytes)
        ns = _nsmap_from(root)

        # Iterate real footnotes (skip separators)
        for fn in root.findall(".//w:footnote", ns):
            fid = int(fn.get(qn("w:id")))
            ftype = fn.get(qn("w:type"))
            if ftype in ("separator", "continuationSeparator"):
                continue

            # Collect visible text from all runs; preserve basic breaks
            parts = []
            for node in fn.iter():
                tag = node.tag if isinstance(node.tag, str) else ""
                if tag.endswith("}t") and node.text:
                    parts.append(node.text)
                elif tag.endswith("}tab"):
                    parts.append("\t")
                elif tag.endswith(("}br", "}cr")):
                    parts.append("\n")

            text = " ".join(p.strip() for p in parts if p is not None and p.strip() != "")
            fn_map[fid] = text.strip()

    return fn_map

def extract_rows(docx_path):
    doc = Document(docx_path)
    # Try zip-level footnotes first (works even when footnotes_part is missing)
    footnote_map = load_footnotes_from_zip(docx_path)

    rows = []
    for para in doc.paragraphs:
        # Find all footnote references inside this paragraph
        p_el = para._p
        ns = _nsmap_from(p_el)
        refs = p_el.findall(".//w:footnoteReference", ns)
        if not refs:
            continue

        # Map docx runs -> underlying <w:r> to locate reference positions
        run_elements = [r._r for r in para.runs]

        last_pos = 0
        for ref in refs:
            # The footnoteReference lives inside a <w:r>. Get that run element.
            r_el = ref.getparent()
            # Occasionally there is nesting: ensure we bubble up to the nearest <w:r>
            # (rare, but safe)
            while r_el is not None and r_el.tag != f"{{{W_NS}}}r":
                r_el = r_el.getparent()
            if r_el is None:
                continue

            # Find index of this run in the runs list
            try:
                pos = next(i for i, el in enumerate(run_elements) if el is r_el)
            except StopIteration:
                continue

            # Text preceding this reference since the last capture
            prior_text = "".join(r.text for r in para.runs[last_pos:pos] if r.text).strip()

            # Resolve the footnote ID -> actual text
            fid_str = ref.get(qn("w:id"))
            try:
                fid = int(fid_str)
            except (TypeError, ValueError):
                fid = None

            footnote_text = footnote_map.get(fid, "") if fid is not None else ""

            if prior_text or footnote_text:
                rows.append({
                    "Sentence": prior_text,
                    "FootnoteNumber": fid,
                    "Footnote": footnote_text
                })

            # Continue after this run
            last_pos = pos + 1

    return rows

def docx_to_excel(docx_path, output_xlsx):
    rows = extract_rows(docx_path)
    df = pd.DataFrame(rows, columns=["Sentence", "FootnoteNumber", "Footnote"])
    df.to_excel(output_xlsx, index=False)
    print(f"Extracted {len(df)} rows → {output_xlsx}")

# --- Example usage ---
docx_to_excel("A_LETTER_TO_MY_DOG_1600 (2) (3).docx", "output.xlsx")