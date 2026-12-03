"""Give the Riello Word template the specification layout used by Stulz."""

from copy import deepcopy
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
STULZ = ROOT / "templates" / "Stulz" / "Offer_Company_22-05-26_TAGGED_stulz.docx"
RIELLO = ROOT / "templates" / "riello" / "Offer_Company_17-08-26_TAGGED_UPS.docx"


def main() -> None:
    source = Document(STULZ)
    target = Document(RIELLO)
    if not any("{{options_title}}" in paragraph.text for paragraph in target.paragraphs):
        title = next(
            paragraph for paragraph in source.paragraphs
            if paragraph.text.strip() == "СПЕЦИФИКАЦИЯ"
        )
        source_elements = list(source.element.body)
        first = source_elements.index(title._p) - 1  # page break before heading
        for element in source_elements[first:-1]:  # omit section properties
            target.element.body.insert(len(target.element.body) - 1, deepcopy(element))

    for paragraph in list(target.paragraphs):
        if "фреон, клиновые ремни" in paragraph.text.lower():
            paragraph._p.getparent().remove(paragraph._p)

    temporary = RIELLO.with_suffix(".tmp.docx")
    target.save(temporary)
    temporary.replace(RIELLO)
    print(RIELLO)


if __name__ == "__main__":
    main()
