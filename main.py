import os
from pathlib import Path

import pandas as pd
from docx import Document


def replace_tags_in_docx(template_path: Path, output_path: Path, mapping: dict[str, str]) -> None:
    """
    Nahrazení textových tagů ve tvaru [Tag] tak, aby se co nejvíc
    zachovalo formátování – měníme jen celé runy, které jsou přesně tag.
    """
    doc = Document(template_path)

    def replace_in_paragraph(paragraph) -> None:
        for run in paragraph.runs:
            text = run.text
            # hledáme runy, které obsahují přesně jeden tag, např. "[Jméno Příjmení]"
            stripped = text.strip()
            if stripped.startswith("[") and stripped.endswith("]"):
                tag_name = stripped[1:-1]
                if tag_name in mapping:
                    value = mapping[tag_name] or ""
                    run.text = value

    # Odstavce
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)

    # Tabulky
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)


def main() -> None:
    base_dir = Path(__file__).parent
    csv_path = base_dir / "prihlaseni.csv"
    # POZOR: python-docx neumí pracovat s ODT, šablonu je potřeba uložit jako DOCX
    # se stejnými tagy jako v souboru DIGIBEZSTRESU_TEMPLATE.odt:
    # [Jméno Příjmení], [Datum narození], [Název], [Datum konání], [Počet hodin]
    template_path = base_dir / "DIGIBEZSTRESU_TEMPLATE.docx"
    out_dir = base_dir / "vystup_docx"

    # Zeptáme se v konzoli na počet hodin, který se má propsat do šablony
    pocet_hodin = input("Zadej počet hodin (např. '2 hodiny'): ").strip()

    # Načtení CSV (pandas ignoruje přebytečné sloupce automaticky,
    # použijeme jen ty, které chceme)
    df = pd.read_csv(csv_path)

    # PŘÍKLAD mapování: přizpůsob si názvy tagů podle docx šablony.
    # Např. v šabloně máš texty: [Jmeno], [Prijmeni], [Kurz], [Datum]
    for _, row in df.iterrows():
        # Sestav název souboru podle jména + příjmení nebo variabilního symbolu
        jmeno = str(row.get("Jméno", "")).strip()
        prijmeni = str(row.get("Příjmení", "")).strip()
        variabilni_symbol = str(row.get("VariabilniSymbol", "")).strip()

        if jmeno and prijmeni:
            filename_base = f"{prijmeni}_{jmeno}".replace(" ", "_")
        else:
            filename_base = variabilni_symbol or "osvedceni"

        output_docx = out_dir / f"{filename_base}.docx"

        # Mapování přesně podle tagů v šabloně DIGIBEZSTRESU_TEMPLATE:
        # [Jméno Příjmení], [Datum narození], [Název], [Datum konání], [Počet hodin]
        cele_jmeno = f"{jmeno} {prijmeni}".strip()

        tag_mapping: dict[str, str] = {
            "Jméno Příjmení": cele_jmeno,
            "Datum narození": str(row.get("Datum narození", "")).strip(),
            "Název": str(row.get("KurzNázev", "")).strip(),
            "Datum konání": str(row.get("DatumRealizace", "")).strip(),
            "Počet hodin": pocet_hodin,
        }

        replace_tags_in_docx(template_path, output_docx, tag_mapping)

        # Pokud chceš generovat i PDF, můžeš následně využít LibreOffice nebo balík docx2pdf.
        # Např. (nutné mít nainstalovaný libreoffice):
        #
        #   os.system(f'libreoffice --headless --convert-to pdf "{output_docx}" --outdir "{out_dir}"')
        #
        # Případně tento krok odkomentuj a otestuj v prostředí, kde máš LibreOffice.


if __name__ == "__main__":
    main()

