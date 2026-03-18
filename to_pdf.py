from pathlib import Path
import subprocess


def convert_docx_folder_to_pdf(source_dir: Path, output_dir: Path | None = None) -> None:
    """
    Převede všechny .docx soubory ve složce na PDF pomocí LibreOffice (headless).
    Vyžaduje nainstalovaný balík 'libreoffice'.
    """
    source_dir = source_dir.resolve()
    if output_dir is None:
        output_dir = source_dir
    else:
        output_dir = output_dir.resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

    docx_files = list(source_dir.glob("*.docx"))
    if not docx_files:
        print(f"Ve složce {source_dir} nejsou žádné .docx soubory.")
        return

    for docx_file in docx_files:
        print(f"Převádím: {docx_file.name}")
        # LibreOffice umí převádět dokumenty na PDF v headless režimu
        subprocess.run(
            [
                "libreoffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_dir),
                str(docx_file),
            ],
            check=False,
        )

    print("Hotovo.")


def main() -> None:
    base_dir = Path(__file__).parent
    source_dir = base_dir / "vystup_docx"
    # PDF se uloží do stejné složky; pokud chceš jinam, změň/cestu odkomentuj:
    # output_dir = base_dir / "vystup_pdf"
    output_dir = source_dir

    convert_docx_folder_to_pdf(source_dir, output_dir)


if __name__ == "__main__":
    main()

