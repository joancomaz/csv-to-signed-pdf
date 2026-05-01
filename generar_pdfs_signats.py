import argparse
import csv
import re
import sys
import unicodedata
from datetime import datetime
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import fields, signers
from pyhanko.stamp import TextStampStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas


COLUMNES_OBLIGATORIES = {"nom", "cognoms", "email"}
CERTIFICAT_PATH = Path("certificat.pfx")
CONTRASENYA_CERTIFICAT_PATH = Path("contrasenya_certificat.txt")


def normalitza_valor_excel(valor):
    if valor is None:
        return ""
    return str(valor).strip()


def normalitza_nom_fitxer(text):
    text = unicodedata.normalize("NFKD", text)
    text = text.encode("ascii", "ignore").decode("ascii")
    text = text.lower().strip()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_") or "persona"


def converteix_excel_a_csv(excel_path, csv_path):
    try:
        workbook = load_workbook(excel_path, read_only=True, data_only=True)
    except Exception as exc:
        raise ValueError(
            "No s'ha pogut llegir l'Excel. Comprova que el fitxer sigui un .xlsx valid."
        ) from exc

    sheet = workbook.active
    csv_path.parent.mkdir(parents=True, exist_ok=True)

    with csv_path.open("w", encoding="utf-8", newline="") as csv_file:
        writer = csv.writer(csv_file)
        files_escrites = 0

        for fila in sheet.iter_rows(values_only=True):
            valors = [normalitza_valor_excel(valor) for valor in fila]
            if not any(valors):
                continue
            writer.writerow(valors)
            files_escrites += 1

    workbook.close()

    if files_escrites == 0:
        raise ValueError("L'Excel esta buit.")

    print(f"Excel convertit a CSV: {csv_path}")
    return csv_path


def llegeix_persones(csv_path):
    with csv_path.open("r", encoding="utf-8-sig", newline="") as csv_file:
        reader = csv.DictReader(csv_file)
        if reader.fieldnames:
            reader.fieldnames = [field.strip().lower() for field in reader.fieldnames]

        columnes = set(reader.fieldnames or [])
        columnes_faltants = COLUMNES_OBLIGATORIES - columnes

        if columnes_faltants:
            faltants = ", ".join(sorted(columnes_faltants))
            raise ValueError(f"Falten columnes obligatories al CSV: {faltants}")

        persones = []
        for numero_linia, fila in enumerate(reader, start=2):
            persona = {clau: (valor or "").strip() for clau, valor in fila.items()}
            if not persona["nom"] or not persona["cognoms"] or not persona["email"]:
                raise ValueError(
                    "Hi ha camps obligatoris buits a la linia "
                    f"{numero_linia}: nom, cognoms i email son obligatoris."
                )
            persones.append(persona)

    return persones


def crea_pdf_personalitzat(persona):
    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    amplada, alcada = A4

    nom_complet = f"{persona['nom']} {persona['cognoms']}"

    pdf.setTitle(f"Document personalitzat - {nom_complet}")
    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(2.5 * cm, alcada - 3 * cm, "Document personalitzat")

    pdf.setFont("Helvetica", 11)
    pdf.drawString(2.5 * cm, alcada - 4.5 * cm, f"Nom: {persona['nom']}")
    pdf.drawString(2.5 * cm, alcada - 5.2 * cm, f"Cognoms: {persona['cognoms']}")
    pdf.drawString(2.5 * cm, alcada - 5.9 * cm, f"Email: {persona['email']}")
    pdf.drawString(
        2.5 * cm,
        alcada - 7.2 * cm,
        f"Data de generacio: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
    )

    pdf.setFont("Helvetica", 10)
    pdf.drawString(
        2.5 * cm,
        2.5 * cm,
        "Aquest document es genera automaticament i s'incrusta una signatura digital.",
    )

    pdf.line(2.5 * cm, 2.2 * cm, amplada - 2.5 * cm, 2.2 * cm)
    pdf.save()
    return buffer.getvalue()


def carrega_signador(certificat_path, contrasenya):
    passphrase = contrasenya.encode("utf-8") if contrasenya else None
    try:
        signador = signers.SimpleSigner.load_pkcs12(
            pfx_file=str(certificat_path),
            passphrase=passphrase,
        )
        if signador is None:
            raise ValueError("pyHanko no ha retornat cap signador.")
        return signador
    except Exception as exc:
        raise ValueError(
            "No s'ha pogut carregar el certificat .pfx. "
            "Comprova que el fitxer sigui correcte i que la contrasenya sigui valida."
        ) from exc


def carrega_dades_certificat():
    if not CERTIFICAT_PATH.is_file():
        raise FileNotFoundError(
            f"No s'ha trobat el certificat digital: {CERTIFICAT_PATH}. "
            "Ha d'estar a l'arrel del projecte amb el nom certificat.pfx."
        )

    if CERTIFICAT_PATH.suffix.lower() != ".pfx":
        raise ValueError("El certificat ha de tenir extensio .pfx.")

    if not CONTRASENYA_CERTIFICAT_PATH.is_file():
        raise FileNotFoundError(
            f"No s'ha trobat el fitxer de contrasenya: {CONTRASENYA_CERTIFICAT_PATH}. "
            "Crea'l a l'arrel del projecte i escriu-hi nomes la contrasenya del certificat."
        )

    contrasenya = CONTRASENYA_CERTIFICAT_PATH.read_text(encoding="utf-8-sig").strip()
    if not contrasenya:
        raise ValueError(
            f"El fitxer {CONTRASENYA_CERTIFICAT_PATH} esta buit. "
            "Escriu-hi la contrasenya del certificat."
        )

    return CERTIFICAT_PATH, contrasenya


def signa_pdf(pdf_bytes, sortida_path, signador, persona):
    input_pdf = BytesIO(pdf_bytes)
    writer = IncrementalPdfFileWriter(input_pdf)
    nom_camp = "SignaturaDigital"

    fields.append_signature_field(
        writer,
        sig_field_spec=fields.SigFieldSpec(
            sig_field_name=nom_camp,
            on_page=0,
            box=(
                int(2.5 * cm),
                int(0.9 * cm),
                int(18.5 * cm),
                int(2.1 * cm),
            ),
        ),
    )

    metadata = signers.PdfSignatureMetadata(
        field_name=nom_camp,
        reason=f"Document personalitzat per a {persona['nom']} {persona['cognoms']}",
        name=f"{persona['nom']} {persona['cognoms']}",
    )
    pdf_signer = signers.PdfSigner(
        metadata,
        signer=signador,
        stamp_style=TextStampStyle(stamp_text="Document signat digitalment"),
    )

    with sortida_path.open("wb") as output_file:
        pdf_signer.sign_pdf(
            writer,
            output=output_file,
            existing_fields_only=True,
        )


def genera_documents(csv_path, output_dir, certificat_path, contrasenya):
    persones = llegeix_persones(csv_path)
    output_dir.mkdir(parents=True, exist_ok=True)

    signador = carrega_signador(certificat_path, contrasenya)

    for persona in persones:
        nom = normalitza_nom_fitxer(persona["nom"])
        cognoms = normalitza_nom_fitxer(persona["cognoms"])
        sortida_path = output_dir / f"document_{nom}_{cognoms}_signat.pdf"
        pdf_bytes = crea_pdf_personalitzat(persona)
        signa_pdf(pdf_bytes, sortida_path, signador, persona)
        print(f"Creat: {sortida_path}")

    print(f"\nS'han generat {len(persones)} PDF signats a: {output_dir}")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Genera un PDF personalitzat i signat digitalment per cada registre d'un Excel."
    )
    parser.add_argument(
        "--excel",
        default="persones.xlsx",
        type=Path,
        help="Ruta de l'Excel d'entrada. Per defecte: persones.xlsx",
    )
    parser.add_argument(
        "--csv-sortida",
        default=Path("output") / "persones_convertit.csv",
        type=Path,
        help="Ruta del CSV generat a partir de l'Excel. Per defecte: output/persones_convertit.csv",
    )
    parser.add_argument(
        "--output",
        default="output",
        type=Path,
        help="Carpeta de sortida. Per defecte: output",
    )
    return parser.parse_args()


def main():
    args = parse_args()

    try:
        if not args.excel.is_file():
            raise FileNotFoundError(f"No s'ha trobat l'Excel: {args.excel}")
        if args.excel.suffix.lower() != ".xlsx":
            raise ValueError("L'Excel d'entrada ha de tenir extensio .xlsx.")

        csv_path = converteix_excel_a_csv(args.excel, args.csv_sortida)
        certificat_path, contrasenya = carrega_dades_certificat()
        genera_documents(csv_path, args.output, certificat_path, contrasenya)
    except (FileNotFoundError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
