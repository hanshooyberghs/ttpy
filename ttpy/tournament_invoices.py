"""Word- en PDF-facturen voor club- en individuele tornooiafrekeningen.

Dit onderdeel leest geen ledenexport, maakt geen netwerkverbinding en verstuurt
geen mails. Alle bedragen worden gecontroleerd voordat facturen worden geschreven.
"""
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path, PureWindowsPath
import os
import re
import shutil
import subprocess
import tempfile

from pypdf import PdfReader

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

NAVY = "203D56"
LIGHT = "EDF2F5"
GRAY = "5B6570"
CENT = Decimal("0.01")


def amount(value):
    """Normaliseer geldbedragen, inclusief ontbrekende supplementen en floatruis."""
    if pd.isna(value):
        return Decimal("0.00")
    try:
        number = Decimal(str(value).replace(",", "."))
        rounded = number.quantize(CENT)
    except InvalidOperation as exc:
        raise ValueError(f"Ongeldig geldbedrag: {value!r}") from exc
    if not number.is_finite() or abs(number - rounded) > Decimal("0.0000001"):
        raise ValueError(f"Bedrag heeft meer dan twee decimalen: {value!r}")
    return rounded


def money(value):
    return f"{amount(value):.2f}".replace(".", ",") + " EUR"


def player_name(row):
    return f"{row['Voornaam']} {row['Naam']}"


def normalise_balances(data, supplement="Supplement", reason="Reden Supplement"):
    """Aanvaard zowel de routine-output als het eerder opgeslagen Excel-overzicht."""
    data = data.copy()
    if "Totaal" not in data and "Totaal (euro)" in data:
        data = data.rename(columns={"Totaal (euro)": "Totaal"})
    required = {"Lidnummer", "Naam", "Voornaam", "Club", "Totaal",
                "Inschrijvingsgeld", "Tornooi"}
    missing = required - set(data.columns)
    if missing:
        raise ValueError("Ontbrekende afrekenkolommen: " + ", ".join(sorted(missing)))
    if supplement not in data:
        data[supplement] = 0
    if reason not in data:
        data[reason] = ""
    if data.empty:
        return data
    ids = pd.to_numeric(data["Lidnummer"], errors="raise")
    if ids.isna().any() or (ids <= 0).any() or (ids % 1 != 0).any():
        raise ValueError("Elke speler moet een geldig lidnummer hebben.")
    data["Lidnummer"] = ids.astype("int64")
    if data["Lidnummer"].duplicated().any():
        raise ValueError("Dubbele lidnummers in de afrekening; eerst samenvoegen.")
    for column in ["Naam", "Voornaam", "Club"]:
        data[column] = data[column].fillna("").astype(str).str.strip()
    if (data["Naam"] == "").any() or (data["Voornaam"] == "").any():
        raise ValueError("Naam en voornaam mogen niet ontbreken.")
    for column in ["Totaal", "Inschrijvingsgeld"]:
        if data[column].isna().any():
            raise ValueError(f"{column} mag niet ontbreken.")
    return data.reset_index(drop=True)


def participation_details(row, supplement="Supplement"):
    """Lees de bestaande 'Tornooi (EUR bedrag),...' zonder bedragen te verliezen."""
    raw = row["Tornooi"]
    text = "" if pd.isna(raw) else str(raw).strip()
    entries = []
    if text and text != "Geen":
        pattern = r"\s*(.*?)\s*\(EUR\s+(-?\d+(?:[.,]\d+)?)\)\s*(?:,|$)"
        matches = list(re.finditer(pattern, text))
        if not matches or "".join(match.group(0) for match in matches) != text:
            raise ValueError(f"Onleesbare tornooidetails voor lid {row['Lidnummer']}: {text}")
        entries = [(match.group(1).strip(), amount(match.group(2))) for match in matches]
        if any(not title for title, _ in entries):
            raise ValueError("Tornooinaam ontbreekt.")
    fees = amount(row["Inschrijvingsgeld"])
    if sum((value for _, value in entries), Decimal(0)) != fees:
        raise ValueError(f"Tornooidetails tellen niet op voor lid {row['Lidnummer']}.")
    if fees + amount(row[supplement]) != amount(row["Totaal"]):
        raise ValueError(f"Totaal klopt niet voor lid {row['Lidnummer']}.")
    return entries


@dataclass
class Invoice:
    kind: str
    key: str
    number: str
    rows: pd.DataFrame
    path: Path

    @property
    def pdf_path(self):
        return self.path.with_suffix(".pdf")

    @property
    def total(self):
        return sum((amount(value) for value in self.rows["Totaal"]), Decimal(0))


def invoice_plan(data, clubs_direct, folder, start=0, prefix="A-2023/",
                 supplement="Supplement", reason="Reden Supplement"):
    """Nummer eerst aanwezige clubs in configuratievolgorde, daarna spelers op naam."""
    if isinstance(start, bool) or not isinstance(start, int) or start < 0:
        raise ValueError("startnummer_factuur moet een niet-negatief geheel getal zijn.")
    if len(clubs_direct) != len(set(clubs_direct)):
        raise ValueError("clubs_direct bevat dubbele clubcodes.")
    data = normalise_balances(data, supplement, reason)
    for _, row in data.iterrows():
        participation_details(row, supplement)
    plans = []
    for club in clubs_direct:
        rows = data[data["Club"] == club].sort_values(
            ["Naam", "Voornaam", "Lidnummer"], kind="stable")
        if rows.empty:
            continue
        if not re.fullmatch(r"[A-Za-z0-9_-]+", club):
            raise ValueError(f"Ongeldige clubcode: {club!r}")
        serial = start + len(plans)
        plans.append(Invoice("club", club, prefix + str(serial).zfill(3), rows,
                             Path(folder).resolve() / f"{club}_{serial}.docx"))
    individuals = data[~data["Club"].isin(clubs_direct)].sort_values(
        ["Naam", "Voornaam", "Lidnummer"], kind="stable")
    for index, row in individuals.iterrows():
        serial = start + len(plans)
        member = str(int(row["Lidnummer"]))
        plans.append(Invoice("speler", member, prefix + str(serial).zfill(3),
                             individuals.loc[[index]],
                             Path(folder).resolve() / f"Lid_{member}_{serial}.docx"))
    return plans


def _shade(cell, fill):
    element = OxmlElement("w:shd")
    element.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(element)


def _paragraph(doc, text="", bold=False, size=10, color=None, before=0, after=5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return p


def _heading(doc, text):
    p = _paragraph(doc, text, True, 12, NAVY, 9, 6)
    p.paragraph_format.keep_with_next = True


def _cell(cell, text, bold=False, right=False, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if right else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(9.5)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def _table(doc, headers, widths, numeric):
    table = doc.add_table(rows=1, cols=len(headers))
    table.autofit = False
    # Fit the current template's writing area, including a different paper size.
    section = doc.sections[-1]
    available = section.page_width - section.left_margin - section.right_margin
    for column, weight in zip(table.columns, widths):
        column.width = int(available * weight / sum(widths))
    for j, label in enumerate(headers):
        table.rows[0].cells[j].width = int(available * widths[j] / sum(widths))
        _cell(table.rows[0].cells[j], label, True, j in numeric, "FFFFFF")
        _shade(table.rows[0].cells[j], NAVY)
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    return table


def _row(table, values, numeric=(), bold=False, fill=None, keep_next=False):
    row = table.add_row()
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for j, value in enumerate(values):
        _cell(row.cells[j], value, bold, j in numeric)
        row.cells[j].paragraphs[0].paragraph_format.keep_with_next = keep_next
        if fill:
            _shade(row.cells[j], fill)
    return row


def _document(template, example):
    doc = Document(template)
    body = doc.element.body
    elements = list(body)
    # A user-editable marker separates the retained letterhead from generated content.
    marker = None
    for i, el in enumerate(elements):
        text = "".join(node.text or "" for node in el.iter(qn("w:t"))).strip()
        if text == "FACTUURINHOUD":
            marker = i
            break
    if marker is None:
        # Backwards compatibility with the current LegeFactuur.docx.
        marker = next((i for i, el in enumerate(elements)
                       if "".join(node.text or "" for node in el.iter(qn("w:t"))).strip().startswith("Bank")), None)
        if marker is None:
            raise ValueError("Zet FACTUURINHOUD op een aparte regel na de hoofding in het Word-sjabloon.")
        while marker and not "".join(node.text or "" for node in elements[marker-1].iter(qn("w:t"))).strip():
            marker -= 1
    for element in elements[marker:]:
        if element.tag != qn("w:sectPr"):
            body.remove(element)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.paragraph_format.line_spacing = 1.05
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for p in doc.paragraphs:
        p.paragraph_format.space_after = Pt(1)
    p = doc.sections[0].footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run(("VOORBEELD  |  " if example else "") + "Pagina ")
    run.font.size = Pt(8)
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    p._p.append(field)
    doc.core_properties.author = "Provinciaal Comité Antwerpen"
    return doc


def _date(value):
    if not value:
        return ""
    for pattern in ("%Y/%m/%d", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(str(value), pattern).strftime("%d/%m/%Y")
        except ValueError:
            pass
    raise ValueError(f"Ongeldige factuurdatum: {value!r}")


def render_invoice(invoice, template, items, *, example=False,
                   supplement="Supplement", reason="Reden Supplement"):
    doc = _document(template, example)
    is_club = invoice.kind == "club"
    first = invoice.rows.iloc[0]
    recipient = "club " + invoice.key if is_club else player_name(first)
    issued, due = _date(items.get("UITZENDDATUM")), _date(items.get("VERVALDATUM"))
    period = items.get("PERIODE", "")
    _paragraph(doc, "FACTUUR • TORNOOIAFREKENING", True, 18, NAVY, 38, 3)
    if example:
        _paragraph(doc, "VOORBEELD — historische gegevens; geen nieuw betaalverzoek", True, 9, GRAY, after=10)
    _paragraph(doc, "Ter attentie van " + recipient, True, 11, after=8)
    meta = doc.add_table(rows=3, cols=2)
    labels = [
        (("Voorbeeldnummer: " if example else "Factuurnummer: ") + invoice.number,
         "Periode: " + period),
        ("Factuurdatum: " + issued, "Vervaldatum: " + due),
        ("Type: " + ("clubafrekening" if is_club else "individuele afrekening"),
         "Te betalen: " + money(invoice.total)),
    ]
    for row, values in zip(meta.rows, labels):
        for cell, label in zip(row.cells, values):
            _cell(cell, label)
            _shade(cell, LIGHT)
    _paragraph(doc, "Afrekening van de inschrijvingsgelden en eventuele extra kosten voor de onderstaande deelnames.", before=9, after=7)
    if is_club:
        _heading(doc, "Overzicht per speler")
        table = _table(doc, ["Lidnr.", "Speler", "Inschrijving", "Extra kosten", "Totaal"],
                       [1.8, 5.2, 3, 3, 3], (2, 3, 4))
        for _, row in invoice.rows.iterrows():
            _row(table, [int(row["Lidnummer"]), player_name(row), money(row["Inschrijvingsgeld"]),
                         money(row[supplement]), money(row["Totaal"])], (2, 3, 4))
        fees = sum((amount(v) for v in invoice.rows["Inschrijvingsgeld"]), Decimal(0))
        extras = sum((amount(v) for v in invoice.rows[supplement]), Decimal(0))
        _row(table, ["", "TOTAAL CLUB", money(fees), money(extras), money(invoice.total)],
             (2, 3, 4), True, LIGHT)
        _paragraph(doc, "De volledige uitsplitsing per speler en tornooi staat op de volgende pagina.", size=9, color=GRAY, before=6)
    else:
        _paragraph(doc, f"Lidnummer: {invoice.key}  •  Club: {first['Club']}", after=4)
        _heading(doc, "Deelnames en kosten")
        table = _table(doc, ["Tornooi of extra kosten", "Bedrag"], [13.5, 2.5], (1,))
        for title, value in participation_details(first, supplement):
            _row(table, [title, money(value)], (1,))
        if amount(first[supplement]):
            _row(table, [_extra_reason(first, reason), money(first[supplement])], (1,))
        _row(table, ["TOTAAL TE BETALEN", money(invoice.total)], (1,), True, LIGHT)
    _heading(doc, "Betalingsgegevens")
    _paragraph(doc, f"Bedrag: {money(invoice.total)}  •  Vervaldatum: {due}", True, color=NAVY)
    reference = invoice.key if is_club else f"{player_name(first)} / {invoice.key}"
    beneficiary = items.get("BEGUNSTIGDE", "Provinciaal Comité Antwerpen")
    iban = items.get("IBAN", "BE71 0017 0026 1769")
    bic = items.get("BIC", "GEBABEBB")
    _paragraph(doc, f"Begunstigde: {beneficiary}\nIBAN: {iban}  •  BIC: {bic}\nMededeling: {reference} — {invoice.number}", after=6)
    if example:
        _paragraph(doc, "Deze voorbeeldfactuur gebruikt de oorspronkelijke vervaldatum en vraagt geen nieuwe betaling.", size=9, color=GRAY, after=7)
    payments = items.get("CONTACT_BETALINGEN", "penningmeester@tafeltennisantwerpen.be")
    entries = items.get("CONTACT_DEELNAMES", "secretariaat@tafeltennisantwerpen.be")
    _paragraph(doc, f"Vragen over betalingen: {payments}\nVragen over deelnames of kosten: {entries}", size=9)
    _paragraph(doc, items.get("ONDERTEKENING", "Vriendelijke groeten,\nPenningmeester PCA\nPeter De Heel"), after=0)
    if is_club:
        doc.add_page_break()
        _paragraph(doc, "FACTUURDETAILS • CLUB " + invoice.key, True, 16, NAVY, after=3)
        _paragraph(doc, invoice.number + ("  •  " + period if period else "") +
                   ("  •  VOORBEELD" if example else ""), size=9, color=GRAY, after=10)
        _heading(doc, "Alle deelnames en kosten")
        table = _table(doc, ["Speler / lidnummer", "Tornooi of extra kosten", "Bedrag"],
                       [4.1, 9.4, 2.5], (2,))
        for _, row in invoice.rows.iterrows():
            rows = participation_details(row, supplement)
            if amount(row[supplement]):
                rows.append((_extra_reason(row, reason), amount(row[supplement])))
            for index, (title, value) in enumerate(rows):
                label = f"{player_name(row)}\n{int(row['Lidnummer'])}" if index == 0 else ""
                _row(table, [label, title, money(value)], (2,), keep_next=True)
            _row(table, ["", "Totaal " + player_name(row), money(row["Totaal"])],
                 (2,), True, LIGHT)
        _row(table, ["", "TOTAAL CLUB", money(invoice.total)], (2,), True, LIGHT)
    doc.core_properties.title = f"Tornooiafrekening {recipient} – {invoice.number}"
    doc.core_properties.subject = "Voorbeeld; niet uitgegeven" if example else "Tornooiafrekening"
    return doc


def _extra_reason(row, reason):
    value = row[reason]
    return "Extra kosten" if pd.isna(value) or not str(value).strip() else str(value)


def generate_invoices(data, clubs_direct, items, template, folder, start=0,
                      prefix="A-2023/", supplement="Supplement",
                      reason="Reden Supplement", *, example=False, selection=None):
    """Genereer facturen; selecties veranderen nooit de volledige nummerplanning."""
    if selection is not None and not example:
        raise ValueError("Een ontvangersselectie is alleen toegestaan in voorbeeldmodus.")
    plans = invoice_plan(data, clubs_direct, folder, start, prefix, supplement, reason)
    if selection is not None:
        available = {f"{p.kind}:{p.key}" for p in plans}
        missing = set(selection) - available
        if missing:
            raise ValueError("Onbekende voorbeeldontvangers: " + ", ".join(sorted(missing)))
        plans = [p for p in plans if f"{p.kind}:{p.key}" in selection]
    # Check template and dates as well before writing any document.
    _document(template, example)
    _date(items.get("UITZENDDATUM"))
    _date(items.get("VERVALDATUM"))
    for invoice in plans:
        doc = render_invoice(invoice, template, items, example=example,
                             supplement=supplement, reason=reason)
        invoice.path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(invoice.path)
    convert_invoices_to_pdf([invoice.path for invoice in plans])
    return plans

def _libreoffice():
    candidates = [shutil.which("libreoffice"), shutil.which("soffice")]
    if os.name == "nt":
        for base in [os.environ.get("ProgramFiles", "C:/Program Files"),
                     os.environ.get("ProgramFiles(x86)", "C:/Program Files (x86)")]:
            candidates.extend(str(Path(base) / "LibreOffice/program" / name)
                              for name in ["soffice.com", "soffice.exe"])
    else:
        candidates.extend("/mnt/c/Program Files/LibreOffice/program/" + name
                          for name in ["soffice.com", "soffice.exe"])
    executable = next((str(path) for path in candidates if path and Path(path).is_file()), None)
    if not executable:
        raise RuntimeError("Geen LibreOffice gevonden. Installeer LibreOffice om PDF-facturen te maken.")
    return executable


def convert_invoices_to_pdf(paths):
    """Converteer met een eigen LibreOffice-profiel; publiceer pas na PDF-controle."""
    paths = [Path(path).resolve() for path in paths]
    if not paths:
        return
    folder = paths[0].parent
    if any(path.parent != folder for path in paths):
        raise ValueError("Facturen voor PDF-conversie moeten in dezelfde map staan.")
    executable = _libreoffice()
    windows_from_wsl = executable.startswith("/mnt/") and executable.lower().endswith((".exe", ".com"))

    def office_path(path):
        path = Path(path).resolve()
        if windows_from_wsl:
            match = re.fullmatch(r"/mnt/([a-z])/(.*)", str(path))
            if not match:
                raise ValueError(f"Windows LibreOffice kan dit pad niet openen: {path}")
            return str(PureWindowsPath(match[1].upper() + ":/" + match[2]))
        return str(path)

    with tempfile.TemporaryDirectory(prefix=".factuur-pdf-", dir=folder) as directory:
        temporary = Path(directory)
        profile = temporary / "profiel"
        profile_uri = (PureWindowsPath(office_path(profile)).as_uri()
                       if windows_from_wsl or os.name == "nt" else profile.as_uri())
        # Short batches also work with Windows command-line length limits.
        for start in range(0, len(paths), 20):
            batch = paths[start:start + 20]
            command = [executable, "-env:UserInstallation=" + profile_uri,
                       "--headless", "--convert-to", "pdf", "--outdir",
                       office_path(temporary)] + [office_path(path) for path in batch]
            print(f"PDF-facturen maken: {start + 1}–{start + len(batch)} van {len(paths)}.", flush=True)
            try:
                result = subprocess.run(command, capture_output=True, text=True,
                                        errors="replace", timeout=180, check=False)
            except (OSError, subprocess.TimeoutExpired) as exc:
                raise RuntimeError("PDF-conversie mislukt; er zijn geen mails verstuurd.") from exc
            if result.returncode:
                detail = (result.stderr or result.stdout or "").strip()[-1000:]
                raise RuntimeError("PDF-conversie mislukt; er zijn geen mails verstuurd. " + detail)
        # A previous PDF in the destination must never conceal a failed conversion.
        for source in paths:
            pdf = temporary / (source.stem + ".pdf")
            if not pdf.is_file():
                raise RuntimeError(f"PDF ontbreekt na conversie: {source.name}. Er zijn geen mails verstuurd.")
            with pdf.open("rb") as handle:
                if not len(PdfReader(handle).pages):
                    raise ValueError(f"PDF zonder pagina's: {pdf.name}")
        for source in paths:
            (temporary / (source.stem + ".pdf")).replace(source.with_suffix(".pdf"))
