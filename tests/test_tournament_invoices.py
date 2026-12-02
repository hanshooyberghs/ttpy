import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from decimal import Decimal
from types import SimpleNamespace
from pypdf import PdfWriter

import pandas as pd
from docx import Document
from docx.oxml.ns import qn

from ttpy import afrekening_tornooien as cli
from ttpy.tournament_invoices import (
    convert_invoices_to_pdf, generate_invoices, invoice_plan, normalise_balances, participation_details,
)
from ttpy.tournamentroutines import TournamentsSaveAndMail, SendTournamentInvoices


def balances():
    # Deliberately shuffled, with names containing commas and decimal prices.
    return pd.DataFrame([
        {"Lidnummer": 30, "Naam": "Zulu", "Voornaam": "Zoë", "Club": "A999",
         "Inschrijvingsgeld": 8, "Supplement": None, "Totaal": 8,
         "Tornooi": "Jeugd (EUR 8)", "Reden Supplement": None},
        {"Lidnummer": 11, "Naam": "Boon", "Voornaam": "Ben", "Club": "A002",
         "Inschrijvingsgeld": 13.5, "Supplement": 15, "Totaal": 28.5,
         "Tornooi": "PK, Jeugd (EUR 8),PK Dubbel (EUR 5.5)",
         "Reden Supplement": "Boete afwezigheid"},
        {"Lidnummer": 20, "Naam": "Aerts", "Voornaam": "Anne", "Club": "A999",
         "Inschrijvingsgeld": 0, "Supplement": 20, "Totaal": 20,
         "Tornooi": "Geen", "Reden Supplement": "Niet arbitreren"},
        {"Lidnummer": 10, "Naam": "Aerts", "Voornaam": "Ada", "Club": "A002",
         "Inschrijvingsgeld": 8, "Supplement": 0, "Totaal": 8,
         "Tornooi": "Jeugd (EUR 8)", "Reden Supplement": ""},
        {"Lidnummer": 12, "Naam": "Claes", "Voornaam": "Cas", "Club": "A001",
         "Inschrijvingsgeld": 5, "Supplement": -2, "Totaal": 3,
         "Tornooi": "Dubbel (EUR 5)", "Reden Supplement": "Correctie"},
    ])


def document_text(doc):
    return "\n".join([p.text for p in doc.paragraphs] +
                     [cell.text for table in doc.tables for row in table.rows for cell in row.cells])


class InvoiceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.template = self.root / "template.docx"
        doc = Document()
        doc.add_paragraph("Onze hoofding")
        doc.add_paragraph("FACTUURINHOUD")
        doc.add_paragraph("Oude inhoud verwijderen")
        doc.sections[0].footer.paragraphs[0].text = "Sponsor"
        doc.save(self.template)
        self.items = {"UITZENDDATUM": "2026/04/05", "VERVALDATUM": "2026/04/25",
                      "PERIODE": "2025–2026 • voorjaar"}
        self.pdf_converter = self.enterContext(patch(
            "ttpy.tournament_invoices.convert_invoices_to_pdf", side_effect=self.fake_pdf))

    @staticmethod
    def fake_pdf(paths):
        for path in paths:
            writer = PdfWriter()
            writer.add_blank_page(width=595, height=842)
            with Path(path).with_suffix(".pdf").open("wb") as handle:
                writer.write(handle)


    def generate(self, data=None, **options):
        return generate_invoices(
            balances() if data is None else data, ["A002", "A000", "A001"],
            self.items, self.template, self.root / "uit",
            start=2, prefix="A-2026/", **options)

    def test_numbering_clubs_first_and_selection_keeps_full_numbers(self):
        full = invoice_plan(balances(), ["A002", "A000", "A001"], self.root, 2, "A-2026/")
        self.assertEqual([(i.kind, i.key, i.number) for i in full], [
            ("club", "A002", "A-2026/002"), ("club", "A001", "A-2026/003"),
            ("speler", "20", "A-2026/004"), ("speler", "30", "A-2026/005")])
        selected = self.generate(example=True, selection={"club:A002", "speler:30"})
        self.assertEqual([i.number for i in selected], ["A-2026/002", "A-2026/005"])
        self.assertEqual(len(list((self.root / "uit").glob("*.docx"))), 2)

    def test_all_details_totals_and_letterhead_are_preserved(self):
        plans = self.generate()
        club = Document(plans[0].path)
        text = document_text(club)
        for value in ["Onze hoofding", "PK, Jeugd", "PK Dubbel", "Boete afwezigheid",
                      "Totaal Ben Boon", "28,50 EUR", "36,50 EUR", "05/04/2026"]:
            self.assertIn(value, text)
        self.assertNotIn("Oude inhoud", text)
        self.assertNotIn("FACTUURINHOUD", text)
        self.assertNotIn("VOORBEELD", text)
        self.assertEqual(len(club.tables), 3)
        self.assertIn("Sponsor", "\n".join(p.text for p in club.sections[0].footer.paragraphs))
        self.assertTrue(club.tables[-1].rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
        self.assertIn("Niet arbitreren", document_text(Document(plans[2].path)))
        self.assertIn("20,00 EUR", document_text(Document(plans[2].path)))
        self.assertIn("-2,00 EUR", document_text(Document(plans[1].path)))

    def test_invalid_details_or_totals_fail_before_any_invoice_is_written(self):
        for column, value in [("Tornooi", "Onleesbare prijs"), ("Totaal", 999),
                              ("Inschrijvingsgeld", 999)]:
            data = balances()
            data.loc[1, column] = value
            with self.subTest(column=column), self.assertRaises(ValueError):
                self.generate(data)
            self.assertFalse((self.root / "uit").exists())
        with self.assertRaisesRegex(ValueError, "Dubbele lidnummers"):
            self.generate(pd.concat([balances(), balances().iloc[[0]]]))

    def test_saved_excel_column_and_nonunique_dataframe_index(self):
        data = balances().rename(columns={"Totaal": "Totaal (euro)"})
        data.index = [0] * len(data)
        plans = self.generate(data)
        self.assertEqual([len(i.rows) for i in plans], [2, 1, 1, 1])
        self.assertEqual(plans[0].total, Decimal("36.50"))

    def test_unknown_selection_and_nonexample_selection_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "Onbekende voorbeeldontvangers"):
            self.generate(example=True, selection={"club:A888"})
        with self.assertRaisesRegex(ValueError, "alleen"):
            self.generate(selection={"club:A002"})
        self.assertFalse((self.root / "uit").exists())

    def test_no_mail_also_skips_all_address_lookup_and_exports_no_recipient_excel(self):
        with patch("ttpy.mailroutines.GetMailClubs", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.GetMailinglijst_Lidnummer", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            overview = TournamentsSaveAndMail(
                balances(), ["A002", "A001"], self.items,
                str(self.root / "clubs.xlsx"), str(self.root / "spelers.xlsx"),
                self.template, [], 2, "A-2026/", send_mails=False)
        self.assertEqual(len(overview), 4)
        self.assertEqual(set(p.name for p in self.root.glob("*.xlsx")),
                         {"clubs.xlsx", "spelers.xlsx", "Facturenoverzicht.xlsx"})
        self.assertEqual(pd.read_excel(self.root / "spelers.xlsx").Factuurnummer.tolist(),
                         ["A-2026/004", "A-2026/005"])

    def test_example_forbids_sending_even_for_direct_python_call(self):
        with patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            with self.assertRaisesRegex(ValueError, "nooit"):
                TournamentsSaveAndMail(
                    balances(), [], self.items, str(self.root / "c.xlsx"),
                    str(self.root / "i.xlsx"), self.template, [],
                    send_mails=True, voorbeeld=True)

    def test_mail_attachments_are_only_complete_pdf_documents(self):
        def individual_addresses(data, **kwargs):
            return data.assign(Email="test@example.invalid")
        club_addresses = pd.DataFrame({"Email": ["test@example.invalid"]},
                                      index=["A002"])
        with patch("ttpy.mailroutines.GetMailinglijst_Lidnummer", side_effect=individual_addresses), \
             patch("ttpy.mailroutines.GetMailClubs", return_value=("", club_addresses)), \
             patch("ttpy.mailroutines.send_emails") as send:
            TournamentsSaveAndMail(
                balances().query("Club != 'A001'"), ["A002"], self.items,
                str(self.root / "c.xlsx"), str(self.root / "i.xlsx"),
                self.template, [], send_mails=True)
        self.assertEqual(send.call_count, 2)
        for call in send.call_args_list:
            self.assertTrue(call.args[0]["attachment"].str.endswith(".pdf").all())
            self.assertTrue(call.kwargs["test_mode"])

    def test_cli_local_input_does_not_download_or_add_fines_and_disables_mail(self):
        source = self.root / "saldo.xlsx"
        balances().rename(columns={"Totaal": "Totaal (euro)"}).to_excel(source, sheet_name="Saldo", index=False)
        config = self.root / "config.toml"
        config.write_text(
            'send_mails = true\nseason = 26\nclubs_direct = ["A002", "A001"]\n'
            'tornooien = []\nformaat_factuur = "A-2026/"\nstartnummer_factuur = 2\n'
            f'lege_factuur = "{self.template.as_posix()}"\n'
            f'folder_out = "{(self.root / "uit").as_posix()}"\n', encoding="utf-8")
        with patch.object(cli, "GetTournamentEntries", side_effect=AssertionError("Geen download")), \
             patch.object(cli, "AddFines", side_effect=AssertionError("Niet opnieuw boetes toevoegen")), \
             patch("ttpy.mailroutines.GetMailClubs", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.GetMailinglijst_Lidnummer", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            for flags in [["--no-mail"], ["--voorbeeld", "--club", "A002", "--lidnummer", "30"]]:
                result = cli.main(["--cfg", str(config), "--input", str(source), *flags])
                self.assertIn("A-2026/005", result.Factuurnummer.tolist())
        self.assertIn("VOORBEELD", document_text(Document(self.root / "uit/Lid_30_5.docx")))


    def test_single_kind_and_empty_afrekening_need_no_address_lookup(self):
        for data in [balances().query("Club == 'A999'"), balances().iloc[:0]]:
            with patch("ttpy.mailroutines.GetMailClubs", side_effect=AssertionError("Geen lookup")), \
                 patch("ttpy.mailroutines.GetMailinglijst_Lidnummer", side_effect=AssertionError("Geen lookup")), \
                 patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
                overview = TournamentsSaveAndMail(
                    data, ["A002"], self.items, str(self.root / "c.xlsx"),
                    str(self.root / "i.xlsx"), self.template, [])
            self.assertEqual(len(overview), len(data))

    def test_cli_protects_all_internal_output_files_as_input(self):
        config = self.root / "config.toml"
        config.write_text(f'folder_out = "{self.root.as_posix()}"\n', encoding="utf-8")
        for filename in ["Afrekening_Tornooien_Totaal.xlsx",
                         "Afrekening_Tornooien_Clubs.xlsx",
                         "Afrekening_Tornooien_Individueel.xlsx", "Facturenoverzicht.xlsx"]:
            with self.subTest(filename=filename), patch("sys.stderr"):
                with self.assertRaises(SystemExit) as exc:
                    cli.main(["--cfg", str(config), "--input", str(self.root / filename)])
                self.assertEqual(exc.exception.code, 2)

    def test_existing_download_path_and_console_return_value(self):
        config = self.root / "config.toml"
        config.write_text(
            'send_mails = true\nseason = 26\nclubs_direct = ["A002", "A001"]\n'
            'tornooien = ["Jeugd"]\nformaat_factuur = "A-2026/"\nstartnummer_factuur = 2\n'
            'file_boetes = "boetes.xlsx"\n'
            f'lege_factuur = "{self.template.as_posix()}"\n'
            f'folder_out = "{(self.root / "uit").as_posix()}"\n', encoding="utf-8")
        with patch.object(cli, "GetTournamentEntries", return_value=(balances(), pd.DataFrame())) as download, \
             patch.object(cli, "AddFines", return_value=balances()) as fines, \
             patch.object(cli, "PrintTotals") as totals, \
             patch("ttpy.mailroutines.GetMailClubs", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.GetMailinglijst_Lidnummer", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            result = cli.main(["--cfg", str(config), "--no-mail"])
        self.assertEqual(len(result), 4)
        download.assert_called_once_with(["Jeugd"], season=26, provincie="A", csv_dubbels=True)
        fines.assert_called_once()
        totals.assert_called_once()
        with patch.object(cli, "main", return_value=result):
            self.assertIsNone(cli.run())


    def test_create_now_send_later_reuses_saved_pdfs_without_generation(self):
        source = self.root / "saldo.xlsx"
        balances().to_excel(source, sheet_name="Saldo", index=False)
        config = self.root / "config.toml"
        folder = self.root / "uit"
        config.write_text(
            'maak_facturen = true\nsend_mails = false\n'
            'clubs_direct = ["A002", "A001"]\ntornooien = []\n'
            'formaat_factuur = "A-2026/"\nstartnummer_factuur = 2\n'
            f'lege_factuur = "{self.template.as_posix()}"\n'
            f'folder_out = "{folder.as_posix()}"\n', encoding="utf-8")
        with patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            created = cli.main(["--cfg", str(config), "--input", str(source)])
        self.assertTrue(created["Bestand"].str.endswith(".pdf").all())
        before = {p.name: (p.stat().st_mtime_ns, p.read_bytes())
                  for p in folder.iterdir() if p.suffix in [".pdf", ".docx", ".xlsx"]}
        # No tournament, input, template or numbering settings are needed for sending.
        config.write_text(
            'maak_facturen = false\nsend_mails = true\nmail_test = true\n'
            f'folder_out = "{folder.as_posix()}"\n', encoding="utf-8")
        clubs = pd.DataFrame({"Email": ["test@example.invalid", "test@example.invalid"]},
                             index=["A002", "A001"])
        with patch.object(cli, "GetTournamentEntries", side_effect=AssertionError("Geen download")), \
             patch.object(cli, "AddFines", side_effect=AssertionError("Geen herberekening")), \
             patch("ttpy.tournament_invoices.generate_invoices", side_effect=AssertionError("Geen nieuwe facturen")), \
             patch("ttpy.mailroutines.GetMailClubs", return_value=("", clubs)), \
             patch("ttpy.mailroutines.GetMailinglijst_Lidnummer",
                   side_effect=lambda data, **kw: data.assign(Email="test@example.invalid")), \
             patch("ttpy.mailroutines.send_emails") as send:
            sent = cli.main(["--cfg", str(config)])
        self.assertEqual(send.call_count, 2)
        self.assertEqual(sent["Factuurnummer"].tolist(), created["Factuurnummer"].tolist())
        for call in send.call_args_list:
            self.assertTrue(call.args[0]["attachment"].str.endswith(".pdf").all())
        after = {p.name: (p.stat().st_mtime_ns, p.read_bytes())
                 for p in folder.iterdir() if p.suffix in [".pdf", ".docx", ".xlsx"]}
        self.assertEqual(before, after)

    def test_pdf_failure_blocks_all_mails(self):
        self.pdf_converter.side_effect = RuntimeError("Conversie mislukt")
        with patch("ttpy.mailroutines.GetMailClubs", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.GetMailinglijst_Lidnummer", side_effect=AssertionError("Geen lookup")), \
             patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            with self.assertRaisesRegex(RuntimeError, "Conversie"):
                TournamentsSaveAndMail(
                    balances(), ["A002", "A001"], self.items,
                    str(self.root / "c.xlsx"), str(self.root / "i.xlsx"),
                    self.template, [], send_mails=True)

    def test_saved_examples_cannot_be_sent(self):
        TournamentsSaveAndMail(
            balances(), ["A002"], self.items,
            str(self.root / "Afrekening_Tornooien_Clubs.xlsx"),
            str(self.root / "Afrekening_Tornooien_Individueel.xlsx"),
            self.template, [], voorbeeld=True)
        with patch("ttpy.mailroutines.send_emails", side_effect=AssertionError("Geen mails")):
            with self.assertRaisesRegex(ValueError, "Voorbeeldfacturen"):
                SendTournamentInvoices(self.root, self.items)

    def test_no_actions_enabled_is_a_noop(self):
        config = self.root / "config.toml"
        config.write_text("maak_facturen = false\nsend_mails = false\n", encoding="utf-8")
        with patch.object(cli, "GetTournamentEntries", side_effect=AssertionError("Geen download")), \
             patch.object(cli, "SendTournamentInvoices", side_effect=AssertionError("Geen mails")):
            self.assertTrue(cli.main(["--cfg", str(config)]).empty)


class PdfConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.sources = [self.root / "a.docx", self.root / "b.docx"]
        for path in self.sources:
            path.write_bytes(b"mock Word file")

    @staticmethod
    def write_pdf(path):
        writer = PdfWriter()
        writer.add_blank_page(width=595, height=842)
        with Path(path).open("wb") as handle:
            writer.write(handle)

    def test_conversion_validates_all_files_before_publishing(self):
        def convert(command, **kwargs):
            destination = Path(command[command.index("--outdir") + 1])
            for source in self.sources:
                self.write_pdf(destination / (source.stem + ".pdf"))
            self.assertTrue(any("UserInstallation=" in arg for arg in command))
            self.assertIn("--headless", command)
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        with patch("ttpy.tournament_invoices._libreoffice", return_value="/usr/bin/libreoffice"), \
             patch("ttpy.tournament_invoices.subprocess.run", side_effect=convert):
            convert_invoices_to_pdf(self.sources)
        self.assertTrue(all(path.with_suffix(".pdf").is_file() for path in self.sources))
        self.assertFalse(list(self.root.glob(".factuur-pdf-*")))

    def test_failed_or_missing_conversion_never_uses_an_old_pdf(self):
        stale = self.sources[0].with_suffix(".pdf")
        stale.write_bytes(b"old PDF must be kept")
        def missing(command, **kwargs):
            destination = Path(command[command.index("--outdir") + 1])
            self.write_pdf(destination / "a.pdf")
            return SimpleNamespace(returncode=0, stdout="", stderr="")
        for effect in [missing, lambda *a, **k: SimpleNamespace(returncode=1, stdout="", stderr="failure")]:
            with patch("ttpy.tournament_invoices._libreoffice", return_value="/usr/bin/libreoffice"), \
                 patch("ttpy.tournament_invoices.subprocess.run", side_effect=effect):
                with self.assertRaises(RuntimeError):
                    convert_invoices_to_pdf(self.sources)
            self.assertEqual(stale.read_bytes(), b"old PDF must be kept")
            self.assertFalse(self.sources[1].with_suffix(".pdf").exists())



if __name__ == "__main__":
    unittest.main()
