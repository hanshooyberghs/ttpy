"""Maak tornooifacturen (Word en PDF) en verzend opgeslagen PDF's in een aparte stap."""
import argparse
from pathlib import Path
import tomllib

import pandas as pd

from ttpy.generalroutines import SaveExcel
from ttpy.tournament_invoices import normalise_balances
from ttpy.tournamentroutines import (
    AddFines, GetTournamentEntries, PrintTotals, SendTournamentInvoices,
    TournamentsSaveAndMail,
)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Maak of verzend tornooifacturen.")
    parser.add_argument("--cfg", required=True, help="Pad naar het TOML-configuratiebestand")
    parser.add_argument("--input", type=Path,
                        help="Bestaande afrekening (Excel, tabblad Saldo); geen download of nieuwe boetes")
    parser.add_argument("--folder-out", type=Path, help="Andere uitvoermap dan in de config")
    parser.add_argument("--no-mail", action="store_true",
                        help="Nooit mails versturen, ook niet als send_mails=true in de config")
    parser.add_argument("--voorbeeld", action="store_true",
                        help="Markeer als voorbeeld en sluit mailen uit")
    parser.add_argument("--club", action="append", default=[],
                        help="Alleen deze club als voorbeeld; herhaalbaar, vereist --voorbeeld")
    parser.add_argument("--lidnummer", action="append", type=int, default=[],
                        help="Alleen dit individuele lid als voorbeeld; herhaalbaar, vereist --voorbeeld")
    args = parser.parse_args(argv)
    if (args.club or args.lidnummer) and not args.voorbeeld:
        parser.error("--club en --lidnummer vereisen --voorbeeld")
    with open(args.cfg, "rb") as f:
        config = tomllib.load(f)
    create = config.get("maak_facturen", True)
    send_mails = config.get("send_mails", False) and not (args.no_mail or args.voorbeeld)
    if not create and (args.voorbeeld or args.input):
        parser.error("--voorbeeld en --input vereisen maak_facturen = true")
    if not create and not send_mails:
        print("Geen actie: facturen aanmaken en mails versturen staan beide uit.")
        return pd.DataFrame()

    folder = args.folder_out or Path(config["folder_out"])
    mail = config.get("mail", {})
    items = {
        "Mailindividueel": mail.get("mail_individueel", "").strip(),
        "MailClubs": mail.get("mail_clubs", "").strip(),
        "UITZENDDATUM": mail.get("uitzenddatum", ""),
        "VERVALDATUM": mail.get("vervaldatum", ""),
    }
    # Sending reuses saved invoices; configuration of tournaments/numbering is irrelevant.
    if not create:
        return SendTournamentInvoices(
            folder, items, functies=["secretaris", "penningmeester"],
            mail_test=config.get("mail_test", False))

    # Historical configs resolve paths from the working directory; preserve that.
    source = args.input or (Path(config["input_file"]) if config.get("input_file") else None)
    output_names = ["Afrekening_Tornooien_Totaal.xlsx", "Afrekening_Tornooien_Clubs.xlsx",
                    "Afrekening_Tornooien_Individueel.xlsx", "Facturenoverzicht.xlsx"]
    if source and source.resolve() in {(folder / name).resolve() for name in output_names}:
        parser.error("Kies een andere uitvoermap: het invoerbestand mag niet worden overschreven.")
    season = config.get("season")
    invoice_options = config.get("factuur", {})
    mapping = {
        "periode": "PERIODE", "begunstigde": "BEGUNSTIGDE", "iban": "IBAN",
        "bic": "BIC", "contact_betalingen": "CONTACT_BETALINGEN",
        "contact_deelnames": "CONTACT_DEELNAMES", "ondertekening": "ONDERTEKENING",
    }
    for key, target in mapping.items():
        if key in invoice_options:
            items[target] = invoice_options[key]
    if "PERIODE" not in items and season is not None:
        year = int(season) + (2000 if int(season) < 100 else 0)
        items["PERIODE"] = f"{year-1}–{year}"

    folder.mkdir(parents=True, exist_ok=True)
    total_path = folder / "Afrekening_Tornooien_Totaal.xlsx"
    if source:
        # Stored totals already include fines: never call AddFines on this branch.
        final = normalise_balances(pd.read_excel(source, sheet_name="Saldo"))
        export = final.rename(columns={"Totaal": "Totaal (euro)"})
        if export.empty:
            export.to_excel(total_path, sheet_name="Saldo", index=False)
        else:
            SaveExcel(export, str(total_path), "Saldo")
    else:
        final, registrations = GetTournamentEntries(
            config["tornooien"], season=season,
            provincie=config.get("provincie", "A"), csv_dubbels=True)
        final = AddFines(final, config["file_boetes"])
        PrintTotals(final, registrations, str(total_path))
    selection = None
    if args.club or args.lidnummer:
        selection = {f"club:{code}" for code in args.club}
        selection.update(f"speler:{member}" for member in args.lidnummer)
    return TournamentsSaveAndMail(
        final, config["clubs_direct"], items,
        str(folder / "Afrekening_Tornooien_Clubs.xlsx"),
        str(folder / "Afrekening_Tornooien_Individueel.xlsx"),
        config["lege_factuur"], config["tornooien"],
        startnummer_factuur=config["startnummer_factuur"],
        formaat_factuur=config["formaat_factuur"],
        functies=["secretaris", "penningmeester"],
        send_mails=send_mails, mail_test=config.get("mail_test", False),
        voorbeeld=args.voorbeeld, selectie=selection)


def run():
    """Console-entrypoint: een succesvolle uitvoering eindigt met exitcode nul."""
    main()


if __name__ == "__main__":
    run()
