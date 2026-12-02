"""
tournamentroutines.py
---------------------
Routines voor het ophalen, verwerken en doorsturen van tornooi-inschrijvingen
via de VTTL SOAP-API (zeep).

Functies:
    GetTournamentSeriesEntries() – Haal volledige inschrijvingen per reeks op.
    GetTournamentEntries()    – Haal inschrijvingen op voor een lijst tornooien.
    AddFines()                – Voeg boetes (niet-deelname) toe aan de inschrijvingslijst.
    PrintTotals()             – Druk totalen af en sla detail op als Excel.
    TournamentsSaveAndMail()  – Maak Word- en PDF-facturen en verstuur optioneel e-mails.
    Inschrijving()            – Schrijf een speler in via lidnummer.
    InschrijvingNaam()        – Schrijf een speler in via naam.

Vereiste omgevingsvariabelen:
    ACCOUNT_TT   – VTTL API-accountnaam.
    PASWOORD_TT  – VTTL API-wachtwoord.
"""
##############
import sys
import os
import csv
import io
import re
import zeep
from zeep import helpers
from zeep.wsse.username import UsernameToken
import pandas as pd
import requests
from ttpy import mailroutines
from ttpy.generalroutines import SaveExcel


WSDL = 'http://api.vttl.be/0.7/?wsdl'
COMPETITIE_BASE = 'https://competitie.vttl.be'


def _vttl_competition_login():
    """Login op competitie.vttl.be via SAML en retourneer een ingelogde requests.Session.

    Gebruikt omgevingsvariabelen ``ACCOUNT_TT`` en ``PASWOORD_TT`` voor de
    inloggegevens.  Voert de volledige SAML-flow uit en retourneert een sessie
    waarmee beveiligde pagina's (o.a. CSV-exports) kunnen worden opgehaald.

    Returns:
        requests.Session: Ingelogde sessie voor competitie.vttl.be.

    Raises:
        SystemExit: Als het inloggen mislukt (geen SAMLResponse gevonden).
    """
    account = os.getenv('ACCOUNT_TT') or input("ACCOUNT_TT niet ingesteld. Voer account in: ")
    paswoord = os.getenv('PASWOORD_TT') or input("PASWOORD_TT niet ingesteld. Voer wachtwoord in: ")

    s = requests.Session()
    s.headers['User-Agent'] = 'Mozilla/5.0'
    s.cookies.set('readytohelp', 'ofcourse', domain='competitie.vttl.be')

    # Stap 1: initieer SAML-flow via een willekeurige beveiligde pagina
    target = f'{COMPETITIE_BASE}/'
    login_url = (f'{COMPETITIE_BASE}/auth/module.php/core/as_login.php'
                 f'?AuthId=tabt-sp&ReturnTo={requests.utils.quote(target)}')
    r1 = s.get(login_url)

    relay    = re.search(r'name="lmhidden_RelayState"[^>]*value="([^"]+)"', r1.text)
    method   = re.search(r'name="lmhidden_Method"[^>]*value="([^"]+)"',     r1.text)
    saml_req = re.search(r'name="lmhidden_SAMLRequest"[^>]*value="([^"]+)"', r1.text)

    if not (relay and saml_req):
        sys.exit('✗ SAML-login kon niet worden gestart op competitie.vttl.be.')

    # Stap 2: POST inloggegevens naar auth.vttl.be
    r2 = s.post(r1.url, data={
        'lmhidden_RelayState':   relay.group(1),
        'lmhidden_Method':       method.group(1) if method else '',
        'lmhidden_SAMLRequest':  saml_req.group(1),
        'url':      '',
        'user':     account,
        'password': paswoord,
    })

    saml_resp  = re.search(r'name="SAMLResponse"[^>]*value="([^"]+)"', r2.text)
    relay_back = re.search(r'name="RelayState"[^>]*value="([^"]+)"',   r2.text)
    form_act   = re.search(r'<form[^>]*action="([^"]+)"',              r2.text)

    if not (saml_resp and form_act):
        sys.exit('✗ SAML-authenticatie mislukt. Controleer ACCOUNT_TT en PASWOORD_TT.')

    # Stap 3: POST SAMLResponse terug naar de service provider
    s.post(form_act.group(1), data={
        'SAMLResponse': saml_resp.group(1),
        'RelayState':   relay_back.group(1) if relay_back else '',
    })

    print('✓ Ingelogd op competitie.vttl.be')
    return s


def _parse_tournament_csv(csv_text, t_id, tornooi_naam, include_free=False,
                          strict_structure=False):
    """Parseer een VTTL-tornooi-export naar één rij per ingeschreven speler."""
    columns = [
        'Tornooi', 'Reeks', 'ReeksType', 'TeamId', 'Lidnummer',
        'Inschrijvingsgeld',
    ]
    lines = csv_text.strip().splitlines()

    series = {}
    for line in lines:
        if not line.startswith('R;'):
            continue
        row = next(csv.reader(io.StringIO(line), delimiter=';'))
        sid, sname = row[1], row[2].strip()
        try:
            price = int(row[4])
        except (IndexError, ValueError):
            price = 0
        stype = next((field for field in row
                      if field in ('single', 'double', 'mixed')), None)
        if stype is None:
            continue
        if 'menu' in sname.lower():
            continue
        if price == 0 and not include_free:
            continue
        series[sid] = {'name': sname, 'type': stype, 'price': price}

    rows = []
    registration_number = {}
    for line in lines:
        if not line.startswith('I;'):
            continue
        parts = line.rstrip(';').split(';')
        sid = parts[1]
        if sid not in series:
            continue
        member_ids = [int(value) for value in parts[2:]
                      if value.strip().isdigit()]
        info = series[sid]
        if (strict_structure and info['type'] in ('double', 'mixed')
                and len(member_ids) != 2):
            raise ValueError(
                f'Onvolledig dubbelpaar in {tornooi_naam}, reeks '
                f'{info["name"]}: {member_ids}')
        if strict_structure and info['type'] == 'single' and len(member_ids) != 1:
            raise ValueError(
                f'Ongeldige enkelinschrijving in {tornooi_naam}, reeks '
                f'{info["name"]}: {member_ids}')

        registration_number[sid] = registration_number.get(sid, 0) + 1
        team_id = f'{t_id}:{sid}:{registration_number[sid]}'
        for member_id in member_ids:
            rows.append({
                'Tornooi': tornooi_naam,
                'Reeks': info['name'],
                'ReeksType': info['type'],
                'TeamId': team_id,
                'Lidnummer': member_id,
                'Inschrijvingsgeld': info['price'],
            })

    return pd.DataFrame(rows, columns=columns)


def _add_member_details(entries, provincie='A', strict_members=False,
                        fallback_members=None):
    """Verrijk ruwe tornooi-inschrijvingen met naam en club."""
    if entries.empty:
        return entries.assign(
            Naam=pd.Series(dtype='object'),
            Voornaam=pd.Series(dtype='object'),
            Club=pd.Series(dtype='object'),
            ClubNaam=pd.Series(dtype='object'),
        )

    export, _ = mailroutines.getExport()
    lookup_columns = ['Lidnummer', 'Naam', 'Voornaam', 'Club (0)']
    if 'NaamClub' in export.columns:
        lookup_columns.append('NaamClub')
    lookup = export[lookup_columns].drop_duplicates('Lidnummer').rename(
        columns={'Club (0)': 'Club', 'NaamClub': 'ClubNaam'})
    if fallback_members is not None and not fallback_members.empty:
        lookup = pd.concat(
            [lookup, fallback_members], ignore_index=True
        ).drop_duplicates('Lidnummer', keep='first')
    entries = entries.merge(lookup, on='Lidnummer', how='left')

    unknown = entries[entries['Club'].isna()]['Lidnummer'].drop_duplicates()
    if not unknown.empty:
        if strict_members:
            raise ValueError(
                'Lidnummers niet gevonden in de ledenexport: '
                + ', '.join(str(value) for value in unknown.tolist()))
        print(
            '\t⚠ Lidnummers zonder club in de ledenexport worden uitgesloten: '
            + ', '.join(str(value) for value in unknown.tolist()))

    if provincie:
        entries = entries[
            entries['Club'].fillna('').str.startswith(provincie)]
    entries = entries[entries['Club'] != 'AFTT'].copy()
    entries['Naam'] = entries['Naam'].str.title().str.strip()
    entries['Voornaam'] = entries['Voornaam'].str.title().str.strip()
    if 'ClubNaam' not in entries.columns:
        entries['ClubNaam'] = entries['Club']
    else:
        entries['ClubNaam'] = entries['ClubNaam'].fillna(entries['Club'])
    return entries


def _download_tournament_entries(session, t_id, tornooi_naam, provincie='A',
                                 include_free=False, strict_members=False,
                                 fallback_members=None,
                                 strict_structure=False):
    """Download, parseer en verrijk één tornooi-export."""
    url = f'{COMPETITIE_BASE}/index.php?menu=7&export=3&format=csv&t_id={t_id}'
    r = session.get(url)

    if 'text/html' in r.headers.get('Content-Type', ''):
        raise RuntimeError(
            f'Geen toegang tot CSV voor tornooi {tornooi_naam} ({t_id}).')
    r.raise_for_status()

    entries = _parse_tournament_csv(
        r.text, t_id, tornooi_naam, include_free=include_free,
        strict_structure=strict_structure)
    return _add_member_details(
        entries, provincie=provincie, strict_members=strict_members,
        fallback_members=fallback_members)


def _get_api_member_lookup(client, season, tournament_id):
    """Lees naam en club uit de SOAP-inschrijvingen als exportfallback."""
    tournament = helpers.serialize_object(client.service.GetTournaments(
        Season=season,
        WithRegistrations=True,
        TournamentUniqueIndex=tournament_id,
    ))
    rows = []
    for item in tournament.get('TournamentEntries') or []:
        for series in item.get('SerieEntries') or []:
            for entry in series.get('RegistrationEntries') or []:
                member = entry.get('Member') or {}
                club = entry.get('Club') or {}
                if member.get('UniqueIndex') is None:
                    continue
                rows.append({
                    'Lidnummer': member['UniqueIndex'],
                    'Naam': member.get('LastName'),
                    'Voornaam': member.get('FirstName'),
                    'Club': club.get('UniqueIndex'),
                    'ClubNaam': club.get('Name'),
                })
    return pd.DataFrame(
        rows,
        columns=['Lidnummer', 'Naam', 'Voornaam', 'Club', 'ClubNaam'],
    ).drop_duplicates('Lidnummer')


def GetTournamentSeriesEntries(tornooien, season=None, provincie='A'):
    """Haal volledige inschrijvingen per reeks op, inclusief dubbelteams.

    Anders dan :func:`GetTournamentEntries` wordt niet per speler/tornooi
    gededupliceerd en worden gratis reeksen niet verwijderd. De uitvoer is
    daardoor geschikt voor deelnemersaantallen en klassementen.
    """
    client = zeep.Client(wsdl=WSDL)
    session = _vttl_competition_login()
    tournaments = helpers.serialize_object(
        client.service.GetTournaments(Season=season))
    available = {
        item['Name']: item
        for item in tournaments['TournamentEntries']
    }
    missing = [name for name in tornooien if name not in available]
    if missing:
        raise ValueError(
            'Tornooien niet gevonden voor seizoen '
            f'{season}: {", ".join(missing)}')

    frames = []
    for tournament_name in tornooien:
        item = available[tournament_name]
        print(tournament_name, ' ', item['UniqueIndex'])
        fallback_members = _get_api_member_lookup(
            client, season, item['UniqueIndex'])
        frames.append(_download_tournament_entries(
            session,
            item['UniqueIndex'],
            tournament_name,
            provincie=provincie,
            include_free=True,
            strict_members=True,
            fallback_members=fallback_members,
            strict_structure=True,
        ))

    columns = [
        'Tornooi', 'Reeks', 'ReeksType', 'TeamId', 'Lidnummer',
        'Inschrijvingsgeld', 'Naam', 'Voornaam', 'Club', 'ClubNaam',
    ]
    if not frames:
        return pd.DataFrame(columns=columns)
    return pd.concat(frames, ignore_index=True)[columns]


def _get_entries_from_csv(session, t_id, tornooi_naam, provincie='A'):
    """Download tornooi-inschrijvingen in het bestaande afrekeningsformaat."""
    try:
        df = _download_tournament_entries(
            session, t_id, tornooi_naam, provincie=provincie,
            include_free=False, strict_members=False)
    except (RuntimeError, requests.HTTPError):
        print(f'\t⚠ Geen toegang tot CSV voor tornooi {t_id} – overgeslagen.')
        return pd.DataFrame()

    if df.empty:
        return pd.DataFrame()

    df['Tornooi'] = df.apply(
        lambda row: (
            f'{tornooi_naam} Dubbel Gemengd'
            if row['ReeksType'] == 'mixed'
            else f'{tornooi_naam} Dubbel'
            if row['ReeksType'] == 'double'
            else tornooi_naam
        ),
        axis=1,
    )
    df['reeks'] = tornooi_naam + ' ' + df['Reeks']

    n_enkels  = (df['Tornooi'] == tornooi_naam).sum()
    n_dubbels = (df['Tornooi'] != tornooi_naam).sum()
    print(f'\t CSV geladen: {n_enkels} enkels + {n_dubbels} dubbels/gemengd voor {tornooi_naam}')
    return df[['Lidnummer', 'Naam', 'Voornaam', 'Club', 'Tornooi', 'reeks', 'Inschrijvingsgeld']]


def _create_client():
    """Maak een zeep SOAP-client aan en haal de tornooidatalijst op.

    Returns:
        tuple[zeep.Client, dict]: De SOAP-client en een geserialiseerd
        woordenboek met alle tornooigegevens.
    """
    client = zeep.Client(wsdl=WSDL)
    tournaments = client.service.GetTournaments()
    input_dict = helpers.serialize_object(tournaments)
    return client, input_dict


def _get_credentials():
    """Haal VTTL API-inloggegevens op uit omgevingsvariabelen of gebruikersinvoer.

    Returns:
        tuple[str, str]: Account en wachtwoord voor de VTTL API.
    """
    account = os.getenv('ACCOUNT_TT') or input("Environmental variable ACCOUNT_TT not set. Please enter manually: ")
    paswoord = os.getenv('PASWOORD_TT') or input("Environmental variable PASWOORD_TT not set. Please enter manually: ")
    return account, paswoord


def _lookup_tournament_indices(input_dict, tornooi, reeks):
    """Zoek de unieke indices op van een tornooi en een reeks.

    Args:
        input_dict (dict): Geserialiseerde tornooilijst afkomstig van de VTTL API.
        tornooi (str): Naam van het tornooi (hoofdletterongevoelig).
        reeks (str): Naam van de reeks binnen het tornooi (hoofdletterongevoelig).

    Returns:
        tuple[int, int]: ``(tornooi_index, reeks_index)`` als unieke API-indices.

    Raises:
        SystemExit: Als ``reeks`` niet opgegeven is, of als het tornooi of de
            reeks niet gevonden wordt in de API-data.
    """
    if reeks is None:
        print('Reeks moet opgegeven worden')
        sys.exit()
    for item in input_dict['TournamentEntries']:
        if item['Name'].lower() == tornooi.lower():
            for item2 in item['SerieEntries']:
                if item2['Name'].lower() == reeks.lower():
                    return item['UniqueIndex'], item2['UniqueIndex']
    print('Tornooi of reeks niet gevonden, controleer input')
    print(tornooi, reeks)
    sys.exit()

def GetTournamentEntries(tornooien, inschrijvingsgeld=None, file_dubbels='Dubbels.xlsx',
                         provincie='A', dubbels_gebruiken=False, season=None,
                         csv_dubbels=False):
    """Haal inschrijvingen op voor een lijst tornooien via de VTTL API.

    Vraagt per tornooi de registraties op, filtert op provincie en sluit
    dubbel/mixed/menu-reeksen standaard uit.  Dubbels kunnen op twee manieren
    worden toegevoegd (niet exclusief):

    * ``file_dubbels``: pad naar een handmatig bijgehouden Excel-bestand.
    * ``csv_dubbels=True``: automatisch downloaden van de VTTL competitiesite
      (vereist ``ACCOUNT_TT`` en ``PASWOORD_TT``).  De prijs per reeks wordt
      rechtstreeks uit de CSV gelezen.  Naam en clubcode worden opgezocht via de
      ledenexport (``EXPORT_TT``).  Als een reeks een prijs van 0 heeft stopt
      het programma met een foutmelding.

    Args:
        tornooien (list[str]): Lijst van tornooinamen zoals ze in de VTTL API
            voorkomen.
        inschrijvingsgeld (int | dict | None): Niet meer gebruikt bij
            ``csv_dubbels=True``; bewaard voor het API-pad.
        file_dubbels (str, optional): Pad naar een Excel-bestand met handmatig
            ingegeven dubbels.  Standaard ``'Dubbels.xlsx'``.
        provincie (str, optional): Provinciefilter op basis van het eerste teken
            van de clubcode.  Standaard ``'A'`` (Antwerpen).
        dubbels_gebruiken (bool, optional): Indien ``True`` worden ook
            dubbel/mixed-reeksen via de API opgenomen (enkel eerste speler per
            koppel beschikbaar).  Standaard ``False``.
        season (int, optional): VTTL-seizoensnummer (bv. ``26`` voor 2025-2026).
            Standaard ``None`` (huidig seizoen).
        csv_dubbels (bool, optional): Indien ``True`` worden dubbels en gemengd
            automatisch gedownload via de VTTL competitiesite CSV-export.
            Standaard ``False``.

    Returns:
        tuple[pandas.DataFrame, pandas.DataFrame]:
            - ``final``: Geaggregeerd DataFrame per speler met totale
              inschrijvingsgelden en een kommalijst van tornooien.
            - ``all_registrations``: Gedetailleerd DataFrame met één rij per
              inschrijving (voor rapportage en totalen).
    """
    # client aanmaken
    wsdl = 'http://api.vttl.be/0.7/?wsdl'
    client = zeep.Client(wsdl=wsdl)

    # éénmalig inloggen op competitiesite als csv_dubbels gevraagd
    comp_session = _vttl_competition_login() if csv_dubbels else None

    # tornooien inladen
    tournaments = client.service.GetTournaments(Season=season)
    input_dict = helpers.serialize_object(tournaments)

    # find tournaments and players
    print('Lees tornooien')
    dfs = []
    for item in input_dict['TournamentEntries']:
        if item['Name'] in tornooien:
            # BK A eindtabellen krijgt een kortere weergavenaam
            tornooi_label = ('BK A - CB A' if item['Name'] == 'BK A eindtabellen - CB A tableaux final'
                             else item['Name'])
            print(item['Name'], ' ', item['UniqueIndex'])

            if csv_dubbels:
                # ── CSV-pad: enkels + dubbels + gemengd, prijs uit de CSV ──
                csv_df = _get_entries_from_csv(
                    comp_session, item['UniqueIndex'], tornooi_label, provincie)
                if not csv_df.empty:
                    dfs.append(csv_df)
            else:
                # ── API-pad (bewaard voor als de API ooit volledig werkt) ──
                spelers_tornooi = client.service.GetTournaments(
                    Season=season, WithRegistrations=True,
                    TournamentUniqueIndex=item['UniqueIndex'])
                spelers_tornooi = helpers.serialize_object(spelers_tornooi)
                spelers = spelers_tornooi['TournamentEntries'][0]['SerieEntries']

                for serie in spelers:
                    # gratis in A-reeks dames en heren
                    if (serie['Name'] == 'Dames A') or (serie['Name'] == 'Heren A'):
                        continue

                    is_dubbel = any(sub in serie['Name'].lower()
                                    for sub in ['dubbel', 'doubles', 'mixed', 'mixte', 'menu'])

                    if not is_dubbel or dubbels_gebruiken:
                        print('\t opgenomen reeks:', serie['Name'])
                        nummers = [w['Member']['UniqueIndex'] for w in serie['RegistrationEntries']]
                        nummers = pd.DataFrame(nummers, columns=['Lidnummer'])
                        nummers['Tornooi']   = tornooi_label
                        nummers['reeks']     = item['Name'] + ' ' + serie['Name']
                        nummers['Naam']      = [w['Member']['LastName']  for w in serie['RegistrationEntries']]
                        nummers['Voornaam']  = [w['Member']['FirstName'] for w in serie['RegistrationEntries']]
                        nummers['Club']      = [w['Club']['UniqueIndex'] for w in serie['RegistrationEntries']]

                        if isinstance(inschrijvingsgeld, int):
                            nummers['Inschrijvingsgeld'] = inschrijvingsgeld
                        else:
                            nummers['Inschrijvingsgeld'] = inschrijvingsgeld[item['Name']]

                        dfs.append(nummers)
                    else:
                        print('\t Niet opgenomen reeks:', serie['Name'])

    # combine all
    all_registrations = pd.concat(dfs, ignore_index=True)

    # only one participation in the same tournament
    all_registrations = all_registrations.drop_duplicates(
        ['Lidnummer', 'Naam', 'Voornaam', 'Club', 'Tornooi'])

    # select province (alleen voor enkels nodig; CSV-dubbels zijn al gefilterd)
    all_registrations = all_registrations[
        [w[0] == provincie for w in all_registrations.Club]]
    all_registrations = all_registrations[all_registrations['Club'] != 'AFTT']

    # handmatig Excel-bestand met dubbels (achterwaartse compatibiliteit)
    if file_dubbels and os.path.exists(file_dubbels):
        tmp = pd.read_excel(file_dubbels)
        all_registrations = pd.concat([all_registrations, tmp], ignore_index=True)

    # all Name and Voornaam to capital letter for first letter of each word
    all_registrations['Naam']     = all_registrations['Naam'].str.title()
    all_registrations['Voornaam'] = all_registrations['Voornaam'].str.title()

    # remove leading and trailing spaces
    all_registrations['Naam']     = all_registrations['Naam'].str.strip()
    all_registrations['Voornaam'] = all_registrations['Voornaam'].str.strip()

    # add price in name of tournament
    all_registrations['Tornooi'] = (all_registrations['Tornooi'] + ' (EUR '
                                    + all_registrations['Inschrijvingsgeld'].astype(str) + ')')

    # convert to simple list
    combi_amount = all_registrations.groupby(
        ['Lidnummer', 'Naam', 'Voornaam', 'Club'])[['Inschrijvingsgeld']].sum()
    combi_list_tournaments = (all_registrations
                              .groupby(['Lidnummer', 'Naam', 'Voornaam', 'Club'])['Tornooi']
                              .apply(list).apply(lambda p: ','.join(p)))
    final = combi_amount.merge(combi_list_tournaments,
                               left_index=True, right_index=True).reset_index()

    # check on duplicated lidnummer
    if final['Lidnummer'].duplicated().sum() > 0:
        print('Duplicated lidnummer, stopping')
        print(final[final['Lidnummer'].duplicated()])
        sys.exit()

    return final, all_registrations

def AddFines(final, file_boetes, tag_lidnummer='Lidnummer', tag_supplement='Supplement'):
    """Voeg boetes (niet-deelname) toe aan de inschrijvingslijst.

    Laadt een Excel-boetelijst in en koppelt deze op lidnummer aan het
    inschrijvings-DataFrame.  Boetes voor spelers die niet ingeschreven zijn,
    worden als extra rijen toegevoegd.  Een kolom ``'Totaal'`` wordt berekend
    als de som van inschrijvingsgeld en supplement.

    Args:
        final (pandas.DataFrame): Inschrijvings-DataFrame zoals geretourneerd
            door ``GetTournamentEntries()``.
        file_boetes (str): Pad naar het Excel-bestand met boetes.  Verwachte
            kolommen: ``Lidnummer``, ``Supplement``, ``Reden Supplement``.
        tag_lidnummer (str, optional): Kolomnaam voor het lidnummer.
            Standaard ``'Lidnummer'``.
        tag_supplement (str, optional): Kolomnaam voor het supplement/boete.
            Standaard ``'Supplement'``.

    Returns:
        pandas.DataFrame: Het bijgewerkte DataFrame met kolommen
        ``Supplement``, ``Reden Supplement`` en ``Totaal``.
    """
    # load input
    boetes=pd.read_excel(file_boetes)

    # merge op lidnummer
    final=final.merge(boetes[[tag_lidnummer,tag_supplement,'Reden Supplement']],left_on=tag_lidnummer,right_on=tag_lidnummer,how='left')

    # check op boete-lijnen die niet gematcht zijn en voeg ze toe
    unmatched_boetes=boetes.merge(
        final[[tag_lidnummer]].drop_duplicates(),
        on=tag_lidnummer,
        how='left',
        indicator=True
    )
    unmatched_boetes=unmatched_boetes[unmatched_boetes['_merge']=='left_only']

    if len(unmatched_boetes)>0:
        print('\nBoetes zonder match in final (worden toegevoegd):')
        cols_to_print=[w for w in ['Naam','Voornaam',tag_lidnummer,tag_supplement,'Reden Supplement'] if w in unmatched_boetes.columns]
        print(unmatched_boetes[cols_to_print])

        add_rows=pd.DataFrame(columns=final.columns)

        # kopieer beschikbare velden vanuit boetes
        for col in unmatched_boetes.columns:
            if col in add_rows.columns and col!='_merge':
                add_rows[col]=unmatched_boetes[col].values

        # standaardwaarden voor niet-ingeschreven spelers met boete
        if 'Inschrijvingsgeld' in add_rows.columns:
            add_rows['Inschrijvingsgeld']=0
        if 'Tornooi' in add_rows.columns:
            add_rows['Tornooi']='Geen'
        if 'Club' in add_rows.columns:
            add_rows['Club']=add_rows['Club'].fillna('')

        final=pd.concat([final,add_rows],ignore_index=True)

    final['Totaal']=final['Inschrijvingsgeld']+final[tag_supplement].fillna(0)
    
    return final
    
def PrintTotals(final, all_registrations, uitvoer_detail_totaal, column_supplement='Supplement', column_reason_supplement='Reden Supplement'):
    """Druk totaaloverzichten af en sla het gedetailleerde saldo op als Excel.

    Toont via stdout de inschrijvingsgelden per tornooi en de supplementen per
    reden.  Slaat vervolgens het volledige saldo-DataFrame op als Excel-bestand.

    Args:
        final (pandas.DataFrame): Geaggregeerd inschrijvings-DataFrame (output
            van ``AddFines``).
        all_registrations (pandas.DataFrame): Gedetailleerde inschrijvingslijst
            (output van ``GetTournamentEntries``).
        uitvoer_detail_totaal (str): Pad naar het te schrijven Excel-bestand.
        column_supplement (str, optional): Kolomnaam voor het supplement.
            Standaard ``'Supplement'``.
        column_reason_supplement (str, optional): Kolomnaam voor de reden van
            het supplement.  Standaard ``'Reden Supplement'``.
    """
    
    print('\nTotalen')
    print(all_registrations.groupby('Tornooi').sum()['Inschrijvingsgeld'])
    
    print('\nTotale supplementen')
    print(final.groupby(column_reason_supplement).sum()[column_supplement])

    # opslaan lijst nog te betalen
    df=final.sort_values('Naam')[['Lidnummer', 'Naam','Voornaam','Club', 'Totaal','Inschrijvingsgeld', column_supplement,
          'Tornooi',column_reason_supplement]].rename(columns={'Totaal':'Totaal (euro)'})
    SaveExcel(df,uitvoer_detail_totaal,'Saldo')




def TournamentsSaveAndMail(final, clubs_direct, default_items, uitvoer_detail_club, uitvoer_detail_individueel, lege_factuur, tornooien, startnummer_factuur=0, formaat_factuur='A-2023/', column_supplement='Supplement', column_reason_supplement='Reden Supplement', functies=['secretaris', 'voorzitter', 'penningmeester'], send_mails=False, mail_test=True, *, voorbeeld=False, selectie=None):
    """Maak Word- en PDF-facturen, interne overzichten en optioneel mails.

    Factuurnummers volgen eerst aanwezige clubs in clubs_direct en daarna
    individuele spelers op achternaam, voornaam en lidnummer. Elke ontvanger krijgt
    een PDF met alle deelnames, extra kosten en totalen en een lokale Wordversie. Excelbestanden
    zijn interne overzichten; ze worden niet als bijlage verstuurd.

    Met send_mails=False worden ook geen mailadressen opgehaald.
    voorbeeld=True markeert documenten en verbiedt mailen. selectie bevat
    eventueel sleutels als club:A008 of speler:524450; deze selectie wordt
    pas na de volledige nummerplanning toegepast en mag alleen bij voorbeelden.

    Retourneert het facturenoverzicht met de werkelijk aangemaakte documenten.
    De bestaande positionele argumenten blijven ondersteund.
    """
    from pathlib import Path
    from ttpy.tournament_invoices import (
        generate_invoices, normalise_balances, money, player_name,
    )

    if voorbeeld and send_mails:
        raise ValueError("Voorbeeldfacturen mogen nooit gemaild worden.")
    final = normalise_balances(final, column_supplement, column_reason_supplement)
    invoices = generate_invoices(
        final, clubs_direct, default_items, lege_factuur,
        Path(uitvoer_detail_club).parent,
        startnummer_factuur, formaat_factuur, column_supplement,
        column_reason_supplement, example=voorbeeld, selection=selectie)
    overview = pd.DataFrame([
        {"Factuurnummer": invoice.number, "Type": invoice.kind,
         "Club": invoice.rows.iloc[0]["Club"],
         "Lidnummer": int(invoice.key) if invoice.kind == "speler" else None,
         "Ontvanger": invoice.key if invoice.kind == "club" else player_name(invoice.rows.iloc[0]),
         "Totaal": float(invoice.total), "Bestand": str(invoice.pdf_path), "Voorbeeld": voorbeeld}
        for invoice in invoices
    ], columns=["Factuurnummer", "Type", "Club", "Lidnummer", "Ontvanger", "Totaal", "Bestand", "Voorbeeld"])
    Path(uitvoer_detail_club).parent.mkdir(parents=True, exist_ok=True)
    Path(uitvoer_detail_individueel).parent.mkdir(parents=True, exist_ok=True)
    columns = ["Lidnummer", "Naam", "Voornaam", "Club", "Totaal",
               "Inschrijvingsgeld", column_supplement, "Tornooi",
               column_reason_supplement, "Factuurnummer", "Bestand"]
    groups = {}
    for kind, filename in [("club", uitvoer_detail_club),
                           ("speler", uitvoer_detail_individueel)]:
        frames = [invoice.rows.assign(Factuurnummer=invoice.number,
                                       Bestand=str(invoice.pdf_path))
                  for invoice in invoices if invoice.kind == kind]
        data = pd.concat(frames, ignore_index=True)[columns] if frames else pd.DataFrame(columns=columns)
        groups[kind] = data
        export = data.rename(columns={"Totaal": "Totaal (euro)"})
        if export.empty:
            export.to_excel(filename, sheet_name="Saldo", index=False)
        else:
            SaveExcel(export, filename, "Saldo")
    with pd.ExcelWriter(uitvoer_detail_club, mode="a", engine="openpyxl") as writer:
        overview[overview["Type"] == "club"].to_excel(writer, sheet_name="Totalen", index=False)
    overview_path = str(Path(uitvoer_detail_club).parent / "Facturenoverzicht.xlsx")
    if overview.empty:
        overview.to_excel(overview_path, sheet_name="Facturen", index=False)
    else:
        SaveExcel(overview, overview_path, "Facturen")
    print(f"Facturen aangemaakt: {len(invoices)}. Mails: {'aan' if send_mails else 'uit'}.")
    if not send_mails:
        return overview

    return SendTournamentInvoices(
        Path(uitvoer_detail_club).parent, default_items, functies=functies,
        mail_test=mail_test, column_supplement=column_supplement,
        column_reason_supplement=column_reason_supplement,
        uitvoer_detail_club=uitvoer_detail_club,
        uitvoer_detail_individueel=uitvoer_detail_individueel)

def SendTournamentInvoices(folder_out, default_items, functies=('secretaris', 'penningmeester'),
                           mail_test=True, column_supplement='Supplement',
                           column_reason_supplement='Reden Supplement',
                           uitvoer_detail_club=None, uitvoer_detail_individueel=None):
    """Verstuur uitsluitend eerder gemaakte PDF-facturen; geen download of nummering."""
    from pathlib import Path
    from pypdf import PdfReader
    from ttpy.tournament_invoices import amount, money, normalise_balances, player_name

    folder = Path(folder_out)
    manifest = folder / "Facturenoverzicht.xlsx"
    overview = pd.read_excel(manifest, sheet_name="Facturen")
    required = {"Factuurnummer", "Type", "Club", "Lidnummer", "Ontvanger",
                "Totaal", "Bestand", "Voorbeeld"}
    if not required.issubset(overview.columns):
        raise ValueError("Geen geldig facturenoverzicht; maak eerst de facturen.")
    if not overview["Voorbeeld"].isin([False, 0]).all():
        raise ValueError("Voorbeeldfacturen mogen nooit gemaild worden.")
    if overview["Factuurnummer"].isna().any() or overview["Factuurnummer"].duplicated().any():
        raise ValueError("Factuurnummers ontbreken of komen dubbel voor.")
    if not overview["Type"].isin(["club", "speler"]).all():
        raise ValueError("Onbekend factuurtype in facturenoverzicht.")
    groups = {}
    for kind, filename in [
        ("club", uitvoer_detail_club or folder / "Afrekening_Tornooien_Clubs.xlsx"),
        ("speler", uitvoer_detail_individueel or folder / "Afrekening_Tornooien_Individueel.xlsx"),
    ]:
        data = normalise_balances(pd.read_excel(filename, sheet_name="Saldo"),
                                  column_supplement, column_reason_supplement)
        if not {"Factuurnummer", "Bestand"}.issubset(data.columns):
            raise ValueError("Factuurnummers ontbreken in de opgeslagen afrekening.")
        expected = overview.loc[overview["Type"] == kind, "Factuurnummer"]
        if set(data["Factuurnummer"]) != set(expected):
            raise ValueError("Facturenoverzicht en opgeslagen afrekening verschillen.")
        groups[kind] = data
    # Verify the entire saved run before any address lookup or mail transmission.
    for _, invoice in overview.iterrows():
        data = groups[invoice["Type"]]
        rows = data[data["Factuurnummer"] == invoice["Factuurnummer"]]
        pdf = Path(str(invoice["Bestand"]))
        if not pdf.is_absolute():
            raise ValueError("Het facturenoverzicht moet absolute PDF-paden bevatten.")
        if pdf.suffix.lower() != ".pdf" or not pdf.is_file():
            raise ValueError(f"PDF-factuur ontbreekt: {pdf}")
        if not rows["Bestand"].eq(str(pdf)).all():
            raise ValueError("PDF-verwijzingen in de opgeslagen overzichten verschillen.")
        if sum((amount(v) for v in rows["Totaal"]), amount(0)) != amount(invoice["Totaal"]):
            raise ValueError("Opgeslagen factuurtotaal klopt niet.")
        if invoice["Type"] == "club":
            if not rows["Club"].eq(invoice["Club"]).all():
                raise ValueError("Clubgegevens in de opgeslagen overzichten verschillen.")
        elif len(rows) != 1 or int(rows.iloc[0]["Lidnummer"]) != int(invoice["Lidnummer"]):
            raise ValueError("Lidgegevens in de opgeslagen overzichten verschillen.")
        with pdf.open("rb") as handle:
            if not len(PdfReader(handle).pages):
                raise ValueError(f"PDF zonder pagina's: {pdf}")
    # All address lookup is confined to the explicitly enabled mail branch.
    messages = []
    individual = groups["speler"]
    if not individual.empty:
        addresses = mailroutines.GetMailinglijst_Lidnummer(
            individual[["Lidnummer"]], functies=functies)
        data = individual.merge(addresses, on="Lidnummer", how="left", validate="one_to_one")
        data["receiver"] = data["Email"]
        data["attachment"] = data["Bestand"]
        data["subject"] = data.apply(
            lambda row: "Tornooiafrekening " + player_name(row) + " – " + row["Factuurnummer"], axis=1)
        def individual_message(row):
            text = default_items.get("Mailindividueel") or "Beste tafeltennisser,\n\nIn bijlage vind je je tornooiafrekening."
            reason = row[column_reason_supplement]
            replacements = {
                "FACTUURNUMMER": row["Factuurnummer"], "SPELER": player_name(row),
                "INSCHRIJVINGSGELDEN": money(row["Inschrijvingsgeld"]).removesuffix(" EUR"),
                "REDENBOETE": "" if pd.isna(reason) else str(reason),
                "BOETES": money(row[column_supplement]).removesuffix(" EUR"),
                "TORNOOIEN": "" if pd.isna(row["Tornooi"]) else str(row["Tornooi"]),
                "TOTAAL": money(row["Totaal"]).removesuffix(" EUR"),
            }
            for key, value in replacements.items():
                text = text.replace(key, value)
            return text
        data["message"] = data.apply(individual_message, axis=1)
        messages.append(data)
    club_invoices = overview[overview["Type"] == "club"]
    if not club_invoices.empty:
        _, addresses = mailroutines.GetMailClubs(club_invoices["Club"].tolist(), functies=functies)
        data = club_invoices.merge(addresses[["Email"]], left_on="Club",
                                   right_index=True, how="left", validate="one_to_one")
        data["receiver"] = data["Email"]
        data["attachment"] = data["Bestand"]
        data["subject"] = "Tornooiafrekening " + data["Club"] + " – " + data["Factuurnummer"]
        data["message"] = default_items.get("MailClubs") or "Beste penningmeester en secretaris,\n\nIn bijlage vinden jullie de volledige tornooiafrekening."
        messages.append(data)
    for data in messages:
        if data["receiver"].isna().any() or data["receiver"].str.strip().eq("").any():
            raise ValueError("Mailadres ontbreekt; er zijn geen mails verstuurd.")
    for data in messages:
        mailroutines.send_emails(
            data, smtp_server="mail.tafeltennisantwerpen.be",
            smtp_port=587, test_mode=mail_test)
    print(f"PDF-facturen ter verzending verwerkt: {len(overview)}.")
    return overview


def Inschrijving(lidnummer, tornooi, reeks=None, mail=True, dubbel=False, unregister=False, check=False):
    """Schrijf een speler in voor een tornooi via de VTTL API (op basis van lidnummer).

    Args:
        lidnummer (int | list[int]): Lidnummer van de speler.  Bij een dubbel
            een lijst van twee lidnummers.
        tornooi (str): Naam van het tornooi zoals vermeld in de VTTL API.
        reeks (str, optional): Naam van de reeks.  Verplicht; het script stopt
            als dit niet opgegeven is.
        mail (bool, optional): Indien ``True`` ontvangt de speler een
            bevestigingsmail van de VTTL API.  Standaard ``True``.
        dubbel (bool, optional): Indien ``True`` wordt een dubbelinschrijving
            gedaan; ``lidnummer`` moet dan een lijst zijn.  Standaard ``False``.
        unregister (bool, optional): Indien ``True`` wordt de inschrijving
            ongedaan gemaakt.  Standaard ``False``.
        check (bool, optional): Indien ``True`` wordt de API-aanroep
            overgeslagen (droge run).  Standaard ``False``.

    Raises:
        ValueError: Als ``dubbel=True`` maar ``lidnummer`` geen lijst is, of
            omgekeerd.
        zeep.exceptions.Fault: Bij een API-fout van de VTTL-server.
    """

    export, clubs = mailroutines.getExport()
    if isinstance(lidnummer, int):
        persoon = str(export[export['Lidnummer'] == lidnummer]['Naam'].iloc[0])
    else:
        persoon = ','.join(list(export[export['Lidnummer'].isin(lidnummer)]['Naam']))

    client, input_dict = _create_client()
    account, paswoord = _get_credentials()
    index_tornooi, index_reeks = _lookup_tournament_indices(input_dict, tornooi, reeks)

    try:
        if dubbel:
            if isinstance(lidnummer, list):
                if not check:
                    response = client.service.TournamentRegister(TournamentUniqueIndex=index_tornooi, SerieUniqueIndex=index_reeks, PlayerUniqueIndex=lidnummer, Credentials={'Account': account, 'Password': paswoord}, NotifyPlayer=mail, Unregister=unregister)
            else:
                raise ValueError("Inschrijving dubbel: lidnummer is geen lijst")
        else:
            if isinstance(lidnummer, int):
                if not check:
                    response = client.service.TournamentRegister(TournamentUniqueIndex=index_tornooi, SerieUniqueIndex=index_reeks, PlayerUniqueIndex=str(lidnummer), Credentials={'Account': account, 'Password': paswoord}, NotifyPlayer=mail, Unregister=unregister)
            else:
                raise ValueError("Inschrijving enkel: lijsten van lidnummers gegeven")

        print('Inschrijving voor ', persoon, ' (', lidnummer, ') in ', tornooi, ' in reeks ', reeks, ' is gelukt.')
    except ValueError as ve:
        print(f"Caught an error: {ve}")
    except zeep.exceptions.Fault as fault:
        print(f"Caught a zeep Fault: {fault}")


def InschrijvingNaam(naam, tornooi, reeks=None, mail=True, dubbel=False, unregister=False, check=False):
    """Schrijf een speler in voor een tornooi via de VTTL API (op basis van naam).

    Zoekt het lidnummer op via de VTTL-ledenexport en delegeert vervolgens
    naar de SOAP-API.

    Args:
        naam (str | list[str]): Volledige naam (achternaam voornaam) van de
            speler.  Bij een dubbel een lijst van twee namen.
        tornooi (str): Naam van het tornooi zoals vermeld in de VTTL API.
        reeks (str, optional): Naam van de reeks.  Verplicht.
        mail (bool, optional): Indien ``True`` ontvangt de speler een
            bevestigingsmail.  Standaard ``True``.
        dubbel (bool, optional): Indien ``True`` wordt een dubbelinschrijving
            gedaan; ``naam`` moet dan een lijst zijn.  Standaard ``False``.
        unregister (bool, optional): Indien ``True`` wordt de inschrijving
            ongedaan gemaakt.  Standaard ``False``.
        check (bool, optional): Indien ``True`` wordt de API-aanroep
            overgeslagen (droge run).  Standaard ``False``.

    Raises:
        ValueError: Als ``dubbel=True`` maar ``naam`` geen lijst is, of
            omgekeerd.
        zeep.exceptions.Fault: Bij een API-fout van de VTTL-server.
    """

    export, clubs = mailroutines.getExport()
    if isinstance(naam, list):
        lidnummer = [export[export['naam_combi'] == w.lower()]['Lidnummer'].iloc[0] for w in naam]
    else:
        lidnummer = export[export['naam_combi'] == naam.lower()]['Lidnummer'].iloc[0]

    client, input_dict = _create_client()
    account, paswoord = _get_credentials()
    index_tornooi, index_reeks = _lookup_tournament_indices(input_dict, tornooi, reeks)

    try:
        if dubbel:
            if isinstance(naam, list):
                if not check:
                    response = client.service.TournamentRegister(TournamentUniqueIndex=index_tornooi, SerieUniqueIndex=index_reeks, PlayerUniqueIndex=lidnummer, Credentials={'Account': account, 'Password': paswoord}, NotifyPlayer=mail, Unregister=unregister)
            else:
                raise ValueError("Inschrijving dubbel: naam is geen lijst")
        else:
            if isinstance(naam, str):
                if not check:
                    response = client.service.TournamentRegister(TournamentUniqueIndex=index_tornooi, SerieUniqueIndex=index_reeks, PlayerUniqueIndex=str(lidnummer), Credentials={'Account': account, 'Password': paswoord}, NotifyPlayer=mail, Unregister=unregister)
            else:
                raise ValueError("Inschrijving enkel: lijsten van namen gegeven")

        print('Inschrijving voor ', naam, ' (', lidnummer, ') in ', tornooi, ' in reeks ', reeks, ' is gelukt.')
    except ValueError as ve:
        print(f"Caught an error: {ve}")
    except zeep.exceptions.Fault as fault:
        print(f"Caught a zeep Fault: {fault}")
