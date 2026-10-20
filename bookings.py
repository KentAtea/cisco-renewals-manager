"""Faktiske bookinger (forberedt i v1.21.2 – beregner endnu intet).

Programmet skelner mellem to målemetoder, som aldrig må blandes:

  Fornyelsespipeline  – fordelt efter UDLØBSDATO (FYRR/PYRR, prognose, kvartalsmål, konkurrence i dag).
                        En aftale, der udløber i januar 2027, ligger i FY27 Q2, uanset hvornår den bestilles.
  Faktiske bookinger  – fordelt efter BOOKINGDATO (salgsresultater, bookingmål, fremtidig konkurrence).
                        Samme aftale booket i oktober 2026 tæller i FY27 Q1.

Faktiske bookinger må kun beregnes ud fra et verificeret datagrundlag med mindst felterne i REQUIRED.
Udløbsdatoen, en status som "Booket" eller tidspunktet, hvor programmet opdagede et statusskift,
er IKKE en bookingdato eller en bookingværdi og må aldrig bruges som sådan.

Ingen af de nuværende kilder (PMC-arket, CCW-R LineDetails, Navision-feltet "Servicetilstand") har
bookingdato og bookingværdi – se Bookingdata_undersøgelse i projektets dokumenter. Derfor returnerer
summary() altid available=False, indtil en verificeret kilde er bygget og godkendt.
"""
# Felter, en verificeret bookingkilde skal have, før programmet må vise faktiske bookingtal.
REQUIRED = {
    'booking_ref': 'Entydig reference (fx Ciscos salgsordre/SO-nummer eller Navision-ordrenummer)',
    'booking_date': 'Faktisk bookingdato',
    'amount': 'Faktisk bookingværdi',
    'currency': 'Valuta for bookingværdien',
    'customer_key': 'Kobling til kunden (End Customer ID eller debitornummer)',
    'owner': 'Medarbejder, der har booket',
}
# Bør også med: hvilke fornyelseslinjer bookingen dækker (instans/kontrakt), og om den er ændret eller annulleret.
OPTIONAL = {'lines': 'Instans- eller kontraktnumre, bookingen dækker', 'state': 'Aktiv / ændret / annulleret'}

WAITING = 'Afventer verificeret datagrundlag'


def summary(db=None, bounds=None, owner=None):
    """Faktiske bookinger i de valgte kvartaler.

    Ingen verificeret kilde er bygget endnu, så der returneres aldrig tal – kun at de afventer datagrundlaget.
    Når en kilde bygges: fordel efter booking_date (aldrig udløbsdato) og tæl hver booking_ref én gang.
    """
    return {'available': False, 'reason': WAITING, 'missing': list(REQUIRED.values())}
