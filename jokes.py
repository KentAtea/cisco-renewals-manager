"""v1.25.1 (issue #24): Dagens joke – lokal samling af originale danske jokes.

Ejerens beslutning 21-10-2026: ingen ekstern kilde (ingen verificeret dansk kilde med tilladelse til automatisk hentning).
Samme joke hele dagen (dansk dato), og ingen gentagelse inden for mindst 90 dage: jokes vises i fast rækkefølge én pr. dag,
så en joke tidligst kommer igen efter len(JOKES) dage (mindst 120). Rækkefølgen fletter emnerne, så to dage i træk ikke
har samme emne. Alle jokes skal passe til en arbejdsplads: ingen personer, grupper, kunder eller følsomme emner.
"""
import datetime

import dktime

# (emne, joke)
_RAW = [
    ('møder', 'Mødet kunne have været en mail. Mailen kunne have været et ja. Jaet kom aldrig.'),
    ('møder', 'Vi holdt et møde om, hvorfor vi holder så mange møder. Konklusionen blev et opfølgningsmøde.'),
    ('møder', 'Dagsordenen havde fire punkter. Vi nåede punkt ét og en god snak om weekenden.'),
    ('møder', '"Kan alle se min skærm?" er dagens mest stillede spørgsmål og mindst besvarede.'),
    ('møder', 'Jeg har slået lyden fra på mødet. Det var først, da jeg grinede, at jeg opdagede, at kameraet var tændt.'),
    ('møder', 'Et kvarters møde er en myte, ligesom en kort kø i kantinen fredag.'),
    ('møder', 'Jeg booker altid mødelokalet en time ekstra. Den ekstra time hedder "vi skal lige finde HDMI-kablet".'),
    ('møder', '"Lad os tage det offline" betyder på dansk: vi mødes igen i næste uge og siger det samme.'),
    ('møder', 'Hvad kalder man et møde uden slides? En samtale. Det er sjældent set i naturen.'),
    ('møder', 'Jeg sagde "kort spørgsmål" på mødet. Tre kvarter senere var spørgsmålet stadig ikke kort.'),
    ('kaffe', 'Jeg spurgte kaffemaskinen, om den også var træt af mandage. Den svarede ved at gå i afkalkning.'),
    ('kaffe', 'Kaffe er ikke en vane. Det er en del af min driftsaftale.'),
    ('kaffe', 'Kaffemaskinen har bedre oppetid end de fleste systemer. Den har bare ingen SLA, når bønnerne slipper op.'),
    ('kaffe', 'Jeg drikker kun én kop kaffe om dagen. Den bliver bare fyldt op mange gange.'),
    ('kaffe', 'Kaffemaskinen fik ny software. Nu siger den "Klar" fem minutter før, den er klar.'),
    ('kaffe', 'Den sidste i kaffekøen laver ny kande. Derfor er der altid tre, der "lige skal hente noget" i stedet.'),
    ('kaffe', 'Min kaffe og jeg har samme mål om morgenen: at komme varm igennem det første møde.'),
    ('kaffe', 'Jeg prøvede koffeinfri kaffe. Det var som en fornyelse uden kontrakt.'),
    ('kaffe', 'Kaffemaskinen siger "tøm grumsbeholderen". Hele kontoret hører det som "det er ikke mit problem".'),
    ('kaffe', 'Hvorfor er kaffe den bedste kollega? Den spørger aldrig, om man har fået læst mailen.'),
    ('it', 'Min computer genstartede for at installere opdateringer. Jeg genstartede for at installere kaffe.'),
    ('it', 'Min adgangskode skal have stort bogstav, tal og tegn. Jeg har prøvet "Fredag!2". Den blev afvist som for optimistisk.'),
    ('it', 'Statuslinjen stod på 99 % i ti minutter. Den havde åbenbart også svært ved at sige farvel.'),
    ('it', 'Det tager ét sekund at trykke "Udskyd opdatering" og tre uger at indse, at man burde have gjort det.'),
    ('it', 'Jeg har tolv faner åbne i browseren. Ni af dem er der, fordi jeg "lige skal kigge på dem senere".'),
    ('it', 'IT siger, at problemet sidder mellem stolen og tastaturet. Jeg har derfor flyttet stolen.'),
    ('it', 'Min bærbare kører så langsomt, at den har nået at blive forældet under opstarten.'),
    ('it', 'Vi flyttede alt til skyen. Nu kan jeg miste mine filer fra hvor som helst i verden.'),
    ('it', 'Jeg navngav mit WiFi "Søg ikke her". Nu kan ingen finde det. Inklusive mig.'),
    ('it', 'Den bedste backup er den, man har testet. Den næstbedste er den, man håber på.'),
    ('netværk', 'Hvorfor tog switchen altid den første plads i køen? Den var født til at forwarde.'),
    ('netværk', 'Hvad siger en router, når den er træt? "Jeg tager lige et hop mere, og så går jeg i seng."'),
    ('netværk', 'Kabelbakken under bordet er kontorets svar på en jungle. Ingen går derind uden lommelygte.'),
    ('netværk', 'Serienummeret står altid på bagsiden af udstyret, der sidder øverst i racket, i mørke.'),
    ('netværk', 'Hvorfor var VLAN\'et altid alene til frokost? Det var blevet segmenteret.'),
    ('netværk', 'Mit hjemmenetværk er så stabilt, at det kun falder ud under videomøder.'),
    ('netværk', 'Firewallen og jeg har det fælles, at vi begge siger nej til det meste før kl. 9.'),
    ('netværk', 'Hvad sagde pakken til routeren? "Du er min eneste vej ud herfra."'),
    ('netværk', 'Latens er, når man fortæller en joke på et videomøde og griner alene i to sekunder.'),
    ('netværk', 'Hvorfor flyttede accesspointet til loftet? Det ville have bedre dækning i livet.'),
    ('fornyelser', 'Min kunde spurgte, om fornyelsen kunne vente til næste år. Jeg sagde ja – den hedder bare "udløbet" i mellemtiden.'),
    ('fornyelser', 'Cisco-kontrakten og jeg har noget til fælles: Vi bliver begge fornyet lige før deadline.'),
    ('fornyelser', 'En kontrakt uden slutdato er som en kaffekop uden bund: et fint koncept, men det holder ikke.'),
    ('fornyelser', 'Hvad er forskellen på en fornyelse og en overraskelse? Ca. 90 dages forvarsel.'),
    ('fornyelser', 'Jeg satte status til "I gang". Så lød det, som om jeg vidste, hvad der skulle ske.'),
    ('fornyelser', 'Fornyelser er som husleje: De kommer hvert år, og man bliver lige overrasket hver gang.'),
    ('fornyelser', 'Min yndlingsstatus er "Booket". Min næstyndlings er "næsten booket". Den findes desværre ikke.'),
    ('fornyelser', 'En udløbsdato er bare kalenderens måde at sige "hej, husker du mig?"'),
    ('fornyelser', 'Jeg har aldrig glemt en fornyelse. Jeg har bare givet nogle af dem ekstra god tid.'),
    ('fornyelser', 'Kvartalets sidste uge: hvor alle fornyelser pludselig bliver vores bedste venner.'),
    ('excel', 'Excel og jeg har et åbent forhold. Den åbner, når den har lyst.'),
    ('excel', 'Jeg lavede et filter i regnearket. Nu kan jeg ikke finde noget, men det ser meget organiseret ud.'),
    ('excel', 'Hvorfor blev cellen sur? Den var blevet flettet uden at blive spurgt.'),
    ('excel', 'Mit regneark har så mange faner, at det har fået sin egen menu.'),
    ('excel', '"#VÆRDI!" er Excels måde at sige: "Jeg ved godt, hvad du mente, men jeg gør det ikke."'),
    ('excel', 'Den mest brugte formel i virksomheden er stadig =SUM og et håb.'),
    ('excel', 'Jeg farvede alle vigtige celler gule. Nu er hele arket gult, og intet er vigtigt.'),
    ('excel', 'Pivottabeller er som yoga: Alle siger, at det er godt for en, men få tør prøve.'),
    ('excel', 'Hvad sagde kolonne A til kolonne B? "Lad os holde os på linje."'),
    ('excel', 'Jeg har gemt filen som "Endelig_v7_rigtig_endelig.xlsx". Det føles stærkt endeligt.'),
    ('mail', 'Jeg sendte en mail med "vedhæftet fil". Filen er stadig på vej. Den tager den naturskønne rute.'),
    ('mail', '"Svar alle" er den hurtigste måde at lære alle i virksomheden at kende.'),
    ('mail', 'Min indbakke er som et køleskab: Jeg åbner den hele tiden i håb om, at der er kommet noget nyt.'),
    ('mail', '"Jf. min tidligere mail" er kontordansk for "nu prøver jeg igen, pænt".'),
    ('mail', 'Mit fraværsbesked er den bedste tekst, jeg har skrevet. Ingen læser den, mens jeg er her.'),
    ('mail', 'Jeg har nul ulæste mails. Jeg har bare 412, der er markeret som læst.'),
    ('mail', 'Den sværeste del af en mail er ikke indholdet. Det er at vælge mellem "Hej" og "Hej igen".'),
    ('mail', 'Jeg skrev "Kort fortalt" i starten af mailen. Det var ikke rigtigt, men det var en god intention.'),
    ('mail', 'Hvad sagde mailen til spamfilteret? "Jeg er ikke som de andre."'),
    ('mail', 'Jeg sætter altid "Haster" på mine mails. Så ved modtageren, at jeg har haft travlt med at skrive dem.'),
    ('mandag', 'Mandag er ugens måde at tjekke, om vi stadig kan logge på.'),
    ('mandag', 'Jeg er ikke langsom om mandagen. Jeg kører bare en grundig opstart.'),
    ('mandag', 'Hvorfor er mandag så populær? Den kommer altid lige efter weekenden og tager al æren for ugen.'),
    ('mandag', 'Om mandagen er mit humør i vedligeholdelsesvindue. Forventet oppetid fra kl. 10.'),
    ('mandag', 'Jeg har fundet en kur mod mandage. Den hedder tirsdag.'),
    ('mandag', 'Mandag morgen spørger jeg mig selv: "Hvad var min adgangskode igen?"'),
    ('mandag', 'Mandage ville være bedre, hvis de startede om onsdagen.'),
    ('mandag', 'Min to do-liste om mandagen er optimistisk. Fredagens version er historisk.'),
    ('fredag', 'Fredag eftermiddag: hvor alle mails pludselig kan vente til mandag.'),
    ('fredag', 'Hvad er fredagens yndlingsord? "Lige hurtigt".'),
    ('fredag', 'Jeg har lagt fredagsbaren i kalenderen som "strategisk netværksmøde".'),
    ('fredag', 'Om fredagen kører min produktivitet i energisparetilstand.'),
    ('fredag', 'Fredag kl. 15:59 er tidspunktet, hvor alle systemer beslutter sig for at fejle.'),
    ('fredag', 'Hvorfor elsker kalenderen fredag? Det er den eneste dag, hvor ingen booker møder efter frokost.'),
    ('fredag', 'Fredagsfølelsen starter torsdag eftermiddag og varer til søndag kl. 19.'),
    ('fredag', 'Jeg holder aldrig fri om fredagen. Jeg arbejder bare meget stille.'),
    ('salg', 'En god sælger kan sælge sand i ørkenen. En god Renewal-sælger kan forny det næste år.'),
    ('salg', 'Tilbuddet er sendt. Nu begynder den spændende disciplin: at vente på "vi vender tilbage".'),
    ('salg', '"Vi vender tilbage" er salgets version af "vi ses", når man ikke ved, hvornår.'),
    ('salg', 'Jeg spurgte, om tilbuddet var godt nok. Kunden sagde, det var "interessant". Så gik jeg i gang med version 2.'),
    ('salg', 'Hvorfor tager sælgeren altid trappen? Fordi elevatorpitchen ikke virker uden elevator.'),
    ('salg', 'Rabatter er som kage på kontoret: Alle vil have et stykke, og der er aldrig nok.'),
    ('salg', 'Min pipeline er som en have: Med lidt vand og opmærksomhed vokser der faktisk noget.'),
    ('salg', 'Den bedste tid at følge op på et tilbud var i går. Den næstbedste er nu.'),
    ('salg', 'Jeg kalder det ikke en kold kundekontakt. Jeg kalder det en tidlig fornyelse.'),
    ('salg', '"Kan vi få det lidt billigere?" er det mest stillede spørgsmål efter "Har du set min oplader?"'),
    ('printer', 'Vores printer og jeg har en aftale: Den lader som om, den virker, og jeg lader som om, jeg tror på den.'),
    ('printer', 'Printeren melder papirstop. Den har stoppet mere papir end vores arkiv.'),
    ('printer', 'Hvorfor er printeren altid i dårligt humør? Den har kun toner, ingen melodi.'),
    ('printer', 'Jeg printede et dokument på fire sider. Printeren leverede side to – og et kurs i tålmodighed.'),
    ('printer', 'Printeren har to indstillinger: "virker ikke" og "virker, mens IT kigger".'),
    ('printer', 'Den mest trådløse ting ved vores printer er dens forbindelse til virkeligheden.'),
    ('kontor', 'Jeg har en ryddelig skrivebordspolitik. Rodet ligger bare i skuffen.'),
    ('kontor', 'Hvorfor sætter vi altid kage på det fælles bord? Fordi det er det eneste møde, alle møder op til.'),
    ('kontor', 'Termostaten på kontoret har to tilstande: for koldt og for varmt.'),
    ('kontor', 'Jeg prøvede et hæve-sænkebord. Nu står jeg op for at sætte mig ned.'),
    ('kontor', 'Plantepasningen på kontoret fungerer efter princippet: Den, der ser den visne, vander den.'),
    ('kontor', 'Den fælles kalender er som et puslespil, hvor alle brikker vil ligge kl. 10 tirsdag.'),
    ('kontor', 'Støjreducerende hovedtelefoner er det moderne kontors "forstyr ikke"-skilt.'),
    ('kontor', 'Hvorfor gik kontorstolen i terapi? Den følte, at alle bare brugte den.'),
    ('kontor', 'Opvaskemaskinen på kontoret er tom, når man skal sætte noget ind, og fuld, når man skal tømme den. Det er fysik.'),
    ('kontor', 'Post-it-sedler er kontorets hukommelse. Indtil limen giver op.'),
    ('ferie', 'Jeg holdt ferie og tjekkede ikke mail. Det var den mest produktive uge for min indbakke.'),
    ('ferie', 'Første dag efter ferien er som at logge ind på et nyt system med gammel adgangskode.'),
    ('ferie', 'Min fraværsbesked lovede, at jeg svarer, når jeg kommer tilbage. Den nævnte ikke hvilket år.'),
    ('ferie', 'Ferieplanlægning på kontoret er det eneste projekt, der altid bliver færdigt til tiden.'),
    ('ferie', 'Jeg tog på ferie for at koble af. Min telefon tog med for at koble på.'),
    ('ferie', 'Efter tre ugers ferie havde jeg 300 mails. 299 af dem havde løst sig selv.'),
    ('vejret', 'Dansk sommer er, når regnen er lidt varmere.'),
    ('vejret', 'Hvorfor taler danskere altid om vejret? Fordi det skifter emne oftere end vi gør.'),
    ('vejret', 'Prognosen sagde "skiftende skydække". Ligesom min kalender.'),
    ('vejret', 'Jeg cykler til arbejde i al slags vejr. I dag var det "modvind begge veje".'),
    ('vejret', 'Hvad har vejret og kvartalsprognosen til fælles? Begge er sikre, indtil de ikke er det.'),
    ('vejret', 'Der findes ikke dårligt vejr, kun dårligt WiFi i mødelokalet ved vinduet.'),
    ('tal', 'Prognosen viste en flot kurve. Så opdagede vi, at akserne var byttet om.'),
    ('tal', 'Et regnestykke med valutakurs er som vejrudsigten: rigtigt i dag, spændende i morgen.'),
    ('tal', 'Statistisk set er 100 % af alle deadlines kommet tættere på, mens du læste denne joke.'),
    ('tal', 'Jeg er god til hovedregning. Jeg er bare endnu bedre til lommeregneren.'),
    ('tal', 'Budgettet går op, hvis man ikke kigger for grundigt på det.'),
    ('tal', 'Jeg talte til ti, før jeg svarede på mailen. Jeg nåede til 400 i alt den dag.'),
    ('tal', 'Kvartalet har tre måneder. Den sidste føles som seks.'),
    ('tal', 'Afrunding er kunsten at få tallene til at se ud, som om de har planlagt det.'),
]


def _interleave(raw):
    """Fast rækkefølge, der skifter emne fra dag til dag (round robin over emnerne)."""
    groups = {}
    for topic, text in raw:
        groups.setdefault(topic, []).append(text)
    order, topics = [], list(groups)
    while any(groups.values()):
        for t in topics:
            if groups[t]:
                order.append((t, groups[t].pop(0)))
    return order


JOKES = _interleave(_RAW)
ANCHOR = datetime.date(2026, 1, 1)


def for_day(day):
    """Dagens joke for en dansk dato."""
    return JOKES[(day - ANCHOR).days % len(JOKES)][1]


def today(utc_now=None):
    return for_day(dktime.today(utc_now))
