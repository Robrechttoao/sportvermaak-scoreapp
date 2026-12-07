# Opdracht: rangschikking berekenen in de planner

Dit document is bedoeld voor Claude Code. Het beschrijft wat er gebouwd moet worden, waarom, en in welke volgorde. De opdrachtgever (Dominiek) werkt in het Nederlands en wil alles stap voor stap, in gewone taal.

## 0. Hoe je moet werken

- **Lees eerst de code** van de planner (map `planner/`) en van de score-app (map `scoreapp/`). Geef een korte samenvatting van wat er al bestaat, vooral bij de punten in sectie 8, voordat je iets wijzigt.
- **Kleine stappen.** Doe één stuk, laat het testen, ga dan verder. Vraag bevestiging bij elke beslissing die hieronder niet vastligt.
- **Leg uit in gewone taal** wat je doet en waarom. Bij elke console-opdracht op PythonAnywhere: zeg hoeveel commando's de stap bevat en of ze één voor één of samen moeten worden ingevoerd, en zeg op welke account.
- **Back-up vóór elke wijziging aan de databank.** Er is er al een gemaakt op 7 december 2026 (`~/backups/sportvermaak_voor_uitslagen_20261207_1020.db`). Maak een nieuwe voor je tabellen of kolommen toevoegt.
- **Geen wachtwoorden of sleutels in de code.** De score-app staat in een openbare repository (GitHub Pages). Sleutels worden in de app zelf ingetypt en in `localStorage` bewaard, niet in de broncode.
- **Een lopende match mag nooit afhangen van de planner.** Als PythonAnywhere of het internet uitvalt, moet de score-app gewoon verder kunnen spelen.
- **Er is nog geen enkele echte match gespeeld.** Er is dus geen bestaande data om om te zetten, en testen kan veilig met testdata.
- **Deployen:** het PythonAnywhere-account is gratis (geen SSH). Code gaat via GitHub: push, dan in de Bash-console `git pull` in de gekloonde map, dan de web-app herladen via het tabblad Web. De databank (`~/data/sportvermaak.db`) staat niet in Git (`*.db` is genegeerd), dus databankwijzigingen moeten op de server zelf gebeuren, bij voorkeur met een herhaalbare (idempotente) aanmaakfunctie in de code (`CREATE TABLE IF NOT EXISTS`, `ALTER TABLE` alleen als de kolom ontbreekt).

## 1. Achtergrond

Biljartclub Sport & Vermaak: 8 tot 10 spelers, ongeveer om de twee weken op zaterdagavond, één tafel, wie aanwezig is speelt, elke speler speelt 2 matchen.

- **Planner:** Flask-app op PythonAnywhere (SQLite). Spelers, seizoenen, speeldagen, speelavond (aanwezigheid), matchen, voorstel voor indeling, login.
- **Score-app:** één HTML-bestand met `stats.js` (JavaScript), draait in een gewone browser op een pc met scherm. Bediening met presenter (Tab = einde beurt, lang naar beneden = ongedaan maken).

Op de even speeldagen worden de matchen van ronde 2 samengesteld volgens de rangschikking.

## 2. Huidige databank (planner)

```sql
CREATE TABLE spelers (id INTEGER PRIMARY KEY AUTOINCREMENT, naam TEXT NOT NULL UNIQUE, korte_naam TEXT, tsg REAL NOT NULL DEFAULT 0, target INTEGER NOT NULL DEFAULT 50, tsg_eerste_zes REAL, target_eerste_zes INTEGER, actief INTEGER NOT NULL DEFAULT 1, voornaam TEXT, achternaam TEXT NOT NULL DEFAULT '');
CREATE TABLE aanwezigheid (id INTEGER PRIMARY KEY AUTOINCREMENT, speeldag_id INTEGER NOT NULL REFERENCES speeldagen(id), speler_id INTEGER NOT NULL REFERENCES spelers(id), volgorde INTEGER NOT NULL, betaald INTEGER NOT NULL DEFAULT 0, klassement INTEGER, UNIQUE (speeldag_id, speler_id));
CREATE TABLE matchen (id INTEGER PRIMARY KEY AUTOINCREMENT, speeldag_id INTEGER NOT NULL REFERENCES speeldagen(id), ronde INTEGER NOT NULL, volgorde INTEGER NOT NULL, speler1_id INTEGER NOT NULL REFERENCES spelers(id), speler2_id INTEGER NOT NULL REFERENCES spelers(id), target1 INTEGER NOT NULL, target2 INTEGER NOT NULL, status TEXT NOT NULL DEFAULT 'gepland');
CREATE TABLE seizoenen (id INTEGER PRIMARY KEY AUTOINCREMENT, naam TEXT NOT NULL UNIQUE, actief INTEGER NOT NULL DEFAULT 0);
CREATE TABLE speler_seizoen (seizoen_id INTEGER NOT NULL REFERENCES seizoenen(id), speler_id INTEGER NOT NULL REFERENCES spelers(id), tsg REAL NOT NULL, target INTEGER NOT NULL, tsg_eerste_zes REAL, target_eerste_zes INTEGER, actief INTEGER NOT NULL, PRIMARY KEY (seizoen_id, speler_id));
CREATE TABLE speeldagen (id INTEGER PRIMARY KEY AUTOINCREMENT, seizoen_id INTEGER NOT NULL DEFAULT 1 REFERENCES seizoenen(id), volgnummer INTEGER NOT NULL, datum TEXT NOT NULL, UNIQUE (seizoen_id, volgnummer));
CREATE TABLE uitslagen (match_id INTEGER PRIMARY KEY REFERENCES matchen(id), score1 INTEGER NOT NULL, score2 INTEGER NOT NULL, beurten1 TEXT NOT NULL, beurten2 TEXT NOT NULL, hoogste1 INTEGER NOT NULL DEFAULT 0, hoogste2 INTEGER NOT NULL DEFAULT 0, wit INTEGER NOT NULL, winnaar INTEGER NOT NULL, eerste_target INTEGER, ontvangen_op TEXT NOT NULL);
CREATE TABLE lopende_stand (match_id INTEGER PRIMARY KEY REFERENCES matchen(id) ON DELETE CASCADE, stand TEXT NOT NULL, bijgewerkt_op TEXT NOT NULL);
CREATE TABLE back_ups (id INTEGER PRIMARY KEY AUTOINCREMENT, gemaakt_op TEXT NOT NULL, bestand TEXT NOT NULL, aantal_uitslagen INTEGER NOT NULL DEFAULT 0, bron TEXT NOT NULL DEFAULT 'knop', gedownload INTEGER NOT NULL DEFAULT 0);
CREATE TABLE uitslag_logboek (id INTEGER PRIMARY KEY AUTOINCREMENT, match_id INTEGER NOT NULL, gewijzigd_op TEXT NOT NULL, soort TEXT NOT NULL, omschrijving TEXT NOT NULL, oud TEXT, nieuw TEXT, reden TEXT);
CREATE TABLE instellingen (sleutel TEXT PRIMARY KEY, waarde TEXT NOT NULL);
```

Opmerkingen:
- `uitslagen` bestaat al. Controleer hoe `beurten1` en `beurten2` (tekst) zijn opgebouwd (vermoedelijk een lijst met de punten per beurt, waarvan het aantal items het aantal beurten is), wat `wit` en `winnaar` betekenen (1/2 of een speler-id) en welke speler `score1` is (de eerstgenoemde speler van de planner, of de speler met wit).
- `aanwezigheid.klassement` is vermoedelijk de handmatige positie per avond. Die wordt vervangen door de berekende stand (sectie 5).
- Of de score-app uitslagen al naar de planner stuurt (`uitslagen`, `lopende_stand`), moet je zelf in de code nagaan en melden.

## 3. Doel

De **planner is de enige plaats waar de rangschikking berekend wordt.** De score-app rekent niets meer zelf uit. Daardoor staan de regels maar op één plaats, en kunnen planner en score-app nooit verschillen.

```
Score-app --uitslag van een voltooide match--> Planner (bewaart, rekent de rangschikking)
Score-app <--rangschikking en spelerdetails, enkel als erom gevraagd wordt-- Planner
```

## 4. Rekenregels (overgenomen uit het Excelbestand van de club)

Per speler per match:

- **Gewonnen** = de speler heeft zijn target gehaald (`score >= target`). Haalt ook de tweede speler zijn target in de nabeurt, dan is dat een **gelijkspel**: beide spelers tellen als gewonnen.
- **Gemiddelde gehaald** = `beurten <= 20` EN `score / beurten >= target / 20`. Bij 0 beurten is het gemiddelde 0.
- Matchpunten:
  - gewonnen en gemiddelde gehaald (voor een winnaar komt dat neer op: in 20 beurten of minder) = **4**
  - verloren en gemiddelde gehaald = **3**
  - gewonnen en gemiddelde niet gehaald (meer dan 20 beurten) = **2**
  - verloren en gemiddelde niet gehaald = **1**

De getallen 4, 3, 2 en 1 zijn de standaardwaarden en moeten **instelbaar per seizoen** zijn (sectie 6). Het getal **20** is vast en staat in de code op één plaats (het wordt gebruikt voor zowel het maximum aantal beurten als het deelgetal in "target gedeeld door 20").

Dezelfde twee spelers kunnen op dezelfde avond twee keer tegen elkaar spelen. Beide matchen tellen mee, er komt **geen** controle op dubbele matchen.

**Testgevallen** (uit het Excelbestand van de club):
- Robrecht (target 37) tegen Thomas (target 20), score 37-0, elk 5 beurten: Robrecht 4 punten, Thomas 1 punt.
- Nicolas (target 20) tegen Dominiek (target 26), score 2-26, elk 6 beurten: Dominiek 4 punten, Nicolas 1 punt.
- Voeg zelf testen toe voor: winst na meer dan 20 beurten (2 punten), verlies met gemiddelde gehaald (3 punten), gelijkspel (beiden 4, zolang de beurten niet boven 20 liggen).

## 5. Berekening van de rangschikking

Bouw één functie die de stand berekent voor een seizoen "tot en met speeldag X" (op volgnummer).

- Alleen voltooide matchen (er is een uitslag) van speeldagen met `volgnummer <= X` tellen mee.
- Per speler: de matchpunten per speeldag (de som van de matchen die dag), en het totaal.
- Sorteer op totaal aflopend. Bij gelijk aantal punten: **nog niet beslist**. Gebruik voorlopig dezelfde positie en sorteer verder alfabetisch. Meld dit als open punt. De puntentelling wordt later nog eens herbekeken.
- Spelers zonder matchen staan er met 0 punten bij.

**Even speeldagen en ronde 2:** de indeling van ronde 2 gebruikt de stand "tot en met de vorige speeldag" (`volgnummer - 1`). De matchen van de avond zelf (ronde 1) tellen dus **niet** mee voor die indeling. Na de avond tellen ze wel mee voor de rangschikking. Dit vervangt de handmatige positie in `aanwezigheid.klassement`. De regel blijft gelden dat de indeling altijd met de hand aanpasbaar is, en dat ronde 2 pas definitief wordt als iedereen er is. Zoek in de bestaande code hoe "even speeldag" nu bepaald wordt en gebruik dezelfde definitie.

## 6. Instellingenpagina voor de punten (per seizoen)

- Nieuwe pagina in de planner met de **vier puntenwaarden per seizoen**.
- Een nieuw seizoen start met een kopie van de waarden van het vorige seizoen (of 4, 3, 2, 1 als er geen vorig is).
- Een wijziging in een **lopend** seizoen is meteen zichtbaar in de rangschikking van dat seizoen.
- Instellingen van een **afgesloten** seizoen zijn alleen-lezen.
- Voorstel voor opslag: tabel `klassement_regels(seizoen_id PRIMARY KEY, punten_winst_binnen, punten_verlies_gemiddelde, punten_winst_boven, punten_verlies_boven)`. Pas de namen aan als dat beter past bij de code.

## 7. Pagina Rangschikking in de planner

- Alleen zichtbaar voor wie ingelogd is (alleen de planner kijkt; sommige leden hebben geen smartphone, dus geen openbare pagina).
- **Bovenaan een knop per seizoen**, opgebouwd uit de tabel `seizoenen`. Komt er een seizoen bij, dan komt er automatisch een knop bij. Het lopende seizoen staat standaard open.
- Inhoud zoals het klassement in de score-app: titel met seizoen, een rij per speler, per speeldag de matchpunten, tussentotaal en eindtotaal. Optioneel een keuze "stand na speeldag X".
- Toon "bijgewerkt op ...".
- Een knop **Kopieer afbeelding voor WhatsApp**: maakt een PNG van de rangschikking en zet die op het klembord (`navigator.clipboard.write` met `ClipboardItem` van type `image/png`, werkt op https in Chrome en Edge op de pc). Op een telefoon is dat onbetrouwbaar (vooral iPhone), dus voeg een knop **Delen of opslaan** toe (Web Share API met bestand, anders de PNG downloaden). Bepaal zelf welke aanpak het beste werkt (afbeelding in de browser tekenen of op de server). Een eventuele bibliotheek moet als bestand in het project staan, niet via een CDN.
- Een pagina met **spelerdetails** per speler: per match de speeldag, tegenstander, datum, punten, beurten, hoogste reeks, gewonnen, gemiddelde en matchpunten, plus totalen en percentages. Gebruik de kolommen van `generateExcelStylePlayerDetail` in `scoreapp/stats.js` als voorbeeld. De score-app toont ze ook (sectie 9), uit dezelfde berekening.

## 8. Seizoen afsluiten en bevriezen

- Knop **Seizoen afsluiten** (met bevestiging, met de hand, niet automatisch).
- Bij afsluiten wordt de eindrangschikking **één keer** berekend en bewaard, samen met de gebruikte puntenwaarden en het tijdstip. Voorstel: kolommen `afgesloten` en `afgesloten_op` bij `seizoenen`, en een tabel `klassement_bevroren(seizoen_id PRIMARY KEY, gemaakt_op, regels, stand)` met `regels` en `stand` als JSON.
- Voor een afgesloten seizoen toont de pagina altijd de bewaarde stand. Latere wijzigingen van regels, of een achteraf aangepaste of verwijderde uitslag, mogen die stand niet meer veranderen. Overweeg uitslagen van een afgesloten seizoen te blokkeren of een duidelijke waarschuwing te geven, en noteer wijzigingen in `uitslag_logboek`.
- Knop **Heropenen** (met bevestiging) voor het geval er per ongeluk is afgesloten. Leg dat vast in het logboek.

## 9. De score-app aanpassen

Voor je begint: controleer welke versie van de score-app in de repository staat. In een eerdere werksessie zijn de volgende aanpassingen met de hand in `index.html` en `stats.js` aangebracht. Ze moeten in de repository staan, anders eerst bijwerken:
- Google Sheets, GitHub-lezen en Apps Script verwijderd; alle opslag loopt via `saveStateToStorage()`; back-up exporteren en terugzetten naar een `.json`-bestand.
- Na het kiezen van de witte bal heten de spelers "Speler wit" en "Speler geel". Intern blijft `p1` altijd de speler met wit, en `p2` de speler met geel, na `startMatch`. `originalP1` en `originalP2` bewaren de volgorde bij het aanmaken van de match, `whitePlayer` bewaart wie wit had.
- Bij het einde van de match worden `p1Won`, `p2Won` en `winner` opgeslagen (`winner` is de naam, of `Gelijkspel`).
- De matchpuntenregels in `stats.js` zijn aangepast aan sectie 4. Ze dienen als referentie, maar worden vervangen.
- Seizoenen en speeldagen kunnen in de score-app worden aangemaakt (`seizoenId` bij speeldagen en matchen, keuzelijst met speeldagen van het actieve seizoen op het beginscherm).
- De spraak is uitgezet, het Archief-tabblad is weg.

Wat er nu verandert:
1. **De score-app stuurt elke voltooide match naar de planner** (scores, targets, aantal beurten en de beurten zelf, hoogste reeks, wie wit had, speeldag en seizoen). Zet de gegevens correct om naar de volgorde van de planner (`speler1`/`speler2`, `score1`/`score2`), want in de score-app is `p1` na de start altijd de witte speler. Bij mislukken: onthouden in een wachtrij in `localStorage` en later opnieuw proberen, zoals het patroon dat al bestaat voor de lopende stand. Controleer eerst wat er al is.
2. **De score-app haalt de rangschikking en de spelerdetails op bij de planner**, alleen wanneer de gebruiker die pagina opent. Bewaar de laatst ontvangen versie in `localStorage`, toon "bijgewerkt op ..." en laat die versie zien als de planner niet bereikbaar is.
3. **Verwijder in de score-app** de lokale berekening van de rangschikking (`berekenExactMacroKlassement` en wat daarbij hoort), en het aanmaken van seizoenen en speeldagen. Seizoenen, speeldagen en de matchen komen uit de planner. Spelerdetails en statistieken blijven in de score-app zichtbaar, maar uit de planner-gegevens.
4. Toegang: de planner weigert verzoeken zonder geheime sleutel. De sleutel wordt in de beheerpagina van de score-app ingetypt en in `localStorage` bewaard, nooit in de code.

## 10. Voorgestelde volgorde

1. Nagaan wat er al bestaat (sectie 2 en 9) en dat samenvatten.
2. Back-up van de databank, daarna de nieuwe tabellen en kolommen (`klassement_regels`, bevroren stand, `afgesloten`), herhaalbaar aangemaakt.
3. De score-app laat uitslagen betrouwbaar doorsturen, met opnieuw proberen.
4. Instellingenpagina voor de punten per seizoen.
5. De berekening "tot en met speeldag X", met tests uit sectie 4, en de pagina Rangschikking met knoppen per seizoen.
6. Seizoen afsluiten, bevriezen en heropenen.
7. Indeling van ronde 2 op de stand van vóór die speeldag.
8. De spelerdetails in de planner, en de score-app laten ophalen in plaats van zelf berekenen.
9. De afbeelding en de knoppen voor kopiëren en delen.

## 11. Nog open

- De volgorde bij gelijk aantal punten.
- De puntentelling wordt later nog eens herbekeken. Houd die dus gemakkelijk aanpasbaar, op één plaats.
- Vanaf wanneer het "seizoen afgelopen" is, blijft een bewuste handeling van de planner.
