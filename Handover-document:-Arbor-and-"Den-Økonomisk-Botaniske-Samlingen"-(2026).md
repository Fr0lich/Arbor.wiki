This document is written in Norwegian. Arbor was made as a part of my trainee period at NHM. This is a public version of the handover document as I am finishing my time at NHM (in case the internal handover document is lost)

# Overleveringsdokument: Arbor og Den Økonomisk Botaniske Samlingen (2026)

Dette dokumentet gir en samlet oversikt over hvordan man laster ned, setter opp og bruker programmet **Arbor** med **Den Økonomisk Botaniske Samlingen** ved Naturhistorisk museum (UiO).

Dokumentet er skrevet slik at det skal være nyttig for to målgrupper:
- **Studenter og andre som jobber med den økonomisk botaniske samlingen** som skal gjennomgå objekter i det daglige – uten krav til teknisk bakgrunn.
- **Kuratorer og fremtidige vedlikeholdere** som trenger oversikt over filstruktur, historiske data, og hvordan man eventuelt endrer eller bygger programmet videre.

> **Tips for deg som er ny i Arbor:** Arbor har innebygde interaktive guider – trykk **`F1`** i oppstartsvinduet for hjelp til å laste inn samlingen, og trykk **`F1`** (eller klikk **`HELP`**) inne i hovedvinduet for å prøve trygg *Practice Mode* der ingenting kan endre ekte museumsfiler. Det finnes også detaljerte engelske brukerveiledninger i programmappen (`USER_GUIDE.md` og `MOBILE_COMPANION_USER_GUIDE.md`).

---

## Hurtigstart (TL;DR)

Vil du bare komme raskt i gang? Her er det viktigste på 30 sekunder:

1. **Start programmet:** Dobbeltklikk på `Arbor.exe` (Windows krever **ingen installasjon** – kan lastes ned fra [GitHub Releases](https://github.com/Fr0lich/arbor/releases)).
2. **Velg de 3 kildene ved oppstart (ovenfra og ned):**
   - **Hovedfil (påkrevd):** `Økonomisk_Botanisk_Arbor.xlsx` – la **Profile** stå på `Økonomisk Botanisk`
   - **Bilder:** Velg hele bildemappen **`Øko`**
   - **Historiske data:** `Books.xlsx`
   *(Spør kurator/ansvarlig hvis du er usikker på hvor filene og bildemappen ligger på fellesområdet.)*
3. **Tre regler du alltid må huske:**
   - **Lukk Microsoft Excel** før du åpner eller lagrer i Arbor (`Ctrl + S`).
   - **Kun én person på PC om gangen** mot hovedfilen (skal flere jobbe samtidig, bruk **Mobile Companion** koblet til én felles PC).
   - **Ikke rediger `Books.xlsx`** – den skal kun brukes som lese-referanse i Arbor.
4. **Ny i programmet?**
   - **I oppstartsvinduet (*Project Setup*):** Trykk **`F1`** (eller klikk tipset øverst / **`Help`**-knappen) for en interaktiv steg-for-steg-guide til hvordan du laster inn filene for Den Økonomisk Botaniske Samlingen.
   - **Når samlingen er åpnet:** Trykk **`F1`** (eller **`HELP`** øverst) og start *Part 1: Desktop Basics* i trygg *Practice Mode*.

---

## Innholdsfortegnelse
1. [Hva er Arbor?](#1-hva-er-arbor)
2. [Hva du trenger (GitHub, Excel-filer og bilder)](#2-hva-du-trenger-github-excel-filer-og-bilder)
3. [Systemkrav – hva må være installert på PC-en?](#3-systemkrav--hva-må-være-installert-på-pc-en)
4. [Å bruke Arbor med Den Økonomisk Botaniske Samlingen](#4-å-bruke-arbor-med-den-økonomisk-botaniske-samlingen)
   - [4.1 Viktige kjøreregler (Excel og samtidig bruk)](#41-viktige-kjøreregler-excel-og-samtidig-bruk)
   - [4.2 Slik kommer du i gang](#42-slik-kommer-du-i-gang)
   - [4.3 Mobile Companion – jobb flere samtidig i magasinet](#43-mobile-companion--jobb-flere-samtidig-i-magasinet)
   - [4.4 Innebygd opplæring og hjelp i Arbor (`F1`)](#44-innebygd-opplæring-og-hjelp-i-arbor-f1)
5. [Excel-filene og arkene forklart](#5-excel-filene-og-arkene-forklart)
   - [5.1 Hovedfilen: `Økonomisk_Botanisk_Arbor.xlsx`](#51-hovedfilen-økonomisk_botanisk_arborxlsx)
   - [5.2 Historiske data: `Books.xlsx`](#52-historiske-data-booksxlsx)
   - [5.3 Hvordan `Books.xlsx` brukes i praksis i Arbor](#53-hvordan-booksxlsx-brukes-i-praksis-i-arbor)
   - [5.4 De fysiske protokollbøkene](#54-de-fysiske-protokollbøkene)
6. [For kuratorer og utviklere: Endre koden og bygge nye versjoner](#6-for-kuratorer-og-utviklere-endre-koden-og-bygge-nye-versjoner)
   - [6.1 Hente kildekoden og installere avhengigheter](#61-hente-kildekoden-og-installere-avhengigheter)
   - [6.2 Kjøre programmet fra kildekode](#62-kjøre-programmet-fra-kildekode)
   - [6.3 Kjøre testsuiten](#63-kjøre-testsuiten)
   - [6.4 Bygge ny frittstående `Arbor.exe` (Windows)](#64-bygge-ny-frittstående-arborexe-windows)
   - [6.5 Tilpasse kolonner, profiler eller oppdaterings-repo](#65-tilpasse-kolonner-profiler-eller-oppdaterings-repo)
   - [6.6 Utvikling med AI – hvordan AI-guidene i repoet fungerer](#66-utvikling-med-ai--hvordan-ai-guidene-i-repoet-fungerer)
   - [6.7 Kjent forbedringspunkt for fremtidige utviklere](#67-kjent-forbedringspunkt-for-fremtidige-utviklere)

---

## 1. Hva er Arbor?

**Arbor** er et skrivebordsprogram laget som et praktisk verktøy for å gå gjennom en fysisk museumssamling, dokumentere objektenes tilstand og lagringsplassering, og rette opp feil i dataene som lagres i vanlige Excel-filer (`.xlsx`). I stedet for å bla i enorme regneark med mange kolonner, viser Arbor hvert enkelt objekt som et oversiktlig kort med tilhørende bilder, plassering, registreringsdata og sammenligning mot eldre historiske kataloger.

**Hovedmålet med arbeidet i Arbor** er å ferdigstille et rent, kontrollert og riktig Excel-ark for Den Økonomisk Botaniske Samlingen, slik at samlingen på sikt kan overføres trygt til et samlingsstyringssystem som **Specify**. *(Arbor har også mulighet for å opprette nye Excel-databaser for andre samlinger ved behov, men hovedfokuset er gjennomgang og opprydding av eksisterende samlinger.)*

Når du lagrer i Arbor (`Ctrl + S`), skrives endringene direkte tilbake til den vanlige Excel-filen. Programmet fungerer **100 % offline** (trenger verken internett eller egne databaseservere), og har i tillegg en innebygd mobil-funksjon (*Mobile Companion*) for arbeid ute i magasinet.

*Merk: Kildekoden til Arbor er utviklet ved hjelp av AI-kodeagenter (som Gemini og Claude), og kodebasen inneholder egne AI-guider for fremtidig videreutvikling (se [kapittel 6](#6-for-kuratorer-og-utviklere-endre-koden-og-bygge-nye-versjoner)).*

---

## 2. Hva du trenger (GitHub, Excel-filer og bilder)

For å bruke Arbor med Den Økonomisk Botaniske Samlingen trenger du selve programmet, **to Excel-filer** og **en mappe med bilder** (eventuelt bilder fra nett).

### Laste ned Arbor fra GitHub
- **GitHub-repository:** `https://github.com/Fr0lich/arbor`
- Ferdige programversjoner for Windows (`Arbor.exe`) kan lastes ned under **Releases** på GitHub-siden (eller kopieres fra fellesområdet hvis tilgjengelig).

> **Viktig – kjør `Arbor.exe` fra din egen PC:**  
> Hvis du henter `Arbor.exe` fra et fellesområde, kopier alltid filen over til en lokal mappe på **din egen PC** før du starter den. Arbor lagrer brukerinnstillinger (`user_prefs.json`), opplæringsstatus og logger i samme mappe som programfilen ligger i.

### Filer og mapper på fellesområdet
*(Nøyaktige interne serverstier finnes i det interne overleveringsdokumentet eller fås av kurator/ansvarlig.)*

| Hva | Fil / Mappe | Rolle i Arbor |
| :--- | :--- | :--- |
| **Hoveddatabase (gjeldende)** | `Økonomisk_Botanisk_Arbor.xlsx` | Det nye hovedregnearket som har all oppdatert informasjon og som skal brukes og redigeres. |
| **Historiske databaser** | `Books.xlsx` | Samlefil med eldre versjoner av databasen – brukes som historiske forslag (kun lesing). |
| **Objektbilder (lokale)** | Mappen `Øko` | Mappen med bilder av objektene – velg hele `Øko`-mappen i Arbor. |

> **Viktig om bildemappen:** Når Arbor ber om en bildemappe, skal du bare velge **hele `Øko`-mappen**. Programmet kobler selv riktig bilde til riktig objekt basert på objektnummeret (`ObjectID`). Bilder kan eventuelt også vises fra nett (Unimus) dersom lenker ligger i hovedfilen.

---

## 3. Systemkrav – hva må være installert på PC-en?

Arbor kan kjøres på to måter, avhengig av operativsystem og behov:

### Windows (anbefalt)
- **Hva som trengs:** **Ingenting ekstra må installeres.**
- Arbor leveres som en frittstående Windows-fil (`Arbor.exe`). Du trenger bare å dobbeltklikke på `Arbor.exe` for å starte programmet.
- Det kreves **ikke** Python, administratorrettigheter eller oppsett av databaser.

### macOS og Linux (eller kjøring uten `.exe` på Windows)
Arbor er bygget i Python (med `Tkinter` for brukergrensesnittet) og fungerer derfor også på **macOS** og **Linux**, men på disse systemene må programmet kjøres fra kildekoden:
- **Python 3.10 eller nyere** (Python 3.12 anbefales på Windows).
- Python-pakkene listet i `requirements.txt` (bl.a. `pandas`, `openpyxl`, `pillow`, `flask`, `rapidfuzz` m.fl.).
- **Kun Linux:** Systempakken `python3-tk` må være installert (`sudo apt-get install -y python3-tk`).

*(Se [kapittel 6](#6-for-kuratorer-og-utviklere-endre-koden-og-bygge-nye-versjoner) for nøyaktige installasjonskommandoer.)*

---

## 4. Å bruke Arbor med Den Økonomisk Botaniske Samlingen

Den Økonomisk Botaniske Samlingen består i praksis av tre deler:
1. **`Økonomisk_Botanisk_Arbor.xlsx`** – den gjeldende hoveddatabasen som har all oppdatert informasjon og som skal brukes og redigeres.
2. **`Books.xlsx`** – samlefil med eldre versjoner av databasen, som brukes som historisk oppslagsverk/forslag i Arbor.
3. **`Øko`-mappen** – mappen med bilder av objektene (kan suppleres med eller erstattes av bilder fra nett).

### 4.1 Viktige kjøreregler (Excel og samtidig bruk)
> **1. Kun én bruker på hovedfilen om gangen (på PC):**  
> **To personer kan ikke jobbe samtidig i to separate Arbor-programmer mot den samme Excel-filen.** Hvert skrivebordsprogram leser hele filen inn i minnet og overskriver hele filen når man lagrer – den som lagrer sist vil derfor overskrive endringene til den andre. *(Vil dere jobbe flere samtidig, bruk **Mobile Companion** koblet til én felles PC – se under.)*
>
> **2. Lukk alltid Microsoft Excel før du åpner eller lagrer i Arbor:**  
> Windows låser Excel-filer når de er åpne i Excel. Hvis hovedfilen er åpen i Excel samtidig som du bruker Arbor, vil ikke Arbor få lagret endringene dine før Excel lukkes.

### 4.2 Slik kommer du i gang
1. Start **Arbor** (dobbeltklikk på `Arbor.exe`). *(Trenger du veiledning i oppstartsvinduet? Trykk **`F1`** eller klikk tipset øverst!)*
2. Pek på hovedfilen **`Økonomisk_Botanisk_Arbor.xlsx`**, og la nedtrekksmenyen **Profile** stå på **`Økonomisk Botanisk`** *(Profile styrer hvilke felter, problembokser og historiske kolonner Arbor viser for regnearket – du vil nesten aldri ha behov for å bytte bort fra `Økonomisk Botanisk`)*.
3. Under **Image Source**, velg hele **`Øko`-mappen** som lokal bildemappe.
4. Under **Historical Data (Books)**, koble til **`Books.xlsx`** som historisk kilde, slik at Arbor kan vise forslag og avvik fra eldre databaser.
5. Klikk **`Open Collection →`**, og **husk å lagre jevnlig** med **`Ctrl + S`** (f.eks. før pause og når du er ferdig for dagen). Arbor tar også automatiske sikkerhetskopier i mappen `.arbor_backups/` for å hindre tap av data.

### 4.3 Mobile Companion – jobb flere samtidig i magasinet
Arbor har en innebygd mobilmodus (**Mobile Companion**) som lar deg bruke mobilen til å gjennomgå objekter, registrere skap-/hylleplassering (*Set Shelf*) og sjekke gamle navn mens du går mellom hyllene i magasinet – uten å trenge PC-en med deg.

- **Slik fungerer det:** Du starter *Mobile Companion* via **`MOBILE`**-knappen i Arbor på PC-en (eller direkte fra oppstartsvinduet) og skanner en QR-kode med mobilen – ingen egen app må installeres, alt åpnes i nettleseren på telefonen.
- **Flere personer kan jobbe samtidig:** I motsetning til å åpne hovedfilen på to forskjellige PC-er, kan **flere personer koble mobilene sine til det samme Arbor-programmet på én PC samtidig**. Alle endringer sendes inn til den samme PC-økten (som håndterer samtidige oppdateringer trygt per felt) og lagres samlet til Excel-filen derfra.
- **Fungerer offline i kjeller/magasin:** Hvis mobilen mister dekning i magasinet, lagres endringene midlertidig på telefonen og synkroniseres automatisk så snart dekningen er tilbake (ikke lukk nettleserfanen før den er synkronisert).

### 4.4 Innebygd opplæring og hjelp i Arbor (`F1`)
Du trenger ikke pugge hurtigtaster, statusmerker eller detaljregler fra dette dokumentet – **alt dette ligger innebygd i selve Arbor**:

- **I oppstartsvinduet (*Project Setup*):** Trykk **`F1`** eller klikk **`Help`** for en egen interaktiv guide til å laste inn Den Økonomisk Botaniske Samlingen.
- **Inne i hovedvinduet:** Trykk **`F1`** eller klikk **`HELP`** øverst for å åpne **Arbor Help Center**, som inneholder:
  - **Interactive Tutorials:** En 2-delt introduksjon – *Part 1: Desktop Basics* (3–4 min i trygg *Practice Mode* der ingenting kan ødelegges) og *Part 2: Mobile Companion* (2 min på mobil), samt valgfrie kurs for problemkø og nye samlinger.
  - **Badges & Reference:** Full oversikt over alle fargekodede statusmerker (`[REV]`, `[REV+ERR]`, `[CFCT]` osv.), ICEDIG-koder for manglende/uleselig tekst (`?m`, `?i`), datoformat og 3-veis-regelen for hvordan man melder feil.
  - **User Manuals & Troubleshooting:** Fullstendige brukermanualer for både PC og mobil, samt en egen *«Don't Panic!»*-feilsøkingsguide (f.eks. hvis du vil gjenopprette en sikkerhetskopi).
  - **Keyboard Shortcuts:** Oversikt over hurtigtaster og utskriftsvennlig jukselapp.
  - **Tips ved opplæring av nye:** Under fanen **About & Updates** i Help Center finnes knappen **`Reset Tutorial Checkmarks`**, slik at du kan nullstille opplæringsstatusen når en ny person skal bruke PC-en.

---

## 5. Excel-filene og arkene forklart

Felles for alle arkene er at **`ObjectID`** er nøkkelen som binder all informasjon om samme objekt sammen.

### 5.1 Hovedfilen: `Økonomisk_Botanisk_Arbor.xlsx`

Dette er det nye hovedregnearket med all oppdatert informasjon. Det er **kun denne filen** som redigeres under vanlig arbeid i Arbor. Filen består av følgende ark:

- **`Registration`** *(Hovedkatalogen)*  
  Inneholder selve objektdataene: `ObjectID`, vitenskapelig navn (`Genus`, `Species`, `Author`, `Family` osv.), plantedel, innsamler (`Collector`), innsamlingsdato (`Collection Date`), sted (`Collection Place`), etikett-tekst (`Box Label`) m.m.  
  - Grunnlaget for dette arket ble opprinnelig hentet fra `Books_Accepted`-arket i `Books.xlsx` (se under).
  - Lenker til eventuelle nettbilder hentes også fra kolonner i dette arket.
  - Arbor legger automatisk til en unik sikkerhets-ID (`UID`) per rad for å forhindre at rader blandes sammen.

- **`Observation`** *(Daglig kuratering, status og plassering)*  
  Her lagres alt det daglige kontrollarbeidet du gjør i Arbor:
  - Om objektet er gjennomgått (`Reviewed` = `TRUE`/`FALSE`) og tidspunkt (`ReviewedAt`).
  - Avkrysningsbokser for feil/problemer per felt (f.eks. `Genus_Problem`, `Species_Problem`, `Collector_Problem`, `Box_Label_Problem`) samt `Other_problem` (*Needs Specialist*).
  - Fysisk plassering i samlingen (`Building`, `Floor`, `Cabinet`, `Shelf`, `Stored as`, `Loaned Out`).

- **`Log`** *(Endringslogg)*  
  En automatisk historikk som Arbor fører i bakgrunnen. Hver gang noe endres, lagres tidspunkt, bruker og hva som ble endret. Dette gjør det trygt å jobbe i databasen fordi man alltid kan spore hva som har skjedd.

- **`Unvalidated_Source`** *(Legacy / ikke aktivt i bruk nå)*  
  Et eldre hjelpeark som opprinnelig var ment for uverifiserte notater/transkripsjoner. Funksjonaliteten er per i dag deaktivert (legacy), men arket og tilhørende struktur finnes fortsatt dersom noen senere ønsker å gå gjennom koden og aktivere funksjonen igjen.

> **Merknad om `Photo`-arket:** I noen eldre oppsett eller i koden kan et ark kalt `Photo` være nevnt. Dette er **ikke lenger nødvendig** for Den Økonomisk Botaniske Samlingen, fordi lokale bilder hentes direkte fra `Øko`-mappen og nettbilde-lenker ligger i `Registration`-arket.

---

### 5.2 Historiske data: `Books.xlsx`

> **VIKTIG – Ikke rediger `Books.xlsx`!**  
> `Books.xlsx` er kun ment som en **historisk referansefil** og skal **ikke redigeres**. Selv om Arbor bruker en unik `UID` (sikkerhets-ID) for å koble og beskytte rader i hovedfilen (`Økonomisk_Botanisk_Arbor.xlsx`), henter programmet informasjon fra `Books.xlsx` basert på **`ObjectID`**. Endringer i `Books.xlsx` (spesielt i `ObjectID` eller radrekkefølge/innhold) kan derfor ødelegge koblingen mellom objektene og de historiske forslagene.

#### Bakgrunn: Hvorfor finnes `Books.xlsx`?
Alle de tre første arkene i `Books.xlsx` er tidligere forsøk på å digitalisere dataene i Den Økonomisk Botaniske Samlingen. Over tid har det oppstått mange feil i registreringen mellom versjonene – sannsynligvis fantes det også mellomversjoner av filene som vi ikke lenger har. Underveis har informasjon blitt slettet, lagt til, flyttet på seg (forskjøvet mellom rader/kolonner) og fått ulike uoverensstemmelser.

`Books.xlsx` samler disse eldre versjonene på ett sted slik at vi kan sammenligne dem systematisk i stedet for å miste historisk informasjon.

#### De 4 arkene i `Books.xlsx`:

1. **`Book`**  
   Antageligvis det eldste Excel-arket. Den løpende teorien er at dette er den aller første digitaliseringen der data ble skrevet inn fra de fysiske protokollbøkene *«Undervisnings- og Utstillingssamling Protokoll 1»* og *«Protokoll 2»*.

2. **`Registration – Oldest Version`**  
   En nyere digitalisert versjon av databasen sammenlignet med `Book`-arket.

3. **`Registration – ER4 Edit`**  
   En enda nyere versjon/redigering av databasen.

4. **`Books_Accepted`**  
   En sammenstilling av all informasjonen som er **helt lik i alle de tre tidligere arkene** (`Book`, `Registration – Oldest Version` og `Registration – ER4 Edit`). Målet med dette arket var å finne ut hva alle de historiske databasene er enige om.  
   - **`Books_Accepted` ble deretter brukt som grunnlaget for å lage `Registration`-arket i hovedfilen `Økonomisk_Botanisk_Arbor.xlsx`.**

---

### 5.3 Hvordan `Books.xlsx` brukes i praksis i Arbor

I Arbor lastes `Books.xlsx` inn som **historiske forslag** (*Historical Suggestions / Earlier Historical Databases*, åpnes med **`Ctrl + H`**). Dette hjelper deg å oppdage:
- Felt i `Registration` der det **mangler data**, men der ett eller flere av de gamle arkene har informasjon.
- Felt der dataene i `Registration` **skiller seg** fra ett eller flere av arkene i `Books.xlsx`.

Arbor viser tydelig **hvilket ark** i `Books.xlsx` hvert forslag stammer fra:

- **Eksempel 1 – Enighet mellom kildene (f.eks. Objekt 150):**  
  Her kan man se at `Genus` stemmer godt, fordi alle de historiske kildene oppgir samme slekt.
- **Eksempel 2 – Uenighet mellom kildene (f.eks. Objekt 167):**  
  Her har de historiske arkene ulike forslag for `Species`. I Arbor kan man se nøyaktig hvilket av arkene i `Books.xlsx` som sier hva, sammenligne forslagene med **det fysiske objektet og etiketten i virkeligheten**, og velge den informasjonen som faktisk stemmer.

> **Husk:** Eldre kataloger og Excel-ark kan også inneholde feil. Det fysiske objektet og originaletiketten er alltid fasiten – de historiske arkene er et hjelpemiddel for å tolke og nøste opp i gamle registreringsfeil.

---

### 5.4 De fysiske protokollbøkene

De opprinnelige fysiske protokollbøkene for samlingen er *«Undervisnings- og Utstillingssamling Protokoll 1»* og *«Protokoll 2»*.

- **Plassering:** Kjelleren i Johannes Lids hus *(per nov. 2026)*.
- **Når man bør slå opp i dem:** Ved tvilstilfeller der verken etikett eller de digitaliserte arkene i `Books.xlsx` gir et sikkert svar, kan man kontakte kurator for å slå opp direkte i originalprotokollene.

---

## 6. For kuratorer og utviklere: Endre koden og bygge nye versjoner

Denne delen er kun relevant for deg som ønsker å endre kildekoden, tilpasse kolonner/profiler eller bygge en ny versjon av `Arbor.exe`. Du trenger ikke lese dette for vanlig daglig arbeid i samlingen.

### 6.1 Hente kildekoden og installere avhengigheter
Forutsetter **Python 3.10–3.12** (3.12 anbefales på Windows) og **Git**:

```bash
git clone https://github.com/Fr0lich/arbor.git
cd arbor

# Kun for å kjøre programmet fra kildekode:
pip install -r requirements.txt

# Eller for utvikling, testing (pytest) og bygging av .exe (PyInstaller):
pip install -r requirements-dev.txt
```

### 6.2 Kjøre programmet fra kildekode
```bash
python main.py
```

### 6.3 Kjøre testsuiten
Kjør alltid testene før du publiserer endringer:
```bash
python -m pytest tests/ -q
```
*(På Linux uten skjerm/GUI-miljø: `xvfb-run -a python3 -m pytest tests/`)*

### 6.4 Bygge ny frittstående `Arbor.exe` (Windows)
Kjør byggeskriptet fra rotmappen til repoet:
```bat
build_exe.bat
```
Den ferdige programfilen havner i `dist\Arbor.exe`.

### 6.5 Tilpasse kolonner, profiler eller oppdaterings-repo
- **Databaseprofiler og kolonner:** Definert under `DATABASE_CONFIGS` i `config.py`.
- **Innebygd oppdateringssjekk:** Peker som standard til `DEFAULT_GITHUB_REPO = "Fr0lich/arbor"` i `config.py` (kan også overstyres i *Settings → Check for Updates* i selve programmet).
- **Mer teknisk dokumentasjon:** Se `MAINTAINER_HANDOFF.md` og `documentation/MASTER_DOCUMENTATION_MAP.md` i GitHub-repoet.

### 6.6 Utvikling med AI – hvordan AI-guidene i repoet fungerer
Selve koden i Arbor er laget med bruk av AI-kodeagenter (Gemini, Claude m.fl.). For å gjøre det trygt og enkelt for fremtidige utviklere å vedlikeholde eller videreutvikle programmet – enten med AI-verktøy eller manuelt – er repoet bygget opp med et strukturert sett av AI-guider:

- **`AGENTS.md` (Hovedruter / Master Router):** Startpunktet for enhver AI-agent som jobber i repoet. Filen slår fast ufravikelige arkitekturregler (bl.a. *offline-first*, enkel Tkinter-stack uten tunge eksterne databaser/Node.js, og hvilke Python-pakker som er godkjent), og har en **Task Routing Directory** som forteller agenten nøyaktig hvilke spesialguider den må lese *før* den gjør endringer.
- **`documentation/agent/` (Spesialiserte tekniske guider):** Inneholder målrettede regler for hvert område av koden, slik at AI-en ikke trenger å gjette:
  - `codebase_guide.md` og `feature_catalog.md` – arkitektur og funksjonsoversikt
  - `AI_UI_GUIDE.md` – designsystem (farger, skrifttyper, avstander)
  - `CLAUDE_BUG_REVIEW_GUIDE.md` – ytelse, trådsikkerhet og trygg Pandas-bruk
  - `MOBILE_COMPANION_GUIDE.md` og `MOBILE_AUDIT_WORKFLOW_SPEC.md` – strenge regler for mobilserveren og magasin-arbeidsflyten
  - `TUTORIAL_GUIDE.md` – regler for sandboxed opplæring og *Practice Mode*
- **`documentation/MASTER_DOCUMENTATION_MAP.md` og `CHANGE_JOURNAL.md`:** Sørger for at alle brukervendte endringer loggføres og bruker et enkelt, forståelig museumsspråk, slik at manualer og opplæring inne i programmet holdes synkronisert med koden.

> **Tips til fremtidige utviklere:** Hvis du bruker en AI-kodeassistent (f.eks. Gemini, Claude Code, Cursor m.fl.) til å fikse feil eller legge til nye funksjoner i Arbor, be den alltid om å **lese `AGENTS.md` først** – da finner den automatisk frem til riktige regler og tester.

### 6.7 Kjent forbedringspunkt for fremtidige utviklere
- **Kobling mot `Books.xlsx` via `UID` i stedet for kun `ObjectID`:** I dag bruker Arbor en stabil `UID` per rad i hovedfilen (`Økonomisk_Botanisk_Arbor.xlsx`), mens oppslag mot de historiske arkene i `Books.xlsx` skjer ut fra `ObjectID`. Dersom `Books.xlsx` ved et uhell redigeres, eller hvis et `ObjectID` endres/har duplikater, kan koblingen til de historiske forslagene bli sårbar. En fremtidig utvikler bør vurdere å forbedre denne koblingen (f.eks. innføre `UID`-støtte, duplikatsjekk eller eksplisitt skrivebeskyttelse/validering for `Books.xlsx`) for å gjøre arbeidsprosessen og datatryggheten enda mer robust.
