# Mijn opvolging – handleiding

Met deze add-in voor de **nieuwe Outlook** zet je opmerkingen en deadlines bij je mails, houd je bij op welke mails je een antwoord verwacht, en zie je alles in één overzicht.

Je gegevens blijven **op je eigen pc**. Er gaat niets naar een server of naar AI. De website waarop de add-in staat, bevat alleen de programmacode.

---

## 1. Installeren (eenmalig)

1. Ga naar **https://richard-w1992.github.io/Outlook_managing/** en klik op **manifest.xml downloaden**.
2. Open **https://aka.ms/olksideload** in je browser. In de nieuwe Outlook opent dan het venster *Add-ins voor Outlook*.
   - Werkt dat niet? Klik in Outlook links op **Apps**, kies **Apps toevoegen** en daarna **Mijn add-ins**.
3. Scrol naar **Aangepaste add-ins** en kies **Een aangepaste add-in toevoegen → Toevoegen vanuit bestand**.
4. Kies `manifest.xml` en klik op **Installeren**. De waarschuwing die je ziet, krijg je bij elke eigen add-in.
5. Sluit Outlook helemaal af en start hem opnieuw.

**Zie je "Een aangepaste add-in toevoegen" niet?** Dan heeft je organisatie het zelf installeren van add-ins uitgezet. Zonder je IT-afdeling lukt het dan helaas niet.

### Waar staan de knoppen?
- **Bij het lezen van een mail:** **Opmerking** en **Overzicht**.
- **Bij het schrijven van een mail:** **Antwoord verwacht**.

Zie je ze niet direct in het lint, kijk dan onder **Apps** of onder **…** (meer). Daar kun je ze ook vastzetten in het lint.

---

## 2. Gebruiken

### Drie soorten markeringen
| Soort | Betekenis |
|---|---|
| ⏳ **Wacht op antwoord** | Je hebt een mail verstuurd en verwacht antwoord, vóór de deadline |
| 📥 **Zelf doen** | Je hebt een mail ontvangen waarmee je zelf iets moet doen, vóór de deadline |
| 📝 **Opmerking** | Je wilt alleen iets vastleggen, zonder deadline |

De mail krijgt in Outlook ook een **categorie** met dezelfde naam. Zo zie je hem in je inbox herkennen en kun je erop filteren.

### Bij het schrijven van een mail
1. Klik op **Antwoord verwacht**.
2. Het vinkje staat aan. Kies een deadline: **Morgen**, **3 werkdagen** (standaard), **1 week**, **2 weken** of een eigen datum.
3. Typ eventueel een opmerking. Die wordt **niet** meegestuurd.
4. Klik op **Opslaan**. Boven je mail verschijnt een melding als bevestiging.
5. Verstuur je mail zoals altijd.

Bedenk je je, zet het vinkje dan uit en klik op **Opslaan**.

### Bij een mail in je Postvak IN
1. Open de mail en klik op **Opmerking**. Rechts opent het paneel.
2. Typ een opmerking en klik op **Toevoegen**, of druk op **Ctrl+Enter**. De mail staat nu als 📝 in je overzicht.
3. Klik je op een deadline, dan wordt het 📥 **Zelf doen**.

### Bij een mail die je al verstuurd hebt
Open de mail in **Verzonden items**, klik op **Opmerking** en kies een deadline. De mail staat dan als ⏳ **Wacht op antwoord** in je overzicht.

### Het logboek
Elke gemarkeerde mail heeft een logboek, met het nieuwste bovenaan:
- 🟣 **Je eigen opmerkingen**, met datum en tijd. Met het potlood wijzig je een opmerking, met de prullenbak verwijder je hem.
- 🟢 **Antwoord ontvangen.** Dit komt er automatisch bij zodra je het antwoord opent.
- ⚪ **Andere gebeurtenissen:** gemarkeerd, deadline gewijzigd, afgerond en heropend.

Klik op **Alleen opmerkingen** om de automatische regels te verbergen.

Alle mails in hetzelfde **gesprek** delen één logboek: je oorspronkelijke mail, het antwoord en jouw reactie daarop.

### Antwoord ontvangen
Open je het antwoord op een mail waarop je wacht, dan zie je in het paneel: **"Dit is het antwoord waarop je wachtte"**. Ben je klaar met de mail, klik dan op **Afgerond**.

> Het herkennen gebeurt pas als je het antwoord **opent**, met het paneel open. Zet het paneel vast (punaise-icoon), dan blijft het open terwijl je door je mails gaat.

### Het overzicht
Klik op **Overzicht**, of op het tabblad *Overzicht* in het paneel.
- Je mails zijn gegroepeerd op urgentie: **Te laat**, **Vandaag**, **Komende 7 dagen**, **Later** en **Zonder deadline**.
- Met de filters bovenaan kies je **Te laat**, **Wacht op antwoord**, **Zelf doen**, **Opmerkingen** of **Afgerond**.
- Het **zoekveld** zoekt ook in je opmerkingen.
- Klik op een mail om het logboek te zien, een opmerking toe te voegen, de deadline te wijzigen, op **Afgerond** te klikken of de mail te openen.
- Met de knop ⤢ opent het overzicht als **groot venster**, met de lijst links en de details rechts.

---

## 3. Back-up en herstel

Open het overzicht en klik op het **schild-icoon** 🛡.

| Wat | Hoe |
|---|---|
| **Back-up downloaden** | Slaat alles op in één bestand, bijvoorbeeld `mijn-opvolging-backup-2026-12-04.json`. **Bewaar het in je OneDrive-map**, dan staat het automatisch in de cloud. |
| **Kopiëren** | Lukt downloaden niet? Dan kopieert deze knop de back-up naar je klembord. Plak hem in een mail aan jezelf of in een Word-document. |
| **Herinnering** | Is je laatste back-up ouder dan 7 dagen, dan zie je een oranje melding in het overzicht. |
| **Herstellen** | Kies een back-upbestand of plak de tekst. Je ziet eerst wat erin staat. Kies daarna **Vervangen** (alles terugzetten) of **Samenvoegen** (alleen aanvullen wat ontbreekt). |
| **Automatische momentopnamen** | De add-in bewaart elke dag zelf een kopie (de laatste 7 dagen), en ook vlak voor elk herstel. Met **Terugzetten…** maak je een vergissing ongedaan. |
| **Exporteren naar Excel** | Een `.csv`-bestand met al je mails en opmerkingen, om te lezen of te bewaren. Om te herstellen gebruik je de back-up, niet dit bestand. |

**Belangrijk:** je gegevens en de automatische momentopnamen staan op **deze pc**. Krijg je een nieuwe pc of wordt Outlook opnieuw geïnstalleerd, dan heb je een **back-upbestand** nodig om alles terug te zetten. Maak dus regelmatig een back-up.

### Overzetten naar een nieuwe pc
1. Op de oude pc: maak een back-up en zet het bestand in OneDrive.
2. Op de nieuwe pc: installeer de add-in, zoals bij stap 1 van deze handleiding.
3. Open het overzicht, klik op 🛡, kies **Back-upbestand kiezen…** en klik op **Vervangen**.

---

## 4. Goed om te weten
- **Geen meldingen op de achtergrond.** Een add-in kan geen pop-ups tonen op het moment dat een deadline verloopt. Je ziet achterstallige mails in rood in het overzicht.
- **Afgerond vanuit het overzicht.** De categorie op de mail blijft dan staan, tot je die mail de volgende keer opent met het paneel open. Dan wordt hij automatisch weggehaald.
- **Open mail werkt niet meer?** Dan is de mail waarschijnlijk verplaatst of verwijderd. Zoek hem op onderwerp.
- **Telefoon:** de add-in werkt in de nieuwe Outlook op Windows en in Outlook op het web (dan wel met aparte gegevens). Niet op je telefoon.
- **Verwijderen:** ga naar **aka.ms/olksideload → Mijn add-ins → Mijn opvolging → … → Verwijderen**. Maak eerst een back-up.
