# Mijn opvolging – handleiding (versie 1.12)

Met deze add-in voor de **nieuwe Outlook** geef je mails een **status**, schrijf je er een **opmerking** bij, zet je een **deadline**, en zie je alles in één overzicht. Per mail houdt een **logboek** bij wat er gebeurd is.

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

### Bijwerken vanaf versie 1.0
1. Maak eerst een **back-up**: open het overzicht, klik op het schild 🛡 en kies **Back-up downloaden**.
2. Ga naar **aka.ms/olksideload → Mijn add-ins → Mijn opvolging → … → Verwijderen**.
3. Installeer de nieuwe `manifest.xml` zoals hierboven en herstart Outlook.

Je gegevens blijven staan en worden automatisch omgezet naar de nieuwe statussen (⏳ Wacht op antwoord → **Antwoord verwacht**, 📥 Zelf doen → **Actie**, 📝 Opmerking → **Opmerking**). Vooraf maakt de add-in een momentopname.

### Waar staan de knoppen?
- **Bij het lezen van een mail:** één knop **Mijn opvolging** (blauw icoon). Het paneel heeft twee tabbladen: *Deze mail* en *Overzicht*. Het onthoudt welk tabblad je het laatst gebruikte.
- **Bij het schrijven van een mail:** **Antwoord verwacht** (oranje zandloper).

Zie je ze niet direct in het lint, kijk dan onder **Apps** of onder **…** (meer). Daar kun je ze ook vastzetten.

---

## 2. Gebruiken

### Statussen = jouw Outlook-categorieën
| Status | Standaard deadline |
|---|---|
| **Opmerking** | geen |
| **Actie** | 3 werkdagen |
| **Gedelegeerd** (met veld "aan wie") | 3 werkdagen |
| **Antwoord verwacht** | 3 werkdagen |
| **Afgerond** | — |

- De add-in gebruikt je **bestaande categorieën met hun eigen kleuren**. Alleen als een categorie nog niet bestaat, maakt de add-in hem aan.
- Zet je een categorie met een **snelle stap**, dan neemt de add-in die over zodra je de mail opent met het paneel open. Ook **Afgerond** werkt zo.
- De deadline kun je altijd aanpassen of op **Geen** zetten.

### Statussen beheren
Klik op het **tandwiel** rechtsboven en kies **Statussen beheren**. Klik bij een status op het **potlood** om hem aan te passen:
- **Naam** – een nieuwe naam geldt meteen voor alle mails met die status.
- **Outlook-categorie** – elke status is een Outlook-categorie. Kies een bestaande, of laat de add-in een nieuwe maken. Hernoem je een status, dan loopt de categorie mee: de add-in maakt een nieuwe categorie met dezelfde kleur. De oude blijft in Outlook staan; verwijder hem daar als je hem niet meer gebruikt. Op de mail zelf wordt de oude categorie vervangen zodra je de mail opent met het paneel.
- **Kleur** – kies een van de 25 Outlook-kleuren. Bij een bestaande categorie past de add-in de kleur direct in Outlook aan (de categorie op je mails blijft staan).
- **+ Status toevoegen** – geef de status een naam en kies een kleur. Klik op **Klaar**: de categorie wordt meteen in Outlook aangemaakt.
- **Blijft staan na verwijderen van de add-in** – categorieën die de add-in maakt, staan in je gewone Outlook-categorielijst. Verwijder je de add-in, dan blijven de categorieën en de categorieën op je mails staan. Alleen de instellingen van de add-in (standaard deadline, "wacht op reactie") en je opmerkingen verdwijnen: maak vooraf een back-up.
- **Standaard deadline** – geen, of 1 tot 10 werkdagen. Geldt voor nieuwe markeringen; bestaande deadlines blijven staan.
- **Wacht op reactie** – herkent het antwoord ("Dit is het antwoord waarop je wachtte").
- **Veld "aan wie"** – zoals bij Gedelegeerd.
- **Verbergen** (oog) – de status verdwijnt uit de keuzelijst; mails die hem al hebben, houden hem.
- **Verwijderen** (prullenbak) – alleen als geen enkele mail de status gebruikt.
- **Volgorde** – met de pijltjes.

Met **+ Status toevoegen** maak je een nieuwe. **Afgerond** kun je hernoemen of aan een andere categorie koppelen, maar niet verwijderen. Je statussen gaan mee in de back-up.

> De oude categorie zelf blijft in de categorielijst van Outlook staan; die kun je daar met de hand verwijderen. Een add-in kan categorieën niet hernoemen.

### Instellingen (tandwiel rechtsboven)
- **Taal:** Automatisch (taal van Outlook), Nederlands of English. Je eigen statusnamen, opmerkingen en onderwerpen blijven zoals ze zijn. De knoppen in het lint volgen altijd de taal van Outlook.
- **Thema:** Automatisch (volgt Outlook), Licht of Donker.
- **Beheer:** Statussen beheren en Back-up en herstel.
- Onderaan staat het **versienummer**, zodat je ziet of je de nieuwste versie hebt.

### Groot overzicht
Open het paneel met **Mijn opvolging** en klik rechtsboven op het pijltje ↗. (Vanaf manifest 1.13 staat er geen aparte lintknop meer voor; zo opent de lintknop direct je opvolging in plaats van een uitklapmenu.)

### Bij het schrijven van een mail
1. Klik op **Antwoord verwacht**.
2. **Opvolgen na verzenden** staat aan, met status **Antwoord verwacht** en een deadline over 3 werkdagen. Je kunt een andere status kiezen, bijvoorbeeld **Gedelegeerd**; dan staan de ontvangers al bij "aan wie".
3. Typ eventueel een opmerking. Die wordt **niet** meegestuurd.
4. Je hoeft niets op te slaan: alles wordt automatisch bewaard. Onderin het paneel staat **Opgeslagen ✓** en boven je mail verschijnt een melding. Wacht tot je die ziet voordat je op Verzenden klikt.
5. Verstuur je mail zoals altijd.

Bedenk je je, zet het vinkje dan uit. De markering verdwijnt direct.

### Bij een mail in je Postvak IN of Verzonden items
1. Open de mail en klik op **Mijn opvolging** (of laat het paneel vastgepind openstaan).
2. Klik op een **status**. Klaar: de mail staat in je overzicht met de standaard deadline en de categorie.
3. Wil je een opmerking, andere deadline of "aan wie"? Vul dat daarna in. Verkeerd geklikt? Klik in de melding onderin op **Ongedaan maken**.

### De opmerking en het logboek
- Bovenaan staat altijd je **huidige opmerking** in een eigen veld.
- Pas je hem aan en klik je op **Bijwerken**, dan gaat de **vorige opmerking met datum naar het logboek**.
- In het logboek staat verder: antwoord ontvangen, statuswijzigingen, deadlines, gedelegeerd aan, afgerond en heropend. Met **Alleen opmerkingen** verberg je de automatische regels.
- Eerdere opmerkingen kun je met het potlood wijzigen of met de prullenbak verwijderen.
- Alle mails in hetzelfde **gesprek** delen één logboek.

### Meerdere mails tegelijk
Selecteer in de maillijst meerdere mails (Ctrl+klik of Shift+klik) terwijl het paneel vastgepind openstaat. Het paneel toont dan bijvoorbeeld **"15 mails geselecteerd"** met de statusknoppen. Eén klik: alle geselecteerde mails krijgen die status, de categorie en de standaard deadline. Mails die al in je overzicht stonden, krijgen de nieuwe status.
- Hiervoor moet je de add-in **één keer opnieuw installeren** (nieuw manifest, versie 1.10).
- Werkt dit niet in jouw Outlook (organisatie-instelling of oudere versie), dan zie je bij meerdere mails gewoon niets in het paneel. Gebruik dan per mail de statusknoppen.
- Kan Outlook de categorie niet direct op een geselecteerde mail zetten, dan komt die er zodra je de mail een keer opent met het paneel.

### Mail lezen in het overzicht
Klik in het overzicht (paneel of groot venster) op een mail. Bovenaan staan opmerking, status, deadline en logboek; **onderaan staat de mail zelf**. Heb je een antwoord ontvangen, dan wissel je met **Jouw mail / Antwoord**. Met **Openen in Outlook** open je hem in Outlook. Afbeeldingen in de mail (logo's, handtekening) worden meegeladen; in het donkere thema worden de kleuren omgekeerd zoals Outlook dat doet.
- Het leesvenster gebruikt een nieuwere Outlook-functie. Staat jouw Outlook dat niet toe, dan zie je de melding dat de mail hier niet getoond kan worden; gebruik dan *Openen in Outlook*.
- Het grote venster haalt de mail op via het paneel: laat het paneel dus open.

### Afgeronde mails
Zet je een mail op **Afgerond**, dan zet de add-in de categorie **Afgerond** op de mail en haalt hem daarna (na ±7 seconden, zodat *Ongedaan maken* nog kan) uit de add-in. Dat scheelt opslag voor de synchronisatie (32 kB). In Outlook, ook op het web en je telefoon, houdt de mail de categorie Afgerond.
- Rond je af vanuit het overzicht en kan Outlook de categorie niet meteen op die mail zetten, dan blijft hij in het tabblad **Afgerond** staan tot je de mail een keer opent met het paneel.
- Wil je afgeronde mails toch bewaren? **Instellingen → Afgeronde mails bewaren in de add-in**.

### Logboek
Standaard zie je in het logboek **alleen je opmerkingen**. Haal het vinkje *Alleen opmerkingen* weg om ook statuswijzigingen, deadlines en antwoorden te zien. Je keuze wordt onthouden.

### Antwoord ontvangen
Open je een antwoord op een mail met status **Antwoord verwacht** of **Gedelegeerd**, dan zie je **"Dit is het antwoord waarop je wachtte"**. De bal ligt nu bij jou: de status gaat automatisch naar **Actie** met een deadline van 1 werkdag, en in het overzicht staat de mail bovenaan in de groep **Antwoord binnen** (ook bij het filter Postvak IN). Zodra je iets met de mail doet (opmerking, deadline, status of afronden), verdwijnt hij uit die groep. Klaar? Klik op **Afgerond**.

Wil je dit niet? Zet het uit in **Instellingen → Antwoord ontvangen**.

> Dit werkt als je het antwoord **opent** met het paneel open. Zet het paneel vast (punaise-icoon), dan blijft het open terwijl je door je mails gaat.

### Dagenteller
Bij elke mail met een deadline staat hoeveel dagen je nog hebt:
- **groen** – 3 dagen of meer: op schema
- **oranje** – 1 of 2 dagen: kritisch
- **rood** – vandaag (0 dagen) of over de deadline, met een min-teken, bijvoorbeeld **−3 dagen**

### Paneel laten meespringen
Klik in het paneel rechtsboven op de **punaise** (vastzetten). Het paneel blijft dan open als je naar een andere mail klikt en springt automatisch naar *Deze mail* van de mail die je aanklikt.

### Het overzicht
Tabblad **Overzicht** in het paneel:
- Mails gegroepeerd op urgentie: **Antwoord binnen**, **Te laat**, **Vandaag**, **Komende 7 dagen**, **Later** en **Zonder deadline**.
- Op het tabblad zie je hoeveel mails te laat zijn: **Overzicht · 3 te laat**.
- Wijs een regel aan met de muis voor snelle knoppen: **+1d** (1 werkdag uitstellen), **+1w** (1 week) en **✓** (afgerond). Uitstellen gaat vanaf de deadline, of vanaf vandaag als die al voorbij is. Elke actie kun je in de melding onderin **ongedaan maken**.
- Elke regel heeft een gekleurde streep in de kleur van de status en toont je huidige opmerking.
- Filters: **Alles open**, **Te laat**, elke status en **Afgerond**. Het zoekveld zoekt ook in opmerkingen en "gedelegeerd aan".
- Klik op een mail voor de details. Met ⤢ open je het **grote venster** met lijst en details naast elkaar. Dat venster haalt de gegevens op uit het paneel; laat het paneel dus open zolang het grote venster open is. Back-ups maak je in het paneel.

---

### Categorie kiezen met Outlook zelf
Klik je op een mail die al een status-categorie heeft (bijvoorbeeld via **Categoriseren** in het lint of een snelle stap), dan zet de add-in hem **niet** vanzelf in je overzicht. Het paneel meldt *"Deze mail heeft al de categorie …"* en licht die status op; met één klik voeg je hem toe.
- Wil je dat wel automatisch? Zet in **Instellingen → Categorie uit Outlook** het vinkje aan. Dan komt een mail met een status-categorie in je overzicht zodra je hem selecteert met het paneel open, en ziet het paneel een categorie die je kiest terwijl de mail openstaat binnen een paar seconden.
- Mails die al in je overzicht staan, volgen altijd de categorie: kies je in Outlook *Afgerond*, dan wordt de mail afgerond.

### Filter op map
Het overzicht opent in de map waar je staat: selecteer je een mail in *Verzonden items*, dan staat het filter op *Verzonden items*. Selecteer je een mail in *Postvak IN*, dan staat het op *Postvak IN* (aan mij + CC). Dit geldt ook voor het grote overzicht. Daarna kun je het filter zelf wijzigen.

In het overzicht kies je met **Filter op map** wat je ziet: *Alle mappen*, *Postvak IN* (met daaronder *Aan mij* en *CC*) of *Verzonden items*. De add-in kan de echte Outlook-map niet uitlezen. Daarom kijkt hij naar de mail zelf: heb jij hem verstuurd, staat jouw adres bij *Aan* of staat het bij *CC*?

### Synchroniseren (Outlook op het web en andere pc's)
- **Statussen** staan als Outlook-categorie op de mail zelf. Die zie je overal, ook in Outlook op het web en op je telefoon.
- **Opmerkingen, deadlines en het logboek** bewaart de add-in in je mailbox (Instellingen → *Synchroniseren via je mailbox*, staat standaard aan). Daar is 32 kB ruimte. Is dat te weinig, dan blijven oude afgeronde mails en oudere logregels alleen op de pc waar je ze maakte.
- Wijzigingen van een ander apparaat zie je zodra je het paneel daar opnieuw opent.
- Raak je de gegevens op deze pc kwijt, dan haalt de add-in ze bij het openen terug uit je mailbox.

## 3. Back-up en herstel

Open het overzicht en klik op het **schild-icoon** 🛡.

| Wat | Hoe |
|---|---|
| **Back-up downloaden** | Slaat alles op in één bestand, bijvoorbeeld `mijn-opvolging-backup-2026-12-04.json`. **Bewaar het alleen in je werk-OneDrive**. |
| **Kopiëren** | Lukt downloaden niet? Kopieer de back-up en plak hem in een mail aan jezelf. |
| **Herinnering** | Is je laatste back-up ouder dan 7 dagen, dan zie je een oranje melding. |
| **Herstellen** | Kies een back-upbestand of plak de tekst. Je ziet eerst wat erin staat. Kies dan **Vervangen** of **Samenvoegen**. Back-ups van versie 1.0 werken ook. |
| **Automatische momentopnamen** | Elke dag een kopie (laatste 7 dagen), en vlak voor elk herstel en elke update. |

**Belangrijk:** je gegevens staan op **deze pc**. Voor een nieuwe pc heb je een back-upbestand nodig.

---

## 4. Goed om te weten
- **Geen meldingen op de achtergrond.** Achterstallige mails zie je in rood in het overzicht.
- **Afgerond vanuit het overzicht.** De categorie op de mail wordt bijgewerkt zodra je die mail de volgende keer opent met het paneel open.
- **Afgerond (pin)** en andere eigen categorieën laat de add-in met rust.
- **Open mail werkt niet meer?** Dan is de mail verplaatst of verwijderd. Zoek hem op onderwerp.
- **Windows-app en web** hebben aparte gegevens. Gebruik bij voorkeur de Windows-app.
- **Verwijderen:** **aka.ms/olksideload → Mijn add-ins → Mijn opvolging → … → Verwijderen**. Maak eerst een back-up.

## Wacht op info → Antwoord verwacht (v1.13)

**Wacht op info** is samengevoegd met **Antwoord verwacht**, voor ontvangen en verzonden mail. Mails die al op Wacht op info stonden, staan nu automatisch op Antwoord verwacht (deadline en logboek blijven). Open je een mail die in Outlook nog de categorie *Wacht op info* heeft, dan krijgt hij de categorie *Antwoord verwacht*. De oude categorie *Wacht op info* kun je daarna zelf uit je Outlook-categorielijst verwijderen.

## Nieuwe indeling (v1.14)

**Groot venster**
- Bovenbalk met tellers (open · te laat · vandaag · wacht op antwoord) — klik op een teller om te filteren — en een zoekbalk.
- Map als tabbladen: Postvak IN · Verzonden · Alles · Afgerond. Daaronder de statussen als chips met aantallen.
- Per rij: onderwerp (zonder RE:/AW:), daaronder alleen de naam van de afzender (zonder bedrijf), rechts de deadline als datum met "over 4 dagen" of "3 dagen te laat".
- Rechts: status, deadline, +1 dag, +1 week, Afgerond en Open in Outlook op één regel. Opmerking typ je in één regel die vanzelf wordt opgeslagen. Het logboek is ingeklapt (klik om uit te klappen). De e-mail vult de rest van het scherm.

**Zijpaneel**
- Deze mail: onderwerp en naam bovenaan, status en deadline naast elkaar, snelle deadline-knoppen, grote knoppen Afgerond en Open mail. De opmerking slaat zichzelf op (geen knop Bijwerken meer). Het logboek toont de laatste opmerking; "Alles tonen" klapt het uit.
- Nieuwe mail: vier statustegels (Antwoord verwacht eerst) en een brede knop Afgerond.
- Overzicht: tellers, zoeken, mappen als tabbladen, statuschips en dezelfde rijen als in het grote venster. Onderaan de back-up.
- Mail schrijven: status als knoppen, deadline met weeknummer, en onderaan een groene balk **"Opgeslagen — je kunt verzenden"**.

## v1.15.1
- Passen de statuschips niet naast elkaar, dan verschijnt er een horizontale scrollbalk.
- Bij verzonden mail staat de naam van de ontvanger (zonder bedrijfsnaam). Mails die zonder onderwerp of ontvanger waren opgeslagen, worden vanzelf aangevuld vanuit de verzonden mail.
- Chip **Met opmerking**: toont alle mails met een opmerking (huidige of eerdere), los van de status. Je kunt hem combineren met een statuschip.

## v1.16.0
- **Status Opmerking vervalt.** Mails met die status zijn omgezet naar **Actie** (zonder deadline erbij); hun opmerking en logboek blijven. De categorie "Opmerking" gaat van die mails af en wordt uit je Outlook-categorielijst verwijderd.
- Filteren op opmerkingen doe je met de chip **Opmerking** (alle mails met een huidige of eerdere opmerking, los van de status).
- Volgorde van de chips: Alle · Opmerking | Actie · Antwoord · Gedel. Passen ze niet op één regel, dan lopen ze door op de volgende regel.
- Tabblad **Afgerond** is weg: afgeronde mails gaan uit de add-in en houden in Outlook de categorie Afgerond.
- Meerdere mails geselecteerd: rode knop **Verwijderen** onder Afgerond (met bevestiging). De mails gaan uit je overzicht en de statuscategorie gaat eraf; de mails zelf blijven in Outlook staan.

## Nieuw in v1.16.2
- **Privacy in het leesvenster:** afbeeldingen die van internet komen (zoals onzichtbare trackingpixels in nieuwsbrieven) worden standaard geblokkeerd. Zo ziet een afzender niet dat je de mail in het overzicht hebt bekeken. Afbeeldingen die in de mail zelf zitten (logo's, handtekening, schermafbeeldingen) blijven gewoon zichtbaar. Wil je de externe afbeeldingen van een mail toch zien, klik dan op **Toch tonen** in de grijze balk boven de mail.

## Nieuw in v1.16.3
- **Vernieuwde vormgeving (Fluent 2):** iets rondere knoppen en velden, een duidelijkere focusrand bij bediening met het toetsenbord, een rustiger donker thema, en een indeling die meeschaalt: compacter in een smal paneel, twee kolommen bediening in een breder gesleept paneel, en in het grote overzicht een flexibele lijstkolom. Alleen de vormgeving is veranderd; alles werkt hetzelfde.

## Nieuw in v1.16.4
- **Donker thema in het leesvenster:** de mail wordt niet meer omgekeerd (daardoor werd een witte handtekening een zwart vlak). Lichte achtergronden worden nu donker en donkere tekst wordt licht, zoals Outlook zelf doet. Afbeeldingen blijven zoals ze zijn. Wissel je van thema, dan wordt de mail meteen opnieuw gekleurd.
- **Geblokkeerde afbeeldingen** zie je als een rustig grijs vlak in plaats van een kapot plaatje. De grijze balk zegt hoeveel er geblokkeerd zijn; met **Toch tonen** laad je ze alleen voor deze keer (er wordt niets opgeslagen).
- **Rode knop Verwijderen ook bij één mail**, onder Afgerond, net als bij meerdere mails. Met "Weet je het zeker?". De mail gaat uit je overzicht en de statuscategorie gaat eraf; de mail zelf blijft in Outlook staan.

## Nieuw in v1.16.5
- **Afbeeldingen uit de mail zelf** worden beter gevonden: ook als hetzelfde plaatje meerdere keren in de mail staat, als een plaatje als gewone bijlage is meegestuurd, of als het ophalen de eerste keer mislukt. Lukt het toch niet, ga dan met de muis op de grijze melding staan: je ziet welke afbeelding niet gevonden is en welke bijlagen de mail heeft.

## Nieuw in manifest 1.13
- Op het lint staat nog maar één knop: **Mijn opvolging**. Die opent direct het paneel, zonder uitklapmenu. Het grote overzicht open je in het paneel met het pijltje ↗ rechtsboven.
- **Eenmalig opnieuw installeren nodig:** download de nieuwe manifest.xml en installeer hem zoals bovenaan beschreven. Je gegevens blijven bewaard.

## Nieuw in v1.17.0 — extra beveiliging
- **Slot op de add-in:** de add-in mag technisch alleen nog met zijn eigen website en met Microsoft (Office.js) praten. Ook als er ooit per ongeluk iets in de code zou komen, kan die geen gegevens naar een andere server sturen.
- **Externe afbeeldingen worden nooit geladen** in het leesvenster (de knop "Toch tonen" is weg). Wil je ze zien, klik dan op **Openen in Outlook**. Afbeeldingen die in de mail zelf zitten, blijven gewoon zichtbaar.
- **Waarschuwing bij back-up en kopiëren:** je krijgt eerst de melding dat het bestand bedrijfsgegevens bevat en alleen op je werk-OneDrive of werk-pc hoort.

## Nieuw in manifest 1.14
- Als maker van de add-in staat nu "Mijn opvolging" in plaats van een persoonsnaam. Werkt alles al, dan hoef je niet opnieuw te installeren; doe je het toch, dan zie je de nieuwe naam bij de installatie.

## Nieuw in v1.17.1 — na de veiligheidscontrole
- **Excel-export verwijderd** (werd niet gebruikt). Daarmee kan ook een onderwerp van een vreemde mail geen formule meer worden in Excel.
- **Links in het leesvenster:** alleen gewone webadressen (https/http), mail- en telefoonlinks werken. Links die een programma op je pc starten of verborgen code bevatten, zijn onklikbaar. Een website die je opent, ziet niet meer dat je van de add-in komt.
- **Groot venster:** het paneel accepteert alleen nog berichten van de eigen site.
- **Back-up terugzetten:** een bestand wordt eerst gecontroleerd. Kapotte of verdachte onderdelen worden overgeslagen en je krijgt daar een melding van.

## Nieuw in v1.18.0
- **Mailvoorbeeld alleen in het grote overzicht.** In het zijpaneel staat geen voorbeeld van de mail meer; daar zie je status, deadline, opmerking en logboek, en de knop **Open mail** opent hem in Outlook.
- **Nog maar één knop Open in Outlook** in het leesvenster van het grote overzicht (in de toolbar bovenin). De melding over geblokkeerde afbeeldingen heeft geen eigen knop meer.
- **Nieuwe instelling:** *Klik op een mail in het overzicht opent hem ook in Outlook* (Instellingen, standaard uit). Zet je dit aan, dan opent een klik op een mail in het zijpaneel die mail ook in een eigen Outlook-venster. Het detail met status en opmerking blijft in het paneel staan. Outlook laat een add-in de mail in de leesruit van je mailbox niet zelf selecteren; een eigen venster is het dichtst daarbij.

## Nieuw in v1.18.1
- **Mailvoorbeeld in het zijpaneel is weer terug**, zoals het was, maar nu als instelling: **Instellingen → Mailvoorbeeld tonen in het zijpaneel** (standaard aan). Zet je dit uit, dan staat er alleen nog een voorbeeld in het grote overzicht.

## Nieuw in v1.19.0 — opvallende opmerking
- De **opmerking** is nu een eigen kaart met een warme gele tint en een gele rand links, zodat hij opvalt.
- Hij staat **bovenaan het detail**, direct onder het onderwerp, in het paneel en in het grote venster. Je ziet je opmerking dus meteen als je een mail opent.
- In het kaartje staat "Opmerking" met wanneer hij is bijgewerkt, daaronder je tekst in een groter lettertype, en onderaan dat hij automatisch wordt bewaard.
- In de **lijst** staat de opmerking van een mail in een klein geel kaartje in plaats van grijze tekst, zodat je in één oogopslag ziet welke mails een opmerking hebben.

## Nieuw in v1.20.0
- **Help bij Instellingen:** klik op het **?** naast *Opties* en je ziet per vinkje wat het doet. Klik nogmaals op het ? om het weer te sluiten.
- **Logboek bewaart alleen nog opmerkingen.** Systeemregels (status gewijzigd, afgerond, antwoord ontvangen enz.) worden niet meer opgeslagen. Dat bespaart ruimte in je 32 kB-synchronisatie. Het vinkje *Alleen opmerkingen* is daardoor weg. Bij de eerste start na de update worden de oude systeemregels opgeruimd; er wordt eerst een momentopname gemaakt (Instellingen → Back-up en herstel). Je opmerkingen blijven allemaal staan.
- **Melding bij een nieuwe versie:** de add-in kijkt (hooguit één keer per uur) of er een nieuwere versie op de site staat. Dan zie je een blauwe balk bovenin het paneel én een melding in Outlook zelf, met het versienummer. Sluit Outlook helemaal af en open het opnieuw om te updaten. Je kunt de melding wegklikken met het kruisje; bij de volgende versie komt hij weer. Er gaat geen mailinformatie mee: alleen het bestand version.json wordt opgehaald.
- **Pijltje voor het grote venster** staat nu ook bij **Deze mail**, naast het tandwiel.

## Nieuw in v1.21.0 — rustiger paneel
- **Statussen als rijen:** bij *Deze mail* staan de statussen onder elkaar in smalle rijen in plaats van grote kaarten in twee kolommen. Afgerond en Verwijderen blijven volle breedte.
- **Geen uitlegtekst meer** onder de knoppen ("Geef een status…", "Deadline, opmerking en aan wie…", "Deze mail heeft al de categorie…"). De gekozen status is gemarkeerd.
- **Overzicht:** open, te laat en vandaag staan als één regel tekst in plaats van drie vakjes, en de filters zijn lichter en kleiner.
- **Tabs:** slankere balk met één dunne lijn onder het actieve tabblad.

## Nieuw in v1.22.0
- **Eerdere opmerking terugzetten:** in het logboek staat bij elke eerdere opmerking naast Bewerken en Verwijderen een knop **Terugzetten als huidige opmerking**. De opmerking wordt dan de huidige; de opmerking die er stond gaat naar het logboek.
- **Instelling voor opmerkingen in de lijst:** *Opmerking tonen in de lijst van het zijpaneel* (Instellingen, standaard aan). Zet je dit uit, dan is de lijst korter en past er meer in. Bij het detail en in het grote venster blijft de opmerking gewoon staan.
- **Sorteerknop in het overzicht:** kies **Prioriteit** (te laat, vandaag, daarna de dagen die resteren, met groepen) of **Datum ontvangen** (nieuwste mail bovenaan, één lijst zonder groepen). Je keuze wordt onthouden.

## Nieuw in v1.23.0
- **Logboek zonder inklappen:** er is alleen nog een lijst met eerdere opmerkingen, altijd zichtbaar. Heb je nog geen eerdere opmerking, dan staat er niets. Bewerken, Verwijderen en Terugzetten werken zoals eerder.
- **Rustigere kleuren** voor Afgerond (gedempt groen) en Verwijderen (gedempt rood), in licht en donker thema.

## Nieuw in v1.24.0
- **Sorteren is subtieler:** in het overzicht staat *Sorteren op* met een kleine keuzelijst (**Prioriteit** of **Datum ontvangen**) in plaats van twee knoppen.
- **Tekst in Afgerond en Verwijderen** wordt niet meer onderaan afgeknipt (de staart van de g en de j).

## Nieuw in v1.25.0 — echte ontvangstdatum
- **Datum ontvangen** is nu het moment waarop de mail echt in Outlook is aangekomen. De add-in leest dat uit de mailheaders (de bovenste *Received*-regel; als die er niet is, de *Date*-regel). Het moment waarop je de mail in de add-in zet speelt geen rol meer.
- **Bestaande mails** worden op de achtergrond rechtgezet: bij elke start van het paneel maximaal 15 mails tegelijk. Heb je veel mails, dan duurt het dus een paar keer openen voordat alles klopt. Een mail die Outlook niet meer kan laden (verplaatst of verwijderd) behoudt zijn oude datum.
- De datum die bij een mail staat ("ontvangen …") gebruikt dezelfde, juiste tijd.

## Nieuw in v1.26.0 — status verandert alleen als jij klikt
- **Antwoord ontvangen = status blijft staan.** Eerder sprong een mail met *Antwoord verwacht* vanzelf naar *Actie* zodra er een antwoord binnenkwam. Dat gebeurt nu niet meer: je ziet wel dat er antwoord is, maar de status wijzigt alleen als jij erop klikt.
- Wil je de oude werking terug, zet dan in Instellingen **Na een antwoord status naar "Actie"** aan. Die staat voor iedereen weer uit, ook als je hem eerder had aangezet.
- Eén uitzondering blijft bestaan: verander je zelf in Outlook de categorie van een mail (bijvoorbeeld via rechtermuisklik), dan neemt de add-in die status over.

## Nieuw in v1.27.0
- Meerdere mails tegelijk een categorie geven kon blijven hangen op "Bezig… 0 van 2". Elke aanroep naar Outlook heeft nu een time-out (12 seconden); een mail die niet antwoordt wordt overgeslagen en de rest gaat door. De voortgangsbalk verdwijnt altijd weer.

## Nieuw in v1.28.0
- Meerdere mails tegelijk een status geven of verwijderen gaat sneller: de mails worden 4 tegelijk bij Outlook opgehaald en van een categorie voorzien in plaats van een voor een.

## Nieuw in v1.29.0
- Meerdere mails tegelijk een status geven is veel sneller: per mail nog maar 3 aanroepen naar Outlook (laden, oude categorie eraf, nieuwe erop) in plaats van 6. De aankomsttijd van nieuwe mails wordt daarna op de achtergrond aangevuld.

## Nieuw in v1.30.0
- Categorie van een mail wegnemen of wijzigen (ook bij meerdere mails tegelijk verwijderen) is sneller: de oude statuscategorie gaat er direct af zonder eerst op te halen wat erop staat, en de mail wordt zonder wachten vrijgegeven.

## Nieuw in v1.31.0
- Zet je een mail op een status (bijvoorbeeld Afgerond), dan krijgt een antwoord of vervolgmail in hetzelfde gesprek niet meer vanzelf diezelfde categorie. Alleen de mail waar je zelf op klikt krijgt de status.

## Nieuw in v1.31.1
- Opruiming: vier ongebruikte stukjes code verwijderd. Geen verandering in werking.

## Nieuw in v1.32.0
- Mailvoorbeeld: afbeeldingen die als bijlage bij de mail zitten maar niet in de tekst staan, worden nu onderaan getoond. Ingesloten plaatjes (logo, handtekening, screenshots) werden al getoond; grote plaatjes krijgen nu meer tijd om op te halen (45 seconden). Externe plaatjes van internet blijven geblokkeerd, zodat er niets kan uitlekken.
