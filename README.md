# Mijn opvolging – Outlook-add-in

Statussen, een vaste opmerking, deadlines en "antwoord verwacht" bij je mails in de nieuwe Outlook, met één overzicht, een logboek per mail, en back-up en herstel.

- **Installeren en gebruiken:** zie [HANDLEIDING.md](HANDLEIDING.md)
- **Testen na installatie:** zie [TESTLIJST.md](TESTLIJST.md)
- **Website (GitHub Pages):** https://richard-w1992.github.io/Outlook_managing/

## Hoe het werkt
| Bestand | Wat |
|---|---|
| `manifest.xml` | Installatiebestand voor Outlook: knoppen, rechten en webadressen |
| `app.html`, `app.js`, `app.css` | De add-in: paneel bij lezen/schrijven, overzicht, back-up |
| `commands.html` | Verplicht leeg functiebestand voor het lint |
| `assets/` | Pictogrammen |
| `test/` | Nagebootste Office.js en een end-to-end test met Playwright |

- Gegevens staan in `localStorage` van de add-in (sleutel `mijnOpvolging.v1`) op de eigen pc. Er is geen server en geen externe dienst.
- Een concept wordt aan het overzicht gekoppeld via een eigen eigenschap (`moKey`). Antwoorden worden herkend via het `conversationId`, of anders via onderwerp en afzender.
- Statussen zijn de eigen Outlook-categorieën `Opmerking`, `Actie`, `Wacht op info`, `Gedelegeerd`, `Antwoord verwacht` en `Afgerond`. Bestaande categorieën (met hun kleuren) worden hergebruikt; een categorie die via een snelle stap is gezet wordt overgenomen (Mailbox 1.8).
- Het paneel volgt het licht/donker-thema van Outlook (`Office.context.officeTheme`).
- Oude gegevens (versie 1.0) worden bij het laden automatisch omgezet; vooraf wordt een momentopname gemaakt.

## Testen
```bash
python3 -m http.server 8765 &
node test/run.js            # optioneel: node test/run.js <map-voor-schermafbeeldingen>
THEME=dark node test/run.js # hetzelfde in donker thema
```
Hiervoor is Playwright met Chromium nodig.
