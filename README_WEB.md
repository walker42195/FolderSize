# Mappstorleksvisare - Webbversion

En modern webbläsarbaserad applikation för att analysera mapp- och filstorlekar. Denna är en konverterad version av den ursprungliga tkinter-applikationen.

## Funktioner

- 🔍 **Mappsökning**: Skanna och analysera mappar och undermappar
- 📊 **Interaktiv trädvy**: Expanderbara mappar med detaljerad information
- 🎯 **Sortering**: Sortera efter namn, storlek eller antal filer
- 🔎 **Sökfunktion**: Filtrera mappar och filer i realtid
- 📈 **Diagram**: Visualisera de största mapparna med cirkeldiagram
- 📤 **Export**: Exportera data till CSV eller Excel
- ⚠️ **Varningar**: Markera stora mappar (över 1 GB)
- 📱 **Responsiv design**: Fungerar på desktop och mobila enheter

## Installation

### Förutsättningar
- Python 3.7 eller senare
- Pip (Python package manager)

### Steg-för-steg installation

1. **Installera beroenden**:
   ```bash
   pip install -r requirements.txt
   ```

2. **Starta applikationen**:
   ```bash
   python app.py
   ```

3. **Öppna webbläsaren**:
   Gå till `http://127.0.0.1:5000`

## Användning

### 1. Välj mapp att skanna
- Välj från tillgängliga enheter i dropdown-menyn
- Eller klicka "Anpassad sökväg" för att ange en specifik sökväg

### 2. Starta skanning
- Klicka "Skanna mapp" för att börja analysen
- En progress-bar visar framstegen

### 3. Utforska resultaten
- **Expandera mappar**: Klicka på pilarna för att visa innehåll
- **Sortera**: Klicka på kolumnrubrikerna för att sortera
- **Sök**: Använd sökrutan för att filtrera resultat
- **Kontextmeny**: Högerklicka för att kopiera sökvägar

### 4. Export och visualisering
- **CSV Export**: Ladda ner data som CSV-fil
- **Excel Export**: Ladda ner data som Excel-fil
- **Diagram**: Visa cirkeldiagram över de största mapparna

## API Endpoints

Applikationen tillhandahåller följande REST API endpoints:

- `GET /api/drives` - Hämta tillgängliga enheter
- `POST /api/scan` - Starta skanning av mapp
- `GET /api/progress` - Kontrollera skanningsframsteg
- `GET /api/folder/<path>` - Hämta mappdata
- `POST /api/expand` - Expandera en specifik mapp
- `POST /api/export/csv` - Exportera data som CSV
- `POST /api/export/excel` - Exportera data som Excel
- `POST /api/chart` - Generera cirkeldiagram

## Teknisk information

### Arkitektur
- **Backend**: Flask (Python web framework)
- **Frontend**: HTML5, CSS3, Vanilla JavaScript
- **Databehandling**: pandas för export, matplotlib för diagram
- **Styling**: Responsiv CSS med CSS Grid och Flexbox

### Säkerhet
- Applikationen körs som standard på localhost
- Ingen autentisering implementerad (lämpligt för lokal användning)
- Filsystemåtkomst begränsad till användarens behörigheter

### Prestanda
- Lazy loading för mappar (laddar innehåll vid behov)
- Asynkron skanning med progress-uppdateringar
- Caching av mappdata för snabbare navigering

## Felsökning

### Vanliga problem

1. **Import fel vid start**:
   ```
   ImportError: No module named 'flask'
   ```
   **Lösning**: Installera beroenden med `pip install -r requirements.txt`

2. **Permission denied fel**:
   ```
   PermissionError: [Errno 13] Permission denied
   ```
   **Lösning**: Kör som administratör eller välj mappar du har åtkomst till

3. **Port redan används**:
   ```
   OSError: [Errno 98] Address already in use
   ```
   **Lösning**: Ändra port i `app.py` eller stäng andra applikationer som använder port 5000

### Debug-läge
För utveckling, sätt `debug=True` i `app.run()` för detaljerade felmeddelanden.

## Skillnader från originalet

### Förbättringar i webbversionen:
- ✅ Plattformsoberoende (fungerar på alla OS med webbläsare)
- ✅ Responsiv design för mobila enheter
- ✅ Modern gränssnitt med animationer
- ✅ REST API för integration med andra system
- ✅ Asynkron skanning med progress-feedback
- ✅ Bättre prestanda med lazy loading

### Begränsningar:
- ❌ Kan inte öppna mappar direkt i filutforskaren (säkerhetsskäl)
- ❌ Kräver webbserver för att köra
- ❌ Inga desktop-specifika genvägar

## Utveckling

### Projektstruktur
```
FolderSize/
├── app.py                 # Flask-applikation
├── requirements.txt       # Python-beroenden
├── templates/
│   └── index.html        # HTML-mall
├── static/
│   ├── style.css         # CSS-stilar
│   └── script.js         # JavaScript-funktionalitet
├── foldersize.py         # Original tkinter-version
└── README.md             # Denna fil
```

### Bidrag
För att bidra till projektet:
1. Forka repot
2. Skapa en feature branch
3. Gör dina ändringar
4. Testa grundligt
5. Skicka en pull request

## Licens

Detta projekt är licensierat under samma licens som originalprojektet.

## Support

För frågor eller problem, skapa en issue på GitHub-repositoriet.