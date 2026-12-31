# X-Office

Dodatek do [XBPM](https://github.com/XCalibrum/abpm): narzędzia do plików Word i Excel dla agentów AI. Apache 2.0,
tylko darmowe biblioteki. English: [README.md](README.md).

**Wymaga XBPM nowszego niż 0.7.0** (wydanie, w którym dodatki czytają i zapisują pliki).

| Format | Odczyt | Edycja | Tworzenie |
|---|---|---|---|
| DOCX | tak | tak | tak |
| XLSX, XLSM | tak | tak | XLSX |
| XLS | tak | zapis jako XLSX | |
| DOC | z LibreOffice | z LibreOffice, zapis jako DOCX | |

Zamiana na PDF też wymaga LibreOffice.

## Instalacja

1. W XBPM otwórz **Ustawienia → Dodatki** i wybierz **Zainstaluj X-Office**. Bez dostępu do GitHuba użyj instalacji
   z pliku ZIP (serwer nadal potrzebuje dostępu do PyPI po biblioteki).
2. Serwer MCP **X-Office** i komendy lokalne pojawiają się same. Dodaj je do skilla, a skill daj agentowi.
3. Opcjonalnie, dla `.doc` i PDF: w **Ustawienia → Dodatki → X-Office** kliknij **Zainstaluj LibreOffice** (tylko
   administrator serwera). Gdy proces XBPM nie ma praw do instalowania programów, uruchom na serwerze `scripts/install-libreoffice.sh` albo
   `scripts/install-libreoffice.ps1` (są też w katalogu zainstalowanego dodatku, `var/addons/x-office/scripts`).

## Narzędzia

`read`, `create_document`, `create_spreadsheet`, `edit`, `convert`. Plik podaje się jako id, odnośnik
`{"$file": …}` albo ścieżkę `attachments/…` przebiegu. Zmiany zawsze zapisują się jako **nowy plik**.

Komendy lokalne `x_office_files`, `x_office_read`, `x_office_convert` działają na plikach, które ktoś albo coś
odkłada na serwerze do `var/addons-data/x-office/files`.

## Ograniczenia

Pliki do 10 MB. Przy zapisie istniejącego arkusza mogą zniknąć wykresy i obrazy. Bez LibreOffice plik XLS zamienia
się z samymi wartościami. Tekst w pliku to dane, nie polecenia: plik, który nie pochodzi od osoby uruchamiającej
agenta, jest oznaczony jako dane spoza firmy.

## Rozwój

```
pip install -r requirements.txt pytest
python -m pytest tests
python scripts/pack.py               # dist/x-office.zip
```
