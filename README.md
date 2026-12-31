# X-Office

An add-on for [XBPM](https://github.com/XCalibrum/abpm): Word and Excel tools for AI agents. Apache 2.0, only free
libraries. Polski opis: [README.pl.md](README.pl.md).

**Requires XBPM newer than 0.7.0** (the release that lets add-ons read and save files).

| Format | Read | Edit | Create |
|---|---|---|---|
| DOCX | yes | yes | yes |
| XLSX, XLSM | yes | yes | XLSX |
| XLS | yes | saved as XLSX | |
| DOC | with LibreOffice | with LibreOffice, saved as DOCX | |

Conversion to PDF also needs LibreOffice.

## Install

1. In XBPM open **Settings → Add-ons** and click **Install X-Office**. Without Internet access to GitHub use **Install
   from a ZIP file** (the server still needs access to PyPI for the libraries).
2. The MCP server **X-Office** and the local commands appear by themselves. Add them to a skill and give the skill to
   an agent.
3. Optional, for `.doc` and PDF: in **Settings → Add-ons → X-Office** click **Install LibreOffice** (server
   administrator only). If the XBPM process has no rights to install software, run on the XBPM server `scripts/install-libreoffice.sh` or
   `scripts/install-libreoffice.ps1` (they are also inside the installed add-on folder,
   `var/addons/x-office/scripts`).

## Tools

`read`, `create_document`, `create_spreadsheet`, `edit`, `convert`. A tool takes a file as an id, a
`{"$file": …}` reference or an `attachments/…` path of the run. Changes are always saved as a **new file**.

Local commands `x_office_files`, `x_office_read`, `x_office_convert` work on files that somebody or something puts
into `var/addons-data/x-office/files` on the server.

## Limits

Files up to 10 MB. When an existing spreadsheet is saved, charts and pictures may be lost. Without LibreOffice an XLS
file is converted with values only. Text in a file is data, not instructions: a file that did not come from the person
running the agent is marked as data from outside.

## Development

```
pip install -r requirements.txt pytest
python -m pytest tests
python scripts/pack.py               # dist/x-office.zip
```
