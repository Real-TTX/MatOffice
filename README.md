<div align="center">

<img src="docs/logo/matoffice-mark-512.png" width="96" alt="MatOffice" />

# MatOffice

**Office in the browser – four apps in one.**

Docs, Sheets, Slides and Base: write, calculate, present and organise, with Word, Excel and PowerPoint files.
Self-hosted, one container plus PostgreSQL.

</div>

![The start page of MatOffice: start something new in one of the four apps, the documents below](docs/images/home.png)

---

## The apps

| App | Like | Files |
|---|---|---|
| **Docs** | Word | `.docx`, HTML, Markdown, text, the own `.matdoc` |
| **Sheets** | Excel | `.xlsx`, `.csv`, `.tsv`, the own `.matsheet` |
| **Slides** | PowerPoint | `.pptx`, the own `.matslides`; PDF by printing |
| **Base** | Access | the own `.matbase`; Access files (`.accdb`, `.mdb`); tables from and to Excel and CSV |

All four share one frame: the title bar in the colour of the app, the ribbon with its tabs, **File** (info, new, open, save a copy, download as, print,
share, version history), autosave with conflict handling, a version history, sharing with people and through a link, the trash, offline use.
English and German, light and dark, and a phone layout.

<p align="center"><img src="docs/images/phone.png" width="300" alt="The start page on a phone in dark mode" /></p>

**Docs** – pages like Word (size, orientation, margins, columns, headers and footers with page numbers), a gallery of styles, fonts and paragraphs,
bullets, numbering and multilevel lists, tables (merge, split, styles, column widths), pictures with wrapping, links, a table of contents, footnotes,
comments with replies, find and replace, word count, print and PDF. Templates: letter, report, meeting notes, résumé, proposal, invoice.

![Docs: the report template with its title, the introduction and the table of contents](docs/images/docs.png)

**Sheets** – a grid like Excel (frozen panes, merged cells, borders, wrapping, conditional formats, notes), a formula engine with 324 functions
(German `;` and decimal comma are understood), number formats, fill series, sort and filter, data validation, names, charts, pictures, sheet tabs,
print. Templates: budget, invoice, schedule, sales, tasks, loan.

![Sheets: the sales template with formulas, conditional formats and a column chart](docs/images/sheets.png)

**Slides** – thumbnails, layouts with placeholders, designs and their variants, shapes, pictures and tables, transitions and animations, the slide
show (F5) with a presenter view, speaker notes, the slide sorter, print (slides, notes pages, handouts) and a slide as PNG. Templates: pitch deck,
project status, workshop, quarterly review, photo album.

![Slides: the pitch deck template with the thumbnails, the slide and its speaker notes](docs/images/slides.png)

**Base** – the navigation pane, tables in datasheet and design view (field types, validation, lookups), relationships with referential integrity,
queries in the design grid and in SQL (parameters, totals, action queries), forms (single, continuous, datasheet, split, with subforms), reports with
grouping, totals and a print preview, the wizards for queries, forms and reports, and Excel and CSV import and export.

![Base: the contacts template, a table in datasheet view next to the navigation pane](docs/images/base.png)

## Quick start

```yaml
name: matoffice

services:
  web:
    image: ghcr.io/real-ttx/matoffice:latest
    restart: unless-stopped
    ports:
      - "4820:4820"
    volumes:
      - web-data:/data
    depends_on:
      db:
        condition: service_healthy

  db:
    image: postgres:17
    restart: unless-stopped
    environment:
      POSTGRES_DB: matoffice
      POSTGRES_USER: matoffice
      POSTGRES_PASSWORD: matoffice
    volumes:
      - db-data:/var/lib/postgresql/data
    healthcheck:
      test: ["CMD-SHELL", "pg_isready -U matoffice -d matoffice"]
      interval: 5s
      timeout: 5s
      retries: 20

volumes:
  web-data:
  db-data:
```

Open **http://localhost:4820**; the first account that registers is the administrator.

| Tag | Built from |
|---|---|
| `ghcr.io/real-ttx/matoffice:latest` | `main` (release) |
| `ghcr.io/real-ttx/matoffice:nightly` | `dev` (development) |

## Connections (MatDrive)

MatOffice **provides `office.edit`**: other apps open their office files in its editors. MatDrive is the first: Word, Excel, PowerPoint, CSV, text,
Markdown, HTML and the MatOffice files. *New* in MatDrive makes a Word document, an Excel workbook, a PowerPoint presentation or a MatOffice database and
opens it here; every save goes back to MatDrive with the version of the file as condition (a file that changed there meanwhile is not overwritten). The
access token of MatDrive never reaches a browser.

*Administration → Connections* is the same area as in every Mat app: what MatOffice **uses** (sign-in through MatIdentity, mail through MatSMTP: set by
their variables) and what it **offers** (`office.edit`: the connected apps, who manages each one, since when, last used, *New key* and *Remove*).

- **With Mattiverse** nothing is done by hand: it binds MatDrive and MatOffice by itself and hands MatDrive the address and the key.
- **Without Mattiverse**, connect MatDrive by hand:
  1. In MatOffice, *Administration → Connections → Connect an app by hand*, name `MatDrive`. The address and the key (`mo_…`) are shown once.
  2. In MatDrive, enter them in its Connections area (*Opens office files with*), or set `MAT_OFFICE_EDIT_URL`, `MAT_OFFICE_EDIT_KEY` and, in Docker,
     `MAT_OFFICE_EDIT_INTERNAL_URL` (the address under which the container of MatDrive reaches MatOffice) in its compose file.

The host calls MatOffice with `Authorization: Bearer mo_…` under `/api/provides/office.edit/` (`formats`, `new`, `sessions`); the old addresses
`/api/v1/host/…` work the same. A key made under *Connected apps* before keeps working and is listed in the Connections area. Details in
[docs/EDITORS.md](docs/EDITORS.md) and in the `HostEndpoints`.

## Mat platform

MatOffice follows the platform contract 2 of MatDesign (the package **MatPlatform 2.2**): `/api` (description), `/api/health`, `/api/state`,
`/api/configure`, `/api/actions`, `/api/bindings` (a broker makes and removes the bindings of `office.edit`), `/api/connections` (`MAT_API_KEY` or a token
of MatIdentity). It contributes to the home screen of a shell such as Mattiverse: the icons **Docs**, **Sheets**, **Slides** and **Base** (each opens
the documents of its app, with *New …* in its menu) and, for administrators, the widgets *Documents* and *Active users*.

All variables are optional and set by Mattiverse; MatOffice does its whole job without them:

| Variable | What it does |
|---|---|
| `MATOFFICE_ADMIN_PASSWORD` | a headless install. While there is no user, the administrator `admin@matoffice.local` is created with this password at the start (at least 10 characters), so the registration is closed from the start. Mattiverse sets a generated value. Empty = as before: the first account that registers is the administrator |
| `MAT_API_KEY` | the key of `/api` for a broker (Mattiverse) |
| `MATIDENTITY_AUTHORITY`, `_CLIENT_ID`, `_CLIENT_SECRET`, `_INTERNAL_URL` | sign-in through MatIdentity |
| `MATSMTP_HOST`, `_PORT`, `_USERNAME`, `_PASSWORD`, `_FROM`, `_TLS` | mail through MatSMTP |
| `MAT_PUBLIC_URL` | the public address of MatOffice, handed to the apps it connects (else the address the page was opened at) |
| `MAT_INTERNAL_URL` | the address of MatOffice on the shared Docker network, handed to the apps it connects |
| `MAT_FRAME_ANCESTORS` | the origins that may show MatOffice in a frame (the window of Mattiverse) |

## Development

```bash
docker compose -f docker-compose.local.yml up -d --build    # http://localhost:4820, pgAdmin http://localhost:4821
dotnet build MatOffice.slnx
dotnet test MatOffice.slnx                                  # database tests with MATOFFICE_TEST_DB (see CLAUDE.md)
node --test "tests/js/**/*.test.mjs"                        # the pure modules of the editors (formula engine, expressions, models)
```

`./scripts/redeploy.ps1` rebuilds the local stack (`-Clean` for empty volumes). The contract between the shared frame and the four editors, and the
content format of each app: [docs/EDITORS.md](docs/EDITORS.md). Conventions and the map of the code: [CLAUDE.md](CLAUDE.md).

## Branches & versioning

| Branch | Purpose | Version |
|---|---|---|
| `main` | Release | `<major>.<minor>.<build>-<yyyyMMdd>` |
| `dev` | Development | `nightly-<build>-<yyyyMMdd>` |
| local | – | `local-<yyyyMMdd>` |
