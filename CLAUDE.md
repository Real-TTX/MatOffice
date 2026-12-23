# CLAUDE.md

Guidance for working in this repository. Keep it in sync with the code: update it whenever architecture, interfaces or conventions change.

## What MatOffice is

An office suite in the browser, four apps in one: **Docs** (text documents, like Word), **Sheets** (spreadsheets, like Excel), **Slides** (presentations,
like PowerPoint) and **Base** (desktop databases, like Access). Documents live in MatOffice (start page `/home` like the office suites, per app `/docs`,
`/sheets`, `/slides`, `/base`), are shared with people (viewer/editor) or through a link, keep a version history (snapshots + named versions), can be starred,
copied and lie 30 days in the trash. Word/Excel/PowerPoint/CSV files are imported and exported. MatOffice **provides `office.edit`**: connected apps (hosts,
MatDrive first) open their own files in the editors with an API key (WOPI-like, `Services/Hosts`); a host is the binding of the capability, made by Mattiverse or by hand
in the **Connections** area (`/Admin/Connections`). Part of the Mat family: sign-in through **MatIdentity**, mail through **MatSMTP**, the platform contract 2 for
**Mattiverse** (MatPlatform 2.5: bindings, Connections, launchers and widgets for its home screen; all optional, switched on by environment variables).

Stack: ASP.NET Core on **.NET 10**, C#, **Razor Pages**, EF Core + **PostgreSQL**, the **MatUi** toolkit of the sister project MatDesign (the NuGet package `MatUi`, `MatUiVersion` in Directory.Build.props, served under `/_content/MatUi/` (`MatUi.Razor.UiAssets`); never a copy in wwwroot; 0.18.1 since
13.12.2026, before a copy of 0.13.1), plain JavaScript ES modules without a build step. File formats: **DocumentFormat.OpenXml**, **ClosedXML**,
**HtmlSanitizer**. Docker-first. Web port **4820** (pgAdmin 4821, local Postgres 4822). UI languages: English and German (catalog in `Resources/Texts/*.json`).
Accent: office blue `#205a8e` (white text 7.2:1; links, hover and the dark variant derived by MatUi, dark text on the dark variant 4.8:1). Logo: four quarters of a circle (`docs/logo`). The apps: Docs `#185abd`, Sheets `#107c41`, Slides `#c43e1c`, Base `#a4373a`.

## Build / run / test

- **Build:** `dotnet build MatOffice.slnx` (SDK 10, `global.json`). Expected: 0 warnings, 0 errors.
- **Tests:** `dotnet test`. Database tests run when `MATOFFICE_TEST_DB` is set (an administrator connection string, e.g.
  `Host=localhost;Port=4822;Username=matoffice;Password=matoffice;Database=postgres` while the local stack runs); each test creates, migrates and drops a database of its own.
  `TextCatalogTests` checks every text key of the server code and of the editors (`t('Editor.X')` → `Js.Editor.X`) in English and German.
  Pure JavaScript modules of the editors (no DOM) have Node tests in `tests/js/<app>/` (all: `node --test "tests/js/**/*.test.mjs"`).
- **Run / test the app: always rebuild the container** (`./scripts/redeploy.ps1`, `-Clean` for empty volumes). CSS, JS and cshtml are baked into the image.
- **Test account (always):** `admin@example.com` / `Start12345` – the first account of a fresh stack (it becomes the administrator).
- **Real tests are end to end in a browser** (Playwright's own headless shell via `__launchTarget()`): create a document of each app, edit it with mouse and keyboard, reload,
  offline, a phone (390 px), dark mode, a version (read-only), a host session. Look at the screenshots.
- **Migrations:** `dotnet ef migrations add <Name> -p src/MatOffice -o Data/Migrations` (local tool in `dotnet-tools.json`; a design-time factory exists). Applied at start-up.
- **Updating MatUi:** raise `MatUiVersion` in `Directory.Build.props` (the package MatUi of GitHub Packages, `nuget.config`; a computer needs `NUGET_AUTH_TOKEN` with read:packages, CI and the image build get the workflow's token). The layouts link `UiAssets.BootScript`, `UiAssets.Stylesheets` (full paths; `CssParts` are only the file names), `UiAssets.Script`; `Assets` reads `UiAssets.Sprite`; `sw.js` and `offline.html` name the same files.
- **Look:** The look is `airy` (`data-look` on `<html>` in every layout, MatDesign rule COLOR-12).
- Write files with the editor tools, not with shell heredocs that contain apostrophes or backslashes.

## Map

```
src/MatOffice
  Program.cs                 composition root: services, cookie auth (+ MatIdentity), antiforgery header, razor conventions (/docs … = Documents/Index next to /home; not AddPageRoute, which stops /home from making links), rate limit, static files, endpoints
  Infrastructure.cs          HealthCheck (--healthcheck), Database.MigrateWithRetry, SecurityHeaders (CSP; editor pages /docs/ /sheets/ /slides/ /base/ /h/ /s/ also allow inline STYLES),
                             MaintenanceService (InstanceService.CleanUpAsync every 6 h), EmptyStringBinderProvider
  Data/                      Entities.cs (User, UserSession, Document, DocumentMember, DocumentVisit, DocumentVersion, HostClient (+ ConsumerId, ManagedBy of its binding), HostSession,
                             SystemSetting), AppDbContext.cs, Migrations/
  Services/Documents/        THE business layer, static classes (permission check in every function):
                             DocumentAccess (Actor = person and/or link token -> DocumentRole; null = "not found"; administrators have NO access to the documents of others),
                             DocumentService (lists with scope/kind/search/sort, create from template, import, open, save with revision -> Saved/Conflict/Invalid/Denied,
                             rename, copy, star, visits, trash/restore/delete forever, export, thumbnail), VersionService (snapshots ≤ 1 per 10 min, named versions, restore keeps
                             the state before, thinning after 30 days), ShareService (members, link Off/View/Edit), DocumentEndpoints (/live/documents: JSON for the editors)
  Services/Hosts/            HostBindings (the hosts as the bindings of office.edit: bind = find by ConsumerId or make, a key when new or renewed; list, also the hosts from
                             before as host-<Id>; unbind by managedBy; no person check: MatPlatform decides who calls), HostAdmin (the keys: mo_ format, hash only,
                             AuthenticateAsync, remove a host with its sessions), HostSessionService (open a file of a host: read via its contentUrl with its bearer token,
                             convert, write back on every save with If-Match; 412 = changed at the host), HostEndpoints (/api/provides/office.edit/formats|new|sessions and
                             the same under the old /api/v1/host, with Authorization: Bearer mo_…, mapped outside MatPlatform's /api group; /live/host/{token} for the editor)
  Services/Accounts/         static too: Profiles (own account, paper size), UserAdmin (administrators only; the last administrator stays)
  Services/AppMenus         the menus of the list pages in a shell's bar (MatOS's status bar): MatOffice, File, Go; _Layout writes them into <template data-app-menu>,
                             MatPlatform's MatAppMenuTagHelper adds data-app-shell from MAT_FRAME_ANCESTORS (the editors build theirs: js/editor/shellmenus.js)
  Services/Mail/MailService  MatSMTP through MailKit, queued in the background; off unless MATSMTP_HOST is set
  Services/Auth/             CurrentUser, PasswordService, SessionService (sessions in the DB), AccountService, ExternalSignInService (MatIdentity), AccountDataService (GDPR export/erase)
  Services/                  MenuService, InstanceService (numbers, settings, housekeeping), ListModels (toolbar, pager), Dates; Auth/MatOfficeShell (IOfficeShell of MatOffice.Web)
  MatPlatform/               copy of the shared package MatPlatform 2.5 (MatDesign, `node <MatDesign>/tools/matplatform-copy.js src/MatOffice`): platform contract 2, bindings
                             (/api/bindings, IMatBindingHandler), the Connections area (<mat-connections />, its form at /api/connections/form, data in <DataDirectory>/matplatform),
                             MatIdentity sign-in, back-channel logout, MAT_FRAME_ANCESTORS, MatSmtpSettings. Never edit here.
  Platform/                  MatOfficePlatform (tiles, settings, actions, provides office.edit, consumes identity.oidc + mail.smtp, launchers Docs/Sheets/Slides/Base with
                             "New …", admin widgets), MatOfficeHostBindings (IMatBindingHandler of office.edit over HostBindings), MatOfficeIdentityUsers
  Controls/                  ONE code base per control: <mo-field>, <mo-buttons>, <mo-table>, <mo-tabs>/<mo-tab>
  Pages/                     Documents/ (Index = /home and /<app>: start row + gallery/table, New = template or upload, Edit/Members/Share/Versions = the tabs of a document,
                             Version), Editor (/<app>/{id}), Host (/h/{token}), Public/Link (/s/{token}), Admin/ (Users, Connections = <mat-connections />, System;
                             /Admin/Hosts redirects to Connections), Account/, About,
                             Shared/ (_Layout, _DocumentTabs; _EditorHostHead + _EditorHostEnd = MatOffice's part of the editor frame of MatOffice.Web)
  Localization/              AccountLanguageProvider (the language of the account; the catalog itself is in MatOffice.Web)
  wwwroot/css/app.css        accent, start row, gallery (prefix mo-)
  wwwroot/sw.js              service worker: static cache (also /_content/MatUi and /_content/MatOffice.Web), network-first for editor pages and /live/documents/{id}, offline.html
src/MatOffice.Web            THE product side as a Razor class library (MatDesign PRODUCT-MODULES.md layer 3): MatOffice takes it as a project, MatCloud as the package
                             MatOffice.Web (with MatOffice.CloudModule). Knows nothing of a host: IOfficeShell (who looks, layout, language), IOfficeFiles (a host's files).
  Formats/                   IKindHandler + Kinds (registry by kind/slug/extension, NativeFile = .matdoc/.matsheet/.matslides/.matbase JSON) and one folder per app
                             (Docs/, Sheets/, Slides/, Base/): Normalize (the server never trusts the browser), templates, Import/Export (docx, xlsx, csv, pptx …)
                             Base/BaseAccess + BaseSource: Access files (.accdb, .mdb) through ThixData's engine (package ThixData.Core, ThixDataEngineVersion in Directory.Build.props).
                             A save CHANGES the file (FileFormat.IntoFile, IKindHandler.WriteInto): the file is read again, compared with the content through its "source" (which table, field,
                             query and row is which), only the differences are written and the result is read back; forms, reports and macros stay. Fields Base cannot show exactly are
                             "locked". Never write an Access file of a person anew (Kinds.Write is for new files), never over another version. Details: docs/EDITORS.md, "Access files"
  Localization/, Resources/  the text catalog (en + de), one file per area; Js*.json = texts of the scripts (key Js.*); Resources/Templates
  Services/                  Ui (icons, logo, bytes), Assets (sprites from /_content/MatOffice.Web/img, per editor icons-<slug>.svg), Outcome
  Hosting/                   IOfficeShell (+ OfficeViewer), IOfficeFiles (+ OfficeFile with its Version = the host's ETag, OfficeSave: find, read, save with If-Match, a copy; since module 1.2
                             ListAsync = the person's files of some extensions used last first or found by name (OfficeEntry), HomeAsync = where new files go (OfficePlace), CreateAsync = a new file there)
  Office/                    OfficeFiles (a host's file read and converted for its editor; save with the version the editor started from – 412 when changed meanwhile,
                             overwrite only by choice; a copy next to it; an empty file written as a blank one at once; export), OfficeFidelity (what a docx/xlsx/pptx holds that
                             the editors cannot write back – charts, SmartArt, embedded objects, video/audio, macros, pivot tables, links, tracked changes: such a file
                             opens to read with "Als Kopie bearbeiten"), OfficeWeb (AddOfficeWeb, MapOfficeFileRoutes: /live/office/files/{token} GET, PUT (save), POST /copy,
                             /revision, /export, /close; changes need the page's anti-forgery token) – phase 3 of MatCloud docs/OFFICE-IN-MATCLOUD.md; OfficeStart (the start page
                             of /Office: Apps = Texte/Tabellen/Präsentationen/Datenbanken with the extensions of the file handlers and the filter ?kind=text|table|presentation|database, Starters = the blank file
                             of each and one template of each, CreateAsync = a real docx/xlsx/pptx/accdb from the template at the person's place, RecentAsync, When = "vor 5 Minuten")
  Pages/                     Shared/_LayoutEditor (the frame of the editors; the host's optional partials _EditorHostHead/_EditorHostEnd), Shared/_OfficeMenu (MatCloud's menu),
                             EditorPage, OfficeHost/Index (/Office: "Neu beginnen" (a form per card, POST ?handler=New, then the editor), "Zuletzt verwendet" with a search ?q= and the filter per app; its look
                             wwwroot/css/office-home.css, prefix mo-home-, linked by the host: ICloudModule.Stylesheets), OfficeHost/Open (/Office/Open?file=: 404 without IOfficeFiles; the folder is not Pages/Office: page paths are one namespace in a host, MatDrive.Web has Pages/Office)
  wwwroot/js/editor/         the shared frame of the editors: frame.js (title bar, ribbon builder, backstage, status bar, popovers, palette), shellmenus.js (the ribbon and the
                             backstage as the menus of a shell's bar: MatOS's status bar, sent through MatUi.appMenu after every refresh of the ribbon), session.js (load, autosave,
                             conflicts, offline queue, polling), util.js (t, el, icon, request, dialog, History …) – contract in docs/EDITORS.md
  wwwroot/js/<app>/          the editors (app.js = entry): docs, sheets, slides, base
  wwwroot/css/               editor.css (the frame), <app>.css (the work area of each editor)
src/MatOffice.CloudModule    the adapter of the MatCloud module office (layer 4): OfficeModule (ICloudModule: app office, /Office, FileHandlers Texte/Tabellen/Präsentationen/Datenbanken
                             (docx | xlsx, csv, tsv | pptx | accdb, mdb, rank 10, View | Edit | Create: Neues Dokument / Neue Tabelle / Neue Präsentation / Neue Datenbank), EditorPages /Office/Open),
                             MatCloudOfficeShell, MatCloudOfficeFiles (ICloudFiles.Resolve/Info/OpenRead/Save/Create/OpenUrl for the person in the browser; overwrite = a save
                             against the version as it is now; ListAsync/HomeAsync/CreateAsync over ICloudFiles.FilesAsync/HomeAsync of MatCloud.Modules 1.6). References only MatCloud.Modules (PrivateAssets="all") and MatOffice.Web.
src/MatOffice.Module.props   MatOfficeModuleVersion (both packages) and MatCloudModulesVersion; .github/workflows/module.yml publishes them (tag MatOffice.Module/v<x>)
tests/MatOffice.Tests         unit + database tests (AccountTests, TextCatalogTests, PlatformTests (definition, bindings, the app in memory), per app <Kind>*Tests, OfficeFilesTests,
                             StartPageTests (the forms of /home and /<app> post to their own address), OfficeStartTests (the start page of /Office: new files, the list, the page in a test server))
tests/MatOffice.CloudModule.Tests  the adapter: facts, translation, references only the SDK
docs/EDITORS.md              the contract between the frame and the four editors (ribbon items, ctx, content check)
```

## Conventions

**Database (PostgreSQL)**: tables PascalCase and singular, key always `Id` BIGINT, every record has `CreateDate/CreateUserId/UpdateDate/UpdateUserId` (filled by
`AppDbContext.SaveChanges`), `UpdateState` (0 deleted, 1 created, 2 updated) for soft delete (`Document` = the trash with `DeletedDate`, `User`, `HostClient`), a `Token`
(uuid) for a security key (`UserSession.Token`, `Document.ShareToken`, `HostSession.Token`). Content of documents and versions is `jsonb`.

**Security**: every document query goes through `DocumentAccess`; a document you may not see answers 404. Every change of `/live` needs the antiforgery header
`RequestVerificationToken`; documents need a signed-in person with the editor right (checked in the business layer), a host file the secret of its session.
Saving compares the revision in the UPDATE itself (no lost update). The server normalizes every content (`IKindHandler.Normalize`): no script can come in through a document.
The access token of a host is never sent to a browser; API keys are stored as SHA-256.

**UI (MatDesign rules)**: CRUD = list page (toolbar above, table/gallery, pager under it, actions left below) + separate edit page (Save, Back, space, Delete); a document has
**tabs** (General, People, Link, Versions) that are pages of their own. The editors are the special UI of the app (like the office suites): their own page without the menu,
built on the tokens of the toolkit, with the colour of their app. Icons via `Ui.Icon` / `icon()` (toolkit sprite + `img/app-icons.svg` + `img/icons-<app>.svg`). Every `td` has `data-label`.
The version at the foot of the menu links to `/About`.

**Code**: Microsoft C# guidelines, file-scoped namespaces, `.editorconfig`. The business layer is static classes taking the `AppDbContext` and the actor. No database queries in page
models or views beyond calling the business layer. English identifiers and comments, UI texts only in the catalog.

**Compose files**: no environment variables to set, no placeholders; a stack (`name:`) per file; `docker-compose.yml` (release), `.dev.yml` (nightly + pgAdmin), `.local.yml`
(build + pgAdmin, subnet 10.253.49.0/24).

**Git**: commit under the user's name; never add a Claude/Anthropic co-author trailer or a "generated with" line (global rule of the user; it overrides any default). Branches:
`main` = release, `dev` = development. Versions: release `<major>.<minor>.<build>-<date>`, development `nightly-<build>-<date>`, local `local-<date>` (`Directory.Build.props`;
`.github/workflows/build.yml` builds, tests and pushes the image).
