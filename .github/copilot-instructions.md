# Extensions Manager — SPFx Web Part

## Purpose

This is an SPFx 1.22.2 web part ("Extensions Manager") that lets SharePoint administrators view, register, and remove SPFx extensions (UserCustomActions) across web and site collection scopes. It also discovers all available extensions from the tenant App Catalog by unpacking deployed `.sppkg` files.

## Architecture

- **Framework:** SPFx 1.22.2, React 17, Fluent UI v8, TypeScript ~5.8
- **Build tooling:** `@microsoft/spfx-heft-plugins` with Heft (not gulp). Use `heft test --clean --production && heft package-solution --production` to build.
- **Key dependency:** `jszip` — used to unpack `.sppkg` ZIP archives in the browser.

### Component structure

- `ExtensionsListWebPart.ts` — Web part entry point. Passes `spHttpClient`, `siteUrl`, `siteCollectionUrl`, and `enableSiteSelection` to the React component.
- `IExtensionsListProps.ts` — Props interface with `SPHttpClient`, site URLs, and the boolean toggle.
- `ExtensionsList.tsx` — Main React component containing all logic (single-file, class component).
- `ExtensionsList.module.scss` — Scoped styles.

### Three tabs (Pivot)

1. **Web Extensions** — Lists `UserCustomActions` from `/_api/web/UserCustomActions` filtered by `ClientSideExtension.*` locations. Has a delete button per row.
2. **Site Extensions** — Lists `UserCustomActions` from `/_api/site/UserCustomActions` with the same filter and delete buttons.
3. **App Catalog** — Discovers extensions by:
   - Calling `/_api/SP_TenantSettings_Current` to get `CorporateCatalogUrl`
   - Listing items from the "Apps for SharePoint" library with file URLs
   - Downloading each `.sppkg` file via `getfilebyserverrelativeurl(...)/$value`
   - Unpacking with JSZip
   - Finding files matching `Extension_<guid>.xml` inside the ZIP
   - Extracting the component ID from the filename
   - Parsing the `ComponentManifest` XML attribute (HTML-encoded JSON) for `extensionType` and `alias`
   - Each row has a "Register" button opening a dialog

### Register dialog

Creates a `UserCustomAction` via POST to `/_api/web/UserCustomActions` or `/_api/site/UserCustomActions`. Fields:
- Title, Component Id, Location (dropdown), Scope (Web/Site)
- Registration Type and Registration Id (shown only for ListViewCommandSet/FieldCustomizer)
- Sequence number
- Client Side Component Properties (JSON)

### Web part property: Enable Site Selection

When toggled on, the Web and Site tabs show URL text fields with a Load button, allowing the user to query a different web or site collection than the current one. The custom URL is also used for register/remove operations.

## Things to watch out for

### OData headers
- Do NOT set custom `Accept` or `Content-Type` headers when using `SPHttpClient.configurations.v1` — it manages those internally. Setting them causes 406 errors.
- Do NOT use `odata=verbose` with `__metadata` wrappers — causes ODataException errors. Just send plain JSON body; `SPHttpClient` uses `odata.metadata=minimal` by default.

### .sppkg file structure
- `.sppkg` files are ZIP archives but do NOT contain `.manifest.json` files. The manifests are compiled away.
- Extensions are identified by XML files named `<feature-guid>/Extension_<component-guid>.xml`.
- The `ComponentManifest` attribute in those XML files is HTML-encoded JSON (`&quot;` etc.) containing `extensionType`, `alias`, `id`, and other manifest data.
- Web parts have files named `WebPart_<guid>.xml` — these are NOT extensions.

### SharePoint API specifics
- `/_api/SP_TenantSettings_Current` is SharePoint Online only. For SP2019, the App Catalog URL must be provided manually.
- The `$filter` on UserCustomActions uses `startswith(Location,'ClientSideExtension.')` to catch all extension types.
- Deleting a UserCustomAction requires `X-HTTP-Method: DELETE` and `If-Match: *` headers via a POST request.
- `RegistrationType` must be sent as a numeric value (1=List, 2=ContentType, 3=ProgId, 4=FileExtension).

### SCSS modules
- The type declarations for `.module.scss` files are generated at build time by SPFx tooling. New class names will show TypeScript errors in the IDE until a build runs — this is expected.

### Table layout
- The container uses `overflow: auto` (not `hidden`) to ensure action button columns are always accessible.
- The table uses `table-layout: fixed` with the last column set to 40px for the action buttons.
