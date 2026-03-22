# Extensions Manager — SPFx Web Part

A SharePoint Framework (SPFx) web part that lets SharePoint administrators **view**, **register**, and **remove** SPFx extensions (`UserCustomActions`) across web and site collection scopes. It also **discovers all available extensions** from the tenant App Catalog by unpacking deployed `.sppkg` packages directly in the browser.

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/SPFx-1.22.2-green.svg)
![node](https://img.shields.io/badge/node-%3E%3D22.14.0-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 / SharePoint Online](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)

## Features

The web part provides three tabs:

### Web Extensions
- Lists all `UserCustomActions` registered at the **web** scope that have a `ClientSideExtension.*` location.
- Each row shows the Title, Component Id, Location, and Client-Side Component Properties.
- A **Delete** button per row to remove individual registrations.
- Right-click the Properties cell to **copy properties to clipboard**.

### Site Extensions
- Same as Web Extensions but queries the **site collection** scope.

### App Catalog
- Automatically discovers the tenant App Catalog URL via `/_api/SP_TenantSettings_Current`.
- Lists all `.sppkg` packages from the "Apps for SharePoint" library.
- Downloads and unpacks each `.sppkg` file in the browser using **JSZip**.
- Finds extension components by locating `Extension_<guid>.xml` files inside the package.
- Parses the `ComponentManifest` XML attribute (HTML-encoded JSON) to extract the **extension type** (`ApplicationCustomizer`, `ListViewCommandSet`, `FieldCustomizer`, `FormCustomizer`) and **alias**.
- Each row has a **Register** button that opens a dialog to create a new `UserCustomAction`.

### Register Dialog
- **Title** — display name for the custom action.
- **Component Id** — pre-filled from the App Catalog row.
- **Location** — dropdown: `ApplicationCustomizer`, `ListViewCommandSet`, `FieldCustomizer`.
- **Scope** — `Web` or `Site`.
- **Registration Type / Registration Id** — shown only for `ListViewCommandSet` and `FieldCustomizer` (e.g. List template id `100` for GenericList).
- **Sequence** — execution order.
- **Client Side Component Properties** — JSON configuration string.

### Enable Site Selection (Web Part Property)
When toggled on in the property pane, the Web and Site tabs display a **ComboBox with typeahead** to select a different web or site collection:
- **Web selector** — loads subwebs from `/_api/web/webs`.
- **Site selector** — loads site collections via the SharePoint Search API (`contentclass:STS_Site`).

Selecting a different URL reloads the extensions for that target, and all register/remove operations use the selected URL.

## Prerequisites

- A **SharePoint Online** tenant (the App Catalog tab uses `SP_TenantSettings_Current`, which is SPO-only).
- The user must have at least **site collection administrator** permissions to register or remove `UserCustomActions`.
- An **App Catalog** must be configured in the tenant for the App Catalog tab to function.

## Technology Stack

| Technology | Version |
| --- | --- |
| SharePoint Framework | 1.22.2 |
| React | 17 |
| Fluent UI (v8) | ^8.106.4 |
| TypeScript | ~5.8 |
| JSZip | ^3.10.1 |
| Build tooling | Heft (`@microsoft/spfx-heft-plugins`) |

## Getting Started

1. Clone this repository
2. Navigate to the solution folder
3. Install dependencies and start the dev server:

   ```bash
   npm install
   npm run start
   ```

4. Open the SharePoint Workbench or add the web part to a SharePoint page.

## Building for Production

```bash
npm run build
```

This runs `heft test --clean --production && heft package-solution --production` and produces the `.sppkg` file in `sharepoint/solution/`.

> **Note:** This project uses **Heft**, not gulp. There is no `gulpfile.js`.

## Deployment

1. Build the solution (see above).
2. Upload the `.sppkg` file from `sharepoint/solution/` to your tenant App Catalog.
3. Deploy the app and add the **Extensions Manager** web part to any SharePoint page.

The package is configured with `skipFeatureDeployment: true`, so it can be made available tenant-wide without activating a feature on each site.

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

> Include any additional steps as needed.

Other build commands can be listed using `heft --help`.

## Features

Description of the extension that expands upon high-level summary above.

This extension illustrates the following concepts:

- topic 1
- topic 2
- topic 3

> Notice that better pictures and documentation will increase the sample usage and the value you are providing for others. Thanks for your submissions advance.

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
- [Heft Documentation](https://heft.rushstack.io/)