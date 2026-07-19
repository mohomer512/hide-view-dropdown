# Hide View Dropdown

SharePoint Framework Application Customizer for SharePoint Server 2019 and
Subscription Edition. It hides the modern list view selector and limits visible
columns according to the current user's SharePoint group.

## Requirements

- Node.js 8.17.0
- SharePoint Framework 1.4.1
- Gulp CLI compatible with Gulp 3
- A configured SharePoint App Catalog, App Management service, and Subscription
  Settings service

## Development

```powershell
npm install
gulp serve
```

The debug URL is configured in `config/serve.json`.

## Production package

```powershell
gulp clean
gulp bundle --ship
gulp package-solution --ship
```

The deployable package is generated at:

```text
sharepoint/solution/hide-view-dropdown.sppkg
```

Upload the package to the farm App Catalog, deploy/trust it, and add the app to
the target site. Production pages must be opened without `debugManifestsFile`,
`loadSPFX`, or `customActions` query parameters.

## Environment-specific configuration

The target list ID, target list URL, SharePoint group names, and allowed columns
are currently defined in
`src/extensions/hideViewDropdown/HideViewDropdownApplicationCustomizer.ts`.
Update these values and increment the solution version in
`config/package-solution.json` before packaging for another environment.
