# Customer onboarding form

An SPFx 1.18.2 web part that uses PnPjs to create, read, update, and delete customer onboarding records in a SharePoint list. It uses the signed-in user's SharePoint permissions; no client secret, app registration, or separate authentication configuration is required.

## Implementation plan

1. Create a SharePoint list with the schema below.
2. Configure the web part's **SharePoint list name** property.
3. PnPjs is initialized from the SPFx context and reads the list on load.
4. The form validates input and sends create, update, and delete operations through PnPjs.
5. Build and package the solution, then deploy its `.sppkg` to the tenant App Catalog.

## SharePoint list setup

Create a blank list called `Customers` (or use another name and configure it in the web part). The internal names must match exactly; set the column names below when creating the columns so SharePoint generates the listed internal name.

| Display name | Internal name | Type | Required |
| --- | --- | --- | --- |
| Customer name | `Title` | Single line of text (rename the default Title column) | Yes |
| Address | `Address` | Multiple lines of text or single line of text | No |
| Number of rigs | `NumberOfRigs` | Number, 0 decimal places | No |
| Number of jack-ups | `NumberOfJackUps` | Number, 0 decimal places | No |
| Number of MODUs | `NumberOfMODUs` | Number, 0 decimal places | No |
| Site URL | `SiteURL` | Single line of text (or a hyperlink field configured to accept a string REST value) | No |

If the display names have already been created differently, update the field keys in `src/webparts/customerOnboardingForm/components/CustomerOnboardingForm.tsx` to their actual internal names. SharePoint internal names do not change when a column is renamed.

Give web-part users at least **Contribute** permission on the list to add, edit, and delete records; Visitors can only read it.

## Run and deploy

```bash
npm install
npx gulp serve
```

Use the hosted workbench URL in `config/serve.json`, add the web part, and set **SharePoint list name** if it is not `Customers`.

For deployment:

```bash
npx gulp bundle --ship
npx gulp package-solution --ship
```

Upload `sharepoint/solution/customer-onboarding-form.sppkg` to the App Catalog, trust/deploy it, then add the web part to a SharePoint page.

## Notes

- PnPjs is configured in `src/webparts/customerOnboardingForm/pnpjsConfig.ts` with the SPFx context.
- The form handles loading, empty, save, validation, and REST error states. The list is refreshed after each successful mutation.
- This project intentionally does not use Microsoft Graph because these are SharePoint list operations; PnPjs `@pnp/sp` is the direct integration.
