# Form Designer API

**English** · [Deutsch](README.de.md)

Azure Function that lets a form create entries in lists the signed-in user has no permissions on. Optional: Form Designer also works without it.

```js
form.onAfterSave(async itemId => {
  await form.elevated.createItem('journal', {
    Title: form.field('Title').value,
    AuftragId: itemId
  });
});
```

## Security

- The function writes with its managed identity. There are no secrets, and with `Sites.Selected` it can only access individually approved sites.
- Writable lists and columns are defined only in the `TARGETS` app setting, never in the form. Everything else is rejected.
- Every request needs a valid Entra ID token of the user (signature, tenant, audience, expiry, permission).
- **Checks in the form are not a barrier:** any permitted user can also call the API directly. Rules that must hold belong in `TARGETS`.
- SharePoint shows the app as the creator. The function writes the submitting user to `submittedByField`; the form cannot set this value.
- The API can only create, not read, change or delete.

## TARGETS

Template: `targets.example.json`. The top-level key (e.g. `journal`) is the target for `createItem`.

| Property | Meaning |
|---|---|
| `siteId`, `listId` | Graph IDs of the site (`host,guid,guid`) and the list |
| `allowedGroups` | Object IDs of Entra ID groups; `[]` = everyone who can obtain a token for the API |
| `submittedByField` | Text column for the user's sign-in name (optional) |
| `fields` | Allowed columns with `type` (`text`, `number`, `boolean`, `date`, `choice`), `required`, `maxLength`, `min`, `max`, `choices` |

For `allowedGroups`, enable the groups claim in the app registration, preferably "Groups assigned to the application". If the claim is missing, the request is rejected.

## Setup

1. Create the app registration "Form Designer API" (single tenant), application ID URI `api://<Client-ID>`, add the scope `user_impersonation`.
2. Create a function app (Node.js 22) with a system-assigned managed identity.
3. App settings: `TENANT_ID`, `API_CLIENT_ID` and `TARGETS` (single-line JSON).
4. CORS of the function app: only `https://contoso.sharepoint.com`.
5. In the `api` folder: `npm ci`, then `func azure functionapp publish <app>`.
6. Set permissions and address:

```powershell
# 1. Managed identity: Sites.Selected
Connect-PnPOnline -Url https://contoso-admin.sharepoint.com -Interactive -ClientId <PnP-App-ID>
Add-PnPEntraIDServicePrincipalAppRole -Principal <MI-Object-ID> -AppRole "Sites.Selected" -BuiltInType MicrosoftGraph

# 2. Write access to the target site only
Grant-PnPEntraIDAppSitePermission -AppId <MI-Client-ID> -DisplayName "Form Designer API" -Permissions Write -Site https://contoso.sharepoint.com/sites/ziel

# 3. Allow SPFx to obtain tokens for the API
Grant-PnPTenantServicePrincipalPermission -Scope "user_impersonation" -Resource "Form Designer API"

# 4. API address as a tenant property
Set-PnPStorageEntity -Scope Tenant -Key "FormDesignerApi" -Value '{"url":"https://<app>.azurewebsites.net","resource":"api://<Client-ID>"}'
```

The approval in step 3 applies to all SPFx solutions in the tenant. This is another reason why the function itself decides what is allowed.

Tests: `npm test`
