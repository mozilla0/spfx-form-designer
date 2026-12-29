# Form Designer API

[English](README.md) · **Deutsch**

Azure Function, mit der ein Formular Einträge in Listen erstellt, auf die die angemeldete Person keine Rechte hat. Optional: Der Form Designer läuft auch ohne sie.

```js
form.onAfterSave(async itemId => {
  await form.elevated.createItem('journal', {
    Title: form.field('Title').value,
    AuftragId: itemId
  });
});
```

## Sicherheit

- Die Function schreibt mit ihrer Managed Identity. Es gibt keine Secrets, und mit `Sites.Selected` hat sie nur Zugriff auf einzeln freigegebene Websites.
- Welche Listen und Spalten beschreibbar sind, steht nur in der App-Einstellung `TARGETS`, nie im Formular. Alles andere wird abgelehnt.
- Jede Anfrage braucht ein gültiges Entra-ID-Token der Person (Signatur, Mandant, Empfänger, Ablauf, Berechtigung).
- **Die Prüfungen im Formular sind keine Schranke:** Jede berechtigte Person kann die API auch direkt aufrufen. Regeln, die gelten müssen, gehören in `TARGETS`.
- Als Ersteller erscheint in SharePoint die App. Die einreichende Person schreibt die Function in `submittedByField`; das Formular kann diesen Wert nicht setzen.
- Die API kann nur erstellen, nicht lesen, ändern oder löschen.

## TARGETS

Vorlage: `targets.example.json`. Der oberste Schlüssel (z. B. `journal`) ist das Ziel für `createItem`.

| Eigenschaft | Bedeutung |
|---|---|
| `siteId`, `listId` | Graph-IDs der Website (`host,guid,guid`) und der Liste |
| `allowedGroups` | Objekt-IDs von Entra-ID-Gruppen; `[]` = alle Personen, die ein Token für die API erhalten |
| `submittedByField` | Textspalte für den Anmeldenamen der Person (optional) |
| `fields` | Erlaubte Spalten mit `type` (`text`, `number`, `boolean`, `date`, `choice`), `required`, `maxLength`, `min`, `max`, `choices` |

Für `allowedGroups` in der App-Registrierung den Gruppen-Claim aktivieren, am besten «Der Anwendung zugewiesene Gruppen». Fehlt der Claim, wird abgelehnt.

## Einrichtung

1. App-Registrierung «Form Designer API» anlegen (ein Mandant), App-ID-URI `api://<Client-ID>`, Bereich `user_impersonation` hinzufügen.
2. Function App (Node.js 22) mit systemseitig zugewiesener Managed Identity erstellen.
3. App-Einstellungen: `TENANT_ID`, `API_CLIENT_ID` und `TARGETS` (JSON in einer Zeile).
4. CORS der Function App: nur `https://contoso.sharepoint.com`.
5. Im Ordner `api`: `npm ci`, dann `func azure functionapp publish <app>`.
6. Berechtigungen und Adresse setzen:

```powershell
# 1. Managed Identity: Sites.Selected
Connect-PnPOnline -Url https://contoso-admin.sharepoint.com -Interactive -ClientId <PnP-App-ID>
Add-PnPEntraIDServicePrincipalAppRole -Principal <MI-Object-ID> -AppRole "Sites.Selected" -BuiltInType MicrosoftGraph

# 2. Schreibrecht nur auf die Ziel-Website
Grant-PnPEntraIDAppSitePermission -AppId <MI-Client-ID> -DisplayName "Form Designer API" -Permissions Write -Site https://contoso.sharepoint.com/sites/ziel

# 3. SPFx darf Tokens für die API beziehen
Grant-PnPTenantServicePrincipalPermission -Scope "user_impersonation" -Resource "Form Designer API"

# 4. Adresse der API als Tenant-Eigenschaft
Set-PnPStorageEntity -Scope Tenant -Key "FormDesignerApi" -Value '{"url":"https://<app>.azurewebsites.net","resource":"api://<Client-ID>"}'
```

Die Freigabe in Schritt 3 gilt für alle SPFx-Lösungen des Tenants. Auch deshalb entscheidet die Function selbst, was erlaubt ist.

Tests: `npm test`
