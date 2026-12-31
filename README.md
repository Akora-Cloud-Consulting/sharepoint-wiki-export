# SharePoint wiki export

One PowerShell script that copies a whole [Wiki for SharePoint](https://akoracloud.com/sharepoint-wiki) wiki out of SharePoint, into a folder of markdown files.

You need no licence, and the app does not have to be installed any more. A wiki is ordinary SharePoint data, and the script reads it from SharePoint as you. It sends nothing to Akora Cloud, or to anyone else.

You get:

- every page as a `.md` file, in folders that follow the page tree, with the page's properties at the top;
- links between pages, and links to the wiki's images and files, that work in the folder;
- the wiki's images and files, in `_files`;
- the comments, in `_comments`;
- `_export.json`, which lists every page, anything that could not be exported, and the links to files that stay in SharePoint.

```
handbook/
  Company.md
  Company/
    Org chart.md
  _comments/
    Company/
      Org chart.md
  _files/
    1a2b3c4d5e6f/
      org-chart.png
  _export.json
```

Files that the wiki links to in other SharePoint libraries, such as a picture in Site Assets or a document in Shared Documents, are not copied. They stay where they are, and the links to them keep their full SharePoint address. `_export.json` lists each of these links under `linksToSharePoint`, and the summary at the end says how many are pictures or videos that a page shows. Links to other websites are left as they are and are not listed.

[FORMAT.md](FORMAT.md) describes every detail of the export.

## What you need

- [PowerShell](https://learn.microsoft.com/powershell/scripting/install/installing-powershell) 7.5, 7.6 or 7.7, on Windows, macOS or Linux. Windows PowerShell 5.1 does not work. `$PSVersionTable.PSVersion` shows your version.
- The PnP.PowerShell module, for signing in: `Install-Module PnP.PowerShell -Scope CurrentUser`
- An app registration in your own Microsoft Entra ID (below). You make it once.
- An account that can open the wiki.

The commands below are for PowerShell. On macOS and Linux, open a terminal and start PowerShell first with `pwsh`; the prompt then begins with `PS`. On Windows, open **PowerShell 7**.

## Set up the sign-in, once

PnP.PowerShell signs you in through an app registration that belongs to your organisation. If you already have one for PnP.PowerShell, with a SharePoint permission, use its client ID and go to the next section.

**With one command.** The person who runs this must be allowed to register applications:

```powershell
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "SharePoint wiki export" -Tenant contoso.onmicrosoft.com -SharePointDelegatePermissions "AllSites.Read"
```

It prints the client ID.

**Or by hand**, in the [Entra admin center](https://entra.microsoft.com):

1. Go to **App registrations** > **New registration**. Give it a name, such as "SharePoint wiki export", and select **Register**.
2. Copy the **Application (client) ID**.
3. Go to **Authentication** > **Add a platform** > **Mobile and desktop applications**. Under **Custom redirect URIs** enter `http://localhost`, and select **Configure**.
4. Go to **API permissions** > **Add a permission** > **SharePoint** > **Delegated permissions**. Select **AllSites.Read**, and then **Add permissions**.
5. Select **Grant admin consent**. This needs an administrator.

`AllSites.Read` lets the script read what you can already read. It gives nobody more access, and it cannot change anything.

## Run it

```powershell
./Export-SharePointWiki.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Handbook -OutputFolder ./handbook -ClientId <your client ID>
```

A browser opens for you to sign in. At the end you see how many pages, comments and files were copied, and a warning for anything that was not.

| Parameter | |
|---|---|
| `-SiteUrl` | The site that holds the wiki. The address of one of its pages works too. |
| `-OutputFolder` | A new or empty folder, or an earlier export of the same wiki. |
| `-ClientId` | The client ID from the set-up. |
| `-Tenant` | For example `contoso.onmicrosoft.com`. Only needed if the sign-in cannot find your tenant. |
| `-Zip` | Also makes `<OutputFolder>.zip`. |
| `-AccessToken` | A SharePoint access token you already have, instead of `-ClientId`. PnP.PowerShell is then not needed. Put it in a variable, so that it does not stay in your command history. |

On Windows, a script from the internet may be blocked. Read it, and then run `Unblock-File ./Export-SharePointWiki.ps1`.

**Time.** SharePoint gives comments one page at a time, so a large wiki takes a while: a wiki of 5,000 pages took 8 minutes.

## What you get depends on who signs in

The script sees what you see. A page you cannot open is not in the export, and SharePoint does not tell the script that it exists. For a complete copy, sign in as someone who can read everything, such as an owner of the site.

If a page has a draft that is not published yet, people who can edit the page get the draft, and people who can only read get the published version. `Version` at the top of each page says which one you have: `3.0` is published, `3.1` is a draft. SharePoint decides which one it sends.

Only the current version of a page is exported, not its history.

## Run it again

You can run the command again with the same folder, to update an export or to finish one that stopped.

- The script never deletes a file.
- It only replaces files it wrote itself and that nobody has changed since. If you edited a page in the folder, it stops before writing anything and names the file. Use a new folder then.
- If a page was renamed or deleted in SharePoint, its old file stays. `_export.json` lists such files under `leftover`.
- It refuses a folder with anything else in it, or with another wiki.

Copy an export with its file dates. The script uses them to see whether a file was changed.

## Check it yourself

The script is one file. Everything it sends goes through one function, `Start-SharePointGet`: an HTTPS `GET` to the REST API of the site you name. `Assert-AllowedUrl` refuses any other address, and redirects are not followed. To see this happen, run it behind a proxy that logs, or look for the user agent `NONISV|SharePointWikiExport` in your own logs.

Two things around the script can use the network:

- **PnP.PowerShell** signs you in with Microsoft. The script turns off its usage reports and its check for updates.
- **PowerShell** itself sends usage data to Microsoft when it starts, whatever you run. To stop that, set the environment variable `POWERSHELL_TELEMETRY_OPTOUT` to `1` before you start PowerShell.

The tests run against a made-up SharePoint and need no account:

```powershell
Install-Module Pester -MinimumVersion 5.5 -Scope CurrentUser
Invoke-Pester ./tests
```

## If something goes wrong

| Message | What to do |
|---|---|
| `has no wiki` | The address is a site without a wiki. Use the site whose pages you read. |
| `did not accept the sign-in (401)` | The sign-in or token has ended. Run the same command again. |
| `403` | The app registration has no consent for `AllSites.Read`, or you cannot open the site. |
| `sent a redirect` | The site was renamed. Use the address it has now. |
| Nothing seems to happen | SharePoint may have asked the script to slow down. It waits as long as SharePoint says and then goes on. Add `-Verbose` to see it. |

## Licence

[MIT](LICENSE).
