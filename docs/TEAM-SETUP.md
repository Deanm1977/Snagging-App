# Team setup: Microsoft 365 sign-in and SharePoint

When `js/config.js` is filled in, everyone signs in with Microsoft 365 and snags and photos are shared through a SharePoint site. While it is empty, the app works on one phone, as before.

## One-off setup (company admin)

1. **App registration** (entra.microsoft.com > App registrations > New registration)
   - Name: Snagging app. Supported accounts: this organisational directory only.
   - Redirect URI: *Single-page application*, `https://<app address>/redirect.html`. Add one per web address (Netlify address and custom domain).
   - API permissions > Microsoft Graph > Delegated: `Sites.ReadWrite.All` (plus the default `User.Read`). Grant admin consent.
   - Copy the Application (client) ID and Directory (tenant) ID into `js/config.js`.
2. **SharePoint site**: create a site (e.g. "Snagging") and put its address in `js/config.js` as `siteUrl`. Add staff as members.
   On first sign-in the app creates the **Snag Projects** and **Snags** lists and the **Snag Photos** library there.

## People

- **Staff**: add them as members of the SharePoint site. They sign in with their work account.
- **Subcontractors**: invite them as guests (Microsoft 365 admin centre > Users > Guest users > Invite, or Share the SharePoint site with their email), then add them as site members. They sign in with the email address they were invited with.
- **Leavers**: block or delete their account (or remove them from the site). Their phone can no longer sync. Anything already on their phone stays there until they sign out.

## How sync works

- Everything is saved on the phone first, so the app works with no signal.
- Changes are sent to SharePoint within a few seconds when there is signal, and other people's changes are fetched when the app is opened, every minute while it is open, and after each change.
- If two people change the same snag, the most recent change wins.
- If two people add snags offline and both pick the same number, the second one to sync is renumbered (noted in the snag's history).
- Photos of open snags are downloaded in the background so they can be seen offline.
- The status button in the top bar shows ✓ (synced), ⇡ (changes waiting), ⚡ Offline, or *Sign in* when Microsoft needs the person to sign in again.
- The Snags list in SharePoint has readable columns (ref, project, location, trade, status, closed by, etc.), so it can be filtered or opened in Excel. The *App data* column holds the full record for the app; don't edit it by hand.
