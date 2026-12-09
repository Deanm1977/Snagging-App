# Integrations plan

Version 1 works entirely on the phone. These are the next steps to connect it to the systems already in use.

## 1. Client snag lists from email (Outlook / Microsoft 365)

**Works today, manually:** save the Excel or CSV attachment from the email to the phone, then use **Import client list** in the project. Columns are matched automatically and items already imported are skipped.

**Next step, automatic:** a small sync service using Microsoft Graph that:

1. Watches a mailbox folder (for example a rule that moves emails with "snag" in the subject into a *Snag lists* folder).
2. Picks up Excel/CSV attachments and runs them through the same importer (`js/importer.js`).
3. Matches the email to a project by the sender's domain or the project name in the subject.
4. Sends a reply or a Teams message when the list is loaded.

What's needed: an Azure app registration in the company's Microsoft 365 tenant with `Mail.Read` permission (an admin approves it once), and somewhere to run the sync (an Azure Function is the simplest).

PDF snag lists need text extraction and are less reliable; ask clients for Excel where possible.

## 2. Procore

There is no ready-made Claude connector for Procore, so this uses the Procore REST API directly. Snags map to **Procore Punch List items**.

| App field | Procore punch item field |
| --- | --- |
| Title | `name` |
| Notes | `description` |
| Location | `location_id` (matched by name) |
| Trade | `trade_id` |
| Priority | `priority` (high / medium / low) |
| Assigned to | `punch_item_assignments` |
| Due date | `due_date` |
| Status | workflow status (open / ready for review / closed) |
| Photos | attachments |

Plan:

1. **Push**: a "Send to Procore" button on a project sends new and changed snags (with photos) as punch items, and stores the Procore item ID on each snag so it isn't sent twice.
2. **Pull**: fetch punch items assigned to your company so the main contractor's items appear in the app, and update statuses both ways.

What's needed:

- A Procore developer account and an app registered at developers.procore.com (free), installed on your Procore company by a Procore company admin.
- Your company's Procore ID, and the Procore project ID for each site (there's a field for it on each project in the app).
- A small server to hold the Procore login securely (the same Azure Function as above can do it). Procore credentials should never live in the phone app.

## 3. Sharing between phones

Right now each phone has its own data. To let a team share one list, the same small server would store snags and photos centrally (for example in SharePoint or an Azure database) and the app would sync when it has signal. This is the natural partner to the Procore and Outlook work, since all three need that server.
