# Nonantum Signature add-in for Outlook

Adds the Nonantum signature automatically to every new email, reply and forward, for whoever is signed in.

* **New emails** get the full signature: name, title, Nonantum Consulting, category line, phone, email, website.
* **Replies and forwards** get the short signature: name, title | Nonantum Consulting.
* **Where it works:** new Outlook for Windows, Outlook on the web, classic Outlook for Windows, Outlook for Mac, and Outlook on iOS and Android (recent versions).
* **Personal signatures:** the add-in turns off each person's own Outlook signature on the email so there aren't two.

Name and email come from each person's Microsoft 365 account automatically. Title and phone come from a short list in `src/launchevent.js`.

## What's in the folder

| File | What it does |
|---|---|
| `manifest.xml` | Tells Outlook what the add-in is and where its files live. This is the file the admin uploads. |
| `src/launchevent.js` | The signature code and the employee list (title and phone). |
| `src/commands.html` | Loads the code in new Outlook, the web and mobile. No need to edit. |
| `assets/` | Add-in icons (Nonantum symbol). |

## Step 1. Fill in the employee list

Open `src/launchevent.js` and edit the `DIRECTORY` block at the top. One line per person, email in lowercase:

```js
var DIRECTORY = {
  "lucas.vargas@nonantumconsulting.com": { title: "Consultant", phone: "+1 000 000 0000" },
  "first.last@nonantumconsulting.com": { title: "Senior Consultant", phone: "+1 000 000 0000" }
};
```

Leave `phone: ""` to hide the phone. Anyone not on the list still gets their name and email.

## Step 2. Host the files (free, GitHub Pages)

1. Create a GitHub repository, for example `nonantum-signature`, and upload this whole folder to it.
2. In the repository: **Settings > Pages**, set **Source** to *Deploy from a branch*, branch `main`, folder `/ (root)`, and save.
3. After a minute the site is live at `https://<your-account>.github.io/nonantum-signature`.
4. In `manifest.xml`, replace every `ADDIN_HOST` with `<your-account>.github.io/nonantum-signature` (no `https://`, it's already there). In PowerShell, from this folder:

```powershell
(Get-Content manifest.xml) -replace 'ADDIN_HOST','<your-account>.github.io/nonantum-signature' | Set-Content manifest.xml
```

5. Check that `https://<your-account>.github.io/nonantum-signature/src/launchevent.js` opens in a browser.

Note: GitHub Pages is public, so anyone with the link can read the titles and phone numbers in `launchevent.js`. They're the same details that go out in every email, but keep that in mind. Azure Static Web Apps (free tier) is an alternative.

## Step 3. Validate the manifest (optional, recommended)

With Node.js installed:

```powershell
npx office-addin-manifest validate manifest.xml
```

## Step 4. Test on one mailbox first

Either of these works:

* **No admin needed:** in Outlook on the web, open https://aka.ms/olksideload, go to **My add-ins > Custom Addins > Add a custom add-in > Add from file**, and pick `manifest.xml`. (Your organization may block this. If so, use the admin option.)
* **Admin:** do Step 5 but assign it to just one test user.

Open a new email, then reply to one. The right signature should appear in each.

## Step 5. Deploy to everyone (Microsoft 365 admin)

1. Go to https://admin.microsoft.com > **Settings > Integrated apps**.
2. Click **Upload custom apps**, choose **Office Add-in**, and select **Upload manifest file (.xml) from device**. Pick `manifest.xml`.
3. Under **Assign users**, choose **Entire organization** (or a group), then **Deploy**.
4. It can take up to 24 hours to show up for everyone. People may need to restart Outlook.

## Updating later

* **New hire, new title or new phone:** edit `src/launchevent.js` and upload it to GitHub again. No admin step needed. Outlook picks it up when it restarts.
* **Changing `manifest.xml`:** increase `<Version>` (for example `1.0.0.1`) and have the admin upload it again under **Integrated apps**.
* **Turning it off:** the admin removes or unassigns it in **Integrated apps**.

## Limits

* Built-in mail apps on phones (Apple Mail, Gmail app) don't run Outlook add-ins, so emails sent from them won't get the signature.
* If a user's Outlook is very old, the add-in won't run. Current Microsoft 365 versions are fine.
* Title and phone are maintained by hand in `launchevent.js`. Pulling them from Microsoft 365 automatically is possible (Microsoft Graph with single sign-on), but needs an app registration. It can be added later.
