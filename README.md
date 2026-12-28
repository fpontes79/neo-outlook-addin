# SiHUB NEO for Forma: Outlook add-in prototype

A thin, working Outlook add-in for the client demo. It runs in Outlook on the web, new Outlook for Windows, classic Outlook for Windows and Outlook for Mac (same manifest).

## What it does

- **New email, reply or forward** ("CC a Forma project" button): pick a project, and its Forma Correspondence address goes in CC. When you send, Forma logs the email and its attachments. A green box shows which projects are already on the email, with Remove.
- **Received email** ("File to Forma" button): pick a project, and Outlook opens a new email to that project's Correspondence address. The body starts with the original sender, date, recipients and subject, then the original message. The original email is attached as an item, so nothing is lost. You press Send and Forma logs it.
- **Manage projects** (gear icon): add or remove projects. The list is saved in your mailbox settings (Outlook roaming settings), so real project addresses never sit on the web server, and the list follows you to other devices.
- **Recent** projects show at the top, and search filters by name or number.

Why the received-email flow works this way: Forma has no Correspondence API, so everything goes through the project's email address. Office.js has no "forward" call, so the add-in opens a pre-filled new email with the original attached. Forma will show you as the sender, which is the same limit any forward has. If the demo needs the original files to show as separate attachments in Forma, use Outlook's own Forward button and then "CC a Forma project" in the forward window.

## Files

```
manifest.template.xml   manifest with {{BASE_URL}} placeholders
build-manifest.js       node build-manifest.js https://host/path  ->  writes manifest.xml
web/                    the files to host over HTTPS
  taskpane.html/.css/.js   the side panel (both modes)
  commands.html            required by the manifest, does nothing
  projects.json            default project list (placeholders)
  index.html               support page; also links to a browser preview
  assets/                  icons
```

Opening `web/taskpane.html?mode=compose` or `?mode=read` in a normal browser shows a preview with a fake email, so you can see the panel without Outlook.

## 1. Hosting (GitHub Pages)

The site is the `gh-pages` branch of this repo (the contents of `web/`), served at:

https://fpontes79.github.io/neo-outlook-addin/

To turn it on once: in the repo on GitHub, open **Settings** > **Pages**, set **Source** to **Deploy from a branch**, pick **gh-pages** and **/ (root)**, and save. On a free GitHub plan, Pages only works for a public repo, so first set the repo to public under **Settings** > **General** > **Danger Zone** > **Change visibility**.

After a change in `web/`, update the site with:

```
git subtree split --prefix web -b gh-pages && git push origin gh-pages
```

Outlook only loads add-ins over HTTPS with a valid certificate, so any other static host works too.

## 2. Build the manifest

`manifest.xml` in this repo is already built for the address above. For another host:

```
node build-manifest.js https://example.com/neo-outlook
```

Install `manifest.xml`, not the template.

## 3. Install it in Outlook (sideload)

1. Open Outlook on the web and sign in with the mailbox you'll demo with.
2. Go to https://aka.ms/olksideload. After a few seconds the add-ins window opens. If it doesn't, open **Apps** (or **Get Add-ins**) in Outlook on the web instead.
3. Choose **My add-ins**, then under **Custom add-ins** choose **Add a custom add-in** > **Add from file**.
4. Pick `manifest.xml` and confirm the install.
5. Open any email: the **File to Forma** button shows in the toolbar (or under the Apps icon / "..." menu). Start a new email: **CC a Forma project** shows the same way.

The add-in then also appears in new Outlook for Windows and Outlook for Mac for the same mailbox. Classic Outlook can take a few minutes to pick it up.

If "Add a custom add-in" is missing, the Microsoft 365 admin has turned off custom add-ins for users. The admin can allow it, or deploy the manifest from the Microsoft 365 admin center (Settings > Integrated apps > Upload custom apps).

## 4. Add the real projects

Open the panel, press the gear icon, and add each demo project with its Correspondence email address (from the project's Correspondence settings in Forma). Use **Restore the default list** to go back to the placeholders.

The sender has to be a member of the Forma project, or Forma won't log the email.

## Known limits of the prototype

- The project list is typed in by hand. In the product it comes from SiHUB NEO (APS project list plus each project's address).
- No sign-in, no licensing, no user count, no filing log.
- Received emails are filed as a new email from you, with the original attached.
- Desktop and web only (no Outlook mobile).
