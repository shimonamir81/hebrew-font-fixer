# Hebrew Font Fixer - Outlook add-in (code v1.11, manifest 1.3.0.0)

Brings back classic Outlook's separate font for Hebrew text in new Outlook and Outlook on the web.

| Trigger | What it does |
|---|---|
| **Picture safety (v1.4, v1.7)** | An email with pictures stored inside it (inline cid: attachments) is never rewritten, since a rewrite can break them. Pictures linked from a web address don't block it (v1.7). The settings pane has a "Check this email" button that shows which kind each picture is. Replies and forwards are not touched when they open.  |
| **Automatically when a draft opens** | Adds the Hebrew font as a fallback right after your English font in the draft's font list, so Hebrew shows in it while you type (when the English font has no Hebrew letters, e.g. Aptos) |
| **Automatically on Send** | New emails only (v1.10). Replies and forwards are never rewritten, because new Outlook dropped their message history. v1.11 adds an off-by-default test switch for replies: it rewrites the whole email with the history unchanged, checks it afterwards, and restores the original if history is missing. |
| Button **Hebrew font: selection** | Same, for the selected text only (use it to preview before sending) |
| Button **Hebrew font: my text** | Same as on Send, but on demand |
| Button **Hebrew font: settings** | Choose the Hebrew font, backup fonts, size and the on-Send switch, with a live preview |

Latin text keeps your normal default font. Each Hebrew run is wrapped in
`<span lang="he" style="font-family:'David', Arial, sans-serif">`. The font is written into the
email itself, so recipients see it whatever client they use, as long as they have the font installed.

The send handler **never blocks a message**. If anything fails, it sends the mail unchanged.
It uses `SendMode="PromptUser"`: if the add-in is unavailable or times out, Outlook sends anyway.
Everything runs inside Outlook. The hosted files are static code only, and no mail content leaves the client.

## 1. Settings
Open any new email and click **Hebrew font: settings**. Settings are saved with your mailbox
(Outlook roaming settings), so they follow you to every device, and they apply to the buttons and to the on-Send run.
Default when nothing is saved: **Calibri**, with Arial as the backup font.

## 2. Host the files (any HTTPS static host)
Upload `commands.html`, `commands.js` and `assets/`. Options, best first for a corporate setup:
- **Azure Storage static website** in the company tenant (ask IT for a storage account), or Azure Static Web Apps
- **GitHub Pages**. The code holds no secrets, but the repo is public.

Replace every `https://YOUR-HOST/hebrew-font-fixer` in `manifest.xml` with that URL, and put the
bare origin in `<AppDomain>`. Optional check: `npx office-addin-manifest validate manifest.xml`

## 3. Install
**Nothing is installed on the laptop.** The add-in is registered against your Exchange Online mailbox.
- **Admin deployment (needed for the automatic on-Send part in production).** Microsoft documents that
  event-based add-ins launch automatically only when an admin deploys them. The admin goes to
  **Microsoft 365 admin center**, then **Settings**, then **Integrated apps**, then **Upload custom apps**,
  uploads `manifest.xml`, and assigns it to you (or to a pilot group).
- **Self-sideload (testing, and the two buttons).** Open https://aka.ms/olksideload, go to **My add-ins**,
  then **Custom Addins**, then **Add a custom add-in**, then **Add from File**. It can take a while to appear
  in the new Outlook desktop app. If "Add a custom add-in" is missing, the tenant blocks user sideloading.

## 4. Test checklist (5 minutes, send to yourself)
1. A new mail with mixed Hebrew and English: Hebrew arrives in the Hebrew font, English in the default font.
2. A reply on a Hebrew thread: nothing changes on Send, and the recipient gets the full history.
3. A mail with an inline image or a signature logo: the image still arrives.
4. Open the received mail in new Outlook, classic Outlook and your phone.

## Known limitations
- A Hebrew run starts and ends with a Hebrew letter. Punctuation, spaces and digits *between* Hebrew
  words get the Hebrew font. Neutral characters at the edges keep the default font.
- Requires Mailbox requirement set 1.12 (on-send). Very old classic Outlook builds get the add-in without the on-send part.
- Event-based add-ins don't run on non-standard surfaces such as "RSVP with note".
- To also cover Arabic, add `\u0600-\u06FF` to `HEB` in `commands.js`.
