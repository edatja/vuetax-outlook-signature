# VueTax signature on send (Outlook add-in)

When you click **Send** in Outlook, this add-in checks the part of the email you wrote (everything above the quoted thread). If your signature isn't there, it adds `signature.html` right under your text, above the quoted thread, with `logo.png` embedded inline (`cid:vuetax-logo.png`), then lets the email go. If the signature is already there, it does nothing.

- Uses Outlook Smart Alerts (`OnMessageSend`, Mailbox requirement set 1.12, `SendMode="PromptUser"`). If the add-in fails or times out, Outlook asks **Send anyway / Don't send**, so you can always send.
- Hosted on GitHub Pages: https://edatja.github.io/vuetax-outlook-signature/ (repo: https://github.com/edatja/vuetax-outlook-signature).
- Manifest: https://edatja.github.io/vuetax-outlook-signature/manifest.xml (XML manifest).
- Nothing leaves Outlook: the add-in only reads and edits the email you are sending, inside Outlook. No server of ours sees your mail.

## What counts as "already signed"

Only the part above the quoted thread is checked. The quoted thread starts at the first of: `<div id="appendonsend">`, `<div id="divRplyFwdMsg">` (with the `<hr>` above it), a `From:` … `Sent:`/`Date:` header block, or a `____` separator line. That part is "signed" if it contains `id="vuetax-sig"`, Outlook's own `id="Signature"` block, or the text "Founder · Enrolled Agent". Signatures in earlier emails of the thread don't count.

When it adds the signature, it first removes an empty signature block (what Outlook leaves when you delete its automatic signature) and any blank lines at the end of your text, so the signature always sits one blank line under your sign-off. Blank lines in the middle of your text are left alone.

## Files

| File | What it is |
|---|---|
| `signature.html` | Your signature. Keep `id="vuetax-sig"` on the outer `<div>`. |
| `logo.png` | The logo the signature shows (`cid:vuetax-logo.png`). |
| `src/launchevent.js` | The send handler. |
| `src/commands.html` | Page Outlook loads to run the handler. |
| `manifest.xml` | The add-in manifest you install. |
| `build.js` | Builds `signature.html` and `logo.png` into the handler (runs on GitHub on every push). |
| `test/test.js` | Tests for where the signature goes. Run `node test/test.js`. |

## Update the signature

1. Edit `signature.html` and/or replace `logo.png` (same file name). Keep `id="vuetax-sig"` and `src="cid:vuetax-logo.png"`.
2. Commit and push to `main`:
   ```powershell
   git add signature.html logo.png; git commit -m "Update signature"; git push
   ```
3. GitHub tests, rebuilds and publishes in about a minute (Actions tab). The add-in loads the newest version on every send, so the next email you send after that uses the new signature. You do not need to reinstall the add-in. If the Actions run fails (for example a test fails), nothing is published and the old signature stays in use.

## Remove the add-in

- **Deployed by admin (Microsoft 365 admin center):** admin.microsoft.com > Settings > Integrated apps > click **VueTax Signature** > **Remove app** (or change **Users** to nobody). It disappears from Outlook within about 24 hours.
- **Sideloaded:** in Outlook on the web open https://aka.ms/olksideload > **My add-ins** > under **Custom Addins**, the **…** on **VueTax Signature** > **Remove**.
- To pause it, remove it as above and reinstall it later from the same `manifest.xml`. Don't "pause" it by breaking the GitHub Pages site: Outlook would then stop on every send with "taking longer than expected" until you click **Send anyway** (that is what test 5 checks).

## Test results

Run on 9 December 2026 in **Outlook on the web** (outlook.cloud.microsoft), add-in sideloaded from `manifest.xml`. Every test email went only to eri@vuetax.com. Checked from the received message's HTML, and on screen for the logo.

| # | Test | Result |
|---|---|---|
| 1 | New email, no signature | **Pass.** Signature added once, directly under the text; logo shows (inline attachment). |
| 2 | Reply whose quoted thread has the signature, new part unsigned (a reply draft made through the connector, sent from Outlook) | **Pass.** New signature under "Best," and above the `<hr>`/From: header of the quoted email. The quoted signature was left alone. |
| 2a | Reply typed in Outlook, which already added the normal signature | **Pass.** Nothing added. |
| 3 | New email that already has the normal Outlook signature | **Pass.** Nothing added; one signature, no extra logo. |
| 4 | Connector draft (plain `<p>` body ending at "Best,") opened and sent from Outlook | **Pass.** Signature added under "Best," with the logo. |
| 5 | Add-in URL broken (handler file removed from the site on purpose) | **Pass.** Outlook showed "VueTax Signature is taking longer than expected" with **Send anyway / Don't send**; **Send anyway** sent the email. Site restored right after. |
| 6 | 21 December 2026, add-in deployed from the admin center, after the colour fix: new email with Outlook's auto-signature deleted | **Pass.** Signature added under "Best," with the logo; the name stays navy and the grey lines stay grey. (Before the fix, Outlook on the web turned the signature's text black.) |
| 7 | 21 December 2026, **classic Outlook for Windows** (Microsoft 365, build 16.0.20625), admin-deployed add-in: new email with an unsigned body, sent with Send (Alt+S) | **Pass.** Outlook downloaded the add-in on start-up and ran it in its JavaScript-only runtime. Signature added once under "Best," with the logo (`vuetax-logo.png`, 140×42); Outlook converts it to Word HTML but keeps the colours (navy name, grey lines, green rule). No prompt shown. |
| 8 | 21 December 2026, **new Outlook for Windows** (1.2026.1207.200), admin-deployed add-in: new email, Outlook's auto-signature deleted by hand, Send clicked | **Pass.** Signature added once under "Best," with the logo; navy name and grey lines kept. Deleting the auto-signature leaves an empty `x_Signature` block, which the add-in correctly treats as unsigned (before the blank-line fix this showed as a few extra blank lines above the signature). |
| 9 | 21 December 2026, Outlook on the web, after the blank-line fix: new email, auto-signature deleted, Send clicked | **Pass.** Exactly one blank line between "Best," and the signature; logo and colours as before. Outlook showed "VueTax Signature is working on your request" briefly, then sent. |

Notes:

- Outlook on the web renames the inline logo to `Outlook-VueTax.png` when it sends. The image still shows in the email; this is normal.
- Classic Outlook for Windows downloads the add-in when it starts; after the admin deploys it, restart Outlook once if it was already open.
- Not tested yet: **Outlook for Mac**. Outlook mobile doesn't run this kind of add-in.
