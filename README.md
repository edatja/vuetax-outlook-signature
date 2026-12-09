# VueTax signature on send (Outlook add-in)

When you click **Send** in Outlook, this add-in checks the part of the email you wrote (everything above the quoted thread). If your signature isn't there, it adds `signature.html` right under your text, above the quoted thread, with `logo.png` embedded inline (`cid:vuetax-logo.png`), then lets the email go. If the signature is already there, it does nothing.

- Uses Outlook Smart Alerts (`OnMessageSend`, Mailbox requirement set 1.12, `SendMode="PromptUser"`). If the add-in fails or times out, Outlook asks **Send anyway / Don't send**, so you can always send.
- Hosted on GitHub Pages: https://edatja.github.io/vuetax-outlook-signature/ (repo: https://github.com/edatja/vuetax-outlook-signature).
- Manifest: https://edatja.github.io/vuetax-outlook-signature/manifest.xml (XML manifest).
- Nothing leaves Outlook: the add-in only reads and edits the email you are sending, inside Outlook. No server of ours sees your mail.

## What counts as "already signed"

Only the part above the quoted thread is checked. The quoted thread starts at the first of: `<div id="appendonsend">`, `<div id="divRplyFwdMsg">` (with the `<hr>` above it), a `From:` … `Sent:`/`Date:` header block, or a `____` separator line. That part is "signed" if it contains `id="vuetax-sig"`, Outlook's own `id="Signature"` block, or the text "Founder · Enrolled Agent". Signatures in earlier emails of the thread don't count.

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
3. GitHub rebuilds and publishes in about a minute (Actions tab). Outlook picks up the new version within about 10 minutes (browser cache); restart Outlook if you want it sooner. You do not need to reinstall the add-in.

## Remove the add-in

- **Deployed by admin (Microsoft 365 admin center):** admin.microsoft.com > Settings > Integrated apps > click **VueTax Signature** > **Remove app** (or change **Users** to nobody). It disappears from Outlook within about 24 hours.
- **Sideloaded:** in Outlook on the web open https://aka.ms/olksideload > **My add-ins** > under **Custom Addins**, the **…** on **VueTax Signature** > **Remove**.
- To stop it temporarily without removing it, delete the repo's GitHub Pages site or rename `src/launchevent.js`: Outlook will then show "Send anyway / Don't send" on every send until you put it back.

## Test results

_To be filled in._
