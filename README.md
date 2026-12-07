# Company Signature – free event-based Outlook add-in

## Files

| File | Purpose |
|---|---|
| `manifest.xml` | Tells Outlook where the add-in lives and that it runs on `OnNewMessageCompose` |
| `commands.html` | Invisible runtime page (web, new Outlook, Mac, mobile) |
| `launchevent.js` | The logic: builds the HTML signature, inserts it |
| `Export-SignatureUsers.ps1` | Optional: exports job title/phone from Entra into `users.json` |
| `assets/` | `logo.png`, `icon-16/32/64/80/128.png` (you provide these) |

## 1. Customize
- Replace every `https://github.com/gh-sp-corp` in `manifest.xml` and `launchevent.js` with your host.
- Edit `CONFIG` and the HTML templates in `launchevent.js`.
- Put a logo and icons into `assets/`.

## 2. Host (static HTTPS only, no backend)
The host needs a publicly trusted TLS certificate and must be reachable from all clients, including phones off VPN.
Free options:
- **Azure Static Web Apps** (free tier): `swa deploy` or a GitHub/GitLab pipeline
- GitHub Pages (public repo)
- Your own nginx/k8s ingress with Let's Encrypt

Upload: `commands.html`, `launchevent.js`, `users.json` (optional), `assets/*`.

## 3. Test (just you)
Outlook on the web → Get Add-ins → My add-ins → **Add a custom add-in → From file** → `manifest.xml`.
Start a new mail, and the signature should appear.

## 4. Deploy to everyone
Microsoft 365 admin center → Settings → **Integrated apps** → Upload custom apps →
App type **Office Add-in** → upload `manifest.xml` → assign to a group (start with a pilot group) → Deploy.
Event-based add-ins only auto-run when they're admin-deployed this way.
Rollout can take several hours, up to about a day.

## 5. Keep user data fresh (optional)
Run `Export-SignatureUsers.ps1` nightly and upload `users.json`.
If `userDataUrl` is `null`, the add-in only uses display name and email.

## Updating
- Changed the template or JS: re-upload the files. No admin action needed. Classic Outlook may cache the old version for a while.
- Changed `manifest.xml` (URLs, events, version): bump `<Version>` and re-upload in Integrated apps.

## Limits
- Needs internet at compose time. On failure, the mail just has no signature.
- Doesn't run when you edit an existing draft, or for mails created via the iOS Share sheet.
- On mobile, the user's own mobile signature flashes briefly and is then replaced.
- Max 5 event-based add-ins active at once (desktop) or 1 (mobile).
- Mails sent from scanners, apps or SMTP relays don't get it. Use a transport rule for those if needed.
