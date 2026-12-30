# Drag-N-Go — Outlook Web & New Outlook Add-in

100% local in-browser companion Web Add-in for **New Outlook**, **Outlook on the Web**, and **Classic Outlook** (including **Shared Mailboxes** and **Task Pane pinning**).

- **Zero backend / zero Microsoft Graph API** — no Entra ID app registration, no servers, and no email data leaves the user's computer.
- **Automatic `<Email Subject>` subfolders** — saves the email PDF and all attachments directly into a clean `<Email Subject>` subfolder inside the user's chosen save folder (no ZIP files, no date prefixes, spaces preserved).
- **Export Options (parity with Drag-N-Go Classic v1.3)** under the Settings gear (`⚙`):
  - **Attached emails (`.msg`, `.eml`) → PDF** + recursive inner attachment extraction *(enabled by default)*
  - **Attached Word docs (`.docx`, `.rtf`, `.doc`) → PDF** *(unchecked by default; legacy binary `.doc` safely keeps original format)*
  - **Attached Excel & CSV docs (`.xlsx`, `.xls`, `.xlsm`, `.xlsb`, `.csv`) → PDF** *(unchecked by default)*
  - **Attached images (`HEIC`, `JPG`, `PNG`, `GIF`, multi-page `TIF`, `WebP`, `BMP`) → PDF** *(unchecked by default)*
  - Safe fallback: password-protected or unreadable attachments automatically keep their original file format.

---

## Local Development & Testing

```powershell
cd web-addin
npm install
npm run build
npm run validate
```

To run the local HTTPS dev server (`https://localhost:3000`) for testing in New Outlook or Outlook on the Web:

```powershell
npm run dev-server
```

Then open **https://aka.ms/olksideload** → **My add-ins → Custom Addins → + Add a custom add-in → Add from file...** and select `web-addin/manifest.xml`.

---

## Hosting on GitHub Pages (Production)

This repository includes `.github/workflows/deploy-web-addin.yml`, which automatically builds `web-addin/` and deploys `web-addin/dist/` to GitHub Pages whenever changes are pushed to `main`.

1. In GitHub, open **Settings → Pages → Build and deployment → Source** and select **GitHub Actions**.
2. Once deployed, the production manifest is live at:
   `https://dcharest-andover.github.io/Drag-N-Go/manifest.xml`

### Installing for Users
- **Individual / Standalone:** Go to **https://aka.ms/olksideload** → **My add-ins → Custom Addins → + Add a custom add-in → Add from URL...** and enter the manifest URL above.
- **Organization-Wide (M365 / Domain):** Upload the production `manifest.xml` once in **Microsoft 365 Admin Center → Settings → Integrated apps → Upload custom apps**.
