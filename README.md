# PDF Editor · पीडीएफ एडिटर

Android PDF editor with Word / Excel / PowerPoint support and Hindi (Unicode + Krutidev). English / हिंदी interface.

## Download the app
Open the **Releases** section of this repository (right side on a computer, or scroll down on a phone),
tap the newest release, then tap **PDF-Editor.apk**. Open the downloaded file on your Android phone to install
(allow "Install unknown apps" when asked).

## How it is built
Every change pushed to `main` runs **Actions → Build APK**:
1. `scripts/prepare-assets.sh` copies the editor from `web/` and downloads the pinned open-source libraries
   (pdf.js, pdf-lib, mammoth, SheetJS, JSZip, html2canvas, Tesseract OCR with Hindi + English data) from npm.
2. Gradle builds the Android app (`app/`), a WebView that runs the editor fully offline.
3. The APK is attached to a new GitHub Release. If the build fails, an issue is opened with the error log.

## Project layout
- `web/` — the editor (HTML, CSS, JavaScript)
- `app/` — Android wrapper (`app.pdfeditor.hindi`), saves to Downloads/PDF Editor, supports "Open with" and "Share"
- Signed with the Android debug key so it installs directly; add your own key in `app/build.gradle` for the Play Store.
