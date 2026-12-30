# AnchorCast v1.9.1

## Bible imports on Windows and macOS

Bible Manager now tells you when a translation has been saved and how many verses it contains. In v1.9.0, the window could stay on **Processing…** after a successful save or an error.

- **Tools → Bible Manager** and **Settings → Preferences → Bible Versions → General** now use the same importer.
- Choose a JSON file, drop it on the upload area, or paste JSON under **Custom Translation**. Supported files include flat verse lists and nested books, chapters and verses with numeric book IDs.
- If a file is empty, malformed or unsupported, the importer explains the problem. Registration and storage errors are also visible. You can correct the problem and select the same file again.
- The importer asks before replacing a translation already shown as installed. A code selected on a translation card applies to that file picker only.
- If a save succeeds but the list fails to refresh, the message tells you to check the installed list. If AnchorCast cannot confirm a save, check the list before retrying.

## If you saw “Processing…” on an earlier version

1. Open **Tools → Bible Manager** and look for the translation abbreviation and verse count under **Installed Translations**.
2. If it appears, select it in the main window and check a familiar verse in that translation.
3. If it is missing, import the original JSON once. For a custom version, enter an unused abbreviation of up to 10 letters or digits. Keep your original file.

The update leaves existing Bible files in place. Older files saved in an unsupported layout need to be imported again from the original source. Additional Bible translations still use the existing registration process.

## Installer and update notes

Choose the installer that matches your operating system and processor. Full includes the speech model when packaged with the offline resources. Light downloads the model in the app. Mac update metadata now uses the filenames expected by the Apple Silicon and Intel clients.
