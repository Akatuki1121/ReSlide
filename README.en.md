# ReSlide

[日本語](./README.md) | **English**

An app that reads existing PowerPoint slides and improves readability by adjusting text size and layout. It can also add, split, or reorder slides when needed.

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://ko-fi.com/sousei_1121)

- **For:** Short project presentations and slides shown during presentations. Windows is the primary platform; the Mac build is best-effort for Apple Silicon (arm64).
- **Input:** Existing PowerPoint (.pptx) files you created.
- **How it evaluates slides:** Its criteria are based on the author's past slide-making experience and feedback received on actual presentation materials.

## Before and after

An example of the output. Body text has been increased to 24 pt.

Before

![Before](images/before.png)

After

![After](images/after.png)

## What it does

- Enlarges small text when there is enough free space, including table cells, labels inside diagrams, and footer notes.
- Fixes overlaps between text and diagrams or lines, and content extending beyond its container.
- Adjusts text size and layout when wrapped headings overlap body text.
- Aligns nearby elements whose positions are inconsistent.
- Splits overcrowded slides and adds pages.
- Reorders slides when their sequence does not fit the presentation flow.
- Can shorten body text instead of enlarging it.
- Flags repeated headings, very short final wrapped lines, inconsistent colors among aligned elements, and long footnotes. Fixable findings can be selected and applied in the GUI.
- Checks for updates at startup and shows a banner when a new version is available. It prefers an MSI when one is available; downloading and running it performs an in-place update. Releases without an MSI link to the zip package.

The adjusted presentation is saved as a new .pptx file. The original is left untouched.

## Notes on the criteria

These initial values are based on experience making project presentations and feedback received on them. They may be adjusted over time.

- 18 pt body text and 14 pt diagram labels were too small in practice.
- Body text should generally be at least 24 pt. In the end, 26–33 pt was easier to read.
- Give titles enough space and make headings clearly distinct from body text.
- Shortening body text is also an option when increasing the font size.

## Download and usage

### Install with MSI (recommended)

1. Download and run `ReSlide-<version>-win-x64-ja.msi` from Releases.
2. Launch ReSlide from the Start menu. You can also drag and drop a .pptx file onto its shortcut to open it.
3. To update, run the new MSI. It installs over the existing version.
4. To uninstall, open **Settings → Apps → Installed apps** in Windows and select ReSlide.

### Mac (best-effort)

1. Download and extract `ReSlide-<version>-mac-arm64.zip` from Releases, then open `ReSlide.app`.
2. The app is not signed or notarized. The first time you open it, right-click the app and choose **Open**. Use the same option if Gatekeeper shows a warning.
3. You can also drag and drop a .pptx file onto the ReSlide.app icon.
4. When reporting a problem, include the log file at `~/Library/Logs/ReSlide/reslide.log`.

The Mac build is a best-effort release for Apple Silicon (arm64). Windows remains the primary platform.

### Portable zip

Extract the zip and run `ReSlide.exe` from the ReSlide folder. You can also continue to drag and drop a .pptx file onto `ReSlide.bat`. To change the analysis criteria, edit `ReSlide/_internal/reslide_config.json`. To update the portable version, replace its files with those from the new zip.

See the included `使い方.txt` for more details.

- Windows is the primary platform. The Mac build is best-effort.
