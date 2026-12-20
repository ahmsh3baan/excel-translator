# Cell Translator: an Excel add-in

> **Two versions are in this repository:**
> - **Desktop (Excel for Windows)**: a file that lives on your computer. No website needed, so the repository can stay private.
>   See **[desktop/README.md](desktop/README.md)**.
> - **Web add-in** (this page): works in Excel on the web, Windows and Mac, but has to be hosted online (for example on GitHub Pages).

Select cells, then click **Translate**. Click **Undo Translate** to get the original text back.

These buttons appear in the **Translate** group on Excel's **Home** tab:

| Button | What it does |
|---|---|
| **Translate** | Translates the text in the selected cells |
| **Undo Translate** | Puts back the text from before the last translation (up to 20 steps) |
| **Settings** | Opens a side panel where you choose the languages (From / To) and where the result goes (replace the cells, or the column to the right) |

Formulas, numbers and dates are left alone. Only text is translated.

## Files

```
manifest.xml     tells Excel about the add-in (name, buttons, web address)
taskpane.html    the side panel
taskpane.css     its styling
taskpane.js      all the logic (translate, undo, settings)
assets/          button icons
```

## Setup (about 10 minutes, free)

An Office add-in is a small web page, so it must be hosted at an **https://** address.
GitHub Pages hosts it for free.

### 1. Put the files online

1. The files are already in this repository. GitHub Pages is free only for **public** repositories, so make it public first
   (**Settings → General → Danger Zone → Change visibility**), or use a paid GitHub plan.
2. In the repository, go to **Settings → Pages**. Under *Branch*, pick `main` and `/ (root)`, then click **Save**.
3. After a minute, the site is live at `https://ahmsh3baan.github.io/excel-translator/`.
   To check, open `.../taskpane.html` in your browser.

### 2. Check the manifest address

`manifest.xml` already points at `https://ahmsh3baan.github.io/excel-translator/`.
If you host the files somewhere else, replace that address everywhere in `manifest.xml`.
Download `manifest.xml` to your computer for the next step.

### 3. Load it into Excel

**Excel on the web (easiest):**
open a workbook → **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in** → choose `manifest.xml`.

**Excel for Windows:**
1. Make a folder, for example `C:\AddinManifests`, and copy `manifest.xml` into it.
2. Right-click the folder → **Properties → Sharing → Share…**, share it with yourself, and copy the network path (like `\\YOUR-PC\AddinManifests`).
3. In Excel: **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**.
   Paste the path into *Catalog Url*, click **Add catalog**, tick **Show in Menu**, click OK, and restart Excel.
4. **Home → Add-ins → More Add-ins → SHARED FOLDER** → select **Cell Translator** → **Add**.

**Excel for Mac:**
copy `manifest.xml` to
`~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` (create the `wef` folder if it doesn't exist),
restart Excel, then go to **Home → Add-ins → My Add-ins** and pick it.

## Using it

1. Click **Settings** once and choose your languages. They are remembered.
2. Select one cell or many, then click **Translate**.
3. Don't like the result? Click **Undo Translate**.

> Note: Excel's own Undo (Ctrl+Z) can't undo changes made by add-ins. Use the **Undo Translate** button instead.
> Its history lasts until you close the workbook.

## About the translation service

It uses the free [MyMemory](https://mymemory.translated.net/) API, which needs no key:

- about **5,000 characters a day** for free, or about **50,000** if you enter an email under *More options*
- quality is fine for short phrases and labels

### Want better quality? Switch to another service

Only the function `translateChunk` in `taskpane.js` calls the service. Swap in another one there,
such as DeepL, Google Cloud Translation, Azure Translator or the Claude API, and add its domain to
`<AppDomains>` in `manifest.xml`.
Don't put a secret API key in these files: anyone who can open the web page can read it.
For a paid service, keep the key on a small server of your own (a "proxy") and have the add-in call that server.

## Changing things

- **More languages:** add entries to `LANGUAGES` at the top of `taskpane.js`.
- **Different button names:** edit the `<bt:ShortStrings>` section of `manifest.xml`.
- After you change `taskpane.js`, `taskpane.html` or `taskpane.css`, upload them to GitHub again and restart Excel.
  After you change `manifest.xml`, remove the add-in and load it again.
