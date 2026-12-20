# Cell Translator: desktop version (Excel for Windows)

This version lives **on your laptop** as an Excel add-in file (`.xlam`).
It doesn't need GitHub Pages or any website, so this repository can stay private.

Excel itself works offline, but the **translating needs an internet connection**:
the text is sent to the free MyMemory translation service.

You do the setup below once. About 5 minutes.

---

## Step 1: Download the code file

1. On GitHub, open the `desktop` folder and click **CellTranslator.bas**.
2. Click the **Download raw file** button (the arrow pointing down, top right of the code).
3. Save it somewhere easy to find, such as your Desktop.

## Step 2: Turn it into an Excel add-in

1. Open Excel and create a **blank workbook**.
2. Press **Alt + F11**. The VBA editor opens.
3. In the editor's menu: **File → Import File…** → choose `CellTranslator.bas` → **Open**.
   On the left, *Modules → CellTranslator* now appears.
4. Close the VBA editor window.
5. In Excel: **File → Save As → Browse**.
   - *Save as type*: choose **Excel Add-in (\*.xlam)**.
     Excel switches to its own *AddIns* folder automatically. Keep that folder.
   - *File name*: `CellTranslator`
   - Click **Save**.
6. Close this workbook. You don't need it anymore.

## Step 3: Switch the add-in on

1. **File → Options → Add-ins**.
2. At the bottom, next to *Manage: Excel Add-ins*, click **Go…**
3. Tick **CellTranslator** → **OK**.
   (If it's not in the list, click **Browse…** and pick `CellTranslator.xlam`.)

From now on it loads every time Excel starts.

## Step 4: Add the buttons to the ribbon

1. **File → Options → Customize Ribbon**.
2. In the list on the **right**, click **Home**, then click **New Group**.
   Click **Rename…**, type `Translate`, pick an icon, **OK**.
3. At the top **left**, change *Choose commands from* to **Macros**.
4. Add these four, one at a time: click the macro, then **Add >>**.

   | Macro | Rename it to (click **Rename…**) | Suggested icon |
   |---|---|---|
   | `TranslateSelection` | Translate | globe or arrow |
   | `UndoTranslation` | Undo Translate | curved arrow |
   | `TranslatorSettings` | Translate Settings | gear |
   | `SwapLanguages` | Swap Languages | two arrows |

5. Click **OK**.

The **Translate** group now shows on your **Home** tab.

---

## Using it

1. Click **Translate Settings** once. Type the *From* and *To* language codes (for example `en` and `ar`),
   then choose whether the translation **replaces** the cells or goes in the **column to the right**.
   Your choices are remembered.
2. Select one cell or a block of cells, then click **Translate**.
   The status bar at the bottom shows the progress.
3. To get the original back, click **Undo Translate**, or press **Ctrl + Z** right after translating.
   You can undo up to 20 translations, until you close Excel.
4. **Swap Languages** switches *From* and *To* (for example, to translate back).

Formulas, numbers and dates are never changed. Only cells with text are translated.

## If something goes wrong

| Problem | What to do |
|---|---|
| *"Macros have been disabled"* or the buttons do nothing | Make sure the `.xlam` was saved in Excel's own *AddIns* folder (Step 2.5). That folder is trusted by default. |
| *"Could not reach the translation service"* | Check your internet connection. |
| *"MYMEMORY WARNING: you used all available free translations"* | You reached the daily limit. Add your email in **Translate Settings** for a higher limit, or wait until tomorrow. |
| A macro name is missing in Customize Ribbon | The add-in isn't switched on. Repeat Step 3. |

## Changing the code later

Press **Alt + F11**, open *VBAProject (CellTranslator.xlam) → Modules → CellTranslator*, make the change,
then press **Ctrl + S** while the editor is open to save the add-in.
