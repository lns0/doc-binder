# DocBinder

Drop documents into a folder. Get one combined PDF out. That's it.

You put PDFs, Word docs, or scanned images (JPG, PNG) into a folder called
`Inbox`, and DocBinder merges them all into a single file called
`Binder.pdf`. It keeps watching the folder, so any time you drop in a new
document, `Binder.pdf` updates itself with the new pages at the end.

## The easy way (no install)

1. Go to the [Releases page](../../releases) and download `DocBinder.exe`.
2. Put it in a new folder somewhere sensible, like `Documents\My Binder`.
3. Double click `DocBinder.exe`.
   Windows may warn you because the app isn't signed by a company.
   Click **More info**, then **Run anyway**.
4. A window opens and two folders appear next to the exe: `Inbox` and
   `Library`.
5. Drag any PDF, Word doc, or image into `Inbox`. A few seconds later,
   `Binder.pdf` appears next to the exe with everything combined.
6. Keep dropping files in whenever you find new ones. As long as the
   window is open, `Binder.pdf` keeps itself up to date. Closed the
   window? No problem, just run it again and it picks up where it left off.

Note for Word files: DocBinder uses Microsoft Word itself to do the
conversion, so Word needs to be installed on the computer. If you don't
have Word but do have the free LibreOffice, it uses that instead.

## Everyday questions

**Where did my original files go?**
Nothing is deleted. PDFs move into the `Library` folder. Word docs and
images get converted to PDF in the `Library`, and the untouched originals
are kept in `Library\originals`.

**How do I remove a document from the binder?**
Open the `Library` folder and delete the PDF you don't want. The binder
rebuilds itself without it.

**How do I change the order?**
Documents appear in the binder in the order of their file names in
`Library` (each one is stamped with the date you added it). Rename them to
reorder, for example put `01`, `02`, `03` at the front of the names.

**Why isn't Binder.pdf updating?**
If you have `Binder.pdf` open in Adobe Reader, Windows locks the file.
Close it, and DocBinder updates it on the next pass. (Viewing it in a
browser like Edge or Chrome is fine and never blocks updates.)

**A file didn't get added.**
Look for a folder called `Could not add`. Files that are corrupt or an
unsupported type end up there, and the DocBinder window says why.

## Optional: start it automatically with Windows

1. Press `Win + R`, type `shell:startup`, press Enter.
2. Right click `DocBinder.exe`, choose **Create shortcut**, and move the
   shortcut into that Startup folder.

## Running from source instead

If you'd rather run the Python script directly:

1. Install Python from [python.org](https://www.python.org/downloads/)
   and tick **Add python.exe to PATH** on the first screen.
2. Download this repo (green **Code** button, then **Download ZIP**) and
   extract it.
3. Double click `install.bat` once.
4. Double click `start.bat` any time you want it running.

It also works on Mac and Linux (`pip install -r requirements.txt`, then
`python3 binder.py`), using LibreOffice for Word conversion.
