"""DocBinder

Drop documents into the Inbox folder and they get merged, in the order
you added them, into one living PDF next to this program: Binder.pdf.

Supported inputs: .pdf, .docx, .doc, .png, .jpg, .jpeg
Word files are converted with Microsoft Word if it is installed,
otherwise with LibreOffice if that is installed.

Run it and leave the window open:  python binder.py
Process whatever is waiting and exit:  python binder.py --once
"""

import os
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

from pypdf import PdfReader, PdfWriter

WORD_EXTENSIONS = {".doc", ".docx"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg"}
SUPPORTED = {".pdf"} | WORD_EXTENSIONS | IMAGE_EXTENSIONS

# Everything lives next to the program itself, whether it runs as a
# script or as a frozen exe.
if getattr(sys, "frozen", False):
    BASE = Path(sys.executable).resolve().parent
else:
    BASE = Path(__file__).resolve().parent

INBOX = BASE / "Inbox"
LIBRARY = BASE / "Library"
ORIGINALS = LIBRARY / "originals"
SKIPPED = BASE / "Could not add"
BINDER = BASE / "Binder.pdf"

POLL_SECONDS = 2
MAX_ATTEMPTS = 5

_attempts = {}


def say(message):
    print(message, flush=True)


def find_soffice():
    found = shutil.which("soffice")
    if found:
        return found
    candidates = [
        Path("C:/Program Files/LibreOffice/program/soffice.exe"),
        Path("C:/Program Files (x86)/LibreOffice/program/soffice.exe"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path("/usr/bin/soffice"),
    ]
    for candidate in candidates:
        if candidate.exists():
            return str(candidate)
    return None


def convert_word_with_word(source, destination):
    """Convert a .doc or .docx to PDF using Microsoft Word (Windows only)."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(source), ReadOnly=True)
        try:
            doc.SaveAs(str(destination), FileFormat=17)  # 17 = wdFormatPDF
        finally:
            doc.Close(False)
    finally:
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


def convert_word_with_soffice(source, destination, soffice):
    with tempfile.TemporaryDirectory() as workdir:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf",
             "--outdir", workdir, str(source)],
            check=True, capture_output=True, timeout=120,
        )
        produced = Path(workdir) / (source.stem + ".pdf")
        if not produced.exists():
            raise RuntimeError("LibreOffice did not produce a PDF")
        shutil.move(str(produced), str(destination))


def convert_word(source, destination):
    if sys.platform == "win32":
        try:
            convert_word_with_word(source, destination)
            return
        except ImportError:
            pass
        except Exception as error:
            say("  Microsoft Word could not convert it (%s)" % error)
    soffice = find_soffice()
    if soffice:
        convert_word_with_soffice(source, destination, soffice)
        return
    raise RuntimeError(
        "No way to convert Word files. Install Microsoft Word or LibreOffice."
    )


def convert_image(source, destination):
    from PIL import Image

    image = Image.open(source)
    if image.mode != "RGB":
        image = image.convert("RGB")
    image.save(str(destination), "PDF", resolution=150.0)


def is_ignorable(path):
    name = path.name
    return (
        name.startswith("~$")
        or name.startswith(".")
        or name.endswith((".tmp", ".crdownload", ".part"))
    )


def is_still_copying(path):
    """A file that is mid-copy changes size between two quick looks."""
    try:
        first = path.stat().st_size
        time.sleep(0.5)
        second = path.stat().st_size
    except OSError:
        return True
    return first != second


def next_library_name(stem):
    stamp = datetime.now().strftime("%Y-%m-%d %H.%M.%S")
    target = LIBRARY / ("%s %s.pdf" % (stamp, stem))
    counter = 2
    while target.exists():
        target = LIBRARY / ("%s %s (%d).pdf" % (stamp, stem, counter))
        counter += 1
    return target


def move_out_of_the_way(path, reason):
    say("  Could not add %s (%s)" % (path.name, reason))
    SKIPPED.mkdir(parents=True, exist_ok=True)
    destination = SKIPPED / path.name
    counter = 2
    while destination.exists():
        destination = SKIPPED / ("%s (%d)%s" % (path.stem, counter, path.suffix))
        counter += 1
    try:
        shutil.move(str(path), str(destination))
    except OSError:
        pass
    _attempts.pop(path.name, None)


def ingest(path):
    """Turn one Inbox file into a PDF in the Library. True if added."""
    extension = path.suffix.lower()
    target = next_library_name(path.stem)
    say("Adding %s ..." % path.name)
    try:
        if extension == ".pdf":
            reader = PdfReader(str(path))
            if len(reader.pages) == 0:
                raise ValueError("the PDF has no pages")
            shutil.move(str(path), str(target))
        else:
            if extension in WORD_EXTENSIONS:
                convert_word(path, target)
            else:
                convert_image(path, target)
            ORIGINALS.mkdir(parents=True, exist_ok=True)
            original_home = ORIGINALS / path.name
            counter = 2
            while original_home.exists():
                original_home = ORIGINALS / (
                    "%s (%d)%s" % (path.stem, counter, path.suffix)
                )
                counter += 1
            shutil.move(str(path), str(original_home))
    except PermissionError:
        # Probably still open or still copying; leave it for the next pass.
        attempts = _attempts.get(path.name, 0) + 1
        _attempts[path.name] = attempts
        if attempts >= MAX_ATTEMPTS:
            move_out_of_the_way(path, "the file stayed locked by another program")
        if target.exists():
            target.unlink()
        return False
    except Exception as error:
        if target.exists():
            target.unlink()
        move_out_of_the_way(path, str(error))
        return False
    _attempts.pop(path.name, None)
    say("  Added.")
    return True


def library_snapshot():
    return tuple(
        sorted((p.name, p.stat().st_size) for p in LIBRARY.glob("*.pdf"))
    )


def rebuild():
    """Merge every PDF in the Library into Binder.pdf. True on success."""
    parts = sorted(LIBRARY.glob("*.pdf"))
    if not parts:
        say("The Library is empty, nothing to combine yet.")
        return True
    writer = PdfWriter()
    added = 0
    for part in parts:
        try:
            writer.append(str(part))
            added += 1
        except Exception as error:
            say("  Skipping %s in the Library (%s)" % (part.name, error))
    if added == 0:
        return True
    scratch = BASE / "Binder.building.pdf"
    try:
        with open(scratch, "wb") as handle:
            writer.write(handle)
        os.replace(scratch, BINDER)
    except PermissionError:
        say("Binder.pdf is open in another program. Close it and I will retry.")
        if scratch.exists():
            try:
                scratch.unlink()
            except OSError:
                pass
        return False
    say("Binder.pdf updated: %d documents, %d pages." % (added, count_pages()))
    return True


def count_pages():
    try:
        return len(PdfReader(str(BINDER)).pages)
    except Exception:
        return 0


def process_inbox():
    """Convert and file everything waiting in the Inbox. True if anything changed."""
    changed = False
    waiting = [
        p for p in sorted(INBOX.iterdir(), key=lambda p: p.stat().st_mtime)
        if p.is_file() and not is_ignorable(p)
    ]
    for path in waiting:
        if path.suffix.lower() not in SUPPORTED:
            move_out_of_the_way(path, "only PDF, Word, JPG and PNG files work")
            continue
        if is_still_copying(path):
            continue
        if ingest(path):
            changed = True
    return changed


def banner():
    say("=" * 58)
    say(" DocBinder is running")
    say("")
    say(" Drop files here:      %s" % INBOX)
    say(" Your combined PDF is: %s" % BINDER)
    say("")
    say(" Keep this window open. Close it (or press Ctrl+C) to stop.")
    say("=" * 58)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    for folder in (INBOX, LIBRARY):
        folder.mkdir(parents=True, exist_ok=True)

    once = "--once" in sys.argv

    banner()
    process_inbox()
    binder_dirty = not rebuild()
    last_library = library_snapshot()

    if once:
        return

    while True:
        try:
            time.sleep(POLL_SECONDS)
            changed = process_inbox()
            current_library = library_snapshot()
            if current_library != last_library:
                changed = True
            if changed or binder_dirty:
                binder_dirty = not rebuild()
                last_library = library_snapshot()
        except KeyboardInterrupt:
            say("Stopped. Run it again any time.")
            return
        except Exception as error:
            say("Hiccup: %s (still running)" % error)
            time.sleep(POLL_SECONDS)


if __name__ == "__main__":
    main()
