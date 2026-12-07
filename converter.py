"""Local converter PDF в DOCX. Run: python converter.py."""

import os
from pathlib import Path
import queue
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from pdf2docx import Converter
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table


def fit_landscape(document):
    for section in document.sections:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width, section.page_height = (
            max(section.page_width, section.page_height),
            min(section.page_width, section.page_height))

    sections = list(document.sections)
    section_index = 0
    for element in document.element.body:
        if element.tag == qn("w:p") and element.find("w:pPr/w:sectPr", element.nsmap) is not None:
            section_index += 1
        elif element.tag == qn("w:tbl"):
            section = sections[section_index]
            available = section.page_width - section.left_margin - section.right_margin
            table = Table(element, document)
            widths = [column.width for column in table.columns]
            total = sum(widths)
            if not total:
                continue
            ratio = available / total
            table.autofit = False
            for column in table.columns:
                column.width = round(column.width * ratio)
            # A direct XML traversal processes merged cells exactly once.
            fitted = [column.width for column in table.columns]
            for row in table.rows:
                index = row.grid_cols_before
                for cell in row._tr.tc_lst:
                    cell.width = sum(fitted[index:index + cell.grid_span])
                    index += cell.grid_span
            properties = element.find(qn("w:tblPr"))
            for name, value in (("tblW", round(available / 635)), ("tblInd", 0)):
                setting = properties.find(qn("w:" + name))
                if setting is None:
                    setting = OxmlElement("w:" + name)
                    properties.append(setting)
                setting.set(qn("w:type"), "dxa")
                setting.set(qn("w:w"), str(value))


def convert_pdf(source, destination, landscape=False):
    source, destination = Path(source), Path(destination)
    if not source.is_file() or source.suffix.lower() != ".pdf":
        raise ValueError("Select existing PDF file.")
    if destination.suffix.lower() != ".docx":
        raise ValueError("The result should be saved with the .docx extension.")
    if source.resolve() == destination.resolve():
        raise ValueError("The source file and the result must be different.")

    # First, we write to a temporary file: an error won’t corrupt the original document.
    fd, temporary = tempfile.mkstemp(suffix=".docx", dir=destination.parent)
    os.close(fd)
    converter = None
    try:
        converter = Converter(str(source))
        if converter.fitz_doc.needs_pass:
            raise ValueError("The PDF is password-protected. First, save it without a password.")
        if not len(converter.fitz_doc):
            raise ValueError("There are no pages in the PDF.")
        converter.convert(temporary, ignore_page_error=False)
        converter.close()
        converter = None
        if landscape:
            document = Document(temporary)
            fit_landscape(document)
            document.save(temporary)
        os.replace(temporary, destination)
    finally:
        if converter is not None:
            converter.close()
        if os.path.exists(temporary):
            os.unlink(temporary)


def main():
    window = tk.Tk()
    window.title("PDF → Word")
    window.geometry("570x340")
    window.minsize(500, 340)
    frame = ttk.Frame(window, padding=24)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text="PDF → Word", font=("Segoe UI", 20, "bold")).pack(anchor="w")
    ttk.Label(frame, text="Files are processed on this computer, without being sent over the internet.",
              wraplength=510).pack(anchor="w", pady=(10, 8))
    ttk.Label(frame, text="The scans will remain images — there is no text recognition.\n"
              "Complex layouts may differ from the original.", wraplength=510).pack(anchor="w")
    status = tk.StringVar(value="Select the PDF and the location where the Word file should be saved.")
    results = queue.Queue()
    busy = False
    landscape = tk.BooleanVar(value=False)
    option = ttk.Checkbutton(frame, text="Landscape-oriented pages + tables spanning the full width",
                             variable=landscape)
    option.pack(anchor="w", pady=(12, 0))

    def worker(source, destination, use_landscape):
        try:
            convert_pdf(source, destination, landscape=use_landscape)
            results.put((destination, None))
        except Exception as error:
            results.put((destination, str(error) or type(error).__name__))

    def choose():
        nonlocal busy
        source = filedialog.askopenfilename(title="Select PDF", filetypes=[("PDF", "*.pdf")])
        if not source:
            return
        destination = filedialog.asksaveasfilename(
            title="Сохранить Word", defaultextension=".docx",
            initialdir=str(Path(source).parent), initialfile=Path(source).stem + ".docx",
            filetypes=[("Документ Word", "*.docx")], confirmoverwrite=True)
        if not destination:
            return
        busy = True
        button.config(state="disabled")
        option.config(state="disabled")
        status.set("Converting… A large document may take a few minutes.")
        progress.start()
        threading.Thread(target=worker, args=(source, destination, landscape.get()), daemon=True).start()

    def poll():
        nonlocal busy
        try:
            destination, error = results.get_nowait()
        except queue.Empty:
            pass
        else:
            busy = False
            progress.stop()
            button.config(state="normal")
            option.config(state="normal")
            status.set("Conversion failed." if error else "Done! The document has been saved.")
            if error:
                messagebox.showerror("Conversion error", error)
            else:
                messagebox.showinfo("Ready", f"The document has been saved:\n{destination}")
        window.after(150, poll)

    def close():
        if busy:
            messagebox.showinfo("Converting...", "Wait for the conversion to complete.")
        else:
            window.destroy()

    button = ttk.Button(frame, text="Select a PDF and convert it", command=choose)
    button.pack(anchor="w", pady=(18, 10))
    progress = ttk.Progressbar(frame, mode="indeterminate")
    progress.pack(fill="x")
    ttk.Label(frame, textvariable=status, wraplength=510).pack(anchor="w", pady=(10, 0))
    window.protocol("WM_DELETE_WINDOW", close)
    window.after(150, poll)
    window.mainloop()


if __name__ == "__main__":
    main()
