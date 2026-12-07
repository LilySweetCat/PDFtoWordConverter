"""Локальная конвертация PDF в DOCX. Запуск: python converter.py."""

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
            # ponytail: масштабируем ширины, не шрифт; очень много столбцов потребуют ручной правки.
            ratio = available / total
            table.autofit = False
            for column in table.columns:
                column.width = round(column.width * ratio)
            # Прямой обход XML обрабатывает объединённые ячейки ровно один раз.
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
        raise ValueError("Выберите существующий PDF-файл.")
    if destination.suffix.lower() != ".docx":
        raise ValueError("Результат нужно сохранить с расширением .docx.")
    if source.resolve() == destination.resolve():
        raise ValueError("Исходный файл и результат должны отличаться.")

    # Сначала пишем во временный файл: ошибка не испортит прежний документ.
    fd, temporary = tempfile.mkstemp(suffix=".docx", dir=destination.parent)
    os.close(fd)
    converter = None
    try:
        converter = Converter(str(source))
        if converter.fitz_doc.needs_pass:
            raise ValueError("PDF защищён паролем. Сначала сохраните его без пароля.")
        if not len(converter.fitz_doc):
            raise ValueError("В PDF нет страниц.")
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
    window.title("PDF → Word · локально")
    window.geometry("570x340")
    window.minsize(500, 340)
    frame = ttk.Frame(window, padding=24)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text="PDF → Word", font=("Segoe UI", 20, "bold")).pack(anchor="w")
    ttk.Label(frame, text="Файлы обрабатываются на этом компьютере, без отправки в интернет.",
              wraplength=510).pack(anchor="w", pady=(10, 8))
    ttk.Label(frame, text="Сканы останутся картинками — распознавания текста нет.\n"
              "Сложная вёрстка может отличаться от оригинала.", wraplength=510).pack(anchor="w")
    status = tk.StringVar(value="Выберите PDF и место для сохранения Word.")
    results = queue.Queue()
    busy = False
    landscape = tk.BooleanVar(value=False)
    option = ttk.Checkbutton(frame, text="Альбомные страницы + таблицы по ширине",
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
        source = filedialog.askopenfilename(title="Выберите PDF", filetypes=[("PDF", "*.pdf")])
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
        status.set("Конвертация… Большой документ может занять несколько минут.")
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
            status.set("Не удалось конвертировать." if error else "Готово! Документ сохранён.")
            if error:
                messagebox.showerror("Ошибка конвертации", error)
            else:
                messagebox.showinfo("Готово", f"Документ сохранён:\n{destination}")
        window.after(150, poll)

    def close():
        if busy:
            messagebox.showinfo("Идёт конвертация", "Дождитесь завершения конвертации.")
        else:
            window.destroy()

    button = ttk.Button(frame, text="Выбрать PDF и конвертировать", command=choose)
    button.pack(anchor="w", pady=(18, 10))
    progress = ttk.Progressbar(frame, mode="indeterminate")
    progress.pack(fill="x")
    ttk.Label(frame, textvariable=status, wraplength=510).pack(anchor="w", pady=(10, 0))
    window.protocol("WM_DELETE_WINDOW", close)
    window.after(150, poll)
    window.mainloop()


if __name__ == "__main__":
    main()
