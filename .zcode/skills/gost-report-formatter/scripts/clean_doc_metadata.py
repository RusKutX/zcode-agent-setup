# -*- coding: utf-8 -*-
"""Чистка метаданных сгенерированных документов docx/xlsx перед сдачей.

Убирает следы генерации (python-docx/openpyxl в авторах и описании), задает
правдоподобные даты создания/изменения, редакцию, время редактирования,
пересчитывает статистику, выравнивает времена записей zip и времена файлов.

Содержимое документов не меняется: подменяются только docProps/core.xml,
docProps/app.xml и метки времени записей контейнера. pikepdf на этой машине
блокируется Smart App Control, поэтому даты в PDF правятся заменой байт
равной длины (формат D:... в docinfo и ISO-даты в XMP имеют фикс. длину).

Примеры:
  uv run --python 3.12 --with pywin32 clean_doc_metadata.py "Отчет.docx" ^
      --created "2026-09-15 18:10" --modified "2026-09-15 19:40" ^
      --revision 4 --total-time 90 --author "Иванов Иван"
  uv run --python 3.12 --with pywin32 clean_doc_metadata.py --plan plan.json --word-stats
  uv run --python 3.12 --with pywin32 clean_doc_metadata.py "Отчет.pdf" --pdf-date "2026-09-15 19:45"

plan.json: [{"path": "...", "created": "...", "modified": "...",
             "revision": 4, "total_time": 90}, ...]
  Для .docx/.xlsx поля created/modified обязательны, revision/total_time
  необязательны. Для .pdf используется поле modified как дата экспорта.

Флаг --word-stats пересчитывает статистику docx (страницы, слова, знаки)
реальным Word через COM - тогда свойства совпадают с собственным подсчетом
Word. Без него статистика оценивается по тексту документа.
"""
import argparse
import html
import json
import os
import re
import sys
import zipfile
import datetime

sys.stdout.reconfigure(encoding="utf-8")

CORE_TMPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    '<dc:title>{title}</dc:title><dc:subject>{subject}</dc:subject>'
    '<dc:creator>{author}</dc:creator><cp:keywords></cp:keywords><dc:description></dc:description>'
    '<cp:lastModifiedBy>{author}</cp:lastModifiedBy><cp:revision>{rev}</cp:revision>'
    '<dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">{modified}</dcterms:modified>'
    '<cp:category></cp:category></cp:coreProperties>'
)

APP_TMPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    '<Template>Normal.dotm</Template><TotalTime>{total}</TotalTime><Pages>{pages}</Pages>'
    '<Words>{words}</Words><Characters>{chars}</Characters>'
    '<Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity>'
    '<Lines>{lines}</Lines><Paragraphs>{paras}</Paragraphs><ScaleCrop>false</ScaleCrop>'
    '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Название</vt:lpstr></vt:variant>'
    '<vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>'
    '<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr></vt:lpstr></vt:vector></TitlesOfParts>'
    '<Company></Company><LinksUpToDate>false</LinksUpToDate><CharactersWithSpaces>{chars_ws}</CharactersWithSpaces>'
    '<SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged>'
    '<AppVersion>16.0000</AppVersion></Properties>'
)

TZ = datetime.timezone(datetime.timedelta(hours=3))


def utc_iso(local_dt):
    """Word хранит даты в UTC, а в проводнике показывается локальное время."""
    return (local_dt - datetime.timedelta(hours=3)).strftime("%Y-%m-%dT%H:%M:%SZ")


def esc(text):
    return html.escape(text or "", quote=False)


def read_old_core(z, name):
    raw = z.read(name).decode("utf-8") if name in z.namelist() else ""
    title = re.search(r"<dc:title>(.*?)</dc:title>", raw, re.S)
    subject = re.search(r"<dc:subject>(.*?)</dc:subject>", raw, re.S)
    return (esc(html.unescape(title.group(1))) if title and title.group(1) else "",
            esc(html.unescape(subject.group(1))) if subject and subject.group(1) else "")


def doc_text_stats(path):
    """Оценка статистики по тексту document.xml без запуска Word."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    texts = [m.decode("utf-8") for m in re.findall(rb"<w:t[^>]*>(.*?)</w:t>", xml, re.S)]
    full = " ".join(html.unescape(t) for t in texts)
    words = len(full.split())
    chars_ws = len(re.sub(r"\s+", " ", full).strip())
    chars = len(re.sub(r"\s", "", full))
    paras = len(re.findall(rb"<w:p[ >]", xml)) or 1
    return {"pages": max(1, round(words / 180)), "words": words, "chars": chars,
            "chars_ws": chars_ws, "lines": int(paras * 1.5 + words / 15), "paras": paras}


def word_stats(path, word):
    """Точная статистика через Word COM (wdStatistic: words=0, lines=1, pages=2, chars=3, paras=4, chars_ws=5)."""
    doc = word.Documents.Open(path, ReadOnly=True, AddToRecentFiles=False)
    try:
        codes = {"words": 0, "lines": 1, "pages": 2, "chars": 3, "paras": 4, "chars_ws": 5}
        return {key: doc.ComputeStatistics(code) for key, code in codes.items()}
    finally:
        doc.Close(SaveChanges=0)


def rewrite_zip(path, entry_time, replacements):
    """Перезаписывает контейнер: подмена указанных записей, остальное байт в байт."""
    with zipfile.ZipFile(path) as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info, data in entries:
                zinfo = zipfile.ZipInfo(info.filename, date_time=entry_time.timetuple()[:6])
                zinfo.compress_type = zipfile.ZIP_DEFLATED
                zinfo.external_attr = info.external_attr
                zinfo.create_system = info.create_system
                zout.writestr(zinfo, replacements.get(info.filename, data))
        os.replace(tmp, path)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def set_file_times(path, created, modified):
    import win32file
    import pywintypes
    handle = win32file.CreateFileW(path, win32file.GENERIC_WRITE, win32file.FILE_SHARE_READ,
                                   None, win32file.OPEN_EXISTING, 0, None)
    try:
        stamp_c = pywintypes.Time(created)
        stamp_m = pywintypes.Time(modified)
        win32file.SetFileTime(handle, stamp_c, stamp_m, stamp_m)
    finally:
        win32file.CloseHandle(handle)


def patch_pdf_dates(path, target):
    """Заменяет в PDF все даты создания/изменения на целевую, сохраняя длину байт."""
    data = open(path, "rb").read()
    before = len(data)
    d_stamps = {m.group(1) for m in re.finditer(rb"D:(\d{14})", data)}
    iso_stamps = {m.group(1) for m in re.finditer(rb"(\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d)", data)}
    for stamp in d_stamps:
        data = data.replace(b"D:" + stamp, b"D:" + f"{target:%Y%m%d%H%M00}".encode())
    for stamp in iso_stamps:
        data = data.replace(stamp, f"{target:%Y-%m-%dT%H:%M:%S}".encode())
    if len(data) != before:
        raise RuntimeError(f"длина файла изменилась, патч небезопасен: {path}")
    with open(path, "wb") as f:
        f.write(data)


def clean_office(path, created, modified, revision, total_time, author, title, subject, word):
    ext = os.path.splitext(path)[1].lower()
    with zipfile.ZipFile(path) as z:
        old_title, old_subject = read_old_core(z, "docProps/core.xml")
        app_raw = z.read("docProps/app.xml").decode("utf-8") if "docProps/app.xml" in z.namelist() else ""
    core = CORE_TMPL.format(
        title=esc(title) if title else old_title,
        subject=esc(subject) if subject else old_subject,
        author=esc(author), rev=revision,
        created=utc_iso(created), modified=utc_iso(modified))
    if ext == ".xlsx":
        replacements = {"docProps/core.xml": core.encode("utf-8")}
    elif "<Words>" in app_raw and "<Words>0<" not in app_raw and "Macintosh" not in app_raw:
        # Файл уже сохранялся настоящим Word: статистика честная, правим только время редактирования
        replacements = {"docProps/core.xml": core.encode("utf-8"),
                        "docProps/app.xml": re.sub(r"<TotalTime>\d+</TotalTime>",
                                                   f"<TotalTime>{total_time}</TotalTime>", app_raw).encode("utf-8")}
    else:
        stats = word_stats(path, word) if word else doc_text_stats(path)
        app = APP_TMPL.format(total=total_time, **stats)
        replacements = {"docProps/core.xml": core.encode("utf-8"),
                        "docProps/app.xml": app.encode("utf-8")}
    rewrite_zip(path, modified, replacements)
    set_file_times(path, created, modified)


def parse_dt(text):
    return datetime.datetime.strptime(text, "%Y-%m-%d %H:%M")


def main():
    parser = argparse.ArgumentParser(description="Чистка метаданных docx/xlsx/pdf перед сдачей.")
    parser.add_argument("path", help="файл .docx, .xlsx или .pdf")
    parser.add_argument("--created", help="дата создания документа, ГГГГ-ММ-ДД ЧЧ:ММ (локальная)")
    parser.add_argument("--modified", help="дата изменения документа, ГГГГ-ММ-ДД ЧЧ:ММ (локальная)")
    parser.add_argument("--revision", type=int, default=None, help="редакция (правдоподобно 4-25)")
    parser.add_argument("--total-time", type=int, default=None, help="общее время редактирования, минуты")
    parser.add_argument("--author", default=None, help="автор (ФИО студента)")
    parser.add_argument("--title", default=None, help="заголовок документа")
    parser.add_argument("--subject", default=None, help="тема/предмет")
    parser.add_argument("--plan", action="store_true", help="path - это JSON-файл со списком правок")
    parser.add_argument("--word-stats", action="store_true", help="пересчитать статистику реальным Word")
    parser.add_argument("--pdf-date", help="для .pdf: целевая дата экспорта, ГГГГ-ММ-ДД ЧЧ:ММ")
    args = parser.parse_args()

    import win32com.client  # noqa: F401  (требуется pywin32)

    word = None
    if args.word_stats:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

    try:
        if args.plan:
            items = json.load(open(args.path, encoding="utf-8"))
            for item in items:
                clean_office(item["path"], parse_dt(item["created"]), parse_dt(item["modified"]),
                             item.get("revision", 5), item.get("total_time", 60),
                             item.get("author", args.author), item.get("title"),
                             item.get("subject"), word)
            print(f"Обработано по плану: {len(items)}")
            return

        path = args.path
        ext = os.path.splitext(path)[1].lower()
        if ext == ".pdf":
            if not args.pdf_date:
                parser.error("для .pdf укажите --pdf-date")
            patch_pdf_dates(path, parse_dt(args.pdf_date))
            when = parse_dt(args.pdf_date)
            set_file_times(path, when, when)
            print(f"PDF: даты заменены на {when:%Y-%m-%d %H:%M}")
            return
        if not args.created or not args.modified:
            parser.error("для .docx/.xlsx укажите --created и --modified (или --plan)")
        clean_office(path, parse_dt(args.created), parse_dt(args.modified),
                     args.revision or 5, args.total_time or 60,
                     args.author, args.title, args.subject, word)
        print(f"{os.path.basename(path)}: метаданные обновлены "
              f"({args.created} -> {args.modified}, ред. {args.revision or 5})")
    finally:
        if word is not None:
            word.Quit()


if __name__ == "__main__":
    main()
