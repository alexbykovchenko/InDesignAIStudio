"""Импорт статей из Word (.docx), InCopy (.icml), TXT и Markdown без внешних зависимостей.

Документ .docx читается как ZIP/XML: извлекаются абзацы и таблицы, стили
Word используются для заголовков статей (Title / Heading 1 / Заголовок 1),
лида (Лид / Lead), подзаголовков (Heading 2+ / Заголовок 2+) и цитат (Quote / Цитата).
Один файл может содержать несколько статей: каждая начинается с заголовка
верхнего уровня. Если заголовков нет, получается одна статья с именем файла.
"""
import pathlib
import re
import zipfile
import tempfile
import shutil
import locale
import xml.etree.ElementTree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}


class DocxError(Exception):
    pass


def _q(tag):
    return '{%s}%s' % (W, tag)


def _local(tag):
    return tag.rsplit('}', 1)[-1] if '}' in tag else tag


def _style_maps(z):
    names = {}
    based = {}
    try:
        root = ET.fromstring(z.read('word/styles.xml'))
    except Exception:
        return names, based
    for st in root.findall('.//w:style', NS):
        if st.get(_q('type')) not in (None, 'paragraph'):
            continue
        sid = st.get(_q('styleId'))
        if not sid:
            continue
        name_el = st.find('w:name', NS)
        names[sid] = (name_el.get(_q('val')) if name_el is not None else '') or ''
        base_el = st.find('w:basedOn', NS)
        based[sid] = base_el.get(_q('val')) if base_el is not None else None
    return names, based


def _style_chain(style_id, names, based):
    """Возвращает имена стиля и его родителей (для пользовательских стилей на основе Heading)."""
    chain = []
    seen = set()
    sid = style_id
    while sid and sid not in seen and len(chain) < 10:
        seen.add(sid)
        chain.append((names.get(sid) or '').strip())
        sid = based.get(sid)
    return chain


def _heading_level(style_id, names, based):
    """0 — Title/Название, 1..6 — Heading/Заголовок, None — обычный абзац."""
    if not style_id:
        return None
    chain = _style_chain(style_id, names, based)
    candidates = chain + [style_id]
    for value in candidates:
        low = str(value or '').strip().lower()
        if not low:
            continue
        m = re.search(r'(?:heading|заголовок)\s*([1-9])', low)
        if m:
            return min(6, int(m.group(1)))
        if re.match(r'^(?:title|название)(?:\s|$)', low):
            return 0
    return None


def _is_lead_style(style_id, names, based):
    """Стиль абзаца-лида: «Лид», «Лид статьи», Lead, Lead paragraph (не заголовок и не основной текст)."""
    if not style_id:
        return False
    for value in _style_chain(style_id, names, based):
        low = str(value or '').strip().lower()
        if not low:
            continue
        if 'лид' in low or re.search(r'(^|[^a-z])lead([^a-z]|$)', low):
            return True
    return False


def _is_quote_style(style_id, names, based):
    if not style_id:
        return False
    for value in _style_chain(style_id, names, based):
        low = str(value or '').strip().lower()
        if 'quote' in low or 'цитат' in low or 'выноск' in low:
            return True
    return False


def _para_text(p):
    parts = []
    for el in p.iter():
        tag = _local(el.tag)
        if tag == 't':
            parts.append(el.text or '')
        elif tag in ('tab', 'br', 'cr'):
            parts.append(' ')
    text = ''.join(parts).replace('\u00a0', ' ')
    return re.sub(r'\s+', ' ', text).strip()


def _iter_blocks(body, names, based):
    """По абзацам и ячейкам таблиц: (вид, style_id, текст)."""
    for child in list(body):
        tag = _local(child.tag)
        if tag == 'p':
            text = _para_text(child)
            if not text:
                continue
            ppr = child.find('w:pPr', NS)
            style_id = None
            if ppr is not None:
                ps = ppr.find('w:pStyle', NS)
                if ps is not None:
                    style_id = ps.get(_q('val'))
            yield ('p', style_id, text)
        elif tag == 'tbl':
            for tr in child.findall('w:tr', NS):
                for tc in tr.findall('w:tc', NS):
                    for p in tc.findall('w:p', NS):
                        text = _para_text(p)
                        if text:
                            yield ('cell', None, text)


def read_docx_articles(path):
    path = pathlib.Path(path)
    try:
        with zipfile.ZipFile(path) as z:
            if 'word/document.xml' not in z.namelist():
                raise DocxError('Файл не похож на документ Word (.docx).')
            names, based = _style_maps(z)
            try:
                root = ET.fromstring(z.read('word/document.xml'))
            except ET.ParseError as exc:
                raise DocxError('Не удалось разобрать документ Word: %s' % exc)
    except zipfile.BadZipFile:
        raise DocxError('Не удалось открыть файл Word (повреждённый .docx).')
    except OSError as exc:
        raise DocxError('Не удалось прочитать файл: %s' % exc)
    body = root.find('w:body', NS)
    if body is None:
        raise DocxError('В документе Word нет основного содержимого.')
    fallback_title = path.stem.strip() or 'Статья'
    current = None
    front = []
    articles = []
    for kind, style_id, text in _iter_blocks(body, names, based):
        level = _heading_level(style_id, names, based) if kind == 'p' else None
        if kind == 'p' and level is not None and level <= 1:
            if current is not None:
                articles.append(current)
            current = {'title': text.strip() or fallback_title, 'lead': '', 'blocks': front}
            front = []
            continue
        if kind == 'p' and _is_lead_style(style_id, names, based):
            if current is not None and not current.get('lead'):
                current['lead'] = text
            elif current is None:
                front.append(text)
            else:
                current['blocks'].append(text)
            continue
        if kind == 'p' and level is not None and level >= 2:
            formatted = '#' * min(6, max(2, level)) + ' ' + text
        elif kind == 'p' and _is_quote_style(style_id, names, based):
            formatted = '> ' + text
        else:
            formatted = text
        if current is None:
            front.append(formatted)
        else:
            current['blocks'].append(formatted)
    if current is not None:
        articles.append(current)
    elif front:
        articles.append({'title': fallback_title, 'blocks': front})
    result = []
    for item in articles:
        blocks = [b for b in item['blocks'] if b and b.strip()]
        if not blocks:
            continue
        result.append({
            'title': item['title'].strip() or fallback_title,
            'lead': str(item.get('lead') or '').strip(),
            'body': '\n\n'.join(blocks),
            'quotes': '',
            'brief': '',
            'source': path.name,
        })
    if not result:
        raise DocxError('В документе Word не найден текст статей.')
    return result


def read_text_articles(path):
    path = pathlib.Path(path)
    raw = path.read_bytes()
    try:
        text = raw.decode('utf-8-sig')
    except UnicodeDecodeError:
        text = raw.decode('cp1251')
    from article import parse_article
    parsed = parse_article(text)
    title = parsed['title'] if parsed['title'] and parsed['title'] != 'Без заголовка' else (path.stem.strip() or 'Статья')
    return [{'title': title, 'lead': parsed.get('subtitle', ''), 'body': text, 'quotes': '', 'brief': '', 'source': path.name}]


def _clean_ws(text):
    text = str(text or '').replace('\u00a0', ' ').replace('\ufeff', '')
    lines = []
    for line in text.replace('\r\n', '\n').replace('\r', '\n').replace('\x0c', '\n').split('\n'):
        line = re.sub(r'[ \t]+', ' ', line).strip()
        if line:
            lines.append(line)
    return '\n'.join(lines).strip()


def plain_text_from_docx(path):
    """Возвращает весь текст документа Word (.docx) как обычный текст: абзацы построчно, строки таблиц — через « | »."""
    path = pathlib.Path(path)
    try:
        with zipfile.ZipFile(path) as z:
            if 'word/document.xml' not in z.namelist():
                raise DocxError('Файл не похож на документ Word (.docx).')
            try:
                root = ET.fromstring(z.read('word/document.xml'))
            except ET.ParseError as exc:
                raise DocxError('Не удалось разобрать документ Word: %s' % exc)
    except zipfile.BadZipFile:
        raise DocxError('Не удалось открыть файл Word (повреждённый .docx).')
    except OSError as exc:
        raise DocxError('Не удалось прочитать файл: %s' % exc)
    body = root.find('w:body', NS)
    if body is None:
        raise DocxError('В документе Word нет основного содержимого.')
    lines = []
    for child in list(body):
        tag = _local(child.tag)
        if tag == 'p':
            text = _para_text(child)
            if text:
                lines.append(text)
        elif tag == 'tbl':
            for tr in child.findall('w:tr', NS):
                cells = []
                for tc in tr.findall('w:tc', NS):
                    parts = [_para_text(p) for p in tc.findall('w:p', NS)]
                    cells.append(' '.join(x for x in parts if x))
                if any(cells):
                    lines.append(' | '.join(cells).strip())
    text = '\n'.join(lines).strip()
    if not text:
        raise DocxError('В документе Word не найден текст.')
    return text


def _decode_word_text_bytes(raw):
    enc = locale.getpreferredencoding(False) or 'cp1251'
    for candidate in ('utf-8-sig', enc, 'cp1251'):
        try:
            return raw.decode(candidate)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode('utf-8', errors='replace')


def _word_content_text_to_plain(raw):
    """Запасное преобразование doc.Content.Text (если Word не смог сохранить копию в текст)."""
    s = str(raw or '').replace('\x0b', ' ').replace('\x0c', '\r')
    lines = []
    cur = ''
    row = []

    def flush_cell():
        nonlocal cur
        row.append(re.sub(r'[ \t]+', ' ', cur).strip())
        cur = ''

    def flush_row():
        nonlocal row
        if row:
            cells = list(row)
            while cells and not cells[-1]:
                cells.pop()
            if cells:
                lines.append(' | '.join(cells))
            row = []

    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == '\r':
            if i + 1 < n and s[i + 1] == '\x07':
                flush_cell()
                if row and row[-1] == '':
                    flush_row()
                i += 2
                continue
            if row:
                flush_cell()
            else:
                txt = re.sub(r'[ \t]+', ' ', cur).strip()
                if txt:
                    lines.append(txt)
            cur = ''
            i += 1
            continue
        if ch == '\x07':
            flush_cell()
            if row and row[-1] == '':
                flush_row()
            i += 1
            continue
        cur += ch
        i += 1
    if row:
        if cur.strip():
            flush_cell()
        flush_row()
    elif cur.strip():
        lines.append(re.sub(r'[ \t]+', ' ', cur).strip())
    return _clean_ws('\n'.join(lines))


def plain_text_from_doc(path):
    """Читает текст старого документа Word (.doc) через установленный Microsoft Word (COM, скрытый экземпляр)."""
    path = pathlib.Path(path).resolve()
    try:
        import pythoncom
        import win32com.client
    except Exception as exc:
        raise DocxError('Для чтения файлов .doc нужен Microsoft Word (pywin32): %s. Сохраните файл как .docx.' % exc)
    word = None
    doc = None
    work = pathlib.Path(tempfile.mkdtemp(prefix='studio_doc_'))
    com_inited = False
    old_alerts = None
    old_security = None
    try:
        pythoncom.CoInitialize()
        com_inited = True
        word = win32com.client.DispatchEx('Word.Application')
        # Visible не меняем: если автоматизация подключилась к уже открытому Word пользователя, его окно не трогаем.
        try:
            old_alerts = word.DisplayAlerts
            word.DisplayAlerts = 0
        except Exception:
            old_alerts = None
        try:
            old_security = word.AutomationSecurity
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable — макросы отключены
        except Exception:
            old_security = None
        doc = word.Documents.Open(FileName=str(path), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False, Visible=False, OpenAndRepair=False)
        text = None
        # Основной способ: doc.Content.Text (сохраняет «кавычки» и тире как в документе);
        # таблицы разбираются по маркерам ячеек Word (\x07).
        try:
            text = _word_content_text_to_plain(doc.Content.Text)
        except Exception:
            text = None
        if not text:
            # Запасной способ: экспорт копии документа в текст средствами Word.
            try:
                out_txt = work / 'word_text.txt'
                doc.SaveAs2(FileName=str(out_txt), FileFormat=7)
                if out_txt.exists():
                    text = _clean_ws(_decode_word_text_bytes(out_txt.read_bytes()))
            except Exception:
                text = None
        if not text:
            raise DocxError('В документе Word не найден текст.')
        return text
    except DocxError:
        raise
    except Exception as exc:
        msg = str(exc).strip() or type(exc).__name__
        raise DocxError('Не удалось прочитать файл .doc через Microsoft Word: %s. Проверьте, что Word установлен и файл не повреждён; можно сохранить файл как .docx.' % msg)
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=0)
        except Exception:
            pass
        try:
            if word is not None:
                if old_alerts is not None:
                    try:
                        word.DisplayAlerts = old_alerts
                    except Exception:
                        pass
                if old_security is not None:
                    try:
                        word.AutomationSecurity = old_security
                    except Exception:
                        pass
        except Exception:
            pass
        try:
            # DispatchEx создаёт отдельный скрытый экземпляр Word; завершаем только его (окно Word пользователя не затрагивается).
            if word is not None:
                word.Quit(SaveChanges=0)
        except Exception:
            pass
        doc = None
        word = None
        if com_inited:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        shutil.rmtree(work, ignore_errors=True)


def read_plain_text(path):
    """Возвращает обычный текст документа Word: .docx читается напрямую, .doc — через Microsoft Word."""
    path = pathlib.Path(path)
    ext = path.suffix.lower()
    if not path.is_file():
        raise DocxError('Файл не найден: %s' % path.name)
    if ext == '.docx':
        return plain_text_from_docx(path)
    if ext == '.doc':
        try:
            return plain_text_from_doc(path)
        except DocxError as word_err:
            # Иногда .doc — это на самом деле .docx (zip): пробуем прочитать напрямую.
            try:
                if zipfile.is_zipfile(path):
                    return plain_text_from_docx(path)
            except Exception:
                pass
            raise word_err
    raise DocxError('Неподдерживаемый формат файла: %s. Используйте документ Word (.docx или .doc).' % (ext or 'без расширения'))


def read_articles(path):
    """Возвращает список статей из .docx, .icml, .txt или .md."""
    path = pathlib.Path(path)
    ext = path.suffix.lower()
    if ext == '.docx':
        return read_docx_articles(path)
    if ext == '.doc':
        raise DocxError('Формат .doc не поддерживается. Сохраните файл Word как .docx.')
    if ext == '.icml':
        from icml_import import read_icml_articles
        return read_icml_articles(path)
    if ext in ('.txt', '.md', '.markdown'):
        return read_text_articles(path)
    raise DocxError('Неподдерживаемый формат файла: %s. Используйте .docx, .icml, .txt или .md.' % (ext or 'без расширения'))
