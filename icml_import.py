"""Импорт статей из InCopy Markup Language (.icml) без внешних зависимостей.

ICML — текстовый XML-формат Adobe InCopy/InDesign (файл экспорта истории
InCopyInterchange). Файл читается напрямую как XML: извлекаются стили абзацев
(ParagraphStyle) и текстовые истории (Story) с абзацами ParagraphStyleRange.
Назначение абзаца определяется по имени применённого стиля:
  - заголовок («Название» / «Заголовок» / «Заголовок 1» / Title / Headline /
    Heading 1 / H1) — заголовок статьи; каждый следующий такой абзац начинает
    новую статью (как заголовок Heading 1 в Word);
  - подзаголовок («Подзаголовок» / Subhead / Subtitle / Heading 2+ / H2+) —
    строка «## …» (подзаголовок внутри статьи);
  - лид («Лид» / «Лид статьи» / Lead / Lead paragraph) — поле «Лид» статьи
    (если лида нет, строка «## …» остаётся подзаголовком внутри статьи);
  - цитата («Цитата» / «Выноска» / «Выносная цитата» / Quote / Pull Quote) —
    выносная цитата статьи (поле «Цитаты»);
  - остальные абзацы — основной текст.
Если в истории нет ни одного абзаца-заголовка, статья получает имя файла
(несколько историй без заголовков — «имя», «имя (2)», …).
"""
import pathlib
import re
import xml.etree.ElementTree as ET


class IcmlError(Exception):
    pass


def _local(tag):
    if not isinstance(tag, str):
        return ''
    return tag.rsplit('}', 1)[-1] if '}' in tag else tag


def _norm(text):
    text = (text or '').replace('\u00a0', ' ').replace('\u200b', '').replace('\ufeff', '')
    return re.sub(r'[ \t\r]+', ' ', text).strip()


def _style_role(style_name):
    """'title' | 'sub' | 'quote' | 'body' по имени стиля абзаца ICML."""
    low = str(style_name or '').strip().lower()
    if not low:
        return 'body'
    # Лид статьи (вкладка «Лид»): стили «Лид», «Лид статьи», Lead / Lead paragraph
    if 'лид' in low or re.search(r'(^|[^a-z])lead([^a-z]|$)', low):
        return 'lead'
    if ('подзаголов' in low or 'subhead' in low or 'subtitle' in low or 'sub-title' in low
            or re.search(r'(?:заголовок|heading)\s*[2-6]\b', low) or re.match(r'^h[2-6](?:\b|[^0-9])', low)):
        return 'sub'
    if ('цитат' in low or 'вынос' in low or 'врезк' in low or 'quote' in low
            or 'реплик' in low or 'speak' in low):
        return 'quote'
    if ('название' in low or 'headline' in low or 'заголовок' in low or 'title' in low
            or re.search(r'heading\s*1\b', low) or re.match(r'^h1(?:\b|[^0-9])', low)):
        return 'title'
    return 'body'


def _style_names(root):
    """Карта Self → Name для стилей абзацев (полный Self и короткая форма после «/»)."""
    names = {}
    for el in root.iter():
        if _local(el.tag) != 'ParagraphStyle':
            continue
        self_id = el.get('Self') or ''
        name = el.get('Name') or ''
        if not name:
            continue
        if self_id:
            names[self_id] = name
            if '/' in self_id:
                names.setdefault(self_id.split('/', 1)[1], name)
        names.setdefault(name, name)
    return names


def _iter_paragraphs(el):
    """Абзацы истории по порядку документа; служебные блоки (Note, HiddenText) пропускаются."""
    for child in el:
        tag = _local(child.tag)
        if tag in ('Note', 'HiddenText', 'Properties'):
            continue
        if tag == 'ParagraphStyleRange':
            yield child
        else:
            yield from _iter_paragraphs(child)


def _para_lines(psr):
    """Текст абзаца ICML: Content собирается, Br — конец абзаца/перенос строки."""
    parts = []

    def walk(el):
        for child in el:
            tag = _local(child.tag)
            if tag in ('Properties', 'Note', 'HiddenText', 'MetadataPacketPreference'):
                continue
            if tag == 'Content':
                parts.append(child.text or '')
            elif tag == 'Br':
                parts.append('\n')
            elif tag in ('Tab',):
                parts.append(' ')
            else:
                walk(child)

    walk(psr)
    text = ''.join(parts).replace('\f', '\n')
    lines = [_norm(line) for line in text.split('\n')]
    return [line for line in lines if line]


def _format_lines(role, lines):
    out = []
    for line in lines:
        if role == 'sub':
            out.append('## ' + line)
        elif role == 'quote':
            out.append(line)
        else:
            out.append(line)
    return out


def read_icml_articles(path):
    """Возвращает список статей из файла .icml."""
    path = pathlib.Path(path)
    try:
        raw = path.read_bytes()
    except OSError as exc:
        raise IcmlError('Не удалось прочитать файл: %s' % exc)
    if not raw.strip():
        raise IcmlError('Файл ICML пуст.')
    root = None
    first_error = None
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        first_error = exc
        # Иногда ICML сохраняют в cp1251 без корректного объявления кодировки.
        try:
            text = raw.decode('cp1251')
            text = re.sub(r'^\s*<\?xml[^>]*\?>', '', text, count=1)
            root = ET.fromstring(text)
        except Exception:
            root = None
    if root is None:
        raise IcmlError('Не удалось разобрать ICML: %s' % first_error)
    if _local(root.tag) != 'Document':
        raise IcmlError('Файл не похож на ICML (корневой элемент «%s» вместо Document).' % _local(root.tag))
    names = _style_names(root)
    stories = [el for el in root.iter() if _local(el.tag) == 'Story']
    if not stories:
        raise IcmlError('В файле ICML не найдены текстовые истории (Story).')
    fallback = path.stem.strip() or 'Статья'
    result = []
    story_no = 0
    for story in stories:
        paragraphs = []
        for psr in _iter_paragraphs(story):
            applied = psr.get('AppliedParagraphStyle') or ''
            style_name = names.get(applied) or names.get(applied.split('/', 1)[-1]) or applied.split('/', 1)[-1]
            lines = _para_lines(psr)
            if not lines:
                continue
            paragraphs.append((_style_role(style_name), lines, style_name))
        if not paragraphs:
            continue
        story_no += 1
        has_title = any(role == 'title' for role, _, _ in paragraphs)
        articles = []
        if has_title:
            current = None
            front = []
            for role, lines, _ in paragraphs:
                if role == 'title':
                    if current is not None:
                        articles.append(current)
                    current = {'title': ' '.join(lines), 'lead': '', 'blocks': list(front), 'quotes': []}
                    front = []
                    continue
                if role == 'lead':
                    if current is not None:
                        if not current.get('lead'):
                            current['lead'] = ' '.join(lines)
                        else:
                            current['blocks'].extend(lines)
                    else:
                        front.extend(lines)
                    continue
                if role == 'quote':
                    if current is None:
                        front.extend(lines)
                    else:
                        current['quotes'].extend(lines)
                    continue
                formatted = _format_lines(role, lines)
                if current is None:
                    front.extend(formatted)
                else:
                    current['blocks'].extend(formatted)
            if current is not None:
                articles.append(current)
        else:
            title = fallback if story_no == 1 else '%s (%d)' % (fallback, story_no)
            blocks = []
            quotes = []
            lead = ''
            for role, lines, _ in paragraphs:
                if role == 'quote':
                    quotes.extend(lines)
                elif role == 'lead':
                    if not lead:
                        lead = ' '.join(lines)
                    else:
                        blocks.extend(lines)
                else:
                    blocks.extend(_format_lines(role, lines))
            articles.append({'title': title, 'lead': lead, 'blocks': blocks, 'quotes': quotes})
        for item in articles:
            title = str(item.get('title') or '').strip() or fallback
            blocks = [b for b in item.get('blocks') or [] if b and b.strip()]
            quotes = []
            for q in item.get('quotes') or []:
                if q and q not in quotes:
                    quotes.append(q)
            if not blocks and not quotes:
                continue
            result.append({
                'title': title,
                'lead': str(item.get('lead') or '').strip(),
                'body': '\n\n'.join(blocks),
                'quotes': '\n'.join(quotes),
                'brief': '',
                'source': path.name,
            })
    if not result:
        raise IcmlError('В файле ICML не найден текст статей.')
    return result
