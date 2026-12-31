"""Анализ файлов-образцов макетов (INDD / INDT / IDML) и построение шаблонов.

Из образца извлекаются размер страницы, разворот/полоса, поля, колонки,
межколонник, кегль заголовка и основного текста, акцентный CMYK-цвет,
доля фотографий и нормализованные координаты фото/цитат. На основе этого
профиля приложение формирует новые макеты с той же геометрией и композицией.

INDD/INDT сначала экспортируются во временный IDML через установленный InDesign
(COM), затем разбираются стандартными средствами Python (zipfile + XML).
"""
import json
import pathlib
import re
import shutil
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET


class SampleError(Exception):
    pass


def _floats(value):
    if not value:
        return []
    out = []
    for part in str(value).replace(',', ' ').split():
        try:
            out.append(float(part))
        except ValueError:
            pass
    return out


def _pt_to_mm(value):
    return float(value) * 25.4 / 72.0


def _clamp(value, lo, hi):
    return max(lo, min(hi, value))


def _round_box(box):
    return {'x': round(_clamp(box['x0'], 0, 1), 4), 'y': round(_clamp(box['y0'], 0, 1), 4),
            'w': round(_clamp(box['x1'] - box['x0'], 0.01, 1), 4), 'h': round(_clamp(box['y1'] - box['y0'], 0.01, 1), 4),
            'page': int(box.get('page', 0))}


def _parse_style(sroot, colors):
    styles = {}
    for ps in sroot.iter('ParagraphStyle'):
        self_id = ps.get('Self') or ('ParagraphStyle/' + (ps.get('Name') or ''))
        props = ps.find('Properties')
        size = ps.get('PointSize')
        if size is None and props is not None:
            pe = props.find('PointSize')
            if pe is not None:
                size = pe.text
        try:
            point = float(size) if size not in (None, '') else None
        except ValueError:
            point = None
        fill = ps.get('FillColor')
        based = ps.get('BasedOn')
        if based is None and props is not None:
            be = props.find('BasedOn')
            if be is not None:
                based = be.text
        styles[self_id] = {'name': ps.get('Name') or '', 'point': point, 'fill': fill,
                           'based': based, 'justification': ps.get('Justification') or ''}
    return styles


def _resolve_style(style_id, styles, seen=None):
    point = None
    fill = None
    just = ''
    cur = style_id
    seen = set() if seen is None else seen
    steps = 0
    while cur and cur not in seen and steps < 12:
        seen.add(cur)
        steps += 1
        st = styles.get(cur)
        if st is None:
            for key, value in styles.items():
                if value['name'] and ('ParagraphStyle/' + value['name']) == cur:
                    st = value
                    break
        if st is None:
            break
        if point is None and st['point'] is not None:
            point = st['point']
        if fill is None and st['fill']:
            fill = st['fill']
        if not just and st['justification']:
            just = st['justification']
        cur = st['based']
    return point, fill, just


def analyze_idml(path):
    path = pathlib.Path(path)
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as exc:
        raise SampleError('Не удалось открыть IDML: %s' % exc)
    with z:
        names = z.namelist()
        if 'Resources/Preferences.xml' not in names:
            raise SampleError('Файл не похож на IDML: нет Resources/Preferences.xml.')
        spread_names = sorted(n for n in names if n.startswith('Spreads/Spread_') and n.endswith('.xml'))
        if not spread_names:
            raise SampleError('В IDML не найдено ни одного разворота.')
        try:
            prefs = ET.fromstring(z.read('Resources/Preferences.xml'))
        except ET.ParseError as exc:
            raise SampleError('Повреждён Preferences.xml: %s' % exc)
        dp = prefs.find('.//DocumentPreference')
        if dp is None:
            raise SampleError('В IDML не найден DocumentPreference.')
        page_w_pt = float(dp.get('PageWidth') or 841.8898)
        page_h_pt = float(dp.get('PageHeight') or 1190.5512)
        width_mm = round(_pt_to_mm(page_w_pt), 1)
        height_mm = round(_pt_to_mm(page_h_pt), 1)

        colors = {}
        if 'Resources/Graphic.xml' in names:
            try:
                groot = ET.fromstring(z.read('Resources/Graphic.xml'))
                for col in groot.iter('Color'):
                    space = (col.get('Space') or '').upper()
                    if space != 'CMYK':
                        continue
                    vals = _floats(col.get('ColorValue'))
                    if len(vals) != 4:
                        continue
                    key = col.get('Self') or ''
                    name = col.get('Name') or ''
                    if key:
                        colors[key] = vals
                    if name:
                        colors[name] = vals
                        colors['Color/' + name] = vals
            except ET.ParseError:
                pass

        styles = {}
        if 'Resources/Styles.xml' in names:
            try:
                styles = _parse_style(ET.fromstring(z.read('Resources/Styles.xml')), colors)
            except ET.ParseError:
                styles = {}

        def resolve_color(fill):
            if not fill:
                return None
            for key in (fill, fill.replace('Color/', ''), 'Color/' + fill):
                if key in colors and isinstance(colors[key], list):
                    return list(colors[key])
            return None

        # Тексты историй: длина, кегли, цвет и выключка абзацев.
        stories = {}
        for n in names:
            if not (n.startswith('Stories/Story_') and n.endswith('.xml')):
                continue
            try:
                sroot = ET.fromstring(z.read(n))
            except ET.ParseError:
                continue
            story = sroot.find('Story')
            if story is None:
                continue
            sid = story.get('Self')
            segs = []
            total = 0
            for psr in story.iter('ParagraphStyleRange'):
                pstyle = psr.get('AppliedParagraphStyle')
                base_point, base_fill, base_just = _resolve_style(pstyle, styles)
                psr_just = psr.get('Justification') or base_just
                for csr in psr.iter('CharacterStyleRange'):
                    content = ''.join((c.text or '') for c in csr.iter('Content'))
                    if not content:
                        continue
                    total += len(content)
                    ps_attr = csr.get('PointSize')
                    try:
                        cs_point = float(ps_attr) if ps_attr not in (None, '') else None
                    except ValueError:
                        cs_point = None
                    point = cs_point if cs_point is not None else base_point
                    fill = csr.get('FillColor') or base_fill
                    segs.append({'chars': len(content), 'point': point, 'fill': fill,
                                 'just': csr.get('Justification') or psr_just})
            if total:
                stories[sid] = {'chars': total, 'segs': segs}

        margin_samples = []
        text_frames = []
        photo_boxes_raw = []
        page_count = 0
        spreads_pages = 0
        sp_roots = []
        for spn in spread_names:
            try:
                sroot = ET.fromstring(z.read(spn))
            except ET.ParseError:
                continue
            sp = sroot.find('Spread')
            if sp is None:
                continue
            pages = []
            for pg in sp.findall('Page'):
                gb = _floats(pg.get('GeometricBounds'))
                if len(gb) != 4:
                    continue
                tr = _floats(pg.get('ItemTransform', '1 0 0 1 0 0'))
                x0, x1 = min(gb[1], gb[3]), max(gb[1], gb[3])
                y0, y1 = min(gb[0], gb[2]), max(gb[0], gb[2])
                if x1 - x0 < 10 or y1 - y0 < 10:
                    continue
                pages.append({'x0': x0, 'y0': y0, 'x1': x1, 'y1': y1,
                              'trx': tr[4] if len(tr) >= 6 else 0.0, 'try': tr[5] if len(tr) >= 6 else 0.0})
                mp = pg.find('MarginPreference')
                if mp is not None:
                    try:
                        margin_samples.append({
                            'top': round(_pt_to_mm(float(mp.get('Top') or 0)), 1),
                            'bottom': round(_pt_to_mm(float(mp.get('Bottom') or 0)), 1),
                            'left': round(_pt_to_mm(float(mp.get('Left') or 0)), 1),
                            'right': round(_pt_to_mm(float(mp.get('Right') or 0)), 1),
                            'columns': int(float(mp.get('ColumnCount') or 1)),
                            'gutter': round(_pt_to_mm(float(mp.get('ColumnGutter') or 0)), 1)})
                    except (TypeError, ValueError):
                        pass
            if not pages:
                continue
            base_page = page_count
            page_count += len(pages)
            spreads_pages = max(spreads_pages, len(pages))
            sp_roots.append((sp, pages, base_page))

        def local_box(el, pages, base_page=0):
            tr = _floats(el.get('ItemTransform', '1 0 0 1 0 0'))
            tx = tr[4] if len(tr) >= 6 else 0.0
            ty = tr[5] if len(tr) >= 6 else 0.0
            pg = el.find('Properties/PathGeometry/GeometryPathType/PathPointArray')
            if pg is None:
                return None
            xs = []
            ys = []
            for pp in pg.findall('PathPointType'):
                a = _floats(pp.get('Anchor'))
                if len(a) >= 2:
                    xs.append(a[0] + tx)
                    ys.append(a[1] + ty)
            if not xs:
                return None
            ix0, ix1, iy0, iy1 = min(xs), max(xs), min(ys), max(ys)
            icx, icy = (ix0 + ix1) / 2.0, (iy0 + iy1) / 2.0
            best = None
            for idx, pgd in enumerate(pages):
                pw = pgd['x1'] - pgd['x0']
                ph = pgd['y1'] - pgd['y0']
                lx0 = ix0 - pgd['trx'] - pgd['x0']
                lx1 = ix1 - pgd['trx'] - pgd['x0']
                ly0 = iy0 - pgd['try'] - pgd['y0']
                ly1 = iy1 - pgd['try'] - pgd['y0']
                cx, cy = (lx0 + lx1) / 2.0, (ly0 + ly1) / 2.0
                inside = (0 <= cx <= pw and 0 <= cy <= ph)
                near = (-0.1 * pw <= cx <= 1.1 * pw and -0.1 * ph <= cy <= 1.1 * ph)
                if inside or (best is None and near):
                    box = {'page': base_page + idx, 'x0': lx0 / pw, 'x1': lx1 / pw, 'y0': ly0 / ph, 'y1': ly1 / ph,
                           'pw': pw, 'ph': ph, 'inside': inside}
                    if inside:
                        return box
                    best = box
            return best

        for sp, pages, base_page in sp_roots:
            for el in list(sp):
                tag = el.tag.rsplit('}', 1)[-1]
                if tag in ('Rectangle', 'Oval', 'Polygon'):
                    graphic = None
                    for child in el.iter():
                        ctag = child.tag.rsplit('}', 1)[-1]
                        if ctag in ('Image', 'PDF', 'EPS', 'ImportedPage'):
                            graphic = child
                            break
                    if graphic is None:
                        continue
                    box = local_box(el, pages, base_page)
                    if box:
                        photo_boxes_raw.append(box)
                elif tag == 'TextFrame':
                    box = local_box(el, pages, base_page)
                    if not box:
                        continue
                    story = stories.get(el.get('ParentStory'))
                    if not story:
                        continue
                    segs = story['segs']
                    # Доминирующий кегль и цвет по числу символов.
                    weights = {}
                    color_weights = {}
                    just_weights = {}
                    for seg in segs:
                        if seg['point']:
                            key = round(float(seg['point']), 1)
                            weights[key] = weights.get(key, 0) + seg['chars']
                        if seg['fill']:
                            color_weights[seg['fill']] = color_weights.get(seg['fill'], 0) + seg['chars']
                        j = seg.get('just') or ''
                        if j:
                            just_weights[j] = just_weights.get(j, 0) + seg['chars']
                    size = max(weights.items(), key=lambda kv: kv[1])[0] if weights else None
                    max_size = max(weights.keys()) if weights else None
                    fill = max(color_weights.items(), key=lambda kv: kv[1])[0] if color_weights else None
                    just = max(just_weights.items(), key=lambda kv: kv[1])[0] if just_weights else ''
                    text_frames.append({'box': box, 'chars': story['chars'], 'size': size,
                                        'max_size': max_size, 'fill': fill, 'cmyk': resolve_color(fill),
                                        'just': just})

        if not text_frames and not photo_boxes_raw:
            raise SampleError('В образце не найдено текстовых блоков или изображений.')

        kind = 'Разворот' if spreads_pages >= 2 else 'Полоса'
        # Поля, колонки и межколонник — самый частый вариант среди страниц.
        if margin_samples:
            counts = {}
            for m in margin_samples:
                key = (m['top'], m['bottom'], m['left'], m['right'], m['columns'], m['gutter'])
                counts[key] = counts.get(key, 0) + 1
            top, bottom, left, right, cols, gutter = max(counts.items(), key=lambda kv: kv[1])[0]
        else:
            top = bottom = left = right = 15.0
            cols, gutter = 5, 4.0
        cols = int(_clamp(int(cols), 1, 12))
        margin_mm = round((top + bottom + left + right) / 4.0, 1)

        def is_black(cmyk):
            if not cmyk:
                return True
            c, m, y, k = cmyk
            if c + m + y + k >= 250:
                return True
            # Чёрный в CMYK часто задан как [0, 0, 0, 100] (или близкий к нему) — это не акцентный цвет.
            return max(c, m, y) <= 12 and k >= 45

        def is_paper(cmyk):
            return (not cmyk) or all(x <= 6 for x in cmyk)

        # Заголовок: самый крупный кегль среди коротких текстовых блоков.
        title_candidates = [f for f in text_frames if f['size'] and f['chars'] <= 600]
        title_frame = None
        if title_candidates:
            title_frame = max(title_candidates, key=lambda f: (f['size'], f['max_size'] or 0, -f['box']['y0']))
        elif text_frames:
            title_frame = max(text_frames, key=lambda f: (f['size'] or 0, f['chars']))
        title_size = round(float(title_frame['size']), 1) if title_frame and title_frame.get('size') else 36.0
        title_align = 'center' if title_frame and 'center' in (title_frame.get('just') or '').lower() else 'left'

        # Основной текст: взвешенное по символам модальное значение кегля без заголовка.
        body_weights = {}
        for f in text_frames:
            if f is title_frame or not f.get('size'):
                continue
            key = round(float(f['size']) * 2) / 2.0
            body_weights[key] = body_weights.get(key, 0) + f['chars']
        if body_weights:
            body_size = max(body_weights.items(), key=lambda kv: kv[1])[0]
        else:
            body_size = 11.0

        # Акцентный цвет: цвет заголовка, иначе самый частый непустой CMYK-цвет текста/стилей.
        accent = None
        if title_frame:
            c = title_frame.get('cmyk')
            if c and not is_black(c) and not is_paper(c):
                accent = c
        if accent is None:
            color_counts = {}
            for f in text_frames:
                c = f.get('cmyk')
                if c and not is_black(c) and not is_paper(c):
                    key = tuple(round(x, 1) for x in c)
                    color_counts[key] = color_counts.get(key, 0) + max(1, f['chars'])
            if color_counts:
                accent = list(max(color_counts.items(), key=lambda kv: kv[1])[0])
        if accent is None:
            for key in sorted(colors.keys(), key=len):
                c = colors[key]
                if not is_black(c) and not is_paper(c):
                    accent = c
                    break
        if accent is None:
            accent = [85, 55, 0, 20]
        accent = [int(round(_clamp(x, 0, 100))) for x in accent[:4]]

        # Фото: нормализованные рамки и доля высоты полосы, которую они занимают.
        # Мелкие картинки-иконки, логотипы, декоративные стрелки и бейджи (площадь меньше 2% полосы
        # или узкие/низкие рамки) не считаем фото-рамками шаблона — иначе фото статьи попадают в них.
        photo_boxes = []
        for box in sorted(photo_boxes_raw, key=lambda b: (b['page'], b['y0'], b['x0'])):
            w = box['x1'] - box['x0']
            h = box['y1'] - box['y0']
            if w < 0.03 or h < 0.03:
                continue
            if w < 0.15 or h < 0.10 or w * h < 0.02:
                continue
            photo_boxes.append(_round_box(box))
        photo_boxes = photo_boxes[:6]
        if photo_boxes:
            title_mm = _pt_to_mm(title_size)
            avail_mm = max(60.0, height_mm - 2 * margin_mm - title_mm * 0.5 - 22.0)
            avg_h_mm = sum(b['h'] for b in photo_boxes) / len(photo_boxes) * height_mm
            photo_fraction = round(_clamp(avg_h_mm / avail_mm, 0.15, 0.65), 2)
        else:
            photo_fraction = 0.30

        # Цитаты: короткие акцентные текстовые блоки, отличные от заголовка.
        quote_boxes = []
        for f in text_frames:
            if f is title_frame or not f.get('size'):
                continue
            c = f.get('cmyk')
            if not c or not accent or sum(abs(a - b) for a, b in zip(c, accent)) > 25:
                continue
            if f['size'] >= body_size + 1.5 and f['chars'] <= 500 and (f['box']['x1'] - f['box']['x0']) <= 0.62:
                if len(quote_boxes) < 4:
                    quote_boxes.append(_round_box(f['box']))

        summary = ('%g×%g мм · %s · %d кол. · заголовок %g pt · текст %g pt · фото: %d' %
                   (width_mm, height_mm, 'разворот' if kind == 'Разворот' else 'полоса', cols,
                    round(title_size, 1), round(body_size, 1), len(photo_boxes)))
        return {
            'source': path.name, 'type': 'IDML',
            'width_mm': width_mm, 'height_mm': height_mm, 'kind': kind, 'pages': page_count,
            'columns': cols, 'gutter_mm': gutter, 'margin_mm': margin_mm,
            'margins_mm': {'top': top, 'bottom': bottom, 'left': left, 'right': right},
            'title_size': round(title_size, 1), 'title_align': title_align,
            'body_size': round(body_size, 1), 'accent': accent, 'photo_fraction': photo_fraction,
            'photo_boxes': photo_boxes, 'quote_boxes': quote_boxes,
            'counts': {'images': len(photo_boxes_raw), 'text_frames': len(text_frames), 'pages': page_count},
            'summary': summary,
        }


def _export_indd_to_idml(src_path, work_dir):
    import win32com.client
    src_path = pathlib.Path(src_path)
    suffix = src_path.suffix.lower() or '.indd'
    tmp_in = pathlib.Path(work_dir) / ('sample_%s%s' % (uuid.uuid4().hex[:8], suffix))
    tmp_out = pathlib.Path(work_dir) / ('sample_%s.idml' % uuid.uuid4().hex[:8])
    shutil.copy2(src_path, tmp_in)
    app = win32com.client.Dispatch('InDesign.Application')
    js = (
        'var old=app.scriptPreferences.userInteractionLevel;'
        'try{app.scriptPreferences.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;'
        'var d=app.open(File(%s), false);'
        'try{d.exportFile(ExportFormat.INDESIGN_MARKUP, File(%s), false);}finally{d.close(SaveOptions.NO);}'
        '}finally{app.scriptPreferences.userInteractionLevel=old;} "OK";'
        % (json.dumps(tmp_in.as_posix()), json.dumps(tmp_out.as_posix()))
    )
    app.DoScript(js, 1246973031)
    if not tmp_out.exists():
        raise SampleError('InDesign не создал IDML при разборе образца.')
    return tmp_out


IMAGE_SAMPLE_EXTS = ('.jpg', '.jpeg', '.jfif', '.png', '.tif', '.tiff', '.bmp', '.webp')


def analyze_image(path):
    """Профиль-шаблон для образца-картинки (JPG, PNG, TIFF, BMP, WEBP) — макет газеты/журнала картинкой.
    Размер страницы оценивается по пропорциям картинки (широкий кадр — разворот 420×H, вертикальный — полоса W×420),
    сетка/кегли/цвета — стандартные; картинка используется как визуальный образец композиции (без разбора текста)."""
    path = pathlib.Path(path)
    if not path.is_file():
        raise SampleError('Файл не найден: %s' % path.name)
    try:
        from PIL import Image, ImageOps
    except Exception as exc:
        raise SampleError('Для образцов-картинок нужна библиотека Pillow: %s' % exc)
    try:
        with Image.open(path) as im:
            fmt = im.format or path.suffix.lstrip('.').upper()
            try:
                im2 = ImageOps.exif_transpose(im)
            except Exception:
                im2 = im
            w, h = im2.size
    except Exception as exc:
        raise SampleError('Не удалось прочитать картинку %s: %s' % (path.name, exc))
    if w < 16 or h < 16:
        raise SampleError('Картинка слишком маленькая для образца: %s (%d×%d px)' % (path.name, w, h))
    aspect = float(w) / float(h)
    if aspect >= 1.25:
        kind = 'Разворот'; width_mm = 420.0; height_mm = round(420.0 / aspect, 1)
    else:
        kind = 'Полоса'; height_mm = 420.0; width_mm = round(420.0 * aspect, 1)
    width_mm = _clamp(width_mm, 50.0, 1500.0); height_mm = _clamp(height_mm, 50.0, 1500.0)
    cols = 5; margin_mm = 15.0; gutter = 4.0
    title_size = 36.0; body_size = 11.0; accent = [85, 55, 0, 20]; photo_fraction = 0.3
    summary = ('%g×%g мм · %s · %d кол. · образец-картинка %d×%d px (%s)' %
               (width_mm, height_mm, 'разворот' if kind == 'Разворот' else 'полоса', cols, w, h, fmt))
    return {
        'source': path.name, 'type': 'IMAGE', 'image_sample': True, 'image_format': fmt, 'image_size': [int(w), int(h)],
        'width_mm': round(width_mm, 1), 'height_mm': round(height_mm, 1), 'kind': kind, 'pages': 1,
        'columns': cols, 'gutter_mm': gutter, 'margin_mm': margin_mm,
        'margins_mm': {'top': margin_mm, 'bottom': margin_mm, 'left': margin_mm, 'right': margin_mm},
        'title_size': title_size, 'title_align': 'left',
        'body_size': body_size, 'accent': accent, 'photo_fraction': photo_fraction,
        'photo_boxes': [], 'quote_boxes': [],
        'counts': {'images': 0, 'text_frames': 0, 'pages': 1},
        'summary': summary,
    }


def _lum_rgb(r, g, b):
    return 0.299 * r + 0.587 * g + 0.114 * b


def _rgb_to_cmyk_color(r, g, b):
    r = r / 255.0; g = g / 255.0; b = b / 255.0
    k = 1.0 - max(r, g, b)
    if k >= 0.995:
        return [0, 0, 0, 100]
    c = (1.0 - r - k) / (1.0 - k); m = (1.0 - g - k) / (1.0 - k); y = (1.0 - b - k) / (1.0 - k)
    return [int(round(max(0.0, min(1.0, v)) * 100)) for v in (c, m, y)] + [int(round(k * 100))]


def _open_image_rgb(path):
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ('RGBA', 'LA', 'PA') or (im.mode == 'P' and 'transparency' in im.info):
            rgba = im.convert('RGBA'); bgim = Image.new('RGB', rgba.size, (255, 255, 255)); bgim.paste(rgba, mask=rgba.split()[-1]); return bgim
        return im.convert('RGB')


def analyze_image_layout(path, max_width=260):
    """Разбор картинки-образца макета (режим «ИИ Арт-директора» по образцу-картинке):
    находит области заголовков, текста (с разбиением на колонки) и фотографий/картинок.
    Возвращает нормализованные координаты (x, y, w, h в долях страницы 0..1) и цвета текста (CMYK)."""
    path = pathlib.Path(path)
    if not path.is_file():
        raise SampleError('Файл не найден: %s' % path.name)
    try:
        from PIL import Image
    except Exception as exc:
        raise SampleError('Для разбора картинки-образца нужна библиотека Pillow: %s' % exc)
    try:
        im = _open_image_rgb(path); W0, H0 = im.size
        if W0 < 16 or H0 < 16:
            raise SampleError('Картинка слишком маленькая для образца: %s (%d×%d px)' % (path.name, W0, H0))
        scale = min(1.0, float(max_width) / float(W0))
        aw = max(40, int(round(W0 * scale))); ah = max(40, int(round(H0 * scale)))
        small = im.resize((aw, ah), Image.Resampling.BILINEAR) if (aw, ah) != (W0, H0) else im.copy()
    except SampleError:
        raise
    except Exception as exc:
        raise SampleError('Не удалось прочитать картинку %s: %s' % (path.name, exc))
    px = small.load()
    # фон — медиана пикселей по краям картинки
    border = []
    for x in range(aw):
        border.append(px[x, 0]); border.append(px[x, ah - 1])
    for y in range(1, ah - 1):
        border.append(px[0, y]); border.append(px[aw - 1, y])
    bg = tuple(int(sorted(c)[len(c) // 2]) for c in zip(*border))
    br, bgc, bb = bg
    ink = [[False] * aw for _ in range(ah)]; dark = [[False] * aw for _ in range(ah)]
    colorp = [[False] * aw for _ in range(ah)]; midp = [[False] * aw for _ in range(ah)]
    for y in range(ah):
        ri = ink[y]; rd = dark[y]; rc = colorp[y]; rm = midp[y]
        for x in range(aw):
            r, g, b = px[x, y]
            if abs(r - br) + abs(g - bgc) + abs(b - bb) > 42:
                ri[x] = True
                l = _lum_rgb(r, g, b)
                if l < 85: rd[x] = True
                if max(r, g, b) - min(r, g, b) > 26: rc[x] = True
                if 55 < l < 215: rm[x] = True
    # дилатация (rx=1, ry=2): буквы и строки сливаются в блоки, соседние колонки/фото не склеиваются
    rx = 1; ry = 2
    rowpref = []
    for y in range(ah):
        pr = [0] * (aw + 1); s = 0; ri = ink[y]
        for x in range(aw):
            if ri[x]: s += 1
            pr[x + 1] = s
        rowpref.append(pr)
    dil = [[False] * aw for _ in range(ah)]
    for y in range(ah):
        r0 = max(0, y - ry); r1 = min(ah - 1, y + ry); out = dil[y]
        for x in range(aw):
            x0 = max(0, x - rx); x1 = min(aw - 1, x + rx)
            for yy in range(r0, r1 + 1):
                pr = rowpref[yy]
                if pr[x1 + 1] - pr[x0] > 0:
                    out[x] = True; break
    seen = [[False] * aw for _ in range(ah)]; comps = []
    for y0 in range(ah):
        for x0 in range(aw):
            if not dil[y0][x0] or seen[y0][x0]: continue
            stack = [(x0, y0)]; seen[y0][x0] = True; minx = maxx = x0; miny = maxy = y0
            while stack:
                cx, cy = stack.pop()
                if cx < minx: minx = cx
                elif cx > maxx: maxx = cx
                if cy < miny: miny = cy
                elif cy > maxy: maxy = cy
                for nx, ny in ((cx - 1, cy), (cx + 1, cy), (cx, cy - 1), (cx, cy + 1)):
                    if 0 <= nx < aw and 0 <= ny < ah and dil[ny][nx] and not seen[ny][nx]:
                        seen[ny][nx] = True; stack.append((nx, ny))
            comps.append((minx, miny, maxx, maxy))
    title_boxes = []; photo_boxes = []; text_boxes = []; title_color = None; text_color = None
    raw_text = []
    for (minx, miny, maxx, maxy) in comps:
        bx0 = max(0, minx + rx - 1); by0 = max(0, miny + ry - 1); bx1 = min(aw - 1, maxx - rx + 1); by1 = min(ah - 1, maxy - ry + 1)
        if bx1 <= bx0 or by1 <= by0: continue
        bw = bx1 - bx0 + 1; bh = by1 - by0 + 1
        if bw < max(3, int(aw * 0.025)) or bh < max(2, int(ah * 0.012)): continue
        inkc = 0; colc = 0
        for yy in range(by0, by1 + 1):
            ri = ink[yy]; rc = colorp[yy]
            for xx in range(bx0, bx1 + 1):
                if ri[xx]:
                    inkc += 1
                    if rc[xx]: colc += 1
        density = inkc / float(bw * bh); cf = colc / float(max(1, inkc))
        # фото/картинка: плотная заливка/полутона или насыщенный цвет; текст — разреженные тёмные штрихи на фоне
        is_photo = (density >= 0.62) or (density >= 0.30 and cf >= 0.28)
        if is_photo:
            photo_boxes.append({'x': round(bx0 / float(aw), 4), 'y': round(by0 / float(ah), 4), 'w': round(bw / float(aw), 4), 'h': round(bh / float(ah), 4)})
            continue
        raw_text.append({'x0': bx0, 'y0': by0, 'x1': bx1, 'y1': by1})
    # объединяем слова одной строки заголовка (невысокие текстовые блоки на одной высоте с небольшим горизонтальным зазором)
    merged = []; used = [False] * len(raw_text)
    for i in range(len(raw_text)):
        if used[i]: continue
        used[i] = True; box = dict(raw_text[i]); changed = True
        while changed:
            changed = False
            for j in range(len(raw_text)):
                if used[j]: continue
                b = raw_text[j]; hA = box['y1'] - box['y0'] + 1; hB = b['y1'] - b['y0'] + 1
                if max(hA, hB) > int(ah * 0.26): continue
                ov = min(box['y1'], b['y1']) - max(box['y0'], b['y0']) + 1
                if ov < 0.5 * min(hA, hB): continue
                if b['x0'] > box['x1']: gap = b['x0'] - box['x1'] - 1
                elif box['x0'] > b['x1']: gap = box['x0'] - b['x1'] - 1
                else: gap = 0
                if gap <= max(3, int(aw * 0.045)):
                    box = {'x0': min(box['x0'], b['x0']), 'y0': min(box['y0'], b['y0']), 'x1': max(box['x1'], b['x1']), 'y1': max(box['y1'], b['y1'])}
                    used[j] = True; changed = True
        merged.append(box)
    for box in merged:
        bx0, by0, bx1, by1 = box['x0'], box['y0'], box['x1'], box['y1']; bw = bx1 - bx0 + 1; bh = by1 - by0 + 1
        # цвет чернил блока
        ir = ig = ib = 0; inkc = 0
        for yy in range(by0, by1 + 1):
            ri = ink[yy]
            for xx in range(bx0, bx1 + 1):
                if ri[xx]:
                    inkc += 1; r, g, b = px[xx, yy]; ir += r; ig += g; ib += b
        # высота текстовых полос (строк) внутри блока
        bands = []; inb = False; bs = 0
        for yy in range(by0, by1 + 1):
            ri = ink[yy]; has = False
            for xx in range(bx0, bx1 + 1):
                if ri[xx]: has = True; break
            if has and not inb: inb = True; bs = yy
            elif not has and inb:
                inb = False; bands.append(yy - bs)
        if inb: bands.append(by1 - bs + 1)
        bands = [h for h in bands if h > 0]
        med = (float(sorted(bands)[len(bands) // 2]) / float(ah)) if bands else 0.0
        if med >= 0.024:
            title_boxes.append({'x': round(bx0 / float(aw), 4), 'y': round(by0 / float(ah), 4), 'w': round(bw / float(aw), 4), 'h': round(bh / float(ah), 4)})
            if title_color is None and inkc:
                title_color = _rgb_to_cmyk_color(ir / float(inkc), ig / float(inkc), ib / float(inkc))
            continue
        if text_color is None and inkc:
            text_color = _rgb_to_cmyk_color(ir / float(inkc), ig / float(inkc), ib / float(inkc))
        # деление текстового блока на колонки по вертикальным белым промежуткам
        col_ink = [0] * (bx1 - bx0 + 1)
        for xx in range(bx0, bx1 + 1):
            c = 0
            for yy in range(by0, by1 + 1):
                if ink[yy][xx]: c += 1
            col_ink[xx - bx0] = c
        gap_min = max(2, int(aw * 0.012))
        segs = []; seg_start = None; gap = 0
        for i, c in enumerate(col_ink):
            if c <= 0:
                gap += 1
                if seg_start is not None and gap >= gap_min:
                    segs.append((seg_start, i - gap)); seg_start = None
            else:
                if seg_start is None: seg_start = i
                gap = 0
        if seg_start is not None: segs.append((seg_start, len(col_ink) - 1))
        if not segs: segs = [(0, len(col_ink) - 1)]
        for (sx, ex) in segs:
            if (ex - sx + 1) < max(3, int(aw * 0.02)): continue
            sy = None; ey = None
            for yy in range(by0, by1 + 1):
                row = ink[yy]; has = False
                for xx in range(bx0 + sx, bx0 + ex + 1):
                    if row[xx]: has = True; break
                if has:
                    if sy is None: sy = yy
                    ey = yy
            if sy is None: continue
            text_boxes.append({'x': round((bx0 + sx) / float(aw), 4), 'y': round(sy / float(ah), 4), 'w': round((ex - sx + 1) / float(aw), 4), 'h': round((ey - sy + 1) / float(ah), 4)})
    title_boxes.sort(key=lambda b: (b['y'], b['x'])); photo_boxes.sort(key=lambda b: (b['y'], b['x']))
    text_boxes.sort(key=lambda b: (round(b['y'] * 50), b['x']))
    columns = len(text_boxes)
    summary = 'макет по образцу: заголовков: %d, текстовых колонок: %d, фото из образца: %d' % (len(title_boxes), len(text_boxes), len(photo_boxes))
    return {'title_boxes': title_boxes, 'text_boxes': text_boxes, 'photo_boxes': photo_boxes, 'columns': columns,
            'title_color': title_color or [0, 0, 0, 100], 'text_color': text_color or [0, 0, 0, 100],
            'size_px': [int(W0), int(H0)], 'analysis_size': [int(aw), int(ah)], 'summary': summary}


CROPS_CLEAN_VERSION = 2


def layout_ink_boxes(layout, pad=0.004):
    """Области образца, где есть текст: все области title_boxes (главный заголовок, плашка, рубрики, подзаголовки),
    текстовые области (text_boxes) и полосы-подзаголовки между рубрикой и текстовой областью под ней.
    Используются, чтобы удалить попавшие в фото фрагменты текста образца (лишний текст на вырезанных картинках).
    pad — запас по краям (в долях страницы), чтобы захватить сглаженные края букв и небольшое смещение разметки."""
    boxes = []
    tb = [b for b in (layout.get('title_boxes') or []) if isinstance(b, dict)]
    texts = [t for t in (layout.get('text_boxes') or []) if isinstance(t, dict)]
    for b in tb + texts:
        try:
            x = float(b.get('x') or 0); y = float(b.get('y') or 0); w = float(b.get('w') or 0); h = float(b.get('h') or 0)
        except (TypeError, ValueError):
            continue
        if w > 0 and h > 0:
            boxes.append({'x': x, 'y': y, 'w': w, 'h': h})
    for h in [b for b in tb if b.get('role') == 'heading']:
        try:
            hx = float(h.get('x') or 0); hy = float(h.get('y') or 0); hw = float(h.get('w') or 0); hh = float(h.get('h') or 0)
        except (TypeError, ValueError):
            continue
        best = None
        for t in texts:
            try:
                tx = float(t.get('x') or 0); ty = float(t.get('y') or 0); tw = float(t.get('w') or 0)
            except (TypeError, ValueError):
                continue
            ox = max(0.0, min(tx + tw, hx + hw) - max(tx, hx)); ov = ox / max(1e-6, min(tw, hw))
            if ov < 0.45 or hy > ty + 0.005 or hy + hh >= ty - 0.012:
                continue
            if best is None or hy > best[1]:
                best = (t, hy)
        if best is not None:
            t = best[0]; tx = float(t.get('x') or 0); ty = float(t.get('y') or 0); tw = float(t.get('w') or 0)
            bx = min(hx, tx); bw = max(hx + hw, tx + tw) - bx; by = hy + hh; bh = ty - by
            if bh > 0.008 and bw > 0.01:
                # полоса подзаголовка: от рубрики до текста, по ширине колонки (не шире текстовой области)
                boxes.append({'x': bx, 'y': by, 'w': min(bw, max(hw, tw)), 'h': bh})
    if pad > 0:
        out = []
        for b in boxes:
            out.append({'x': max(0.0, b['x'] - pad), 'y': max(0.0, b['y'] - pad),
                        'w': min(1.0, b['x'] + b['w'] + pad) - max(0.0, b['x'] - pad),
                        'h': min(1.0, b['y'] + b['h'] + pad) - max(0.0, b['y'] - pad)})
        boxes = out
    return boxes


def _clean_photo_text(crop, mask):
    """Удаляет текст с вырезанного фото: пиксели маски (белые) замещаются плавным продолжением окружающего фона.
    Итеративная гауссова диффузия (только Pillow): на каждом проходе неизвестные пиксели берутся из размытой копии,
    известные — из оригинала; радиус размытия уменьшается, поэтому цвет и фактура фона «затекают» в места букв."""
    from PIL import Image, ImageFilter, ImageDraw, ImageStat
    if crop.size[0] < 2 or crop.size[1] < 2 or mask.getbbox() is None:
        return crop
    inv = Image.eval(mask, lambda v: 255 - v)
    # стартовое заполнение области текста средним цветом нетронутых пикселей (чтобы буквы не «просвечивали»)
    try:
        avg = tuple(int(round(v)) for v in ImageStat.Stat(crop, mask=inv).mean)
    except Exception:
        avg = (128, 128, 128)
    fill = Image.new('RGB', crop.size, avg)
    hard = mask.point(lambda v: 255 if v > 96 else 0)
    img = Image.composite(fill, crop, hard)
    soft = mask.filter(ImageFilter.GaussianBlur(radius=1.2))
    for radius in (12, 10, 8, 7, 6, 5, 4, 3.5, 3, 2.5, 2, 1.6, 1.3, 1.1, 1.0, 0.8, 0.8, 0.7, 0.6, 0.6):
        img = Image.composite(img.filter(ImageFilter.GaussianBlur(radius=radius)), crop, soft)
    return img


def _rgb_from_cmyk(c):
    try:
        cx, m, y, k = [max(0.0, min(100.0, float(v))) / 100.0 for v in c]
    except Exception:
        return (0, 0, 0)
    return (round(255 * (1 - cx) * (1 - k)), round(255 * (1 - m) * (1 - k)), round(255 * (1 - y) * (1 - k)))


def layout_ink_rgb(layout):
    """Палитра цветов текста образца (RGB): чёрный текст + цвета заголовков/рубрик/подзаголовков из разметки.
    Нужна, чтобы после ИИ-очистки проверить, не осталось ли в бывших текстовых областях пикселей цвета шрифта."""
    out = []

    def add(c):
        if isinstance(c, (list, tuple)) and len(c) == 4:
            t = _rgb_from_cmyk(c)
            if all(sum((a - b) ** 2 for a, b in zip(t, o)) > 18 ** 2 for o in out):
                out.append(t)
    add(layout.get('text_color') or [0, 0, 0, 100])
    for k in ('subhead_color', 'title_color', 'title_first_color', 'heading_color', 'heading_color2'):
        add(layout.get(k))
    return out


def crop_image_sample_ex(path, photo_boxes, outdir, ink_boxes=None, clean_mode='local', ink_colors=None, residual_threshold=24, modes_out=None):
    """Вырезает из картинки-образца области фото (нормализованные x, y, w, h) в PNG-файлы outdir/photo_N.png.
    ink_boxes (layout_ink_boxes) — области, где на образце есть текст. clean_mode:
      'local' — пиксели текстовых областей на фото замещаются продолжением фона (_clean_photo_text);
      'ai'    — картинка уже очищена ИИ (remove_text_ai: буквы закрашены фоновым изображением): фото вырезается как есть.
    Возвращает (paths, cleaned): пути photo_N.png и флаги «на фото был текст образца (очищено)»;
    modes_out (если список) заполняется режимами по фото: 'local' / 'ai' / 'none'."""
    from PIL import Image, ImageDraw
    path = pathlib.Path(path); outdir = pathlib.Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    try:
        im = _open_image_rgb(path); W, H = im.size
    except Exception as exc:
        raise SampleError('Не удалось открыть картинку-образец %s: %s' % (path.name, exc))
    ink = [b for b in (ink_boxes or []) if isinstance(b, dict)]
    palette = [(int(c[0]), int(c[1]), int(c[2])) for c in (ink_colors or []) if isinstance(c, (list, tuple)) and len(c) >= 3]
    paths = []; cleaned = []
    for idx, b in enumerate(photo_boxes or []):
        try:
            x = float(b.get('x', 0)); y = float(b.get('y', 0)); w = float(b.get('w', 0)); h = float(b.get('h', 0))
        except (TypeError, ValueError):
            continue
        x0 = max(0, min(W - 2, int(round(x * W)))); y0 = max(0, min(H - 2, int(round(y * H))))
        x1 = max(x0 + 2, min(W, int(round((x + w) * W)))); y1 = max(y0 + 2, min(H, int(round((y + h) * H))))
        crop = im.crop((x0, y0, x1, y1)); out = outdir / ('photo_%d.png' % (len(paths) + 1))
        did = False; mode = 'none'
        if ink:
            mask = Image.new('L', crop.size, 0); dr = ImageDraw.Draw(mask)
            for ib in ink:
                try:
                    ix0 = max(x0, int(round(float(ib.get('x') or 0) * W))); iy0 = max(y0, int(round(float(ib.get('y') or 0) * H)))
                    ix1 = min(x1, int(round((float(ib.get('x') or 0) + float(ib.get('w') or 0)) * W)))
                    iy1 = min(y1, int(round((float(ib.get('y') or 0) + float(ib.get('h') or 0)) * H)))
                except (TypeError, ValueError):
                    continue
                if ix1 - ix0 >= 1 and iy1 - iy0 >= 1 and (ix1 - ix0) * (iy1 - iy0) >= 4:
                    dr.rectangle([ix0 - x0, iy0 - y0, ix1 - x0 - 1, iy1 - y0 - 1], fill=255); did = True
            if did:
                if clean_mode == 'ai':
                    # исходник уже очищен ИИ (буквы закрашены фоном) — кроп используем как есть, не размывая фон повторно
                    mode = 'ai'
                else:
                    mode = 'local'; crop = _clean_photo_text(crop, mask)
        crop.save(out, 'PNG'); paths.append(str(out)); cleaned.append(bool(did))
        if modes_out is not None:
            modes_out.append(mode)
    return paths, cleaned


def crop_image_sample(path, photo_boxes, outdir, ink_boxes=None):
    """Вырезает из картинки-образца области фото в outdir/photo_N.png; возвращает список путей (в порядке photo_boxes)."""
    paths, _cleaned = crop_image_sample_ex(path, photo_boxes, outdir, ink_boxes)
    return paths


def _rgb_hsv(r, g, b):
    mx = max(r, g, b); mn = min(r, g, b); v = mx / 255.0
    if mx == mn:
        return 0.0, 0.0, v
    d = float(mx - mn); s = d / mx
    rf = (mx - r) / d; gf = (mx - g) / d; bf = (mx - b) / d
    if r == mx: h = bf - gf
    elif g == mx: h = 2.0 + rf - bf
    else: h = 4.0 + gf - rf
    h = (h / 6.0) % 1.0
    return h * 360.0, s, v


_COLOR_CLASSES = ('red', 'blue', 'green', 'other', 'dark', 'light', 'gray')


def _new_bucket():
    return {c: {'n': 0, 'r': 0.0, 'g': 0.0, 'b': 0.0, 'ys': 0.0} for c in _COLOR_CLASSES}


def _bucket_add(bucket, c, r, g, b, rel_y):
    d = bucket[c]; d['n'] += 1; d['r'] += r; d['g'] += g; d['b'] += b; d['ys'] += rel_y


def _bucket_merge(dst, src):
    for c in ('red', 'blue', 'green', 'other', 'dark', 'light'):
        for k in ('n', 'r', 'g', 'b', 'ys'):
            dst[c][k] += src[c][k]


def _bucket_cmyk(d, c):
    if not d[c]['n']:
        return None
    return _rgb_to_cmyk_color(d[c]['r'] / d[c]['n'], d[c]['g'] / d[c]['n'], d[c]['b'] / d[c]['n'])


def _ink_class(r, g, b):
    h, s, v = _rgb_hsv(r, g, b)
    if v >= 0.86 and s <= 0.22:
        return 'light'
    if v <= 0.36 and s <= 0.50:
        return 'dark'
    if s <= 0.22:
        return 'gray'
    if s >= 0.42 and v >= 0.16:
        if h < 22.0 or h >= 338.0:
            return 'red'
        if 195.0 <= h <= 268.0:
            return 'blue'
        if 78.0 <= h < 172.0:
            return 'green'
        return 'other'
    return 'gray'


def _region_palette(im, box, limit_px=40000):
    """Статистика цветов прямоугольной области (нормированные координаты 0..1):
    классы red/blue/green/other (насыщенные цвета), dark (тёмное), light (светлое), gray, самый частый цвет bg."""
    W, H = im.size
    try:
        x = float(box.get('x', 0)); y = float(box.get('y', 0)); w = float(box.get('w', 0)); h = float(box.get('h', 0))
    except (TypeError, ValueError):
        return None
    x0 = max(0, min(W - 1, int(round(x * W)))); y0 = max(0, min(H - 1, int(round(y * H))))
    x1 = max(x0 + 1, min(W, int(round((x + w) * W)))); y1 = max(y0 + 1, min(H, int(round((y + h) * H))))
    reg = im.crop((x0, y0, x1, y1)); rw, rh = reg.size
    px = reg.load()
    step = max(1, int(((rw * rh) / float(limit_px)) ** 0.5))
    bucket = _new_bucket(); bg = {}
    total = 0
    for yy in range(0, rh, step):
        ry = yy / float(max(1, rh - 1))
        for xx in range(0, rw, step):
            r, g, b = px[xx, yy]
            _bucket_add(bucket, _ink_class(r, g, b), r, g, b, ry)
            key = (r >> 4, g >> 4, b >> 4); d = bg.get(key)
            if d is None:
                bg[key] = [1, float(r), float(g), float(b)]
            else:
                d[0] += 1; d[1] += r; d[2] += g; d[3] += b
            total += 1
    if not total:
        return None
    top = max(bg.values(), key=lambda d: d[0])
    bucket['bg'] = {'n': top[0], 'r': top[1] / top[0], 'g': top[2] / top[0], 'b': top[3] / top[0]}
    bucket['total'] = total
    return bucket


def detect_layout_colors(path, layout):
    """Определяет цвета оформления образца-картинки по разметке (title_boxes: headline, deck, heading):
    title_color (главный заголовок), title_first_color (первая часть двухцветного заголовка, если есть),
    heading_color / heading_color2 (рубрики блоков и их второй цвет, например тёмное слово),
    subhead_color (подзаголовки блоков под рубриками — полоса сразу под рубрикой),
    deck_bg / deck_color (фон и цвет текста плашки под главным заголовком).
    Возвращает dict с CMYK-списками [c,m,y,k] (0..100) только для найденных цветов."""
    out = {}
    try:
        im = _open_image_rgb(path)
    except Exception:
        return out
    boxes = [b for b in (layout.get('title_boxes') or []) if isinstance(b, dict)]
    mains = [b for b in boxes if b.get('role') == 'headline']
    decks = [b for b in boxes if b.get('role') == 'deck']
    heads = [b for b in boxes if b.get('role') == 'heading']
    chrom_names = ('red', 'blue', 'green', 'other')

    def cmyk_close(a, b, tol=22):
        if not a or not b:
            return False
        return sum(abs(int(a[i]) - int(b[i])) for i in range(4)) <= tol

    # --- главный заголовок (возможен двухцветный: первая часть одним цветом, продолжение — другим)
    if mains:
        st = _region_palette(im, mains[0])
        if st:
            strong = [c for c in chrom_names if st[c]['n'] >= 30]
            tot = sum(st[c]['n'] for c in strong) or 1
            strong = [c for c in strong if st[c]['n'] / float(tot) >= 0.18]
            if strong:
                strong.sort(key=lambda c: st[c]['ys'] / float(st[c]['n']))
                if len(strong) >= 2:
                    out['title_first_color'] = _bucket_cmyk(st, strong[0])
                    out['title_color'] = _bucket_cmyk(st, strong[1])
                else:
                    out['title_color'] = _bucket_cmyk(st, strong[0])

    # --- рубрики блоков: основной цвет (насыщенный) и второй тёмный (например, «ГОДА»)
    # ИИ-зрение может вернуть в headings и сами рубрики, и синие подзаголовки под ними отдельными областями:
    # области, лежащие сразу под другой областью той же колонки, считаем подзаголовками и для цвета рубрик не берём.
    hc = None
    if heads:
        def _overlap_x(a, b):
            ax0 = float(a.get('x') or 0); ax1 = ax0 + float(a.get('w') or 0)
            bx0 = float(b.get('x') or 0); bx1 = bx0 + float(b.get('w') or 0)
            ox = max(0.0, min(ax1, bx1) - max(ax0, bx0))
            return ox / max(1e-6, min(ax1 - ax0, bx1 - bx0))
        sub_idx = set()
        for i, h in enumerate(heads):
            hy = float(h.get('y') or 0)
            for j, o in enumerate(heads):
                if i == j: continue
                if _overlap_x(h, o) >= 0.45 and 0.0 < (hy - float(o.get('y') or 0)) < 0.06:
                    sub_idx.add(i); break
        rub_heads = [h for i, h in enumerate(heads) if i not in sub_idx] or list(heads)
        sub_heads = [h for i, h in enumerate(heads) if i in sub_idx]
        agg = _new_bucket()
        for h in rub_heads:
            st = _region_palette(im, h)
            if st:
                _bucket_merge(agg, st)
        chrom = [c for c in chrom_names if agg[c]['n'] >= 20]
        if chrom:
            top = max(chrom, key=lambda c: agg[c]['n'])
            hc = _bucket_cmyk(agg, top); out['heading_color'] = hc
            if agg['dark']['n'] >= 20 and agg['dark']['n'] >= 0.25 * agg[top]['n']:
                out['heading_color2'] = _bucket_cmyk(agg, 'dark')
        # --- подзаголовки блоков: если есть отдельные области-подзаголовки — цвет по ним; иначе полоса сразу под рубрикой
        band_agg = _new_bucket()
        if sub_heads:
            for h in sub_heads:
                st = _region_palette(im, h)
                if st:
                    _bucket_merge(band_agg, st)
        else:
            for h in rub_heads:
                hx = float(h.get('x') or 0); hy = float(h.get('y') or 0); hw = float(h.get('w') or 0); hh = float(h.get('h') or 0)
                bx = max(0.0, hx - 0.004); by = hy + hh + 0.002; bw = min(1.0, hx + hw + 0.004) - bx; bh = 0.05
                if bh <= 0 or by + 0.008 >= 1.0 or bw <= 0:
                    continue
                st = _region_palette(im, {'x': bx, 'y': by, 'w': bw, 'h': bh})
                if st:
                    _bucket_merge(band_agg, st)
        chrom = [c for c in chrom_names if band_agg[c]['n'] >= 25]
        if chrom:
            chrom.sort(key=lambda c: -band_agg[c]['n'])
            pick = chrom[0]
            if hc and len(chrom) > 1 and cmyk_close(_bucket_cmyk(band_agg, pick), hc):
                # самый частый цвет полосы совпал с цветом рубрики — берём другой насыщенный (подзаголовок отличается от рубрики)
                if band_agg[chrom[1]]['n'] >= 0.3 * band_agg[chrom[0]]['n']:
                    pick = chrom[1]
            out['subhead_color'] = _bucket_cmyk(band_agg, pick)

    # --- плашка под главным заголовком: фон (насыщенный) и цвет текста на ней
    if decks:
        st = _region_palette(im, decks[0])
        if st:
            bg = st.get('bg') or {}
            if bg.get('n'):
                bh, bs, bv = _rgb_hsv(bg['r'], bg['g'], bg['b'])
                if bs >= 0.35 and bv >= 0.22:
                    out['deck_bg'] = _rgb_to_cmyk_color(bg['r'], bg['g'], bg['b'])
                    if st['light']['n'] >= 0.03 * st['total']:
                        lg = _bucket_cmyk(st, 'light')
                        out['deck_color'] = [0, 0, 0, 0] if min(st['light']['r'] / st['light']['n'], st['light']['g'] / st['light']['n'], st['light']['b'] / st['light']['n']) >= 235 else lg
                    elif st['dark']['n'] >= 0.03 * st['total']:
                        out['deck_color'] = _bucket_cmyk(st, 'dark')
                else:
                    chrom = [c for c in chrom_names if st[c]['n'] >= 25]
                    if chrom:
                        top = max(chrom, key=lambda c: st[c]['n'])
                        out['deck_color'] = _bucket_cmyk(st, top)
                    elif st['dark']['n'] >= 0.03 * st['total']:
                        out['deck_color'] = _bucket_cmyk(st, 'dark')
    return out


def analyze_sample(path):
    """Возвращает профиль-шаблон для файла .idml, .indd, .indt или картинки (.jpg, .png, .tif, .bmp, .webp)."""
    path = pathlib.Path(path)
    ext = path.suffix.lower()
    if not path.is_file():
        raise SampleError('Файл не найден: %s' % path.name)
    if ext in IMAGE_SAMPLE_EXTS:
        return analyze_image(path)
    if ext == '.idml':
        profile = analyze_idml(path)
        profile['source'] = path.name
        profile['type'] = 'IDML'
        return profile
    if ext in ('.indd', '.indt'):
        work = pathlib.Path(tempfile.mkdtemp(prefix='studio_sample_'))
        try:
            try:
                idml = _export_indd_to_idml(path, work)
            except SampleError:
                raise
            except Exception as exc:
                raise SampleError('Не удалось разобрать %s через InDesign: %s' % (ext.upper(), exc))
            profile = analyze_idml(idml)
            profile['source'] = path.name
            profile['type'] = 'INDT' if ext == '.indt' else 'INDD'
            return profile
        finally:
            shutil.rmtree(work, ignore_errors=True)
    raise SampleError('Формат %s не поддерживается. Добавьте образец в формате INDD, INDT, IDML или картинку (JPG, PNG, TIFF, BMP, WEBP).' % (ext or 'без расширения'))


def profile_geometry(profile):
    """Геометрия и сетка для движка вёрстки (значения проверяются и ограничиваются)."""
    width = _clamp(float(profile.get('width_mm') or 297.0), 50.0, 1500.0)
    height = _clamp(float(profile.get('height_mm') or 420.0), 50.0, 1500.0)
    columns = int(_clamp(int(profile.get('columns') or 5), 1, 12))
    margin = _clamp(float(profile.get('margin_mm') if profile.get('margin_mm') is not None else 15.0), 8.0, min(width, height) * 0.35)
    gutter = _clamp(float(profile.get('gutter_mm') or 4.0), 0.0, 40.0)
    kind = profile.get('kind') if profile.get('kind') in ('Полоса', 'Разворот') else 'Полоса'
    # Если сетка не помещается на страницу, уменьшаем поля/межколонник.
    tries = 0
    while (width - 2 * margin - (columns - 1) * gutter <= 20 or height - 2 * margin <= 60) and tries < 20:
        tries += 1
        margin = round(max(0.0, margin - 2.0), 1)
        gutter = round(max(0.0, gutter - 0.5), 1)
        if margin == 0 and gutter == 0:
            break
    return {'width': round(width, 1), 'height': round(height, 1), 'columns': columns,
            'margin': round(margin, 1), 'gutter': round(gutter, 1), 'kind': kind}


def profile_style(profile):
    """Базовый локальный стиль варианта по образцу (в допустимых диапазонах движка)."""
    accent = profile.get('accent') if isinstance(profile.get('accent'), list) else [85, 55, 0, 20]
    accent = [_clamp(float(x), 0, 100) for x in (accent + [0, 0, 0, 0])[:4]]
    return {
        'titleSize': round(_clamp(float(profile.get('title_size') or 36), 18, 60), 1),
        'bodySize': round(_clamp(float(profile.get('body_size') or 11), 8, 16), 1),
        'accent': [round(x, 1) for x in accent],
        'photoFraction': round(_clamp(float(profile.get('photo_fraction') or 0.30), 0.15, 0.65), 2),
    }


def template_pattern(profile):
    """Композиционный рисунок образца для layout.jsx (нормализованные рамки фото/цитат)."""
    photo_boxes = []
    for b in (profile.get('photo_boxes') or [])[:6]:
        if isinstance(b, dict):
            try:
                photo_boxes.append({'x': _clamp(float(b.get('x', 0)), 0, 1), 'y': _clamp(float(b.get('y', 0)), 0, 1),
                                    'w': _clamp(float(b.get('w', 0.3)), 0.03, 1), 'h': _clamp(float(b.get('h', 0.2)), 0.03, 1)})
            except (TypeError, ValueError):
                pass
    quote_boxes = []
    for b in (profile.get('quote_boxes') or [])[:4]:
        if isinstance(b, dict):
            try:
                quote_boxes.append({'x': _clamp(float(b.get('x', 0)), 0, 1), 'y': _clamp(float(b.get('y', 0)), 0, 1),
                                    'w': _clamp(float(b.get('w', 0.3)), 0.03, 1), 'h': _clamp(float(b.get('h', 0.1)), 0.02, 1)})
            except (TypeError, ValueError):
                pass
    def group_pages(items):
        groups = []
        by_page = {}
        for b in items:
            page = int(b.get('page', 0) or 0)
            if page not in by_page:
                by_page[page] = []
                groups.append(by_page[page])
            by_page[page].append({'x': _clamp(float(b.get('x', 0)), 0, 1), 'y': _clamp(float(b.get('y', 0)), 0, 1),
                                  'w': _clamp(float(b.get('w', 0.3)), 0.03, 1), 'h': _clamp(float(b.get('h', 0.2)), 0.03, 1)})
        return groups
    photo_pages = group_pages([b for b in (profile.get('photo_boxes') or [])[:12] if isinstance(b, dict)])
    quote_pages = group_pages([b for b in (profile.get('quote_boxes') or [])[:12] if isinstance(b, dict)])
    return {'photo_boxes': photo_boxes, 'quote_boxes': quote_boxes,
            'photo_pages': photo_pages, 'quote_pages': quote_pages,
            'centered': str(profile.get('title_align') or '').lower() == 'center'}
