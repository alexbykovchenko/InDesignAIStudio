"""ИИ-провайдеры для InDesign AI Studio 0.3.6: DeepSeek, OpenRouter, OpenAI.

Проверка ключа, список моделей, запрос арт-директору, обработка HTTP 429/402
и понятные сообщения об ошибках для автоматического перехода на резервный
провайдер или локальный движок вёрстки.
"""
import json
import socket
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime

# Все три API совместимы с OpenAI Chat Completions; отличаются base URL,
# моделями и параметрами запроса. DeepSeek — основной прямой провайдер,
# OpenRouter — шлюз с одним ключом ко многим моделям, OpenAI — резерв.
PROVIDERS = {
    'deepseek': {
        'title': 'DeepSeek',
        'base_url': 'https://api.deepseek.com',
        'recommended': ['deepseek-flash', 'deepseek-v4-pro'],
        'default_model': 'deepseek-flash',
    },
    'openrouter': {
        'title': 'OpenRouter',
        'base_url': 'https://openrouter.ai/api/v1',
        'recommended': ['deepseek/deepseek-v4.1-flash', 'openai/gpt-4.1-mini', 'deepseek/deepseek-v4-pro'],
        'default_model': 'deepseek/deepseek-v4.1-flash',
        'headers': {'X-Title': 'InDesign AI Studio'},
    },
    'openai': {
        'title': 'OpenAI',
        'base_url': 'https://api.openai.com/v1',
        'recommended': ['gpt-4.1-mini', 'gpt-4.1', 'gpt-4o-mini', 'gpt-4o'],
        'default_model': 'gpt-4.1-mini',
    },
}
PROVIDER_ORDER = ['deepseek', 'openrouter', 'openai']
DEFAULT_PROVIDER = 'deepseek'
# Совместимость с кодом версии 0.3.4.
RECOMMENDED_MODELS = PROVIDERS['openai']['recommended']
DEFAULT_MODEL = PROVIDERS['openai']['default_model']

# Модели, которые не подходят для /chat/completions (эмбеддинги, озвучка,
# транскрибация, изображения, модерация, поиск, realtime и т. п.).
NON_CHAT_PARTS = (
    'embedding', 'tts', 'whisper', 'transcribe', 'realtime', 'audio',
    'image', 'moderation', 'search', 'codex', 'sora', 'davinci', 'babbage',
    'live', 'diarize',
)
# HTTP 429 с этими кодами означает исчерпанную квоту/баланс, а не временный лимит частоты.
QUOTA_ERROR_CODES = {'insufficient_quota', 'credit_balance_exhausted', 'billing_hard_limit_reached'}


class AIError(Exception):
    """Базовая ошибка ИИ-провайдера: код и текст пригодны для интерфейса."""

    def __init__(self, message, code=None, retry_after=None):
        super().__init__(message)
        self.code = code
        self.retry_after = retry_after


class AIAuthError(AIError):
    """Ключ отсутствует, отклонён или недостаточно прав (401/403)."""


class AIBalanceError(AIError):
    """Нет средств/квоты: OpenAI 429 (insufficient_quota и др.) или DeepSeek 402."""


class AIRateLimitError(AIError):
    """HTTP 429: временное ограничение частоты или параллельных запросов."""


class AINetworkError(AIError):
    """Нет связи с API провайдера (таймаут, DNS, прокси, нет интернета)."""


class AIResponseError(AIError):
    """Ответ получен, но имеет неожидаемый формат."""


def normalize_provider(provider):
    key = str(provider or '').strip().lower()
    if key not in PROVIDERS:
        raise AIError('Неизвестный провайдер ИИ: %s' % provider, 400)
    return key


def provider_title(provider):
    info = PROVIDERS.get(str(provider or '').strip().lower())
    return info['title'] if info else str(provider)


def recommended_models(provider='openai'):
    return list(PROVIDERS[normalize_provider(provider)]['recommended'])


def default_model(provider='openai'):
    return PROVIDERS[normalize_provider(provider)]['default_model']


def base_url(provider='openai'):
    return PROVIDERS[normalize_provider(provider)]['base_url']


def load_key(key_path):
    import win32crypt
    path = key_path
    if not path.exists():
        return ''
    try:
        return win32crypt.CryptUnprotectData(path.read_bytes(), None, None, None, 0)[1].decode('utf-8').strip()
    except Exception:
        return ''


def save_key(key_path, key):
    import win32crypt
    blob = win32crypt.CryptProtectData(key.strip().encode('utf-8'), 'InDesign AI Studio', None, None, None, 0)
    key_path.write_bytes(blob)


def _header(headers, name):
    if not headers:
        return None
    value = headers.get(name)
    if value is None and hasattr(headers, 'items'):
        low = name.lower()
        for k, v in headers.items():
            if k.lower() == low:
                return v
    return value


def _retry_after_seconds(headers, now=None):
    """Retry-After может быть числом секунд или HTTP-датой; также есть retry-after-ms."""
    ms = _header(headers, 'retry-after-ms')
    if ms is not None:
        try:
            return max(0.0, float(ms) / 1000.0)
        except (TypeError, ValueError):
            pass
    raw = _header(headers, 'retry-after')
    if raw is None:
        return None
    raw = str(raw).strip()
    try:
        return max(0.0, float(raw))
    except ValueError:
        pass
    try:
        dt = parsedate_to_datetime(raw)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        now = now or datetime.now(timezone.utc)
        return max(0.0, (dt - now).total_seconds())
    except (TypeError, ValueError, OverflowError):
        return None


def _http_error(exc, provider='openai'):
    """Преобразует HTTPError в одно из исключений AIError."""
    status = exc.code
    title = provider_title(provider)
    detail = ''
    err_code = None
    err_type = None
    try:
        raw = exc.read()
    except Exception:
        raw = b''
    if raw:
        try:
            body = json.loads(raw.decode('utf-8', errors='replace'))
            err = body.get('error') if isinstance(body, dict) else None
            if isinstance(err, dict):
                detail = str(err.get('message') or '').strip()
                err_code = err.get('code')
                err_type = err.get('type')
            elif isinstance(body, dict) and body.get('message'):
                detail = str(body['message'])
        except Exception:
            detail = raw.decode('utf-8', errors='replace').strip()[:300]
    if status == 401:
        return AIAuthError('API-ключ %s отклонён (HTTP 401). Проверьте ключ.' % title, 401)
    if status == 403:
        return AIAuthError('Доступ к %s запрещён (HTTP 403). Проверьте ключ, лимиты и права доступа.' % title, 403)
    if status == 402:
        # DeepSeek: недостаточно средств на балансе (не временный лимит, повторять бессмысленно).
        return AIBalanceError('Недостаточно средств на балансе %s (HTTP 402). Пополните баланс или переключитесь на другой движок.' % title, 402)
    if status == 429:
        retry_after = _retry_after_seconds(exc.headers)
        codes = [str(x).lower() for x in (err_code, err_type) if x]
        quota = next((c for c in codes if c in QUOTA_ERROR_CODES), None)
        if quota:
            msg = 'Недостаточно средств или квоты %s (HTTP 429, %s). Пополните баланс или переключитесь на другой движок.' % (title, quota)
            error = AIBalanceError(msg, 429, retry_after)
            error.error_code = quota
            return error
        msg = '%s ограничил частоту запросов (HTTP 429).' % title
        if retry_after is not None:
            msg += (' Повтор возможен через %.1f с.' if retry_after < 10 else ' Повтор возможен через %.0f с.') % retry_after
        error = AIRateLimitError(msg, 429, retry_after)
        error.error_code = str(err_code) if err_code else ''
        return error
    if status == 404:
        return AIError('Модель или ресурс %s не найдены (HTTP 404).%s' % (title, ' ' + detail if detail else ''), 404)
    if status in (400, 422):
        return AIError('%s отклонил запрос (HTTP %s).%s' % (title, status, ' ' + detail if detail else ''), status)
    if status >= 500:
        return AIError('Сервис %s временно недоступен (HTTP %s).' % (title, status), status)
    return AIError('Ошибка %s API (HTTP %s).%s' % (title, status, ' ' + detail if detail else ''), status)


def _request(key, path, payload=None, timeout=30, provider='openai'):
    provider = normalize_provider(provider)
    info = PROVIDERS[provider]
    key = (key or '').strip()
    if not key:
        raise AIAuthError('API-ключ %s не сохранён.' % info['title'], 401)
    headers = {
        'Authorization': 'Bearer ' + key,
        'Accept': 'application/json',
        'User-Agent': 'InDesignAIStudio/0.52.0',
    }
    headers.update(info.get('headers') or {})
    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode('utf-8')
        headers['Content-Type'] = 'application/json'
    req = urllib.request.Request(info['base_url'] + path, data=data, headers=headers, method='POST' if data is not None else 'GET')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read()
    except urllib.error.HTTPError as exc:
        raise _http_error(exc, provider) from None
    except (urllib.error.URLError, TimeoutError, socket.timeout, OSError) as exc:
        reason = getattr(exc, 'reason', exc)
        raise AINetworkError('Нет связи с API %s: %s' % (info['title'], reason), None) from None
    try:
        return json.loads(raw.decode('utf-8'))
    except (UnicodeDecodeError, ValueError):
        raise AIResponseError('%s вернул некорректный JSON.' % info['title'], None) from None


def is_chat_model(model_id):
    name = str(model_id).lower()
    return not any(part in name for part in NON_CHAT_PARTS)


def order_models(provider, model_ids, current=None):
    """Оставляет чат-модели: рекомендуемые первыми, затем остальные по алфавиту."""
    provider = normalize_provider(provider)
    unique = []
    seen = set()
    for item in model_ids:
        name = str(item or '').strip()
        if name and name not in seen and is_chat_model(name):
            seen.add(name)
            unique.append(name)
    recommended = [m for m in PROVIDERS[provider]['recommended'] if m in seen]
    rest = sorted(m for m in unique if m not in recommended)
    ordered = recommended + rest
    if current and current in seen and current not in ordered:
        ordered.insert(0, current)
    return ordered


def _openrouter_model_ids(key, timeout=20):
    """OpenRouter: /key проверяет ключ, /models отдаёт каталог; оставляем чат-модели с response_format."""
    _request(key, '/key', timeout=timeout, provider='openrouter')
    data = _request(key, '/models?supported_parameters=response_format&limit=1000', timeout=timeout, provider='openrouter')
    items = data.get('data') if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise AIResponseError('OpenRouter не вернул список моделей.', None)
    ids = []
    for item in items:
        if not isinstance(item, dict):
            continue
        model_id = str(item.get('id') or '').strip()
        if not model_id or model_id.endswith(':batch'):
            continue
        params = item.get('supported_parameters')
        if isinstance(params, list) and 'response_format' not in params:
            continue
        arch = item.get('architecture')
        if isinstance(arch, dict):
            outputs = arch.get('output_modalities')
            if isinstance(outputs, list) and outputs and 'text' not in outputs:
                continue
        if is_chat_model(model_id):
            ids.append(model_id)
    if not ids:
        raise AIResponseError('Список моделей OpenRouter пуст.', None)
    return ids


def list_models(key, provider='openai', timeout=20):
    provider = normalize_provider(provider)
    if provider == 'openrouter':
        return _openrouter_model_ids(key, timeout=timeout)
    data = _request(key, '/models', timeout=timeout, provider=provider)
    items = data.get('data') if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise AIResponseError('%s не вернул список моделей.' % PROVIDERS[provider]['title'], None)
    ids = [str(m.get('id')) for m in items if isinstance(m, dict) and m.get('id')]
    if not ids:
        raise AIResponseError('Список моделей %s пуст.' % PROVIDERS[provider]['title'], None)
    return ids


def check_key(key, provider='openai', current=None, timeout=20):
    """Проверяет ключ через GET /models и возвращает чат-модели провайдера."""
    provider = normalize_provider(provider)
    return order_models(provider, list_models(key, provider=provider, timeout=timeout), current=current)


def _content_text(result, title='Сервис ИИ'):
    try:
        content = result['choices'][0]['message']['content']
    except (KeyError, IndexError, TypeError):
        raise AIResponseError('%s вернул ответ без текста сообщения.' % title, None) from None
    if isinstance(content, list):
        parts = []
        for part in content:
            if isinstance(part, dict):
                parts.append(str(part.get('text') or ''))
            elif isinstance(part, str):
                parts.append(part)
        content = ''.join(parts)
    return str(content or '').strip()


def _parse_json_object(text, title='Сервис ИИ'):
    text = text.strip()
    if not text:
        raise AIResponseError('%s вернул пустой ответ вместо JSON.' % title, None)
    if text.startswith('```'):
        text = text.strip('`').strip()
        if text.lower().startswith('json'):
            text = text[4:].strip()
    try:
        value = json.loads(text)
    except ValueError:
        start, end = text.find('{'), text.rfind('}')
        if start < 0 or end <= start:
            raise AIResponseError('%s вернул ответ не в формате JSON.' % title, None) from None
        try:
            value = json.loads(text[start:end + 1])
        except ValueError:
            raise AIResponseError('%s вернул ответ не в формате JSON.' % title, None) from None
    if not isinstance(value, dict):
        raise AIResponseError('%s вернул JSON не в виде объекта.' % title, None)
    return value


def ask_ai(payload, model, key, provider='openai', retries=2, wait=time.sleep, timeout=90, max_wait=8.0):
    """Запрашивает у провайдера параметры оформления.

    При HTTP 429 (временный лимит) запрос повторяется не более retries раз
    с учётом Retry-After. HTTP 402 и квотные 429 не повторяются.
    Если провайдер недоступен, выбрасывается AIError — вызывающий код
    переходит к резервному провайдеру или локальному движку.
    """
    provider = normalize_provider(provider)
    info = PROVIDERS[provider]
    title = info['title']
    model = (model or '').strip()
    if not model:
        raise AIError('Модель %s не выбрана.' % title, 400)
    example = '{"titleSize": 32, "bodySize": 11, "accent": [85, 55, 0, 20], "photoFraction": 0.3, "description": "..."}'
    prompt = (
        'Ты арт-директор. Верни только json-объект с полями titleSize (18-60), '
        'bodySize (8-16), accent (массив 4 чисел CMYK 0-100), photoFraction (0.15-0.65), '
        'description (строка). Пример json: ' + example + '. '
        'Не меняй исходный текст. Предложи оформление по заданию: '
        + json.dumps(payload, ensure_ascii=False)
    )
    body = {
        'model': model,
        'messages': [
            {'role': 'system', 'content': 'Ты профессиональный арт-директор печатных изданий. Отвечай строго одним json-объектом без пояснений.'},
            {'role': 'user', 'content': prompt},
        ],
        'response_format': {'type': 'json_object'},
    }
    if provider == 'deepseek':
        # Для подбора параметров стиля рассуждения не нужны: отключаем thinking
        # (по умолчанию у DeepSeek он включён) и ограничиваем размер ответа.
        body['thinking'] = {'type': 'disabled'}
        body['max_tokens'] = 1200
    attempt = 0
    while True:
        try:
            result = _request(key, '/chat/completions', payload=body, timeout=timeout, provider=provider)
            break
        except AIRateLimitError as exc:
            if attempt >= retries:
                raise
            delay = exc.retry_after
            if delay is None:
                delay = float(2 ** attempt)
            delay = max(0.0, min(float(delay), float(max_wait)))
            attempt += 1
            wait(delay)
    parsed = _parse_json_object(_content_text(result, title), title)
    allowed = ('titleSize', 'bodySize', 'accent', 'photoFraction', 'description')
    return {k: parsed[k] for k in allowed if k in parsed}


def ask_brief(payload, model, key, provider='openai', retries=2, wait=time.sleep, timeout=120, max_wait=8.0):
    """Просит ИИ разобрать задание (план выпуска) и вернуть JSON-план вёрстки.

    Возвращает словарь ответа модели: поля стиля (titleSize, bodySize, accent,
    photoFraction, description), layout (pages / articles / notes) и др.
    При ошибке провайдера выбрасывается AIError — вызывающий код переходит
    к следующему провайдеру или к обычному распределению статей.
    """
    provider = normalize_provider(provider)
    info = PROVIDERS[provider]
    title = info['title']
    model = (model or '').strip()
    if not model:
        raise AIError('Модель %s не выбрана.' % title, 400)
    example = (
        '{"titleSize": 32, "bodySize": 11, "accent": [85, 55, 0, 20], "photoFraction": 0.3, '
        '"description": "...", "issue": {"number": 13, "date": "21 декабря 2026", "total": null}, '
        '"layout": {"pages": [{"page": 1, "rubric": "тема полосы", '
        '"materials": [{"theme": "...", "heading": "название материала", "chars": 1300, "author": "...", '
        '"photo": "пожелание к фото", "article": 1}]}], "articles": [{"article": 1, "page": 1, "order": 0, '
        '"rubric": "тема полосы", "heading": "название материала", "photo": "пожелание к фото"}], '
        '"notes": "..."}}'
    )
    prompt = (
        'Ты выпускающий редактор и арт-директор газеты. Разбери задание (план выпуска) и верни только '
        'json-объект без пояснений. В задании могут быть номер и дата выпуска, сроки, темы по полосам, '
        'ответственные, объёмы в знаках и пожелания к фото. В поле issue укажи данные для шапки газеты: '
        'number — номер выпуска (целое из «№ 13»), date — дата выпуска строкой «21 декабря 2026» (день '
        'выхода/развозки/подписания номера, если он указан в задании; иначе последний день смены из задания), '
        'total — сквозной номер в скобках (целое из «(366)»), только если он явно указан в задании, иначе null. '
        'Если номера или даты в задании нет — соответствующее поле null; не придумывай. Если у статьи проекта '
        'в поле page указан номер полосы (1..P), обязательно поставь её на эту полосу (page), даже если по '
        'теме она подходит к другой; при нескольких статьях на одной полосе распредели order по объёму и '
        'заданию. Сопоставь каждую '
        'статью проекта (article — номер статьи 1..N из поля articles) с полосой (page, 1..P) и порядком на '
        'полосе (order, 0 — главный материал полосы) по теме, заголовку, заданию статьи и объёму. Если тема '
        'из задания не сопоставилась со статьёй проекта — article: null; если статья не сопоставилась с '
        'заданием — page: 0. rubric — короткая рубрика/тема полосы из задания, heading — '
        'название/подзаголовок материала из задания, photo — пожелание к фото из задания. pages — полосы по '
        'порядку (page, rubric, materials: [{theme, heading, chars, author, photo, article}]). layout.articles '
        '— соответствие для каждой статьи проекта: {article, page, order, rubric, heading, photo}. notes — '
        'коротко (1–3 предложения), что учтено из задания. style: titleSize (18-60), bodySize (8-16), accent '
        '(4 числа CMYK 0-100), photoFraction (0.15-0.65), description. Пример json: ' + example + '. Данные '
        'для разбора: ' + json.dumps(payload, ensure_ascii=False)
    )
    body = {
        'model': model,
        'messages': [
            {'role': 'system', 'content': 'Ты профессиональный выпускающий редактор и арт-директор печатных изданий. Отвечай строго одним json-объектом без пояснений.'},
            {'role': 'user', 'content': prompt},
        ],
        'response_format': {'type': 'json_object'},
    }
    if provider == 'deepseek':
        body['thinking'] = {'type': 'disabled'}
        body['max_tokens'] = 2400
    attempt = 0
    while True:
        try:
            result = _request(key, '/chat/completions', payload=body, timeout=timeout, provider=provider)
            break
        except AIRateLimitError as exc:
            if attempt >= retries:
                raise
            delay = exc.retry_after
            if delay is None:
                delay = float(2 ** attempt)
            delay = max(0.0, min(float(delay), float(max_wait)))
            attempt += 1
            wait(delay)
    return _parse_json_object(_content_text(result, title), title)


def extract_image_from_response(result):
    """Ищет в ответе ИИ (chat completions с выводом изображения или images API) первое изображение:
    строка data:image/...;base64,... (в message.images, частях content, markdown) или поле b64_json.
    Возвращает data URL или None."""
    import re
    if not isinstance(result, (dict, list)):
        return None
    rx = re.compile(r'data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=\s]+')

    def from_str(s):
        if not isinstance(s, str):
            return None
        m = rx.search(s)
        if m:
            return m.group(0)
        if len(s) > 200 and re.fullmatch(r'[A-Za-z0-9+/=\s]+', s[:200] or 'x'):
            return 'data:image/png;base64,' + s
        return None

    # 1) штатные места ответа с изображением: choices[0].message.images / content / data
    try:
        choices = result.get('choices') if isinstance(result, dict) else None
        if isinstance(choices, list) and choices:
            msg = (choices[0] or {}).get('message') or {}
            imgs = msg.get('images')
            if isinstance(imgs, list):
                for it in imgs:
                    u = it.get('image_url', {}).get('url') if isinstance(it, dict) and isinstance(it.get('image_url'), dict) else (it if isinstance(it, str) else None)
                    g = from_str(u)
                    if g:
                        return g
            content = msg.get('content')
            if isinstance(content, list):
                for part in content:
                    if isinstance(part, dict):
                        u = part.get('image_url')
                        u = u.get('url') if isinstance(u, dict) else (u if isinstance(u, str) else None)
                        g = from_str(u) or from_str(part.get('b64_json')) or from_str(part.get('text'))
                        if g:
                            return g
                    else:
                        g = from_str(part)
                        if g:
                            return g
            g = from_str(content) if isinstance(content, str) else None
            if g:
                return g
        if isinstance(result, dict) and isinstance(result.get('data'), list):
            for it in result['data']:
                if isinstance(it, dict):
                    g = from_str(it.get('b64_json')) or from_str(it.get('url'))
                    if g:
                        return g
    except Exception:
        pass
    # 2) запасной рекурсивный поиск по всему ответу
    found = []

    def walk(x):
        if found:
            return
        if isinstance(x, str):
            g = from_str(x)
            if g:
                found.append(g)
        elif isinstance(x, dict):
            for k, v in x.items():
                if k == 'b64_json' and isinstance(v, str) and len(v) > 100:
                    found.append('data:image/png;base64,' + re.sub(r'\s+', '', v))
                    return
                walk(v)
        elif isinstance(x, list):
            for v in x:
                walk(v)
    walk(result)
    return found[0] if found else None


IMAGE_MODEL_PREFERENCE = (
    'gemini-2.5-flash-image', 'gemini-2.5-flash-image-preview', 'gemini-3-flash-image', 'gemini-3-pro-image',
    'gemini-2.5-pro-image', 'gpt-image-1-mini', 'gpt-image-1', 'gpt-4o-image', 'seedream', 'flux', 'qwen-image',
)


def _rank_image_models(ids):
    """Порядок моделей для ИИ-закрашивания текста: сначала быстрые Gemini image (flash), затем gpt-image, затем остальные."""
    def key(m):
        low = str(m).lower()
        for i, pref in enumerate(IMAGE_MODEL_PREFERENCE):
            if pref in low:
                return (0, i, low)
        if 'gemini' in low and 'image' in low:
            return (1, 0, low)
        return (2, 0, low)
    return sorted([str(m) for m in ids if m], key=key)


def list_image_models(key, provider='openai', timeout=25):
    """Модели провайдера, умеющие на выходе отдавать изображение (для «ИИ: закрашивание фоном» — удаления текста с образца).
    OpenRouter: /models?output_modalities=image (если фильтр не поддержан — /models и отбор по architecture.output_modalities);
    OpenAI: модели редактирования изображений (gpt-image-1 и т. п. — используются через /images/edits)."""
    provider = normalize_provider(provider)
    if provider == 'deepseek':
        return []
    if provider == 'openai':
        return ['gpt-image-1', 'gpt-image-1-mini']
    items = None
    for path in ('/models?output_modalities=image', '/models'):
        try:
            data = _request(key, path, timeout=timeout, provider='openrouter')
        except AIError:
            if path.startswith('/models?'):
                continue
            raise
        arr = data.get('data') if isinstance(data, dict) else None
        if not isinstance(arr, list) or not arr:
            continue
        sel = []
        for m in arr:
            if not isinstance(m, dict):
                continue
            mid = str(m.get('id') or '').strip()
            if not mid or mid.endswith(':batch'):
                continue
            arch = m.get('architecture') if isinstance(m.get('architecture'), dict) else {}
            outs = arch.get('output_modalities')
            if isinstance(outs, list) and outs:
                if 'image' not in outs:
                    continue
            elif not any(t in mid.lower() for t in ('image', 'flux', 'seedream', 'dall-e', 'imagen', 'diffusion')):
                continue
            sel.append(mid)
        if sel:
            items = sel
            break
    if not items:
        raise AIResponseError('OpenRouter не вернул модели с выводом изображений.', None)
    return _rank_image_models(items)


def _request_multipart(key, path, fields=None, files=None, timeout=90, provider='openai'):
    """POST multipart/form-data (поля + файлы) — для OpenAI Images API (/images/edits)."""
    import uuid
    provider = normalize_provider(provider)
    info = PROVIDERS[provider]
    key = (key or '').strip()
    if not key:
        raise AIAuthError('API-ключ %s не сохранён.' % info['title'], 401)
    boundary = '----InDesignAIStudio' + uuid.uuid4().hex
    parts = []
    for k, v in (fields or {}).items():
        parts.append(('--' + boundary + '\r\nContent-Disposition: form-data; name="%s"\r\n\r\n' % k).encode('utf-8') + str(v).encode('utf-8') + b'\r\n')
    for k, (fname, ctype, data) in (files or {}).items():
        head = ('--' + boundary + '\r\nContent-Disposition: form-data; name="%s"; filename="%s"\r\nContent-Type: %s\r\n\r\n' % (k, fname, ctype)).encode('utf-8')
        parts.append(head + bytes(data) + b'\r\n')
    parts.append(('--' + boundary + '--\r\n').encode('utf-8'))
    body = b''.join(parts)
    headers = {'Authorization': 'Bearer ' + key, 'Accept': 'application/json', 'User-Agent': 'InDesignAIStudio/0.52.0',
               'Content-Type': 'multipart/form-data; boundary=' + boundary}
    headers.update(info.get('headers') or {})
    req = urllib.request.Request(info['base_url'] + path, data=body, headers=headers, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read()
    except urllib.error.HTTPError as exc:
        raise _http_error(exc, provider) from None
    except (urllib.error.URLError, TimeoutError, socket.timeout, OSError) as exc:
        reason = getattr(exc, 'reason', exc)
        raise AINetworkError('Нет связи с API %s: %s' % (info['title'], reason), None) from None
    try:
        return json.loads(raw.decode('utf-8'))
    except (UnicodeDecodeError, ValueError):
        raise AIResponseError('%s вернул некорректный JSON.' % info['title'], None) from None


REMOVE_TEXT_PROMPT = (
    'На изображении — полоса газеты (или журнала) с текстом: заголовки, подзаголовки, подписи и абзацы, в том числе '
    'поверх фотографий. Удали ВЕСЬ текст и текстовые плашки с изображения: закрась каждую букву и каждую строку '
    'окружающим фоновым изображением (продолжи фон, небо, листву, одежду, фотографию так, чтобы следов текста не '
    'осталось). Не меняй размер, композицию и содержимое фотографий; новый текст не добавляй. Верни только '
    'отредактированное изображение без текста.'
)


def remove_text_ai(image_path, model, key, provider='openai', retries=2, wait=time.sleep, timeout=240, max_wait=8.0):
    """ИИ-редактирование изображения: удаляет с картинки образца (газетной полосы) весь текст, закрашивая места букв
    фоновым изображением. Для чат-моделей с выводом изображений (OpenRouter, Gemini image и т. п.) — /chat/completions
    с modalities ['image','text'] и картинкой (JPEG data URL, до 1600 px); для OpenAI-моделей редактирования (gpt-image-1)
    — /images/edits (multipart). Возвращает (bytes изображения, mime). DeepSeek изображения не принимает — AIError."""
    import base64
    import re
    provider = normalize_provider(provider)
    info = PROVIDERS[provider]
    title = info['title']
    if provider == 'deepseek':
        raise AIError('Провайдер DeepSeek не поддерживает работу с изображениями — используется другой провайдер или фото без очистки.', 400)
    model = (model or '').strip()
    if not model:
        raise AIError('Модель %s не выбрана.' % title, 400)
    prompt = REMOVE_TEXT_PROMPT
    attempt = 0
    low_model = model.lower()
    if provider == 'openai' and ('gpt-image' in low_model or low_model.startswith('dall-e')):
        # OpenAI Images API: /images/edits (multipart: image + prompt) → data[0].b64_json
        import io
        import pathlib as _pl
        from PIL import Image as _Img, ImageOps as _IO
        p = _pl.Path(str(image_path))
        if not p.is_file():
            raise AIError('Файл изображения не найден: %s' % (str(p) or '—'), 400)
        try:
            with _Img.open(p) as im0:
                im0 = _IO.exif_transpose(im0)
                if im0.mode in ('RGBA', 'LA', 'PA', 'P'):
                    im0 = im0.convert('RGB')
                else:
                    im0 = im0.convert('RGB')
                im0.thumbnail((1536, 1536), _Img.Resampling.LANCZOS)
                buf = io.BytesIO(); im0.save(buf, 'PNG'); png = buf.getvalue()
        except Exception as exc:
            raise AIError('Не удалось подготовить изображение %s: %s' % (p.name, exc), 400)
        while True:
            try:
                result = _request_multipart(key, '/images/edits', fields={'model': model, 'prompt': prompt, 'size': 'auto', 'n': '1'},
                                            files={'image': ('sample.png', 'image/png', png)}, timeout=timeout, provider='openai')
                break
            except AIRateLimitError as exc:
                if attempt >= retries:
                    raise
                delay = exc.retry_after if exc.retry_after is not None else float(2 ** attempt)
                delay = max(0.0, min(float(delay), float(max_wait)))
                attempt += 1
                wait(delay)
    else:
        data_url = image_to_data_url(image_path, max_side=1600)
        body = {
            'model': model,
            'modalities': ['image', 'text'],
            'messages': [
                {'role': 'user', 'content': [{'type': 'text', 'text': prompt}, {'type': 'image_url', 'image_url': {'url': data_url}}]},
            ],
        }
        while True:
            try:
                result = _request(key, '/chat/completions', payload=body, timeout=timeout, provider=provider)
                break
            except AIRateLimitError as exc:
                if attempt >= retries:
                    raise
                delay = exc.retry_after
                if delay is None:
                    delay = float(2 ** attempt)
                delay = max(0.0, min(float(delay), float(max_wait)))
                attempt += 1
                wait(delay)
    img = extract_image_from_response(result)
    if not img:
        raise AIError('Модель %s не вернула изображение (возможно, модель не умеет редактировать картинки).' % title, 502)
    m = re.match(r'data:(image/[a-zA-Z0-9.+-]+);base64,(.*)$', img, re.S)
    mime = m.group(1) if m else 'image/png'
    b64 = m.group(2) if m else img
    try:
        data = base64.b64decode(re.sub(r'\s+', '', b64), validate=False)
    except Exception as exc:
        raise AIError('Не удалось декодировать изображение от %s: %s' % (title, exc), 502)
    if len(data) < 500:
        raise AIError('Модель %s вернула пустое изображение.' % title, 502)
    return data, mime


def image_to_data_url(image_path, max_side=1600):
    """Готовит картинку для ИИ-зрения: EXIF-поворот, RGB, уменьшение до max_side, JPEG → data:image/jpeg;base64,..."""
    import base64
    import io
    import pathlib
    try:
        from PIL import Image, ImageOps
    except Exception as exc:
        raise AIError('Для анализа изображения нужна библиотека Pillow: %s' % exc, 400)
    p = pathlib.Path(str(image_path))
    if not p.is_file():
        raise AIError('Файл изображения не найден: %s' % (str(p) or '—'), 400)
    try:
        with Image.open(p) as im:
            im = ImageOps.exif_transpose(im)
            if im.mode in ('RGBA', 'LA', 'PA') or (im.mode == 'P' and 'transparency' in im.info):
                rgba = im.convert('RGBA'); bg = Image.new('RGB', rgba.size, (255, 255, 255)); bg.paste(rgba, mask=rgba.split()[-1]); im = bg
            else:
                im = im.convert('RGB')
            im.thumbnail((int(max_side), int(max_side)), Image.Resampling.LANCZOS)
            buf = io.BytesIO(); im.save(buf, 'JPEG', quality=88); data = buf.getvalue()
    except Exception as exc:
        raise AIError('Не удалось подготовить изображение %s: %s' % (p.name, exc), 400)
    return 'data:image/jpeg;base64,' + base64.b64encode(data).decode('ascii')


def ask_vision_layout(image_path, model, key, provider='openai', retries=2, wait=time.sleep, timeout=180, max_wait=8.0):
    """ИИ-зрение: разбирает картинку-образец полосы газеты и возвращает JSON с нормированными (0..1) областями:
    titles — заголовки, texts — колонки/блоки набора, photos — фотографии/картинки, title_color — CMYK заголовков (или null).
    DeepSeek изображения не принимает — для него выбрасывается AIError (вызывающий код пробует другой провайдер/эвристику)."""
    provider = normalize_provider(provider)
    info = PROVIDERS[provider]
    title = info['title']
    if provider == 'deepseek':
        raise AIError('Провайдер DeepSeek не поддерживает анализ изображений — используется локальный разбор картинки или другой провайдер.', 400)
    model = (model or '').strip()
    if not model:
        raise AIError('Модель %s не выбрана.' % title, 400)
    data_url = image_to_data_url(image_path)
    example = ('{"headline":{"x":0.05,"y":0.03,"w":0.55,"h":0.08},'
               '"deck":{"x":0.05,"y":0.12,"w":0.45,"h":0.03},'
               '"headings":[{"text":"УРОЖАЙ ГОДА","sub":"14 млн т зерна и 13 млн т сахарной свеклы","x":0.03,"y":0.3,"w":0.15,"h":0.025},'
               '{"text":"ДИАЛОГ ГОДА","sub":"Рекордные пять часов «Прямой линии»","x":0.52,"y":0.3,"w":0.15,"h":0.025}],'
               '"texts":[{"x":0.05,"y":0.16,"w":0.28,"h":0.2},{"x":0.36,"y":0.16,"w":0.28,"h":0.2}],'
               '"photos":[{"x":0.05,"y":0.4,"w":0.4,"h":0.25}],'
               '"title_color":[0,94,87,23],"title_first_color":null,"heading_color":[0,90,86,14],"subhead_color":[87,66,0,44],'
               '"deck_bg":[0,98,91,22],"deck_color":[0,0,0,0]}')
    prompt = (
        'Ты арт-директор газеты. На изображении — образец полосы газеты (свёрстанный макет). Разбери его вёрстку и верни '
        'только json-объект без пояснений. Координаты нормированные от 0 до 1: x, y — левый верхний угол, w, h — ширина и '
        'высота прямоугольника в долях ширины и высоты изображения. Поля: headline — главный (самый крупный) заголовок '
        'статьи, один прямоугольник или null; deck — подзаголовок/лид под главным заголовком (например, строка на цветной '
        'плашке), прямоугольник или null; headings — заголовки/рубрики НАД КАЖДЫМ БЛОКОМ (например, «УРОЖАЙ ГОДА», '
        '«ДИАЛОГ ГОДА»): для каждой рубрики укажи текст как на изображении (поле text, коротко, заголовком), подзаголовок '
        'блока под ней как на изображении (поле sub — строка под рубрикой, например «14 млн т зерна и 13 млн т сахарной '
        'свеклы»; пустая строка, если её нет) и прямоугольник самой рубрики {x,y,w,h}; texts — области наборного текста: '
        'каждая колонка или блок текста отдельным прямоугольником в порядке чтения (слева направо, сверху вниз), без '
        'заголовков и фотографий; photos — фотографии, коллажи и картинки (без фоновых цветных подложек, плашек и логотипов); '
        'цвета в CMYK (4 числа 0–100) или null: title_color — цвет главного заголовка, title_first_color — цвет первой '
        '(выделенной) части двухцветного заголовка, heading_color — цвет рубрик над блоками, subhead_color — цвет '
        'подзаголовков блоков под рубриками (часто синий), deck_bg — цвет фона плашки под главным заголовком, deck_color — '
        'цвет текста на этой плашке. Не включай в texts и photos фоновые цветные подложки целиком; не пропускай рубрики над '
        'блоками и их подзаголовки. Пример json: ' + example + '. Верни все области, которые видишь на изображении.'
    )
    body = {
        'model': model,
        'messages': [
            {'role': 'system', 'content': 'Ты профессиональный арт-директор печатных изданий. Отвечай строго одним json-объектом без пояснений.'},
            {'role': 'user', 'content': [{'type': 'text', 'text': prompt}, {'type': 'image_url', 'image_url': {'url': data_url}}]},
        ],
        'response_format': {'type': 'json_object'},
    }
    attempt = 0
    while True:
        try:
            result = _request(key, '/chat/completions', payload=body, timeout=timeout, provider=provider)
            break
        except AIRateLimitError as exc:
            if attempt >= retries:
                raise
            delay = exc.retry_after
            if delay is None:
                delay = float(2 ** attempt)
            delay = max(0.0, min(float(delay), float(max_wait)))
            attempt += 1
            wait(delay)
    return _parse_json_object(_content_text(result, title), title)
