import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pathlib, json, os, math, datetime, traceback, subprocess, queue, ctypes, uuid, re, tempfile, shutil, hashlib
from ctypes import wintypes
import win32com.client
from article import parse_article, split_rows
from docx_import import read_articles as read_article_files, read_plain_text as read_word_text, DocxError
import samples as sample_lib
from brief_examples import BRIEF_EXAMPLES
import ai as ai_api

ROOT=pathlib.Path(__file__).resolve().parent
DATA=pathlib.Path(os.environ['LOCALAPPDATA'])/'InDesignAIStudio'; DATA.mkdir(exist_ok=True)
KEY=DATA/'api.dpapi'
KEY_FILES={'openai':KEY,'deepseek':DATA/'api_deepseek.dpapi','openrouter':DATA/'api_openrouter.dpapi'}
SETTINGS=DATA/'settings.json'
MODELS_CACHE=DATA/'models.json'
VERSION='0.52.0'
PROJECT_FILENAME='studio_project.json'
ISSUE_MANIFEST='studio_issue.json'
# Старый (0.21–0.22) глобальный встроенный образец: больше не регистрируется в общей базе — шаблон теперь хранится в папке templates каждого проекта.
NEWSPAPER_TEMPLATE_ID='gazetatpl1'
NEWSPAPER_TEMPLATE_KEY='newspaper_template'
NEWSPAPER_TEMPLATE_DIR=ROOT/'templates'
NEWSPAPER_TEMPLATE_FILES=('newspaper_template.idml','newspaper_template.indd')
PROJECT_TEMPLATES_DIRNAME='templates'
AUTOSAVE_MS=5000
PROVIDER_LABELS={p:ai_api.PROVIDERS[p]['title'] for p in ai_api.PROVIDER_ORDER}
# Что делать с текстом образца, попавшим на вырезанные фото (выпадающий список в блоке «Образцы»):
#   ai    — ИИ-редактирование картинки образца: буквы закрашиваются фоновым изображением (ai.remove_text_ai);
#   local — локальное закрашивание текстовых областей (эвристика, размытие фона) — только по явному выбору;
#   none  — не удалять текст с фото (фото из образца как есть).
PHOTO_TEXT_MODES=[('ai','ИИ: закрашивание фоном'),('local','Локальное закрашивание (эвристика, размытие)'),('none','Не удалять текст с фото')]
PHOTO_TEXT_LABELS={k:t for k,t in PHOTO_TEXT_MODES}
# Русские названия месяцев (родительный падеж) — для номера и даты выпуска в шапке газеты.
RU_MONTHS=['','января','февраля','марта','апреля','мая','июня','июля','августа','сентября','октября','ноября','декабря']
RU_MONTHS_NUM={m:i for i,m in enumerate(RU_MONTHS) if m}
IMAGE_EXTS={'.jpg','.jpeg','.jfif','.png','.tif','.tiff','.bmp','.webp','.psd','.pdf'}
DOC_EXTS={'.docx','.doc','.icml','.txt','.md','.markdown'}
WORD_FILETYPES=[('Документы Word','*.docx *.doc'),('Word 2007 и новее (.docx)','*.docx'),('Word 97–2003 (.doc)','*.doc'),('Все файлы','*.*')]
WM_DROPFILES=0x0233
GWLP_WNDPROC=-4
PREVIEW_SIZE=(310,172)
# Современная светлая тема интерфейса.
BG='#eef2f7'; CARD='#ffffff'; TEXT='#16202e'; MUTED='#66758a'
ACCENT='#2563eb'; ACCENT_DARK='#1d4ed8'; ACCENT_SOFT='#e8f0fe'; BORDER='#d6deea'
HEADER_BG='#0f1b2d'; HEADER_SUB='#9fb3cc'; PREVIEW_BG='#0f172a'; PREVIEW_FG='#cbd5e1'; FIELD_BG='#ffffff'
FONT=('Segoe UI',10); FONT_SMALL=('Segoe UI',9); FONT_BOLD=('Segoe UI',10,'bold')
LOCAL_STYLES=[
 {'titleSize':36,'bodySize':10.5,'accent':[85,55,0,20],'photoFraction':.32},
 {'titleSize':46,'bodySize':11,'accent':[0,70,60,25],'photoFraction':.42},
 {'titleSize':30,'bodySize':10.5,'accent':[70,0,60,35],'photoFraction':.26},
 {'titleSize':52,'bodySize':11.5,'accent':[40,70,0,20],'photoFraction':.36},
 {'titleSize':34,'bodySize':10,'accent':[80,20,35,10],'photoFraction':.24},
 {'titleSize':40,'bodySize':11,'accent':[20,35,85,10],'photoFraction':.30},
]


def read_json(path, default):
    try:
        value=json.loads(path.read_text(encoding='utf-8'))
        return value
    except Exception:
        return default


def write_json(path, value):
    try:
        path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    except Exception:
        pass


def plural_ru(n, one, few, many):
    n=abs(int(n)); n10=n%10; n100=n%100
    if n10==1 and n100!=11: return one
    if 2<=n10<=4 and not (12<=n100<=14): return few
    return many


def local_style(index):
    base=LOCAL_STYLES[index%len(LOCAL_STYLES)]
    return {'titleSize':base['titleSize'],'bodySize':base['bodySize'],'accent':list(base['accent']),'photoFraction':base['photoFraction']}


def _bounded(value, lo, hi, name):
    try:
        number=float(value)
    except (TypeError, ValueError):
        raise ValueError('Некорректный параметр стиля: '+name)
    if not math.isfinite(number):
        raise ValueError('Некорректный параметр стиля: '+name)
    return max(lo,min(hi,number))


def normalize_style(style):
    result=dict(style)
    for k,lo,hi in [('titleSize',18,60),('bodySize',8,16),('photoFraction',.15,.65)]:
        result[k]=_bounded(result.get(k),lo,hi,k)
    accent=result.get('accent')
    if not isinstance(accent,(list,tuple)) or len(accent)!=4:
        raise ValueError('Некорректный CMYK: нужно 4 числа')
    result['accent']=[_bounded(x,0,100,'accent') for x in accent]
    result.pop('description',None)
    return result


def run_js(data):
    log = pathlib.Path(data.get('folder', DATA)) / 'engine.log'
    with log.open('a', encoding='utf-8') as f:
        f.write(str(datetime.datetime.now()) + ' COM start; variant=' + str(data.get('index',0)+1) + '\n')
    data = dict(data, tracePath=log.as_posix())
    app=win32com.client.Dispatch('InDesign.Application')
    _mode=data.get('mode')
    engine_name='template_fill.jsx' if _mode=='template' else ('image_sample.jsx' if _mode=='imageSample' else ('layout.jsx' if (data.get('article') or data.get('articles')) else 'legacy.jsx'))
    engine=(ROOT/engine_name).read_text(encoding='utf-8')
    # The engine runs inside an IIFE and returns the report string via main().
    # The final expression after try/finally is what DoScript returns to Python.
    source=('var cfg='+json.dumps(data,ensure_ascii=True)+';\nvar __studioResult;\n'
            +(ROOT/'safe_prefix.jsx').read_text(encoding='utf-8')+'\n'
            +'__studioResult=(function(){\n'+engine+'\n})();\n'
            +'} finally { app.scriptPreferences.userInteractionLevel=oldInteraction; }\n__studioResult;')
    try:
        return app.DoScript(source,1246973031)
    except Exception:
        with log.open('a', encoding='utf-8') as f: f.write(traceback.format_exc()+'\n')
        raise


def run_import_js(data):
    """Запускает import_edits.jsx (чтение статей из готового INDD) через COM."""
    app=win32com.client.Dispatch('InDesign.Application')
    engine=(ROOT/'import_edits.jsx').read_text(encoding='utf-8')
    source=('var cfg='+json.dumps(data,ensure_ascii=True)+';\nvar __studioResult;\n'
            +(ROOT/'safe_prefix.jsx').read_text(encoding='utf-8')+'\n'
            +'__studioResult=(function(){\n'+engine+'\n})();\n'
            +'} finally { app.scriptPreferences.userInteractionLevel=oldInteraction; }\n__studioResult;')
    return app.DoScript(source,1246973031)


def parse_import_payload(raw):
    """Разбирает ответ import_edits.jsx: {номер статьи (1..): {title, subtitle, has_main, paras, quotes}}."""
    raw=str(raw or '')
    result={}
    for rec in raw.split('\x1e'):
        if not rec: continue
        parts=rec.split('\x1f')
        if len(parts)<2 or parts[0]!='A': continue
        try: n=int(parts[1])
        except Exception: continue
        item={'index':n,'title':None,'subtitle':'','has_main':False,'paras':[],'quotes':[]}
        i=2; ok=True
        try:
            while i<len(parts):
                tag=parts[i]; i+=1
                if tag=='T': item['title']=parts[i]; i+=1
                elif tag=='D': item['subtitle']=parts[i]; i+=1
                elif tag=='M': item['has_main']=True
                elif tag=='P':
                    cnt=int(parts[i]); i+=1
                    for _ in range(cnt):
                        kind=parts[i]; text=parts[i+1]; i+=2
                        item['paras'].append((kind,text))
                elif tag=='Q':
                    cnt=int(parts[i]); i+=1
                    for _ in range(cnt): item['quotes'].append(parts[i]); i+=1
                else:
                    ok=False; break
        except Exception:
            ok=False
        if ok: result[n]=item
    return result

class Studio:
    def _setup_theme(self):
        self.w.option_add('*TCombobox*Listbox.background',FIELD_BG)
        self.w.option_add('*TCombobox*Listbox.foreground',TEXT)
        self.w.option_add('*TCombobox*Listbox.selectBackground',ACCENT)
        self.w.option_add('*TCombobox*Listbox.selectForeground','#ffffff')
        self.w.option_add('*TCombobox*Listbox.font',FONT)
        style=ttk.Style(self.w)
        try: style.theme_use('clam')
        except tk.TclError: pass
        style.configure('.',background=BG,foreground=TEXT,font=FONT)
        style.configure('TFrame',background=BG)
        style.configure('Card.TFrame',background=CARD)
        style.configure('TLabel',background=BG,foreground=TEXT)
        style.configure('Card.TLabel',background=CARD,foreground=TEXT)
        style.configure('CardTitle.TLabel',background=CARD,foreground=ACCENT_DARK,font=FONT_BOLD)
        style.configure('CardMuted.TLabel',background=CARD,foreground=MUTED,font=FONT_SMALL)
        style.configure('ToolbarMuted.TLabel',background=BG,foreground=MUTED,font=FONT_SMALL)
        style.configure('TButton',background='#eef3f9',foreground=TEXT,bordercolor=BORDER,lightcolor='#eef3f9',darkcolor='#eef3f9',padding=(10,6),relief='flat',font=FONT_SMALL)
        style.map('TButton',background=[('disabled','#f3f6fa'),('pressed','#d7e2f2'),('active','#e1eaf6')],foreground=[('disabled','#9aa8ba')],bordercolor=[('focus',ACCENT),('active','#b8c8de')])
        style.configure('Small.TButton',padding=(7,4),font=FONT_SMALL)
        style.configure('Accent.TButton',background=ACCENT_SOFT,foreground=ACCENT_DARK,bordercolor='#c5d8fb',lightcolor=ACCENT_SOFT,darkcolor=ACCENT_SOFT,padding=(10,6),relief='flat',font=('Segoe UI',9,'bold'))
        style.map('Accent.TButton',background=[('pressed','#cfdffc'),('active','#d9e6fd')],foreground=[('disabled','#8aa4d6')],bordercolor=[('active','#9dbcf5')])
        style.configure('Primary.TButton',background=ACCENT,foreground='#ffffff',bordercolor=ACCENT,lightcolor=ACCENT,darkcolor=ACCENT,padding=(16,8),relief='flat',font=('Segoe UI',10,'bold'))
        style.map('Primary.TButton',background=[('pressed',ACCENT_DARK),('active','#1e55d8'),('disabled','#a8c0f3')],foreground=[('disabled','#f0f4ff')],bordercolor=[('active',ACCENT_DARK)])
        style.configure('Card.TCheckbutton',background=CARD,foreground=TEXT,font=FONT)
        style.map('Card.TCheckbutton',background=[('active',CARD)],indicatorcolor=[('selected',ACCENT),('!selected','#ffffff')])
        style.configure('Card.TRadiobutton',background=CARD,foreground=TEXT,font=FONT)
        style.map('Card.TRadiobutton',background=[('active',CARD)],indicatorcolor=[('selected',ACCENT),('!selected','#ffffff')])
        style.configure('TCheckbutton',background=BG,foreground=TEXT,font=FONT)
        style.configure('TEntry',fieldbackground=FIELD_BG,foreground=TEXT,bordercolor=BORDER,lightcolor=BORDER,darkcolor=BORDER,padding=(8,5),insertcolor=TEXT)
        style.map('TEntry',bordercolor=[('focus',ACCENT)],lightcolor=[('focus',ACCENT)],darkcolor=[('focus',ACCENT)])
        style.configure('TCombobox',fieldbackground=FIELD_BG,background=FIELD_BG,foreground=TEXT,arrowcolor=MUTED,bordercolor=BORDER,lightcolor=BORDER,darkcolor=BORDER,padding=(8,4))
        style.map('TCombobox',fieldbackground=[('readonly',FIELD_BG),('disabled','#f1f5f9')],foreground=[('readonly',TEXT)],selectbackground=[('readonly',FIELD_BG)],selectforeground=[('readonly',TEXT)],bordercolor=[('focus',ACCENT),('active','#9fb8e8')],arrowcolor=[('active',ACCENT)])
        style.configure('TNotebook',background=CARD,borderwidth=0,tabmargins=(0,2,0,0))
        style.configure('TNotebook.Tab',background='#e8edf5',foreground=MUTED,padding=(14,7),font=('Segoe UI',9,'bold'),borderwidth=0)
        style.map('TNotebook.Tab',background=[('selected',CARD),('active','#f1f5fb')],foreground=[('selected',ACCENT_DARK),('active',TEXT)])
        style.configure('TScrollbar',background='#c5d1e2',troughcolor=CARD,bordercolor=CARD,lightcolor='#c5d1e2',darkcolor='#c5d1e2',arrowcolor=MUTED,gripcount=0,arrowsize=12)
        style.map('TScrollbar',background=[('active','#a7b8d1')])
        style.configure('TSeparator',background=BORDER)
        try: style.configure('Studio.Horizontal.TProgressbar',troughcolor='#e3eaf4',background=ACCENT,lightcolor=ACCENT,darkcolor=ACCENT,bordercolor='#c5d1e2',troughrelief='flat',thickness=10)
        except Exception: pass

    def __init__(self):
        self.w=tk.Tk(); self.w.title('InDesign AI Studio '+VERSION+' — Intelligent Layout Engine'); self.w.geometry('1220x800'); self.w.minsize(960,660)
        self._setup_theme(); self.w.configure(background=BG)
        self.photos=[]; self.photo_links=[]; self.photo_extra_links=[]; self.photo_main=[]; self.photo_authors=[]; self.photo_view=[]; self._loading_author=False; self.template=''; self.vars={}; self.texts={}; self.status=tk.StringVar(value='Готово'); self.ai=tk.BooleanVar(value=False)
        self.settings=self._load_settings(read_json(SETTINGS,{})); self.model_cache=self._load_model_cache(read_json(MODELS_CACHE,{}))
        provider=self.settings['provider']; model=self.settings['models'][provider]
        self.vars['provider']=tk.StringVar(value=PROVIDER_LABELS[provider]); self.vars['model']=tk.StringVar(value=model)
        self.vars['title']=tk.StringVar(value=''); self.vars['article_page']=tk.StringVar(value='Авто'); self.api_info=tk.StringVar(value='')
        self.project_info=tk.StringVar(value='Проект не выбран')
        self.last_issue_dir=str(self.settings.get('last_issue') or '')
        self.project_dir=None; self.project_saved_at=''; self._last_snapshot=None; self._loading_project=False
        self._alive=True; self._poll_id=None; self._autosave_id=None; self._sash_id=None; self._busy_depth=0
        self.result_win=None; self.result_previews=[]; self.result_photos=[]; self.result_folder=None; self.preview_zoom=1.0; self._result_resize_id=None; self._last_canvas_w=0; self._rendering_results=False
        self.articles=[self._new_article()]; self.article_pos=0; self._loading_article=False
        self.samples=[]; self.use_samples=tk.BooleanVar(value=True); self.use_template=tk.BooleanVar(value=True)
        self.library_path=DATA/'sample_library.json'; self.sample_library=self._load_library(); self._loading_library=False; self._sample_detail_source='project'
        self.sample_count=tk.StringVar(value='0'); self.library_count=tk.StringVar(value='0'); self.sample_detail=tk.StringVar(value='Выберите образец в базе или в списке проекта.')
        self.brief_library_path=DATA/'brief_library.json'; self._brief_library_existed=self.brief_library_path.exists(); self.brief_library=self._load_brief_library()
        if not self._brief_library_existed: self._save_brief_library()
        self._loading_brief_library=False; self.brief_pick_vars={}; self.brief_pick_boxes={}; self.brief_count=tk.StringVar(value='0')
        # --- шапка приложения ---
        header=tk.Frame(self.w,bg=HEADER_BG,height=60); header.pack(side='top',fill='x'); header.pack_propagate(False)
        left_head=tk.Frame(header,bg=HEADER_BG); left_head.pack(side='left',padx=18,pady=10)
        tk.Label(left_head,text='InDesign AI Studio',bg=HEADER_BG,fg='#ffffff',font=('Segoe UI Semibold',16)).pack(side='left')
        tk.Label(left_head,text=' '+VERSION+' ',bg=ACCENT,fg='#ffffff',font=('Segoe UI',9,'bold'),padx=6,pady=2).pack(side='left',padx=(10,0))
        tk.Label(header,text='Word → статьи → ИИ-арт-директор → InDesign',bg=HEADER_BG,fg=HEADER_SUB,font=FONT_SMALL).pack(side='right',padx=18)
        # --- панель действий ---
        toolbar=ttk.Frame(self.w,padding=(14,8,14,2)); toolbar.pack(side='top',fill='x')
        # «Шаблон INDD…» и «Сброс шаблона» — в блоке «Шаблон проекта (папка templates)» на вкладке «Образцы»
        for label,cmd,st in [('Фото',self.pick,'Accent.TButton'),('Проверить COM',self.check,'TButton'),('Новый проект',self.new_project,'TButton'),('Открыть проект',self.open_project_dialog,'Accent.TButton'),('Сохранить',self.save_project_click,'TButton')]:
            ttk.Button(toolbar,text=label,command=cmd,style=st).pack(side='left',padx=(0,6))
        # --- карточка ИИ: всегда на виду ---
        ai_card=tk.Frame(self.w,bg=BORDER); ai_card.pack(side='top',fill='x',padx=12,pady=(4,6))
        ai_bar=ttk.Frame(ai_card,style='Card.TFrame',padding=(14,8,14,10)); ai_bar.pack(fill='x',padx=1,pady=1)
        ttk.Label(ai_bar,text='Искусственный интеллект',style='CardTitle.TLabel').pack(anchor='w')
        ai_row=ttk.Frame(ai_bar,style='Card.TFrame'); ai_row.pack(fill='x',pady=(4,0))
        ttk.Checkbutton(ai_row,text='Использовать ИИ',variable=self.ai,style='Card.TCheckbutton').pack(side='left')
        ttk.Label(ai_row,text='Провайдер',style='Card.TLabel').pack(side='left',padx=(14,4))
        self.provider_box=ttk.Combobox(ai_row,textvariable=self.vars['provider'],values=[PROVIDER_LABELS[p] for p in ai_api.PROVIDER_ORDER],state='readonly',width=12)
        self.provider_box.pack(side='left'); self.provider_box.bind('<<ComboboxSelected>>',self.provider_changed)
        ttk.Label(ai_row,text='Модель',style='Card.TLabel').pack(side='left',padx=(10,4))
        model_values=self.models_for(provider)
        if model not in model_values: model_values=[model]+model_values
        self.model_box=ttk.Combobox(ai_row,textvariable=self.vars['model'],values=model_values,state='readonly',width=32)
        self.model_box.pack(side='left'); self.model_box.bind('<<ComboboxSelected>>',self.model_changed)
        ttk.Button(ai_row,text='Выбрать модель…',command=self.choose_model,style='Small.TButton').pack(side='left',padx=(8,2))
        ttk.Button(ai_row,text='API-ключ',command=self.key,style='Small.TButton').pack(side='left',padx=2)
        ttk.Button(ai_row,text='Проверить API',command=self.check_api,style='Small.TButton').pack(side='left',padx=2)
        ttk.Label(ai_bar,textvariable=self.api_info,style='CardMuted.TLabel',anchor='w').pack(fill='x',pady=(4,0))
        # --- нижняя панель действий ---
        bottom_wrap=tk.Frame(self.w,bg=BORDER); bottom_wrap.pack(side='bottom',fill='x',padx=12,pady=(4,10))
        bottom=ttk.Frame(bottom_wrap,style='Card.TFrame',padding=(12,8)); bottom.pack(fill='x',padx=1,pady=1)
        self.bottom=bottom
        self.create_btn=ttk.Button(bottom,text='Создать варианты и экспортировать',command=self.create,style='Primary.TButton'); self.create_btn.pack(side='left')
        self.preflight_btn=ttk.Button(bottom,text='Проверить документ',command=self.preflight,style='TButton'); self.preflight_btn.pack(side='left',padx=(8,0))
        self.rebuild_btn=ttk.Button(bottom,text='Пересобрать…',command=self.rebuild_dialog,style='TButton'); self.rebuild_btn.pack(side='left',padx=(8,0))
        self.open_preview_btn=ttk.Button(bottom,text='Открыть превью',command=self.open_last_preview,style='TButton'); self.open_preview_btn.pack(side='left',padx=(8,0))
        self.open_report_btn=ttk.Button(bottom,text='Открыть отчёт',command=lambda:self._open_report(None),style='TButton'); self.open_report_btn.pack(side='left',padx=(8,0))
        # Строка статуса (текстовые сообщения о ходе работы) в области фиксированной ширины,
        # чтобы прогресс-бар справа от неё не «прыгал» при смене сообщений.
        self.status_box=ttk.Frame(bottom,style='Card.TFrame',width=380,height=36); self.status_box.pack(side='left',padx=(14,0)); self.status_box.pack_propagate(False)
        self.status_label=ttk.Label(self.status_box,textvariable=self.status,style='CardMuted.TLabel',anchor='w',justify='left',wraplength=372); self.status_label.pack(fill='both',expand=True)
        # Прогресс процесса — правее строки статуса (показывается только пока идёт процесс).
        self.progress_var=tk.IntVar(value=0); self.progress_info=tk.StringVar(value='')
        self.progress_frame=ttk.Frame(bottom,style='Card.TFrame')
        self.progress_bar=ttk.Progressbar(self.progress_frame,variable=self.progress_var,maximum=100,mode='determinate',length=160,style='Studio.Horizontal.TProgressbar'); self.progress_bar.pack(side='left')
        self.progress_label=ttk.Label(self.progress_frame,textvariable=self.progress_info,style='CardMuted.TLabel',width=5,anchor='w'); self.progress_label.pack(side='left',padx=(8,0))
        bottom.bind('<Configure>',self._on_bottom_configure)
        try: self.status.trace_add('write',self._on_status_changed)
        except Exception: pass
        # --- рабочая область: статьи слева, фотографии справа ---
        panes=tk.PanedWindow(self.w,orient='horizontal',sashwidth=10,showhandle=False,bd=0,relief='flat',bg=BG); panes.pack(fill='both',expand=True,padx=12,pady=(0,2)); self.panes=panes; self._sash_ok=False
        left_card=tk.Frame(panes,bg=BORDER); left=ttk.Frame(left_card,style='Card.TFrame',padding=10); left.pack(fill='both',expand=True,padx=1,pady=1)
        panel_card=tk.Frame(panes,bg=BORDER); panel=ttk.Frame(panel_card,style='Card.TFrame',padding=12); panel.pack(fill='both',expand=True,padx=1,pady=1)
        panes.add(left_card,minsize=420,stretch='always'); panes.add(panel_card,minsize=310,width=352,stretch='never')
        tabs=ttk.Notebook(left); tabs.pack(fill='both',expand=True)
        self.project_info_labels=[]; self.project_info_label=None
        article=ttk.Frame(tabs,padding=(4,10,4,4),style='Card.TFrame'); briefs_tab=ttk.Frame(tabs,padding=(4,10,4,4),style='Card.TFrame'); samples_tab=ttk.Frame(tabs,padding=(4,10,4,4),style='Card.TFrame'); tabs.add(article,text='Статьи'); tabs.add(briefs_tab,text='Задания'); tabs.add(samples_tab,text='Образцы')
        # настройки макета перенесены во вкладку «Образцы» — показываются в режиме «По настройкам макета»
        self.settings_section=ttk.Frame(samples_tab,style='Card.TFrame')
        # --- менеджер статей ---
        self._add_project_info_strip(article)
        head=ttk.Frame(article,style='Card.TFrame'); head.pack(fill='x')
        ttk.Label(head,text='Статьи проекта',style='CardTitle.TLabel').pack(side='left')
        self.article_count=tk.StringVar(value='1')
        ttk.Label(head,textvariable=self.article_count,style='CardMuted.TLabel').pack(side='left',padx=(6,0))
        ttk.Label(article,text='Word (.docx) и InCopy (.icml): заголовок «Заголовок 1» / Heading 1 / Title начинает новую статью; стиль Quote — цитата.',style='CardMuted.TLabel',wraplength=520,justify='left').pack(anchor='w',pady=(2,6))
        list_wrap=ttk.Frame(article,style='Card.TFrame'); list_wrap.pack(fill='x',pady=(0,6))
        self.article_list=tk.Listbox(list_wrap,height=4,exportselection=False,activestyle='none',bg=FIELD_BG,fg=TEXT,selectbackground=ACCENT,selectforeground='#ffffff',relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,font=FONT,borderwidth=0)
        self.article_list.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(list_wrap,command=self.article_list.yview); sb.pack(side='right',fill='y'); self.article_list.configure(yscrollcommand=sb.set)
        ab=ttk.Frame(article,style='Card.TFrame'); ab.pack(fill='x',pady=(0,8))
        for label,cmd,st in [('Добавить',self.add_article,'TButton'),('Загрузить статьи…',self.import_articles,'Accent.TButton'),('Из буфера',self.article_from_clipboard,'TButton'),('Удалить',self.remove_article,'TButton'),('↑',lambda:self.move_article(-1),'Small.TButton'),('↓',lambda:self.move_article(1),'Small.TButton'),('Импорт из INDD…',self.import_edits_dialog,'TButton')]:
            ttk.Button(ab,text=label,command=cmd,style=st).pack(side='left',padx=(0,5))
        ttk.Label(article,text='Заголовок статьи (или # в тексте) и номер полосы («Авто» — искать полосу по заданию через ИИ)',style='CardMuted.TLabel').pack(anchor='w')
        title_row=ttk.Frame(article,style='Card.TFrame'); title_row.pack(fill='x',pady=(2,4))
        self.title_entry=ttk.Entry(title_row,textvariable=self.vars['title']); self.title_entry.pack(side='left',fill='x',expand=True); self.clipboard_bind(self.title_entry)
        self.title_entry.bind('<FocusOut>',self.title_changed); self.title_entry.bind('<Return>',self.title_changed)
        ttk.Label(title_row,text='Полоса №',style='CardMuted.TLabel').pack(side='left',padx=(8,4))
        self.article_page_box=ttk.Combobox(title_row,textvariable=self.vars['article_page'],values=['Авто']+[str(n) for n in range(1,17)],width=5)
        self.article_page_box.pack(side='left'); self.article_page_box.bind('<FocusOut>',self.article_page_changed); self.article_page_box.bind('<Return>',self.article_page_changed); self.article_page_box.bind('<<ComboboxSelected>>',self.article_page_changed)
        self.ai_pages_btn=ttk.Button(title_row,text='Определить полосы (ИИ)',command=self.resolve_article_pages_ai,style='Small.TButton'); self.ai_pages_btn.pack(side='left',padx=(6,0))
        editors=ttk.Notebook(article); editors.pack(fill='both',expand=True,pady=(4,0))
        for k,label in [('body','Текст статьи'),('lead','Лид'),('quotes','Цитаты'),('brief','Задание к статье'),('general','Задание макету (общее)')]:
            tab=ttk.Frame(editors,padding=8,style='Card.TFrame'); editors.add(tab,text=label)
            bar=ttk.Frame(tab,style='Card.TFrame'); bar.pack(fill='x')
            ttk.Button(bar,text='Вставить текст',command=lambda key=k:self.clip_action(self.texts[key],'Paste'),style='TButton').pack(side='left')
            if k=='body':
                ttk.Button(bar,text='Загрузить TXT в статью',command=lambda key=k:self.load_text(self.texts[key]),style='TButton').pack(side='left',padx=(6,0))
            elif k=='lead':
                ttk.Label(bar,text='Лид под заголовком (в шаблоне — стиль лида шаблона); пусто → **…** из текста или первые предложения',style='CardMuted.TLabel',wraplength=390,justify='left').pack(side='left',padx=8)
            elif k=='brief':
                ttk.Button(bar,text='Загрузить из Word…',command=lambda key=k:self.load_word_text_to(key),style='TButton').pack(side='left',padx=(6,0))
                ttk.Label(bar,text='Пусто → используется общее задание макета',style='CardMuted.TLabel').pack(side='left',padx=8)
            elif k=='general':
                ttk.Button(bar,text='Загрузить из Word…',command=lambda key=k:self.load_word_text_to(key),style='TButton').pack(side='left',padx=(6,0))
                ttk.Label(bar,text='Применяется к статьям без своего задания',style='CardMuted.TLabel').pack(side='left',padx=8)
            if k in ('brief','general'):
                pick_row=ttk.Frame(tab,style='Card.TFrame'); pick_row.pack(fill='x',pady=(6,0))
                ttk.Label(pick_row,text='Задание из общей базы:',style='Card.TLabel').pack(side='left')
                pv=tk.StringVar(value='— выбрать из базы —'); box=ttk.Combobox(pick_row,textvariable=pv,values=['— выбрать из базы —'],state='readonly',width=46)
                box.pack(side='left',fill='x',expand=True,padx=(6,0)); box.bind('<<ComboboxSelected>>',lambda event,key=k:self.pick_brief_from_library(key))
                self.brief_pick_vars[k]=pv; self.brief_pick_boxes[k]=box
            area=ttk.Frame(tab,style='Card.TFrame'); area.pack(fill='both',expand=True,pady=(6,0))
            t=tk.Text(area,wrap='word',undo=True,height=6,width=30,bg=FIELD_BG,fg=TEXT,insertbackground=ACCENT,selectbackground=ACCENT,selectforeground='#ffffff',relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,padx=8,pady=6,font=FONT,borderwidth=0)
            t.pack(side='left',fill='both',expand=True)
            sb=ttk.Scrollbar(area,command=t.yview); sb.pack(side='right',fill='y'); t.configure(yscrollcommand=sb.set); self.texts[k]=t
            self.clipboard_bind(t)
            if k in ('brief','general'): t.bind('<<Modified>>',self._on_brief_text_modified)
        rows=[('kind','Тип','Разворот'),('width','Ширина страницы, мм','297'),('height','Высота, мм','420'),('columns','Колонки','5'),('margin','Поля, мм','15'),('gutter','Межколонник, мм','4'),('variants','Варианты','3')]
        for i,(k,label,value) in enumerate(rows):
            v=tk.StringVar(value=value); self.vars[k]=v
            ttk.Label(self.settings_section,text=label,style='Card.TLabel').grid(row=i,column=0,sticky='w',pady=4)
            e=ttk.Combobox(self.settings_section,textvariable=v,values=['Полоса','Разворот','Коллаж','Открытка'],state='readonly') if k=='kind' else ttk.Entry(self.settings_section,textvariable=v)
            e.grid(row=i,column=1,sticky='ew',pady=4,padx=(10,0))
            if k!='kind': self.clipboard_bind(e)
        self.settings_section.columnconfigure(1,weight=1)
        # --- общая база заданий (для статей и макета) ---
        self._add_project_info_strip(briefs_tab)
        bhead=ttk.Frame(briefs_tab,style='Card.TFrame'); bhead.pack(fill='x')
        ttk.Label(bhead,text='Общая база заданий (для статей и макета)',style='CardTitle.TLabel').pack(side='left')
        ttk.Label(bhead,textvariable=self.brief_count,style='CardMuted.TLabel').pack(side='left',padx=(6,0))
        ttk.Label(briefs_tab,text='Задания хранятся в общей базе и доступны во всех проектах. Выберите задание и назначьте его текущей статье или общему макету; также можно выбрать задание из списка на вкладках «Задание к статье» и «Задание макету (общее)».',style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',pady=(2,4))
        blist_wrap=ttk.Frame(briefs_tab,style='Card.TFrame'); blist_wrap.pack(fill='x',pady=(0,4))
        self.brief_list=tk.Listbox(blist_wrap,height=5,exportselection=False,activestyle='none',bg=FIELD_BG,fg=TEXT,selectbackground=ACCENT,selectforeground='#ffffff',relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,font=FONT,borderwidth=0)
        self.brief_list.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(blist_wrap,command=self.brief_list.yview); sb.pack(side='right',fill='y'); self.brief_list.configure(yscrollcommand=sb.set)
        self.brief_list.bind('<<ListboxSelect>>',self.on_brief_select)
        bbtn=ttk.Frame(briefs_tab,style='Card.TFrame'); bbtn.pack(fill='x',pady=(0,6))
        for label,cmd,st in [('+ Новое задание…',self.new_brief_dialog,'Accent.TButton'),('+ Из Word…',self.new_brief_from_word,'TButton'),('Редактировать…',self.edit_brief_dialog,'TButton'),('Удалить из базы',self.delete_brief_entry,'TButton'),('Примеры газетных заданий',self.restore_example_briefs,'TButton')]:
            ttk.Button(bbtn,text=label,command=cmd,style=st).pack(side='left',padx=(0,5))
        bprev_wrap=ttk.Frame(briefs_tab,style='Card.TFrame'); bprev_wrap.pack(fill='both',expand=True,pady=(0,6))
        self.brief_preview=tk.Text(bprev_wrap,height=6,wrap='word',bg='#f8fafc',fg=TEXT,relief='flat',highlightthickness=1,highlightbackground=BORDER,padx=8,pady=6,font=FONT_SMALL,state='disabled',cursor='arrow')
        self.brief_preview.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(bprev_wrap,command=self.brief_preview.yview); sb.pack(side='right',fill='y'); self.brief_preview.configure(yscrollcommand=sb.set)
        basn=ttk.Frame(briefs_tab,style='Card.TFrame'); basn.pack(fill='x')
        ttk.Label(basn,text='Назначить выбранное задание:',style='Card.TLabel').pack(side='left')
        self.brief_assign_article_btn=ttk.Button(basn,text='Текущей статье',command=self.assign_brief_to_article,style='Accent.TButton'); self.brief_assign_article_btn.pack(side='left',padx=(8,4))
        self.brief_assign_layout_btn=ttk.Button(basn,text='Общему макету',command=self.assign_brief_to_layout,style='Accent.TButton'); self.brief_assign_layout_btn.pack(side='left',padx=4)
        # Справа от кнопки «Общему макету» — что и кому назначено (общий макет и текущая статья)
        self.brief_assigned_info=tk.StringVar(value='')
        self.brief_assigned_label=ttk.Label(basn,textvariable=self.brief_assigned_info,style='CardMuted.TLabel',justify='left',wraplength=290)
        self.brief_assigned_label.pack(side='left',padx=(10,0),fill='x',expand=True)
        ttk.Label(briefs_tab,text='Текущая статья — выделенная в списке «Статьи».',style='CardMuted.TLabel').pack(anchor='w',pady=(4,0))
        self.refresh_brief_library()
        # --- режим оформления: «по шаблону проекта» ИЛИ «по образцу» (или по настройкам макета) ---
        self._add_project_info_strip(samples_tab)
        self.mode_box=ttk.Frame(samples_tab,style='Card.TFrame'); self.mode_box.pack(fill='x',pady=(0,4))
        mode_row=ttk.Frame(self.mode_box,style='Card.TFrame'); mode_row.pack(fill='x')
        ttk.Label(mode_row,text='Делать макет:',style='CardTitle.TLabel').pack(side='left')
        self.layout_mode=tk.StringVar(value='template')
        for _val,_label in [('template','По шаблону проекта'),('samples','По образцу'),('settings','По настройкам макета')]:
            ttk.Radiobutton(mode_row,text=_label,value=_val,variable=self.layout_mode,command=self._on_layout_mode_changed,style='Card.TRadiobutton').pack(side='left',padx=(10,0))
        self.layout_mode_hint=tk.StringVar(value='')
        ttk.Label(self.mode_box,textvariable=self.layout_mode_hint,style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',pady=(2,0))
        # --- блок шаблона проекта: виден только в режиме «По шаблону проекта» ---
        self.template_block=ttk.Frame(samples_tab,style='Card.TFrame')
        ttk.Label(self.template_block,text='Шаблон проекта (папка templates)',style='CardTitle.TLabel').pack(anchor='w')
        self.template_info=tk.StringVar(value='')
        ttk.Label(self.template_block,textvariable=self.template_info,style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',pady=(1,2))
        tpl_btns=ttk.Frame(self.template_block,style='Card.TFrame'); tpl_btns.pack(fill='x')
        ttk.Button(tpl_btns,text='Шаблон INDD…',command=self.pick_template,style='TButton').pack(side='left')
        ttk.Button(tpl_btns,text='Сброс шаблона',command=self.clear,style='TButton').pack(side='left',padx=(6,0))
        ttk.Label(self.template_block,text='Шаблон берётся из папки templates проекта; загружать его в базу образцов не нужно.',style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',pady=(3,0))
        # --- блок образцов: виден только в режиме «По образцу» ---
        self.samples_section=ttk.Frame(samples_tab,style='Card.TFrame')
        lhead=ttk.Frame(self.samples_section,style='Card.TFrame'); lhead.pack(fill='x')
        ttk.Label(lhead,text='База образцов (общая для всех проектов)',style='CardTitle.TLabel').pack(side='left')
        ttk.Label(lhead,textvariable=self.library_count,style='CardMuted.TLabel').pack(side='left',padx=(6,0))
        ttk.Label(self.samples_section,text='Файлы InDesign (INDD, INDT, IDML) или картинки макетов (JPG, PNG, TIFF, BMP, WEBP) — в базу, выбранные — в «Образцы текущего проекта».',style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',pady=(1,2))
        llist_wrap=ttk.Frame(self.samples_section,style='Card.TFrame'); llist_wrap.pack(fill='x',pady=(0,4))
        self.library_list=tk.Listbox(llist_wrap,height=2,exportselection=False,activestyle='none',bg=FIELD_BG,fg=TEXT,selectbackground=ACCENT,selectforeground='#ffffff',relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,font=FONT,borderwidth=0)
        self.library_list.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(llist_wrap,command=self.library_list.yview); sb.pack(side='right',fill='y'); self.library_list.configure(yscrollcommand=sb.set)
        self.library_list.bind('<<ListboxSelect>>',self.on_library_select); self.library_list.bind('<Double-Button-1>',self.add_library_to_project)
        lbtn=ttk.Frame(self.samples_section,style='Card.TFrame'); lbtn.pack(fill='x',pady=(0,4))
        for label,cmd,st in [('Добавить файлы в базу…',self.add_samples,'Accent.TButton'),('Редактировать…',self.edit_library_entry_dialog,'TButton'),('Обновить из файла',self.refresh_library_entry,'TButton'),('Удалить из базы',self.delete_library_entry,'TButton')]:
            ttk.Button(lbtn,text=label,command=cmd,style=st).pack(side='left',padx=(0,5))
        phead=ttk.Frame(self.samples_section,style='Card.TFrame'); phead.pack(fill='x')
        ttk.Label(phead,text='Образцы текущего проекта',style='CardTitle.TLabel').pack(side='left')
        ttk.Label(phead,textvariable=self.sample_count,style='CardMuted.TLabel').pack(side='left',padx=(6,0))
        slist_wrap=ttk.Frame(self.samples_section,style='Card.TFrame'); slist_wrap.pack(fill='x',pady=(1,4))
        self.sample_list=tk.Listbox(slist_wrap,height=2,exportselection=False,activestyle='none',bg=FIELD_BG,fg=TEXT,selectbackground=ACCENT,selectforeground='#ffffff',relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,font=FONT,borderwidth=0)
        self.sample_list.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(slist_wrap,command=self.sample_list.yview); sb.pack(side='right',fill='y'); self.sample_list.configure(yscrollcommand=sb.set)
        self.sample_list.bind('<<ListboxSelect>>',self.on_sample_select)
        sbtn=ttk.Frame(self.samples_section,style='Card.TFrame'); sbtn.pack(fill='x',pady=(0,4))
        for label,cmd,st in [('← В проект',self.add_library_to_project,'Accent.TButton'),('Убрать из проекта',self.remove_sample,'TButton'),('↑',lambda:self.move_sample(-1),'Small.TButton'),('↓',lambda:self.move_sample(1),'Small.TButton'),('Применить параметры',self.apply_selected_sample,'TButton')]:
            ttk.Button(sbtn,text=label,command=cmd,style=st).pack(side='left',padx=(0,5))
        ttk.Label(self.samples_section,textvariable=self.sample_detail,style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',fill='x')
        ptext_row=ttk.Frame(self.samples_section,style='Card.TFrame'); ptext_row.pack(fill='x',pady=(5,0))
        ttk.Label(ptext_row,text='Текст на фото образца:',style='CardTitle.TLabel').pack(side='left')
        self.photo_text_box=ttk.Combobox(ptext_row,values=[t for _k,t in PHOTO_TEXT_MODES],state='readonly',width=42)
        self.photo_text_box.current(0); self.photo_text_box.pack(side='left',padx=(8,0))
        self.photo_text_box.bind('<<ComboboxSelected>>',self._on_photo_text_mode_changed)
        ttk.Label(self.samples_section,text='«ИИ: закрашивание фоном» — модель ИИ удаляет весь текст с образца, закрашивая буквы фоновым изображением (нужна модель, умеющая редактировать картинки; если недоступна — фото остаются как есть, без размытия). «Локальное закрашивание» — размытие текстовых мест эвристикой. «Не удалять текст с фото» — фото из образца без очистки.',style='CardMuted.TLabel',wraplength=560,justify='left').pack(anchor='w',pady=(2,0))
        self.refresh_samples()
        # --- правая панель: фото, превью и drag&drop ---
        ttk.Label(panel,text='Фотографии проекта',style='CardTitle.TLabel').pack(anchor='w')
        self.photo_count=tk.StringVar(value='Фото: 0'); ttk.Label(panel,textvariable=self.photo_count,style='CardMuted.TLabel').pack(anchor='w',pady=(0,2))
        ttk.Label(panel,text='Фото выбранной статьи и свободные. «Статьи фото…» — общее фото для нескольких статей.',style='CardMuted.TLabel',wraplength=305,justify='left').pack(anchor='w',pady=(0,6))
        preview_box=tk.Frame(panel,height=PREVIEW_SIZE[1]+18,background=PREVIEW_BG,highlightthickness=1,highlightbackground='#334155'); preview_box.pack(fill='x',pady=(0,6)); preview_box.pack_propagate(False)
        self.preview=tk.Label(preview_box,text='Перетащите изображения в окно\nили выберите фото в списке',background=PREVIEW_BG,foreground=PREVIEW_FG,justify='center',wraplength=285,font=FONT_SMALL); self.preview.pack(fill='both',expand=True,padx=4,pady=4)
        self.photo_name=tk.StringVar(value='Фото не выбрано'); ttk.Label(panel,textvariable=self.photo_name,style='Card.TLabel',wraplength=305,justify='left').pack(fill='x',pady=(0,4))
        ttk.Label(panel,text='Автор фото (подпись в газете):',style='CardMuted.TLabel').pack(anchor='w')
        self.photo_author=tk.StringVar(value=''); self.photo_author_entry=ttk.Entry(panel,textvariable=self.photo_author)
        self.photo_author_entry.pack(fill='x',pady=(1,4)); self.clipboard_bind(self.photo_author_entry)
        self.photo_author.trace_add('write',self._on_photo_author_changed); self.photo_author_entry.bind('<FocusOut>',self._on_photo_author_commit)
        ttk.Button(panel,text='Добавить фото',command=self.pick,style='Accent.TButton').pack(fill='x',pady=(0,4))
        controls=ttk.Frame(panel,style='Card.TFrame'); controls.pack(fill='x')
        for label,cmd in [('Удалить',self.remove_photos),('↑',lambda:self.move_photo(-1)),('↓',lambda:self.move_photo(1)),('Очистить',self.clear_photos)]: ttk.Button(controls,text=label,command=cmd,style='TButton',width=8 if len(label)>1 else 3).pack(side='left',expand=True,fill='x',padx=1)
        btn_row=ttk.Frame(panel,style='Card.TFrame'); btn_row.pack(fill='x',pady=(4,0))
        self.main_photo_btn=ttk.Button(btn_row,text='★ Сделать главной на полосе',command=self.toggle_main_photo,style='TButton'); self.main_photo_btn.pack(side='left')
        self.photo_articles_btn=ttk.Button(btn_row,text='Статьи фото…',command=self.edit_photo_articles,style='TButton'); self.photo_articles_btn.pack(side='left',padx=(4,0))
        lf=ttk.Frame(panel,style='Card.TFrame'); lf.pack(fill='both',expand=True,pady=(6,0))
        self.photo_list=tk.Listbox(lf,width=20,height=5,selectmode='extended',exportselection=False,activestyle='none',bg=FIELD_BG,fg=TEXT,selectbackground=ACCENT,selectforeground='#ffffff',relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,font=FONT,borderwidth=0)
        self.photo_list.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(lf,command=self.photo_list.yview); sb.pack(side='right',fill='y'); self.photo_list.configure(yscrollcommand=sb.set)
        self.photo_list.bind('<<ListboxSelect>>',self.show_photo)
        self.article_list.bind('<<ListboxSelect>>',self.on_article_select)
        self._refresh_article_list(0); self.update_api_info()
        self._drop_queue=queue.Queue(); self._drop_hwnd=None; self._drop_proc=None; self._old_wndproc=None
        self._setup_drag_drop()
        self.panes.bind('<Configure>',self._on_panes_configure); self._sash_id=self.w.after(80,self._place_sash)
        self.w.bind('<Destroy>',self._on_root_destroy,add='+')
        self.w.bind('<Control-KeyPress>',self._global_key)
        self.w.protocol('WM_DELETE_WINDOW',self._on_close)
        self._restore_last_project()
        self._poll_id=self.w.after(100,self._poll_drops)
        self._autosave_id=self.w.after(AUTOSAVE_MS,self._auto_save_tick)
        self.w.after_idle(self.texts['body'].focus_set)
    def _add_project_info_strip(self,parent):
        """Строка «Проект: … · сохранён …» вверху содержимого вкладки (под вкладками, слева) — перенесена с верхней панели.
        Создаётся в каждой вкладке (Статьи/Задания/Образцы) с общей переменной self.project_info; видна у активной вкладки."""
        lbl=ttk.Label(parent,textvariable=self.project_info,style='CardMuted.TLabel',anchor='w',justify='left')
        lbl.pack(fill='x',pady=(0,4))
        self.project_info_labels.append(lbl)
        if self.project_info_label is None: self.project_info_label=lbl
        return lbl
    def _on_panes_configure(self,event=None):
        if not self._sash_ok: self._place_sash()
    def _place_sash(self):
        self._sash_id=None
        try:
            total=self.panes.winfo_width()
            if total>100:
                self.panes.sash_place(0,max(420,total-364),0)
                self._sash_ok=True
        except Exception:
            pass
    def _global_key(self,event):
        # Ctrl+S в любой раскладке (Windows virtual-key code 83).
        if event.keycode==83:
            self.save_project_click(); return 'break'
    def _on_root_destroy(self,event):
        if event.widget is self.w:
            self._alive=False; self._cancel_after_callbacks()
    def _cancel_after_callbacks(self):
        for attr in ('_poll_id','_autosave_id','_sash_id'):
            aid=getattr(self,attr,None)
            if aid:
                try: self.w.after_cancel(aid)
                except Exception: pass
                setattr(self,attr,None)
    def _on_close(self):
        if self.project_dir:
            if not self.save_project(quiet=True):
                if not messagebox.askyesno('Выход','Не удалось сохранить проект в папку проекта. Выйти без сохранения?'):
                    return
        self._alive=False; self._cancel_after_callbacks()
        self.w.destroy()
    # ---------- проект: папка, сохранение, восстановление ----------
    def _store_path(self,path,base):
        if not path: return ''
        try:
            rel=os.path.relpath(str(path),str(base))
            if rel!='..' and not rel.startswith('..'+os.sep) and not os.path.isabs(rel):
                return rel.replace('\\','/')
        except Exception:
            pass
        return os.path.abspath(str(path)).replace('\\','/')
    def _resolve_path(self,stored,base):
        if not stored: return ''
        p=pathlib.Path(str(stored))
        if p.is_absolute(): return str(p)
        return str((pathlib.Path(base)/p).resolve())
    def _project_snapshot(self,data):
        return json.dumps(data,ensure_ascii=False,sort_keys=True)
    def build_project_data(self):
        self.sync_current_article(); self._ensure_photo_arrays()
        base=self.project_dir if self.project_dir else DATA
        return {
            'app':'InDesign AI Studio',
            'version':VERSION,
            'articles':[{'id':a.get('id',''),'title':a['title'],'lead':a.get('lead',''),'body':a['body'],'quotes':a['quotes'],'brief':a['brief'],'source':a.get('source',''),'page':self._parse_article_page(a.get('page'))} for a in self.articles],
            'general_brief':self.texts['general'].get('1.0','end-1c'),
            'layout':{k:self.vars[k].get() for k in ('kind','width','height','columns','margin','gutter','variants')},
            'ai':{'use_ai':bool(self.ai.get()),'provider':self.current_provider(),'model':self.vars['model'].get(),'models':dict(self.settings['models'])},
            'photos':[self._store_path(p,base) for p in self.photos],
            'photo_articles':[self._photo_link_for(i) for i in range(len(self.photos))],
            'photo_extra_articles':[list(self.photo_extra_links[i]) if i<len(self.photo_extra_links) else [] for i in range(len(self.photos))],
            'photo_main':[bool(self._is_main_photo(i)) for i in range(len(self.photos))],
            'photo_authors':[self._photo_author_for(i) for i in range(len(self.photos))],
            'template':self._store_path(self.template,base) if self.template else '',
            'sample_ids':[s.get('id') for s in self.samples if s.get('id')],
            'use_samples':bool(self.use_samples.get()),
            'use_template':bool(self.use_template.get()),
            'photo_text_mode':self._photo_text_mode(),
            'current_article':self.article_pos if self.article_pos is not None else 0,
        }
    def _update_project_info(self):
        if self.project_dir:
            name=self.project_dir.name or str(self.project_dir)
            short=name if len(name)<=34 else name[:31]+'…'
            stamp=self.project_saved_at[11:19] if len(self.project_saved_at)>=19 else ''
            self.project_info.set(f'Проект: {short}'+(f'  •  сохранён {stamp}' if stamp else ''))
            self.w.title('InDesign AI Studio '+VERSION+' — Intelligent Layout Engine — '+short)
        else:
            self.project_info.set('Проект не выбран')
            self.w.title('InDesign AI Studio '+VERSION+' — Intelligent Layout Engine')
    def _write_project_data(self,data,snapshot):
        if not self.project_dir: return False
        self.project_dir.mkdir(parents=True,exist_ok=True)
        target=self.project_dir/PROJECT_FILENAME; tmp=self.project_dir/(PROJECT_FILENAME+'.tmp')
        saved_at=datetime.datetime.now().isoformat(timespec='seconds')
        payload=dict(data); payload['saved_at']=saved_at
        tmp.write_text(json.dumps(payload,ensure_ascii=False,indent=2),encoding='utf-8')
        os.replace(tmp,target)
        self._last_snapshot=snapshot; self.project_saved_at=saved_at; self._update_project_info()
        return True
    def save_project(self,quiet=False,force=False):
        if not self.project_dir:
            if not quiet: messagebox.showinfo('Проект','Сначала создайте новый проект кнопкой «Новый проект» или откройте существующий кнопкой «Открыть проект».')
            return False
        try:
            data=self.build_project_data(); snapshot=self._project_snapshot(data); target=self.project_dir/PROJECT_FILENAME
            if not force and snapshot==self._last_snapshot and target.exists():
                if not self.project_saved_at:
                    try:
                        saved=json.loads(target.read_text(encoding='utf-8')).get('saved_at',''); self.project_saved_at=str(saved or ''); self._update_project_info()
                    except Exception: pass
                if not quiet: self.status.set('Проект уже сохранён: '+str(self.project_dir))
                return True
            if self._write_project_data(data,snapshot):
                if not quiet: self.status.set('Проект сохранён: '+str(self.project_dir))
                return True
            return False
        except Exception as e:
            if not quiet: messagebox.showerror('Сохранение проекта','Не удалось сохранить проект:\n'+str(e))
            else: self.status.set('Ошибка сохранения проекта: '+str(e))
            return False
    def save_project_click(self):
        if not self.project_dir:
            messagebox.showinfo('Проект','Сначала создайте новый проект кнопкой «Новый проект» или откройте существующий кнопкой «Открыть проект».'); return
        self.save_project(quiet=False)
    def set_project_dir(self,folder):
        self.project_dir=pathlib.Path(folder)
        self.settings['last_project']=str(self.project_dir)
        write_json(SETTINGS,self.settings)
        self._update_project_info()
    def _project_has_unsaved_data(self):
        self.sync_current_article()
        if self.photos or self.template or self.samples: return True
        if self.texts['general'].get('1.0','end-1c').strip(): return True
        return any(not self._article_is_empty(a) for a in self.articles)
    def _reset_project_state(self):
        self._loading_project=True
        try:
            self.articles=[self._new_article()]; self.article_pos=0
            self.texts['general'].delete('1.0','end')
            self.photos=[]; self.photo_links=[]; self.photo_extra_links=[]; self.photo_main=[]; self.photo_authors=[]; self.photo_view=[]
            self.photo_list.selection_clear(0,'end')
            self.template=''; self.samples=[]; self._template_profile_cache=None
            self.use_samples.set(False); self.use_template.set(True); self.ai.set(False)
            try: self.set_photo_text_mode(str(self.settings.get('photo_text_mode') or 'ai'))
            except Exception: pass
            for k,v in [('kind','Разворот'),('width','297'),('height','420'),('columns','5'),('margin','15'),('gutter','4'),('variants','3'),('article_page','Авто')]: self.vars[k].set(v)
            self.refresh_photos()
            self._refresh_article_list(0)
            self._sample_detail_source='project'; self.refresh_samples(0 if self.samples else None)
        finally:
            self._loading_project=False
        self._refresh_brief_assigned_info()
    def new_project(self):
        if self.project_dir:
            if not self.save_project(quiet=True):
                if not messagebox.askyesno('Новый проект','Не удалось сохранить текущий проект в папку. Создать новый проект без сохранения текущего?'): return
        elif self._project_has_unsaved_data():
            if not messagebox.askyesno('Новый проект','Текущий проект не сохранён в папку проекта. Создать новый проект без сохранения текущего?'): return
        folder=filedialog.askdirectory(title='Папка для нового проекта')
        if not folder: return
        folder=pathlib.Path(folder)
        if (folder/PROJECT_FILENAME).exists():
            messagebox.showwarning('Новый проект','В выбранной папке уже есть проект ('+PROJECT_FILENAME+').\nНажмите «Открыть проект» или выберите другую папку.'); return
        if not folder.exists():
            try: folder.mkdir(parents=True,exist_ok=True)
            except Exception as e:
                messagebox.showerror('Новый проект','Не удалось создать папку:\n'+str(e)); return
        self._close_results()
        self._reset_project_state()
        self.set_project_dir(folder)
        try:
            self._ensure_project_templates(folder,overwrite=True)
        except Exception as e:
            messagebox.showerror('Новый проект','Не удалось скопировать шаблон templates в папку проекта:\n'+str(e)); return
        self.project_saved_at=''; self._last_snapshot=None
        if self.save_project(quiet=True,force=True):
            self._sync_layout_mode_ui()
            self.status.set('Создан новый проект: '+str(folder)+' (шаблон templates скопирован в проект)')
    def open_project_dialog(self):
        if self.project_dir:
            if not self.save_project(quiet=True):
                if not messagebox.askyesno('Открыть проект','Не удалось сохранить текущий проект в папку. Продолжить открытие другого проекта?'): return
        elif self._project_has_unsaved_data():
            if not messagebox.askyesno('Открыть проект','Текущий проект не сохранён в папку проекта. Открыть другой проект без сохранения текущего?'): return
        initial=str(self.project_dir) if self.project_dir and self.project_dir.is_dir() else (self.settings.get('last_project') or '')
        if initial and not os.path.isdir(initial): initial=''
        folder=filedialog.askdirectory(title='Открыть проект — выберите папку с файлом '+PROJECT_FILENAME,initialdir=initial) if initial else filedialog.askdirectory(title='Открыть проект — выберите папку с файлом '+PROJECT_FILENAME)
        if not folder: return
        folder=pathlib.Path(folder)
        if not (folder/PROJECT_FILENAME).exists():
            messagebox.showwarning('Открыть проект','В выбранной папке нет файла проекта '+PROJECT_FILENAME+'.'); return
        self._close_results()
        try:
            info=self.load_project(folder,announce=False)
            self.status.set(f'Проект загружен: {folder}'+self._missing_suffix(info))
        except Exception as e:
            messagebox.showerror('Открыть проект','Не удалось загрузить проект:\n'+str(e))
    def choose_project_folder(self):
        initial=str(self.project_dir) if self.project_dir and self.project_dir.is_dir() else (self.settings.get('last_project') or '')
        if initial and not os.path.isdir(initial): initial=''
        folder=filedialog.askdirectory(title='Выберите папку проекта',initialdir=initial) if initial else filedialog.askdirectory(title='Выберите папку проекта')
        if not folder: return
        folder=pathlib.Path(folder); pfile=folder/PROJECT_FILENAME
        if pfile.exists():
            if messagebox.askyesno('Проект в папке',f'В папке «{folder.name}» уже есть сохранённый проект.\nЗагрузить его?',parent=self.w):
                self._open_project_with_status(folder); return
            if not messagebox.askyesno('Сохранение проекта',f'Заменить файл проекта в папке «{folder.name}» текущими данными?',parent=self.w): return
        self.set_project_dir(folder); self.project_saved_at=''; self._last_snapshot=None
        self.save_project(quiet=False,force=True)
    def _open_project_with_status(self,folder):
        try:
            info=self.load_project(folder,announce=False)
            msg=f'Проект загружен: {folder}'+self._missing_suffix(info)
            self.status.set(msg)
        except Exception as e:
            messagebox.showerror('Загрузка проекта','Не удалось загрузить проект:\n'+str(e))
    def _missing_suffix(self,info):
        if not isinstance(info,dict): return ''
        parts=[]
        if info.get('photos'): parts.append(f'не найдено фото: {info["photos"]}')
        if info.get('samples'): parts.append(f'не найдено/повреждено образцов: {info["samples"]}')
        return ' ('+'; '.join(parts)+')' if parts else ''
    def load_project(self,folder,announce=False):
        folder=pathlib.Path(folder); pfile=folder/PROJECT_FILENAME
        if not pfile.exists(): raise FileNotFoundError('В папке нет файла проекта '+PROJECT_FILENAME)
        try: data=json.loads(pfile.read_text(encoding='utf-8'))
        except Exception as e: raise ValueError('Файл проекта повреждён: '+str(e))
        if not isinstance(data,dict): raise ValueError('Файл проекта имеет неверный формат.')
        # Папка templates проекта: у старых проектов без неё копируется встроенный шаблон; пользовательский шаблон проекта сохраняется.
        self._ensure_project_templates(folder)
        raw_articles=data.get('articles'); articles=[]; used_ids=set()
        if isinstance(raw_articles,list):
            for a in raw_articles:
                if not isinstance(a,dict): continue
                aid=str(a.get('id') or '').strip()
                if not aid or aid in used_ids: aid=uuid.uuid4().hex[:10]
                used_ids.add(aid)
                articles.append(self._new_article(title=str(a.get('title') or ''),lead=str(a.get('lead') or ''),body=str(a.get('body') or ''),quotes=str(a.get('quotes') or ''),brief=str(a.get('brief') or ''),source=str(a.get('source') or ''),article_id=aid,page=self._parse_article_page(a.get('page'))))
        if not articles: articles=[self._new_article()]
        layout=data.get('layout') if isinstance(data.get('layout'),dict) else {}
        ai_data=data.get('ai') if isinstance(data.get('ai'),dict) else {}
        self._loading_project=True
        try:
            self.articles=articles; self.article_pos=0
            self.texts['general'].delete('1.0','end'); self.texts['general'].insert('1.0',str(data.get('general_brief') or ''))
            photos=[]; links=[]; extras=[]; mains=[]; authors=[]; missing=0
            raw_photos=data.get('photos') if isinstance(data.get('photos'),list) else []
            raw_links=data.get('photo_articles') if isinstance(data.get('photo_articles'),list) else []
            raw_extra=data.get('photo_extra_articles') if isinstance(data.get('photo_extra_articles'),list) else []
            raw_main=data.get('photo_main') if isinstance(data.get('photo_main'),list) else []
            raw_authors=data.get('photo_authors') if isinstance(data.get('photo_authors'),list) else []
            valid_article_ids={a.get('id') for a in articles}
            for idx,p in enumerate(raw_photos):
                if not isinstance(p,str) or not p.strip(): continue
                full=self._resolve_path(p,folder)
                if os.path.isfile(full):
                    photos.append(full)
                    link=raw_links[idx] if idx<len(raw_links) else None
                    link=link if link in valid_article_ids else None
                    ex=[]
                    raw_ex=raw_extra[idx] if idx<len(raw_extra) and isinstance(raw_extra[idx],list) else []
                    for x in raw_ex:
                        if isinstance(x,str) and x in valid_article_ids and x!=link and x not in ex: ex.append(x)
                    if link is None and ex: link=ex.pop(0)
                    links.append(link); extras.append(ex)
                    mains.append(bool(raw_main[idx]) if idx<len(raw_main) else False)
                    authors.append(str(raw_authors[idx] or '').strip() if idx<len(raw_authors) and raw_authors[idx] is not None else '')
                else: missing+=1
            self.photos=photos; self.photo_links=links; self.photo_extra_links=extras; self.photo_main=mains; self.photo_authors=authors; self.refresh_photos(0 if photos else None)
            # Шаблон проекта: если в проекте был указан внешний INDD/INDT (0.22), переносим его в templates проекта;
            # если указан файл templates проекта — просто используем его.
            self._template_profile_cache=None
            raw_template=str(data.get('template') or '').strip()
            self.template=''
            if raw_template:
                tpl_resolved=self._resolve_path(raw_template,folder)
                if tpl_resolved and os.path.isfile(tpl_resolved):
                    if self._is_project_template_file(tpl_resolved,folder):
                        self.template=tpl_resolved
                    else:
                        try:
                            installed,_prof=self._install_template_from_file(tpl_resolved,folder=folder,clear_samples=False)
                            self.template=str(installed)
                        except Exception:
                            self.template=''
            samples=[]; missing_samples=0
            raw_ids=data.get('sample_ids')
            legacy=data.get('samples') if isinstance(data.get('samples'),list) and data.get('samples') else None
            if isinstance(raw_ids,list):
                seen_ids=set()
                for sid in raw_ids:
                    if not isinstance(sid,str) or sid in seen_ids: continue
                    if sid==NEWSPAPER_TEMPLATE_ID or sid==NEWSPAPER_TEMPLATE_KEY: continue  # старая служебная запись встроенного шаблона
                    seen_ids.add(sid)
                    entry=self._library_entry_by_id(sid)
                    if entry is not None and not self._is_builtin_template_sample(entry): samples.append(entry)
                    else: missing_samples+=1
            elif legacy:
                # Миграция проектов 0.7.0–0.8.2: встроенные в проект образцы переносятся в общую базу.
                lib_before=len(self.sample_library); seen_legacy=set()
                for s in legacy:
                    entry=self._migrate_legacy_sample(s,folder)
                    if entry is None: missing_samples+=1; continue
                    if entry.get('id') not in seen_legacy:
                        samples.append(entry); seen_legacy.add(entry.get('id'))
                if len(self.sample_library)!=lib_before or samples: self._save_library()
            self.samples=self._explicit_samples(samples); self.use_samples.set(bool(data.get('use_samples',True))); self.use_template.set(bool(data.get('use_template',True))); self._migrate_template_source_dir(folder); self.refresh_samples(0 if self.samples else None)
            self.set_photo_text_mode(str(data.get('photo_text_mode') or 'ai'))
            defaults={'kind':'Разворот','width':'297','height':'420','columns':'5','margin':'15','gutter':'4','variants':'3'}
            for k,default in defaults.items():
                val=layout.get(k,default); val='' if val is None else str(val)
                if k=='kind' and val not in ('Полоса','Разворот','Коллаж','Открытка'): val=default
                if not val.strip(): val=default
                self.vars[k].set(val)
            self.ai.set(bool(ai_data.get('use_ai',False)))
            provider=str(ai_data.get('provider') or self.settings.get('provider') or ai_api.DEFAULT_PROVIDER).strip().lower()
            if provider not in ai_api.PROVIDERS: provider=ai_api.DEFAULT_PROVIDER
            models_map=ai_data.get('models') if isinstance(ai_data.get('models'),dict) else {}
            for p in ai_api.PROVIDER_ORDER:
                val=str(models_map.get(p) or '').strip()
                if val: self.settings['models'][p]=val
            saved_model=str(ai_data.get('model') or '').strip()
            if saved_model: self.settings['models'][provider]=saved_model
            self.settings['provider']=provider
            self.vars['provider'].set(PROVIDER_LABELS[provider])
            self.provider_changed()
            if saved_model and self.vars['model'].get()!=saved_model:
                vals=list(self.model_box.cget('values'))
                if saved_model not in vals: vals=[saved_model]+vals; self.model_box.configure(values=vals)
                self.vars['model'].set(saved_model); self.model_changed()
            try: idx=int(data.get('current_article',0))
            except Exception: idx=0
            idx=max(0,min(len(self.articles)-1,idx)); self._refresh_article_list(idx)
            self.set_project_dir(folder)
            self.project_saved_at=str(data.get('saved_at') or '')
            self._last_snapshot=self._project_snapshot(self.build_project_data())
            self._update_project_info(); self._sync_layout_mode_ui()
        finally:
            self._loading_project=False
        info={'photos':missing,'samples':missing_samples}
        if announce:
            self.status.set(f'Проект загружен: {folder}'+self._missing_suffix(info))
        return info
    def _restore_last_project(self):
        last=self.settings.get('last_project') or ''
        if not last: return
        folder=pathlib.Path(last)
        if not folder.is_dir() or not (folder/PROJECT_FILENAME).exists(): return
        try:
            info=self.load_project(folder,announce=False)
            self.status.set(f'Проект восстановлен: {folder.name}'+self._missing_suffix(info))
        except Exception as e:
            self.settings.pop('last_project',None); write_json(SETTINGS,self.settings)
            messagebox.showwarning('Восстановление проекта','Не удалось восстановить прошлый проект:\n'+str(e))
    def _auto_save_tick(self):
        self._autosave_id=None
        if not self._alive: return
        try:
            if self.project_dir and not self._loading_project:
                data=self.build_project_data(); snap=self._project_snapshot(data)
                if snap!=self._last_snapshot or not (self.project_dir/PROJECT_FILENAME).exists():
                    self._write_project_data(data,snap)
        except Exception as e:
            self.status.set('Ошибка автосохранения: '+str(e))
        try: self._autosave_id=self.w.after(AUTOSAVE_MS,self._auto_save_tick)
        except tk.TclError: pass
    # ---------- статьи ----------
    def _new_article(self,title='',body='',quotes='',brief='',source='',article_id=None,lead='',page=None):
        return {'id':article_id or uuid.uuid4().hex[:10],'title':title,'lead':lead,'body':body,'quotes':quotes,'brief':brief,'source':source,'page':page}
    def _article_is_empty(self,a):
        return not (a['title'].strip() or a.get('lead','').strip() or a['body'].strip() or a['quotes'].strip() or a['brief'].strip())
    def _parse_article_page(self,value):
        """Номер полосы статьи (1..999); пусто/«Авто»/некорректное значение → None (распределить автоматически)."""
        if isinstance(value,bool): return None
        if isinstance(value,(int,float)):
            try: n=int(value)
            except Exception: return None
            return n if 1<=n<=999 else None
        s=str(value or '').strip().lower()
        if s in ('','авто','auto','-','—','нет','0'): return None
        m=re.search(r'\d+',s)
        if not m: return None
        n=int(m.group())
        return n if 1<=n<=999 else None
    def _article_label(self,i):
        a=self.articles[i]; title=' '.join((a['title'] or '').split()) or 'Без заголовка'
        page=self._parse_article_page(a.get('page'))
        return f'{i+1}. {title}'+(f' · полоса {page}' if page else '')
    def _set_widget(self,w,value):
        w.delete('1.0','end'); w.insert('1.0',value or '')
    def _load_editor_from(self,i):
        a=self.articles[i]
        self.vars['title'].set(a['title']); page=self._parse_article_page(a.get('page')); self.vars['article_page'].set(str(page) if page else 'Авто')
        self._set_widget(self.texts['lead'],a.get('lead','') or ''); self._set_widget(self.texts['body'],a['body']); self._set_widget(self.texts['quotes'],a['quotes']); self._set_widget(self.texts['brief'],a['brief'])
    def _save_editor_to(self,i):
        if i is None or not (0<=i<len(self.articles)): return
        a=self.articles[i]
        a['title']=self.vars['title'].get().strip()
        a['page']=self._parse_article_page(self.vars['article_page'].get())
        a['lead']=self.texts['lead'].get('1.0','end-1c')
        a['body']=self.texts['body'].get('1.0','end-1c')
        a['quotes']=self.texts['quotes'].get('1.0','end-1c')
        a['brief']=self.texts['brief'].get('1.0','end-1c')
    def article_page_changed(self,event=None):
        """Сохраняет номер полосы текущей статьи и обновляет её подпись в списке статей."""
        if getattr(self,'_loading_article',False) or self.article_pos is None or not (0<=self.article_pos<len(self.articles)): return
        a=self.articles[self.article_pos]; page=self._parse_article_page(self.vars['article_page'].get()); a['page']=page
        shown=str(page) if page else 'Авто'
        try:
            if self.vars['article_page'].get()!=shown: self.vars['article_page'].set(shown)
        except Exception: pass
        self._loading_article=True
        try:
            self.article_list.delete(self.article_pos); self.article_list.insert(self.article_pos,self._article_label(self.article_pos)); self.article_list.selection_set(self.article_pos); self.article_list.see(self.article_pos)
        finally:
            self._loading_article=False
        self.update_photo_article_ui(); self._refresh_brief_assigned_info()
        self.status.set((f'Статья {self.article_pos+1}: полоса {page}' if page else f'Статья {self.article_pos+1}: полоса не задана (авто)'))
    def resolve_article_pages_ai(self):
        """Кнопка «Определить полосы (ИИ)»: для статей с «Полоса №» = «Авто» просит ИИ найти в задании проекта
        (общем задании и заданиях статей), какая статья на какой полосе, и подставляет найденные номера полос.
        Полосы, указанные вручную, не меняются; не сопоставленные с заданием статьи остаются «Авто»."""
        self.sync_current_article()
        if not self.ai.get():
            messagebox.showinfo('Полосы по заданию (ИИ)','Включите «Использовать ИИ» (галочка в карточке «Искусственный интеллект»), чтобы ИИ определял полосы по заданию проекта.'); return None
        auto_idx=[i for i,a in enumerate(self.articles) if self._parse_article_page(a.get('page')) is None]
        if not auto_idx:
            messagebox.showinfo('Полосы по заданию (ИИ)','У всех статей номер полосы уже указан явно — статей с «Авто» нет.'); return None
        general_brief=self.texts['general'].get('1.0','end-1c').strip()
        has_brief=bool(general_brief) or any(str(a.get('brief') or '').strip() for a in self.articles)
        if not has_brief:
            messagebox.showinfo('Полосы по заданию (ИИ)','Задание проекта пустое: заполните «Задание макету (общее)» (или «Задание к статье») — ИИ ищет полосы по заданию.'); return None
        try:
            prepared=self._prepare_loose_articles()
        except Exception as e:
            messagebox.showerror('Полосы по заданию (ИИ)','Не удалось подготовить статьи:\n'+str(e)); return None
        assigned=self._assigned_photos_for(prepared)
        pages_hint=0
        if self.use_template.get():
            try:
                if self._template_clone_source() is not None:
                    prof,_name=self._project_template_profile_info(); pages_hint=int(prof.get('pages') or 0)
            except Exception:
                pages_hint=0
        payload=self._brief_payload(prepared,assigned,general_brief,pages_hint)
        state=self._new_ai_state()
        if not state['active']:
            keys_note=', '.join(PROVIDER_LABELS[p] for p in state['order'])
            messagebox.showinfo('Полосы по заданию (ИИ)','Не сохранён API-ключ ни одного провайдера ('+keys_note+'). Нажмите «API-ключ» в карточке «Искусственный интеллект».'); return None
        errors={}; plan=None; used_provider=''; used_model=''
        for provider in state['order']:
            if provider not in state['active']: continue
            key=state['keys'].get(provider); model=state['chosen_models'].get(provider); ptitle=PROVIDER_LABELS[provider]
            self.status.set(f'Поиск полос по заданию (ИИ): {ptitle} / {model}…')
            try: self.w.update_idletasks()
            except Exception: pass
            try:
                raw=ai_api.ask_brief(payload,model,key,provider=provider)
                cand=self._normalize_brief_plan(raw,len(self.articles),pages_hint,general_brief)
                if cand is None: raise ValueError('ИИ вернул пустой план вёрстки')
                plan=cand; used_provider=provider; used_model=model; break
            except Exception as e:
                errors[ptitle]=str(e) if isinstance(e,ai_api.AIError) else f'{type(e).__name__}: {e}'
        if plan is None:
            detail='\n'.join(f'{k}: {v}' for k,v in errors.items())
            self.status.set('Не удалось определить полосы через ИИ')
            messagebox.showwarning('Полосы по заданию (ИИ)','Не удалось получить ответ от ИИ:\n'+detail); return None
        applied=[]; unmatched=[]
        plan_articles=plan.get('articles') or []
        for i in auto_idx:
            page0=plan_articles[i].get('page',-1) if i<len(plan_articles) and isinstance(plan_articles[i],dict) else -1
            if page0 is not None and page0>=0:
                self.articles[i]['page']=int(page0)+1; applied.append((i+1,self.articles[i]['page']))
            else:
                unmatched.append(i+1)
        self._refresh_article_list(self.article_pos if self.article_pos is not None else 0)
        self._refresh_brief_assigned_info()
        if self.project_dir: self.save_project(quiet=True)
        lines=[f'Статья {n} → полоса {p}' for n,p in applied]
        if unmatched: lines.append('Не сопоставлены с заданием (остались «Авто»): '+', '.join(str(x) for x in unmatched))
        notes=str(plan.get('notes') or '')
        title_txt=f'ИИ ({PROVIDER_LABELS.get(used_provider,"")}, модель {used_model}) определил полосы для статей «Авто»: {len(applied)} из {len(auto_idx)}.'
        msg_lines=[title_txt,'']+(lines if lines else ['(ни одна статья не сопоставлена с полосами задания)'])
        if notes: msg_lines+=['','Комментарий ИИ: '+notes]
        self.status.set(f'ИИ определил полосы: {len(applied)} из {len(auto_idx)}'+(f' (не сопоставлено: {len(unmatched)})' if unmatched else ''))
        messagebox.showinfo('Полосы по заданию (ИИ)','\n'.join(msg_lines))
        return {'applied':applied,'unmatched':unmatched,'plan':plan,'provider':used_provider,'model':used_model}
    def sync_current_article(self):
        if self.article_pos is not None: self._save_editor_to(self.article_pos)
    def _refresh_article_list(self,select=None):
        self._loading_article=True
        try:
            self.article_list.delete(0,'end')
            for i in range(len(self.articles)): self.article_list.insert('end',self._article_label(i))
            if select is not None and self.articles:
                select=max(0,min(len(self.articles)-1,select)); self.article_pos=select
                self.article_list.selection_set(select); self.article_list.see(select); self.article_list.activate(select)
                self._load_editor_from(select)
            self.article_count.set(str(len(self.articles)))
        finally:
            self._loading_article=False
        self.update_photo_article_ui()
        self._refresh_brief_assigned_info()
    def on_article_select(self,event=None):
        if self._loading_article: return
        sel=self.article_list.curselection()
        if not sel: return
        new=sel[0]; old=self.article_pos
        if old is None or new==old: return
        self._save_editor_to(old); self.article_pos=new; self._load_editor_from(new); self.update_photo_article_ui()
        self._refresh_brief_assigned_info()
    def title_changed(self,event=None):
        if self._loading_article or self.article_pos is None: return
        a=self.articles[self.article_pos]; a['title']=self.vars['title'].get().strip()
        self._loading_article=True
        try:
            self.article_list.delete(self.article_pos); self.article_list.insert(self.article_pos,self._article_label(self.article_pos)); self.article_list.selection_set(self.article_pos); self.article_list.see(self.article_pos)
        finally:
            self._loading_article=False
        self.update_photo_article_ui()
        self._refresh_brief_assigned_info()
    def add_article(self):
        self.sync_current_article()
        self.articles.append(self._new_article()); self._refresh_article_list(len(self.articles)-1)
        self.texts['body'].focus_set()
    def remove_article(self):
        sel=self.article_list.curselection()
        if not sel: return
        if len(self.articles)<=1:
            messagebox.showinfo('Статьи','В проекте должна остаться хотя бы одна статья.'); return
        self.sync_current_article()
        i=sel[0]; removed_id=self.articles[i].get('id')
        old_ids=[[x for x in self._photo_article_ids(k)] for k in range(len(self.photos))] if removed_id else []
        del self.articles[i]
        if removed_id:
            self._ensure_photo_arrays()
            for k in range(min(len(old_ids),len(self.photo_links))):
                if removed_id in old_ids[k]:
                    new_ids=[x for x in old_ids[k] if x!=removed_id]
                    self._set_photo_article_ids(k,new_ids)
                    if not new_ids and k<len(self.photo_main): self.photo_main[k]=False
        self.article_pos=min(i,len(self.articles)-1); self._refresh_article_list(self.article_pos); self._refresh_brief_assigned_info()
    def move_article(self,delta):
        sel=self.article_list.curselection()
        if not sel: return
        self.sync_current_article()
        i=sel[0]; j=i+delta
        if 0<=j<len(self.articles):
            self.articles[i],self.articles[j]=self.articles[j],self.articles[i]
            self.article_pos=j; self._refresh_article_list(j)
    def _append_articles(self,new_list):
        if not new_list: return
        existing={a.get('id') for a in self.articles if a.get('id')}
        for a in new_list:
            if not a.get('id') or a.get('id') in existing:
                a['id']=uuid.uuid4().hex[:10]
            existing.add(a['id'])
        if len(self.articles)==1 and self._article_is_empty(self.articles[0]):
            self.articles=[]; self.article_pos=None
        first=len(self.articles); self.articles.extend(new_list); self._refresh_article_list(first)
    def article_from_clipboard(self):
        self.sync_current_article()
        try: text=self.w.clipboard_get()
        except tk.TclError:
            messagebox.showinfo('Буфер обмена','Буфер обмена пуст.'); return
        if not text.strip():
            messagebox.showinfo('Буфер обмена','Буфер обмена пуст.'); return
        parsed=parse_article(text)
        title=parsed['title'] if parsed['title']!='Без заголовка' else f'Статья {len(self.articles)+1}'
        self._append_articles([self._new_article(title=title,lead=parsed.get('subtitle',''),body=text,source='буфер обмена')])
        self.status.set('Статья добавлена из буфера обмена')
    def import_articles(self):
        paths=filedialog.askopenfilenames(title='Загрузить статьи: Word, InCopy (ICML) или текст',filetypes=[('Статьи','*.docx *.icml *.txt *.md'),('Word','*.docx'),('InCopy ICML','*.icml'),('Текст','*.txt *.md'),('Все файлы','*.*')])
        if not paths: return
        self._import_article_paths(paths)
    def _import_article_paths(self,paths):
        self.sync_current_article()
        imported=[]; errors=[]
        for path in paths:
            try:
                arts=read_article_files(path)
                for a in arts:
                    item=dict(a); item.setdefault('lead',''); item.setdefault('quotes',''); item.setdefault('brief',''); item.setdefault('source',pathlib.Path(path).name)
                    if not str(item.get('title') or '').strip(): item['title']=pathlib.Path(path).stem or 'Статья'
                    imported.append(item)
            except Exception as e:
                errors.append(f'{pathlib.Path(path).name}: {e}')
        if not imported:
            messagebox.showerror('Импорт статей','Не удалось загрузить статьи.\n'+'\n'.join(errors) if errors else 'Файлы не содержат статей.'); return 0
        self._append_articles(imported)
        self.status.set(f'Загружено статей: {len(imported)}')
        if errors:
            messagebox.showwarning('Импорт статей',f'Загружено статей: {len(imported)}.\nНе удалось загрузить:\n'+'\n'.join(errors))
        return len(imported)
    # ---------- общая база заданий (для статей и макета) ----------
    def _new_brief_entry(self,name,text,builtin=False,key=None,entry_id=None):
        now=datetime.datetime.now().isoformat(timespec='seconds')
        return {'id':entry_id or uuid.uuid4().hex[:10],'name':str(name).strip() or 'Задание','text':str(text).strip(),'builtin':bool(builtin),'key':key or '','created_at':now,'updated_at':now}
    def _example_brief_entry(self,ex):
        return self._new_brief_entry(ex['name'],ex['text'],builtin=True,key=ex['key'])
    def _load_brief_library(self):
        if not self.brief_library_path.exists():
            return [self._example_brief_entry(ex) for ex in BRIEF_EXAMPLES]
        raw=read_json(self.brief_library_path,{})
        entries=raw.get('entries') if isinstance(raw,dict) else None
        if not isinstance(entries,list):
            return [self._example_brief_entry(ex) for ex in BRIEF_EXAMPLES]
        result=[]; seen=set()
        for e in entries:
            if not isinstance(e,dict): continue
            name=str(e.get('name') or '').strip(); text=str(e.get('text') or '').strip()
            if not name and not text: continue
            eid=str(e.get('id') or '').strip()
            if not eid or eid in seen: eid=uuid.uuid4().hex[:10]
            if eid in seen: continue
            seen.add(eid)
            result.append({'id':eid,'name':name or 'Задание','text':text,'builtin':bool(e.get('builtin',False)),'key':str(e.get('key') or ''),'created_at':str(e.get('created_at') or ''),'updated_at':str(e.get('updated_at') or '')})
        return result
    def _save_brief_library(self,quiet=True):
        try:
            self.brief_library_path.parent.mkdir(parents=True,exist_ok=True)
            tmp=self.brief_library_path.with_suffix('.json.tmp')
            tmp.write_text(json.dumps({'version':1,'entries':self.brief_library},ensure_ascii=False,indent=2),encoding='utf-8')
            os.replace(tmp,self.brief_library_path)
            return True
        except Exception as e:
            if hasattr(self,'status'): self.status.set('Ошибка сохранения базы заданий: '+str(e))
            if not quiet: messagebox.showerror('База заданий','Не удалось сохранить базу заданий:\n'+str(e))
            return False
    def _brief_entry_by_id(self,eid):
        for e in self.brief_library:
            if e.get('id')==eid: return e
        return None
    def _show_brief_preview(self,text=''):
        if not hasattr(self,'brief_preview'): return
        self.brief_preview.configure(state='normal'); self.brief_preview.delete('1.0','end'); self.brief_preview.insert('1.0',text or ''); self.brief_preview.configure(state='disabled')
    # ---------- подпись справа от кнопки «Общему макету»: какое задание и кому назначено ----------
    def _brief_assigned_name(self,text):
        """Название задания из общей базы по тексту; для своего (не из базы) текста — краткий фрагмент."""
        t=str(text or '').strip()
        if not t: return ''
        for e in getattr(self,'brief_library',[]):
            if str(e.get('text') or '').strip()==t:
                return '«'+(str(e.get('name') or 'Задание').strip() or 'Задание')+'»'
        flat=' '.join(t.split())
        return '«'+flat[:40]+('…' if len(flat)>40 else '')+'» (свой текст)'
    def _refresh_brief_assigned_info(self):
        var=getattr(self,'brief_assigned_info',None)
        if var is None or getattr(self,'_updating_brief_info',False): return
        self._updating_brief_info=True
        try:
            texts=self.texts or {}
            gen=''
            if 'general' in texts:
                try: gen=texts['general'].get('1.0','end-1c')
                except Exception: gen=''
            gen_name=self._brief_assigned_name(gen)
            parts=['Общему макету: '+(gen_name if gen_name else 'не назначено')]
            pos=self.article_pos
            if pos is not None and 0<=pos<len(self.articles):
                cur=''
                if 'brief' in texts:
                    try: cur=texts['brief'].get('1.0','end-1c')
                    except Exception: cur=''
                art_name=self._brief_assigned_name(cur if cur.strip() else self.articles[pos].get('brief',''))
                try: title=' '.join((self.vars['title'].get() or '').split())
                except Exception: title=''
                if not title: title=' '.join((self.articles[pos].get('title') or '').split())
                who=f'Статье {pos+1}'+(f' «{title[:26]}…»' if len(title)>26 else (f' «{title}»' if title else ''))
                parts.append(who+': '+(art_name if art_name else 'не назначено'))
            var.set('\n'.join(parts))
        finally:
            self._updating_brief_info=False
    def _on_brief_text_modified(self,event=None):
        w=event.widget if event is not None else None
        if w is not None:
            try: w.edit_modified(False)
            except Exception: pass
        self._refresh_brief_assigned_info()
        return None
    def _refresh_brief_choices(self):
        placeholder='— выбрать из базы —'
        names=[e.get('name') or 'Задание' for e in self.brief_library]
        allowed=[placeholder]+names
        for box in self.brief_pick_boxes.values():
            try:
                cur=box.get()
                box.configure(values=allowed)
                if cur not in allowed: box.set(placeholder)
            except Exception: pass
    def refresh_brief_library(self,select=None):
        if not hasattr(self,'brief_list'): return
        self._loading_brief_library=True
        try:
            prev=list(self.brief_list.curselection()); self.brief_list.delete(0,'end')
            for i,e in enumerate(self.brief_library):
                name=e.get('name') or 'Задание'; mark='  · пример' if e.get('builtin') else ''
                self.brief_list.insert('end',f'{i+1}. {name}{mark}')
            self.brief_count.set(str(len(self.brief_library)))
            if self.brief_library:
                if select is None: select=prev[0] if prev else 0
                select=max(0,min(len(self.brief_library)-1,select))
                self.brief_list.selection_set(select); self.brief_list.see(select)
                self._show_brief_preview(self.brief_library[select].get('text') or '')
            else:
                self._show_brief_preview('База заданий пуста. Нажмите «+ Новое задание…» или «Примеры газетных заданий».')
        finally:
            self._loading_brief_library=False
        self._refresh_brief_choices()
        self._refresh_brief_assigned_info()
    def on_brief_select(self,event=None):
        if getattr(self,'_loading_brief_library',False): return
        sel=self.brief_list.curselection()
        if sel and sel[0]<len(self.brief_library): self._show_brief_preview(self.brief_library[sel[0]].get('text') or '')
    def _save_brief_entry(self,entry_id,name,text):
        name=str(name).strip(); text=str(text).strip()
        if not name: raise ValueError('Введите название задания.')
        if not text: raise ValueError('Введите текст задания.')
        now=datetime.datetime.now().isoformat(timespec='seconds')
        if entry_id:
            entry=self._brief_entry_by_id(entry_id)
            if entry is None: return None
            entry['name']=name; entry['text']=text; entry['updated_at']=now
        else:
            entry=self._new_brief_entry(name,text); self.brief_library.append(entry)
        self._save_brief_library()
        idx=next((i for i,e in enumerate(self.brief_library) if e.get('id')==entry.get('id')),0)
        self.refresh_brief_library(select=idx)
        self.status.set('Задание сохранено: '+name)
        return entry
    def _brief_dialog(self,entry=None):
        is_new=entry is None
        dlg=tk.Toplevel(self.w); dlg.title('Новое задание' if is_new else 'Редактировать задание'); dlg.transient(self.w); dlg.geometry('620x440'); dlg.minsize(480,360)
        body=ttk.Frame(dlg,padding=12); body.pack(fill='both',expand=True)
        ttk.Label(body,text='Название задания:',style='Card.TLabel').pack(anchor='w')
        name_var=tk.StringVar(value=(entry or {}).get('name') or ''); name_entry=ttk.Entry(body,textvariable=name_var); name_entry.pack(fill='x',pady=(2,8)); self.clipboard_bind(name_entry)
        ttk.Label(body,text='Текст задания дизайнеру (стиль, кегли, акценты CMYK, фотографии, настроение):',style='Card.TLabel').pack(anchor='w')
        wbar=ttk.Frame(body); wbar.pack(fill='x',pady=(4,0))
        text_box=tk.Text(body,height=11,wrap='word',undo=True,bg=FIELD_BG,fg=TEXT,insertbackground=ACCENT,relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,padx=8,pady=6,font=FONT)
        text_box.pack(fill='both',expand=True,pady=(2,8)); text_box.insert('1.0',(entry or {}).get('text') or ''); self.clipboard_bind(text_box)
        def load_word():
            prev=self.status.get()
            path,text=self._read_word_dialog('Загрузить задание из Word',parent=dlg)
            if path is None: return
            fname=pathlib.Path(path).name
            try: mode=self._word_insert_text(text_box,text,fname,parent=dlg,prompt_title='Загрузка задания из Word')
            except Exception as ex:
                self.status.set(prev); messagebox.showerror('Загрузка задания из Word','Не удалось вставить текст:\n'+str(ex),parent=dlg); return
            if mode is None:
                self.status.set(prev); return
            if not name_var.get().strip():
                stem=pathlib.Path(path).stem.strip()
                if stem: name_var.set(stem)
            self.status.set(f'Текст задания загружен из Word: {fname}'+(' (добавлен в конец)' if mode=='append' else ''))
        ttk.Button(wbar,text='Загрузить из Word…',command=load_word,style='TButton').pack(side='left')
        ttk.Label(wbar,text='Заменить или добавить текст из документа .docx / .doc',style='CardMuted.TLabel').pack(side='left',padx=8)
        def save(event=None):
            try:
                self._save_brief_entry((entry or {}).get('id'),name_var.get(),text_box.get('1.0','end-1c'))
            except ValueError as ex:
                messagebox.showwarning('Задание',str(ex),parent=dlg); return 'break'
            dlg.destroy(); return 'break'
        def cancel(event=None): dlg.destroy(); return 'break'
        btns=ttk.Frame(dlg,padding=(12,0,12,12)); btns.pack(fill='x')
        ttk.Button(btns,text='Сохранить',command=save,style='Accent.TButton').pack(side='right',padx=(6,0))
        ttk.Button(btns,text='Отмена',command=cancel,style='TButton').pack(side='right')
        dlg.bind('<Escape>',cancel); name_entry.bind('<Return>',save)
        dlg.grab_set(); name_entry.focus_set(); self.w.wait_window(dlg)
    def new_brief_dialog(self): self._brief_dialog(None)
    def new_brief_from_word(self):
        """Создаёт новое задание в общей базе из документа Word (.docx/.doc): название из имени файла можно изменить."""
        prev=self.status.get()
        path,text=self._read_word_dialog('Новое задание из Word')
        if path is None: return
        fname=pathlib.Path(path).name; stem=pathlib.Path(path).stem.strip() or 'Задание из Word'
        title=simpledialog.askstring('Новое задание из Word','Название задания в общей базе:',initialvalue=stem,parent=self.w)
        if title is None:
            self.status.set(prev); return
        try:
            entry=self._save_brief_entry(None,title,text)
        except ValueError as ex:
            self.status.set(prev); messagebox.showwarning('Новое задание из Word',str(ex)); return
        if entry is None:
            self.status.set(prev); return
        self.status.set(f'Задание из Word добавлено в базу: {entry.get("name") or ""}')
    def edit_brief_dialog(self):
        sel=self.brief_list.curselection()
        if not sel or sel[0]>=len(self.brief_library):
            messagebox.showinfo('База заданий','Выберите задание в списке.'); return
        self._brief_dialog(self.brief_library[sel[0]])
    def delete_brief_entry(self):
        sel=self.brief_list.curselection()
        if not sel or sel[0]>=len(self.brief_library): return
        i=sel[0]; entry=self.brief_library[i]; del self.brief_library[i]
        self._save_brief_library()
        self.refresh_brief_library(select=min(i,len(self.brief_library)-1) if self.brief_library else None)
        self.status.set('Задание удалено из базы: '+(entry.get('name') or ''))
    def restore_example_briefs(self):
        existing_keys={e.get('key') for e in self.brief_library if e.get('key')}
        added=0
        for ex in BRIEF_EXAMPLES:
            if ex['key'] in existing_keys: continue
            self.brief_library.append(self._example_brief_entry(ex)); added+=1
        if added:
            self._save_brief_library(); self.refresh_brief_library(select=len(self.brief_library)-1)
        self.status.set(f'Примеры газетных заданий: добавлено {added}' if added else 'Все примеры газетных заданий уже есть в базе')
    def _set_text_widget(self,w,text):
        w.delete('1.0','end'); w.insert('1.0',text or '')
    def assign_brief_to_article(self):
        sel=self.brief_list.curselection()
        if not sel or sel[0]>=len(self.brief_library):
            messagebox.showinfo('База заданий','Выберите задание в списке.'); return
        if self.article_pos is None or not (0<=self.article_pos<len(self.articles)):
            messagebox.showinfo('База заданий','Нет активной статьи.'); return
        entry=self.brief_library[sel[0]]; text=entry.get('text') or ''
        self.sync_current_article()
        self.articles[self.article_pos]['brief']=text
        self._set_text_widget(self.texts['brief'],text)
        self._refresh_brief_assigned_info()
        self.status.set(f'Задание «{entry.get("name") or ""}» назначено статье {self.article_pos+1}')
    def assign_brief_to_layout(self):
        sel=self.brief_list.curselection()
        if not sel or sel[0]>=len(self.brief_library):
            messagebox.showinfo('База заданий','Выберите задание в списке.'); return
        entry=self.brief_library[sel[0]]; text=entry.get('text') or ''
        self._set_text_widget(self.texts['general'],text)
        self._refresh_brief_assigned_info()
        self.status.set(f'Задание «{entry.get("name") or ""}» назначено общему макету')
    def pick_brief_from_library(self,key):
        box=self.brief_pick_boxes.get(key)
        if box is None: return 'break'
        values=list(box.cget('values')); idx=box.current()
        box.set(values[0] if values else '— выбрать из базы —')
        if idx<=0 or idx>len(self.brief_library): return 'break'
        entry=self.brief_library[idx-1]; text=entry.get('text') or ''
        w=self.texts[key]; current=w.get('1.0','end-1c')
        if current.strip() and current.strip()!=text.strip():
            if not messagebox.askyesno('Задание из базы',f'Заменить текущее задание заданием «{entry.get("name") or ""}»?'): return 'break'
        self._set_text_widget(w,text)
        self._refresh_brief_assigned_info()
        self.status.set(('Задание к статье' if key=='brief' else 'Задание макету')+f' из базы: {entry.get("name") or ""}')
        return 'break'
    # ---------- образцы макетов: общая база и выбор для проекта ----------
    # ---------- шаблон проекта (папка templates в папке проекта) ----------
    def _is_builtin_template_sample(self,entry):
        return isinstance(entry,dict) and (entry.get('id')==NEWSPAPER_TEMPLATE_ID or entry.get('key')==NEWSPAPER_TEMPLATE_KEY or bool(entry.get('builtin')))
    def _explicit_samples(self,samples=None):
        """Образцы проекта без старой служебной записи встроенного шаблона (0.21–0.22): только явно выбранные пользователем."""
        return [s for s in (self.samples if samples is None else samples) if not self._is_builtin_template_sample(s)]
    def _project_templates_dir(self,folder=None):
        base=pathlib.Path(folder) if folder is not None else (pathlib.Path(self.project_dir) if getattr(self,'project_dir',None) and pathlib.Path(self.project_dir).is_dir() else None)
        return (base/PROJECT_TEMPLATES_DIRNAME) if base is not None else None
    def _copy_default_template_files(self,dest,overwrite=False):
        src=NEWSPAPER_TEMPLATE_DIR
        if not src.is_dir(): return False
        dest.mkdir(parents=True,exist_ok=True); copied=False
        for item in src.iterdir():
            target=dest/item.name
            if item.is_dir():
                if overwrite:
                    if target.exists(): shutil.rmtree(target)
                    shutil.copytree(item,target); copied=True
                elif not target.exists():
                    shutil.copytree(item,target); copied=True
            else:
                if overwrite or not target.exists():
                    shutil.copy2(item,target); copied=True
        if overwrite:
            # при сбросе к встроенному шаблону убираем следы прежнего пользовательского шаблона
            for stale in ('template_source.json','newspaper_template.indt','Links','grayscale_photos'):
                p=dest/stale
                if p.is_dir():
                    try: shutil.rmtree(p)
                    except OSError: pass
                elif p.exists():
                    try: p.unlink()
                    except OSError: pass
            fonts_dir=dest/'Document fonts'
            if fonts_dir.is_dir():
                try: shutil.rmtree(fonts_dir)
                except OSError: pass
        return copied
    def _ensure_project_templates(self,folder=None,overwrite=False):
        """Гарантирует наличие папки templates в папке проекта: новый проект получает копию встроенного шаблона из templates программы; старым проектам без шаблона папка заполняется автоматически."""
        dest=self._project_templates_dir(folder)
        if dest is None: return None
        try:
            if overwrite:
                self._copy_default_template_files(dest,overwrite=True); return dest
            has_any=any((dest/name).is_file() for name in ('newspaper_template.idml','newspaper_template.indd','newspaper_template.indt'))
            if not has_any:
                dest.mkdir(parents=True,exist_ok=True); self._copy_default_template_files(dest,overwrite=False)
            return dest
        except Exception as e:
            raise ValueError('Не удалось подготовить папку шаблона проекта (templates): '+str(e))
    def _project_template_indd_file(self,folder=None):
        dest=self._project_templates_dir(folder)
        if dest is None: return None
        for name in ('newspaper_template.indd','newspaper_template.indt'):
            p=dest/name
            if p.is_file(): return p
        return None
    def _is_project_template_file(self,path,folder=None):
        dest=self._project_templates_dir(folder)
        if dest is None or not path: return False
        try: target=os.path.normcase(os.path.abspath(str(path)))
        except Exception: return False
        for name in ('newspaper_template.indd','newspaper_template.indt'):
            if os.path.normcase(os.path.abspath(str(dest/name)))==target: return True
        return False
    def _project_template_profile_info(self):
        """Профиль шаблона проекта из <папка проекта>/templates (newspaper_template.idml, иначе .indd/.indt). Кэшируется по пути, размеру и mtime файлов; сам шаблон не изменяется."""
        folder=self._export_parent_dir()
        if folder is None:
            raise ValueError('Проект не привязан к папке: шаблон проекта (templates) недоступен. Создайте или откройте проект.')
        dest=self._ensure_project_templates(folder)
        idml=dest/'newspaper_template.idml'; indd=dest/'newspaper_template.indd'; indt=dest/'newspaper_template.indt'
        primary=idml if idml.is_file() else (indd if indd.is_file() else (indt if indt.is_file() else None))
        if primary is None:
            raise ValueError('В папке templates проекта не найден шаблон (newspaper_template.idml / newspaper_template.indd). На вкладке «Образцы» → «Шаблон проекта» нажмите «Сброс шаблона» или выберите шаблон кнопкой «Шаблон INDD…».')
        def sig(p):
            try:
                st=p.stat(); return (str(p),int(st.st_mtime_ns),int(st.st_size))
            except OSError:
                return (str(p),0,0)
        key=(str(folder),sig(idml),sig(indd),sig(indt))
        cache=getattr(self,'_template_profile_cache',None)
        if cache and cache.get('key')==key: return cache.get('profile'),cache.get('name')
        try:
            prof=sample_lib.analyze_sample(str(primary))
        except Exception as e:
            raise ValueError('Не удалось разобрать шаблон проекта «'+primary.name+'»: '+str(e)+'. На вкладке «Образцы» → «Шаблон проекта» нажмите «Сброс шаблона» или выберите шаблон заново кнопкой «Шаблон INDD…».')
        prof['source']=primary.name
        source_name=''
        try:
            info=read_json(dest/'template_source.json',{})
            if isinstance(info,dict): source_name=str(info.get('source_name') or '')
        except Exception:
            source_name=''
        name='Шаблон проекта'+((' — '+source_name) if source_name else '')
        self._template_profile_cache={'key':key,'profile':prof,'name':name}
        return prof,name
    def _install_template_from_file(self,src_path,folder=None,clear_samples=False):
        """Создаёт новый шаблон проекта из выбранного файла InDesign (.indd/.indt): заменяет templates/newspaper_template.indd и newspaper_template.idml в папке проекта. Исходный файл не изменяется. Возвращает (путь установленного INDD/INDT, профиль)."""
        base=pathlib.Path(folder) if folder is not None else (pathlib.Path(self.project_dir) if getattr(self,'project_dir',None) else None)
        if base is None: raise ValueError('Проект ещё не привязан к папке.')
        src=pathlib.Path(src_path)
        if not src.is_file(): raise ValueError('Файл шаблона не найден: '+str(src))
        ext=src.suffix.lower()
        if ext not in ('.indd','.indt'): raise ValueError('Поддерживаются файлы InDesign (.indd, .indt).')
        dest=base/PROJECT_TEMPLATES_DIRNAME; dest.mkdir(parents=True,exist_ok=True)
        tmp=pathlib.Path(tempfile.mkdtemp(prefix='studio_tpl_'))
        try:
            try:
                idml_tmp=sample_lib._export_indd_to_idml(src,tmp)
            except sample_lib.SampleError as e:
                raise ValueError(str(e))
            except Exception as e:
                info=getattr(e,'excepinfo',None)
                detail=(str(info[2]) if isinstance(info,(tuple,list)) and len(info)>2 and info[2] else str(e))
                raise ValueError('InDesign не смог открыть/экспортировать файл «'+src.name+'»: '+detail)
            try:
                prof=sample_lib.analyze_idml(idml_tmp)
            except Exception as e:
                raise ValueError('Не удалось разобрать выбранный файл как шаблон газеты: '+str(e))
            if not prof.get('width_mm') or not prof.get('height_mm'):
                raise ValueError('В выбранном файле не найдены страницы для шаблона.')
            prof['source']='newspaper_template.idml'
            target_name='newspaper_template.indd' if ext=='.indd' else 'newspaper_template.indt'
            other_name='newspaper_template.indt' if ext=='.indd' else 'newspaper_template.indd'
            target=dest/target_name
            replace_file_atomic(src,target)
            other=dest/other_name
            if other.exists():
                try: other.unlink()
                except OSError: pass
            replace_file_atomic(idml_tmp,dest/'newspaper_template.idml')
            stale_pdf=dest/'newspaper_template.pdf'
            if stale_pdf.exists():
                try: stale_pdf.unlink()
                except OSError: pass
            # Шрифты оформления из папки исходного шаблона (Document fonts) копируются в templates проекта:
            # без них сложный шаблон откроется с чужими шрифтами. Папку Links не копируем (она может быть очень
            # большой) — ссылки на изображения шаблона подключаются из папки исходного шаблона (source_dir).
            fonts_src=src.parent/'Document fonts'; fonts_dst=dest/'Document fonts'
            if fonts_dst.is_dir():
                try: shutil.rmtree(fonts_dst)
                except OSError: pass
            if fonts_src.is_dir():
                try: shutil.copytree(fonts_src,fonts_dst)
                except Exception: pass
            # кэш ч/б копий фото для шаблона: при смене шаблона его нужно пересчитать
            bw_cache=dest/'grayscale_photos'
            if bw_cache.is_dir():
                try: shutil.rmtree(bw_cache)
                except OSError: pass
            self._template_photo_style_cache=None
            write_json(dest/'template_source.json',{'source_name':src.name,'source_dir':str(src.parent),'installed_at':datetime.datetime.now().isoformat(timespec='seconds'),'summary':prof.get('summary','')})
            self._template_profile_cache=None
            if clear_samples:
                self.samples=[]; self._sample_detail_source='project'; self.use_template.set(True)
                try: self.use_samples.set(False)
                except Exception: pass
                try: self.refresh_samples(select=None)
                except Exception: pass
            try: self._sync_layout_mode_ui()
            except Exception: pass
            return target,prof
        finally:
            shutil.rmtree(tmp,ignore_errors=True)
    # ---------- режим «по шаблону проекта»: копирование оформления пользовательского шаблона ----------
    def _template_source_info(self,dest=None):
        dest=dest or self._project_templates_dir()
        if dest is None: return {}
        info=read_json(dest/'template_source.json',{})
        return info if isinstance(info,dict) else {}
    def _save_template_source_dir(self,dest,source_dir):
        """Запоминает папку исходного шаблона в template_source.json, чтобы режим «по шаблону» не зависел от базы образцов."""
        try:
            dest=pathlib.Path(dest)
            if not (dest/'template_source.json').is_file() or not source_dir: return
            info=self._template_source_info(dest)
            sd=str(source_dir)
            if str(info.get('source_dir') or '').strip()==sd: return
            info['source_dir']=sd
            write_json(dest/'template_source.json',info)
        except Exception:
            pass
    def _migrate_template_source_dir(self,folder=None):
        """Старые проекты: если в template_source.json не сохранён source_dir, находит папку исходного шаблона (в т.ч. по базе образцов) и записывает её — дальше шаблон от базы образцов не зависит. folder — папка загружаемого проекта (при load_project self.project_dir ещё может указывать на прежний проект)."""
        dest=self._project_templates_dir(folder)
        if dest is None or not (dest/'template_source.json').is_file(): return
        info=self._template_source_info(dest)
        if str(info.get('source_dir') or '').strip(): return
        sd=self._project_template_source_dir(folder)
        if sd is not None: self._save_template_source_dir(dest,sd)
    def _project_template_source_dir(self,folder=None):
        """Папка исходного пользовательского шаблона (где лежат Links и Document fonts): из template_source.json;
        для старых проектов без source_dir — однократный поиск по базе образцов с записью source_dir в template_source.json."""
        dest=self._project_templates_dir(folder)
        if dest is None: return None
        info=self._template_source_info(dest)
        cands=[]
        sd=str(info.get('source_dir') or '').strip()
        if sd: cands.append(pathlib.Path(sd))
        if not sd:
            sname=str(info.get('source_name') or '').strip()
            if sname:
                try:
                    for e in (getattr(self,'sample_library',None) or []):
                        fp=str(e.get('file') or '')
                        if fp and (pathlib.Path(fp).name==sname or str(e.get('file_name') or '')==sname):
                            cands.append(pathlib.Path(fp).parent)
                except Exception:
                    pass
        for c in cands:
            try:
                if c.is_dir():
                    if not sd: self._save_template_source_dir(dest,c)
                    return c
            except OSError:
                pass
        return None
    def _template_links_available(self):
        """True, если у пользовательского шаблона проекта есть папка Links с файлами (в templates проекта или в папке исходного шаблона)."""
        dest=self._project_templates_dir()
        if dest is None: return True
        sd=self._project_template_source_dir()
        bases=[dest]+([sd] if sd is not None else [])
        for base in bases:
            for name in ('Links','links'):
                try:
                    d=base/name
                    if d.is_dir() and any(p.is_file() for p in d.iterdir()): return True
                except OSError:
                    pass
        try:
            for p in dest.iterdir():
                if p.is_file() and p.suffix.lower() in IMAGE_EXTS and not p.name.lower().startswith('placeholder'): return True
        except OSError:
            pass
        return False
    def _template_links_warning(self):
        """Предупреждение для пользовательского шаблона, у которого не найдена папка Links исходного шаблона (фото не станут ч/б, картинки шаблона могут не отобразиться)."""
        try:
            dest=self._project_templates_dir()
            if dest is None or self._is_default_project_template(dest): return ''
            if self._template_links_available(): return ''
            return 'Папка Links исходного шаблона не найдена (templates\\template_source.json: source_dir не указан, а в базе образцов записи нет). Нажмите «Шаблон INDD…» и выберите файл шаблона заново (или положите папку Links в templates проекта). Пока Links не найдена, картинки шаблона могут не отображаться, а стиль фото шаблона не определяется — фото остаются цветными.'
        except Exception:
            return ''
    def _is_default_project_template(self,dest=None):
        """True, если в папке templates проекта лежит встроенный шаблон программы (файлы совпадают с templates программы и нет следов пользовательского шаблона)."""
        dest=dest or self._project_templates_dir()
        if dest is None: return False
        if (dest/'template_source.json').is_file(): return False
        if (dest/'newspaper_template.indt').is_file(): return False
        any_file=False
        try:
            for name in ('newspaper_template.idml','newspaper_template.indd'):
                a=dest/name
                if not a.is_file(): continue
                any_file=True
                b=NEWSPAPER_TEMPLATE_DIR/name
                if not b.is_file(): return False
                if a.stat().st_size!=b.stat().st_size: return False
                if a.read_bytes()!=b.read_bytes(): return False
        except OSError:
            return False
        return any_file
    def _template_clone_source(self):
        """Файл шаблона проекта для режима «копировать оформление» (пользовательский INDD/INDT, иначе IDML); None для встроенного шаблона."""
        dest=self._project_templates_dir()
        if dest is None: return None
        if self._is_default_project_template(dest): return None
        for name in ('newspaper_template.indd','newspaper_template.indt','newspaper_template.idml'):
            p=dest/name
            if p.is_file(): return p
        return None
    def _template_link_dirs(self):
        """Папки, где искать файлы изображений шаблона для восстановления связей (Links проекта, затем Links исходного шаблона)."""
        dirs=[]; seen=set()
        def add(d):
            try:
                if d is not None and d.is_dir():
                    key=os.path.normcase(os.path.abspath(str(d)))
                    if key not in seen: seen.add(key); dirs.append(d)
            except OSError: pass
        dest=self._project_templates_dir()
        if dest is not None:
            add(dest/'Links'); add(dest/'links'); add(dest)
        sd=self._project_template_source_dir()
        if sd is not None:
            add(sd/'Links'); add(sd/'links'); add(sd)
        return dirs
    def _project_document_fonts_dir(self):
        dest=self._project_templates_dir()
        if dest is not None and (dest/'Document fonts').is_dir(): return dest/'Document fonts'
        sd=self._project_template_source_dir()
        if sd is not None and (sd/'Document fonts').is_dir(): return sd/'Document fonts'
        return None
    def _ensure_project_document_fonts(self):
        """Копирует папку Document fonts исходного шаблона в templates проекта (если её там ещё нет) — иначе сложный шаблон откроется с чужими шрифтами."""
        dest=self._project_templates_dir()
        if dest is None or (dest/'Document fonts').is_dir(): return
        sd=self._project_template_source_dir()
        if sd is not None and (sd/'Document fonts').is_dir():
            try: shutil.copytree(sd/'Document fonts',dest/'Document fonts')
            except Exception: pass
    def _ensure_issue_document_fonts(self,folder):
        """Копирует Document fonts в папку выпуска (рядом с variant_N.indd), чтобы оформление шаблона правильно открывалось и позже."""
        folder=pathlib.Path(folder)
        if (folder/'Document fonts').is_dir(): return
        src=self._project_document_fonts_dir()
        if src is not None:
            try: shutil.copytree(src,folder/'Document fonts')
            except Exception: pass
    def _template_photo_style(self,clone_src=None):
        """Стиль фото в пользовательском шаблоне: 'bw' (чёрно-белые, как газетные полосы) или 'color'.
        Определяется по картинкам-фото из папок Links шаблона (логотипы/волны/анонсы не учитываются)."""
        dest=self._project_templates_dir()
        if dest is None: return 'color'
        dirs=self._template_link_dirs()
        def dsig(d):
            try: return (str(d), int(d.stat().st_mtime_ns))
            except OSError: return (str(d),0)
        key=(str(clone_src or (dest/'newspaper_template.indd')), tuple(dsig(d) for d in dirs))
        cache=getattr(self,'_template_photo_style_cache',None)
        if isinstance(cache,dict) and cache.get('key')==key: return cache.get('style','color')
        decor=re.compile(r'logo|логотип|волн|wave|анонс|anons|орнамент|pattern|decor|иконк|icon|стрелк|arrow|фон|background|рамк|frame|баннер|banner|плашк|badge|placeholder|заглушк',re.I)
        exts={'.jpg','.jpeg','.jfif','.png','.tif','.tiff','.bmp','.psd','.webp'}
        items=[]; seen=set()
        for d in dirs:
            try:
                for p in sorted(d.iterdir()):
                    if not p.is_file() or p.suffix.lower() not in exts: continue
                    if decor.search(p.name): continue
                    k=os.path.normcase(os.path.abspath(str(p)))
                    if k in seen: continue
                    seen.add(k); items.append(p)
            except OSError:
                continue
        items=items[:24]
        style='color'
        if items:
            try:
                from PIL import Image
            except Exception:
                self._template_photo_style_cache={'key':key,'style':'color'}
                return 'color'
            gray=0; total=0
            for p in items:
                try:
                    with Image.open(p) as im:
                        mode=im.mode
                        if mode in ('L','1','LA','I','I;16','I;16B','I;16L','F'):
                            gray+=1; total+=1; continue
                        rgb=im.convert('RGB'); rgb.thumbnail((64,64))
                        data=rgb.get_flattened_data() if hasattr(rgb,'get_flattened_data') else rgb.getdata()
                        n=0; colorful=0
                        for px in data:
                            n+=1
                            if max(px)-min(px)>24: colorful+=1
                        total+=1
                        if n and colorful/max(1,n)<0.03: gray+=1
                except Exception:
                    continue
            if total and gray/total>=0.6: style='bw'
        self._template_photo_style_cache={'key':key,'style':style}
        return style
    def _bw_photo_copy(self,photo_path):
        """Возвращает путь к чёрно-белой копии фото (в <папка проекта>/templates/grayscale_photos/<ключ>/<имя файла>), сохраняя имя файла и формат."""
        src=pathlib.Path(str(photo_path))
        dest=self._project_templates_dir()
        if dest is None or not src.is_file(): return str(photo_path)
        cache=dest/'grayscale_photos'
        try:
            key=hashlib.md5(os.path.normcase(os.path.abspath(str(src))).encode('utf-8')).hexdigest()[:10]
        except Exception:
            key='photo'
        ext=src.suffix.lower()
        allowed=ext in ('.jpg','.jpeg','.jfif','.png','.tif','.tiff','.bmp','.webp')
        outdir=cache/key
        out=outdir/(src.name if allowed else (src.stem+'.png'))
        try:
            st=src.stat()
            if out.is_file() and out.stat().st_size>0 and int(out.stat().st_mtime)>=int(st.st_mtime):
                return str(out)
        except OSError:
            pass
        try:
            from PIL import Image, ImageOps
            outdir.mkdir(parents=True,exist_ok=True)
            with Image.open(src) as im:
                try: im=ImageOps.exif_transpose(im)
                except Exception: pass
                if im.mode in ('RGBA','LA','PA') or (im.mode=='P' and 'transparency' in im.info):
                    im=im.convert('RGBA')
                    bg=Image.new('RGBA',im.size,(255,255,255,255)); bg.alpha_composite(im); im=bg
                g=im.convert('L')
                oext=out.suffix.lower()
                tmp=out.with_name(out.name+'.part')
                if oext in ('.jpg','.jpeg','.jfif'): g.save(tmp,'JPEG',quality=92,optimize=True)
                elif oext=='.png': g.save(tmp,'PNG',optimize=True)
                elif oext in ('.tif','.tiff'): g.save(tmp,'TIFF',compression='tiff_lzw')
                elif oext=='.bmp': g.save(tmp,'BMP')
                elif oext=='.webp': g.save(tmp,'WEBP',quality=92)
                else: g.save(tmp,'PNG',optimize=True)
                os.replace(tmp,out)
            return str(out)
        except Exception:
            return str(photo_path)
    def _prepare_clone_photos(self,assigned_photos):
        """Готовит фото для режима шаблона: если фото в шаблоне чёрно-белые — возвращает пути к ч/б копиям (иначе исходные пути).
        Возвращает (photo_style, articlePhotos, allPhotos)."""
        style='color'
        try: style=self._template_photo_style(self._template_clone_source())
        except Exception: style='color'
        if style!='bw':
            return style,assigned_photos,list(self.photos)
        cache={}
        def conv(path):
            key=str(path)
            if key in cache: return cache[key]
            try: newp=self._bw_photo_copy(path)
            except Exception: newp=str(path)
            cache[key]=newp; return newp
        new_assigned=[[conv(p) for p in lst] for lst in assigned_photos]
        new_all=[conv(p) for p in self.photos]
        return style,new_assigned,new_all
    def _parse_template_clone_report(self,text,n_articles):
        """Из отчёта template_fill.jsx извлекает: число страниц, первую страницу каждой статьи (0-based),
        размещение фото по рамкам, блоки статей (article/page/title/body/lead), служебные тексты (aux)."""
        text=str(text or '')
        m=re.search(r'Страниц:\s*(\d+)',text)
        pages=int(m.group(1)) if m else 0
        photos=[]
        for pm in re.finditer(r'^Статья\s+(\d+),\s*стр\.\s*(\d+),\s*рамка\s+(\d+)\s*←\s*(.+?)\s*$',text,re.M):
            a=int(pm.group(1))-1
            if not (0<=a<n_articles): continue
            photos.append({'article':a,'page':int(pm.group(2))-1,'id':int(pm.group(3)),'photo':pm.group(4)})
        slots=[]
        for sm in re.finditer(r'^Блок статьи:\s*статья=(\d+)\s+стр=(\d+)\s+заголовок=(\d+)\s+текст=(\d+)\s+лид=(\d+)\s*$',text,re.M):
            a=int(sm.group(1))-1
            if not (0<=a<n_articles): continue
            slots.append({'article':a,'page':int(sm.group(2))-1,'title':int(sm.group(3)),'body':int(sm.group(4)),'lead':int(sm.group(5))})
        kinds={'заголовок':'heading','цитата':'quote','очистка':'clear','подпись':'caption'}
        aux=[]
        for am in re.finditer(r'^Служебный текст:\s*id=(\d+)\s+стр=(\d+)\s+статья=(\d+)\s+вид=(\w+)(?:\s+номер=(\d+))?(?:\s+фото=(.+?))?\s*$',text,re.M):
            kind=kinds.get(am.group(4))
            if not kind: continue
            a=int(am.group(3))-1
            aux.append({'id':int(am.group(1)),'page':int(am.group(2))-1,'article':a if a>=0 else -1,'kind':kind,'index':int(am.group(5)) if am.group(5) else 0,'photo':am.group(6) or ''})
        starts=[None]*n_articles
        m2=re.search(r'Соответствие статей страницам:\s*([^\r\n]+)',text)
        if m2:
            for am in re.finditer(r'(\d+)\s*→\s*(\d+)',m2.group(1)):
                a=int(am.group(1))-1; p=int(am.group(2))-1
                if 0<=a<n_articles: starts[a]=p
        for s in slots:
            a=s['article']; p=s['page']
            if 0<=a<n_articles and (starts[a] is None or p<starts[a]): starts[a]=p
        for j in range(n_articles):
            if starts[j] is None: starts[j]=j
        if not pages: pages=(max(starts)+1) if starts else 0
        return pages,starts,photos,slots,aux
    def _load_library(self):
        raw=read_json(self.library_path,{})
        entries=raw.get('entries') if isinstance(raw,dict) else None
        if not isinstance(entries,list): return []
        result=[]; seen=set(); removed_old_template=False
        for e in entries:
            if not isinstance(e,dict): continue
            if self._is_builtin_template_sample(e):
                # Запись «Шаблон газеты (встроенный)» из 0.21–0.22: шаблон теперь хранится в папке templates каждого проекта.
                removed_old_template=True; continue
            prof=e.get('profile') if isinstance(e.get('profile'),dict) else None
            if not prof or not prof.get('width_mm'): continue
            eid=str(e.get('id') or '').strip()
            if not eid or eid in seen: eid=uuid.uuid4().hex[:10]
            if eid in seen: continue
            seen.add(eid)
            name=str(e.get('name') or e.get('file_name') or prof.get('source') or 'Образец').strip() or 'Образец'
            file_path=str(e.get('file') or '')
            file_name=str(e.get('file_name') or (pathlib.Path(file_path).name if file_path else prof.get('source') or ''))
            result.append({'id':eid,'name':name,'description':str(e.get('description') or ''),'file':file_path,'file_name':file_name,
                           'type':str(e.get('type') or prof.get('type') or 'IDML'),'profile':prof,
                           'added_at':str(e.get('added_at') or ''),'updated_at':str(e.get('updated_at') or '')})
        if removed_old_template:
            try:
                self.library_path.parent.mkdir(parents=True,exist_ok=True)
                self.library_path.write_text(json.dumps({'version':1,'entries':result},ensure_ascii=False,indent=2),encoding='utf-8')
            except Exception:
                pass
        return result
    def _save_library(self,quiet=True):
        try:
            self.library_path.parent.mkdir(parents=True,exist_ok=True)
            tmp=self.library_path.with_suffix('.json.tmp')
            tmp.write_text(json.dumps({'version':1,'entries':self.sample_library},ensure_ascii=False,indent=2),encoding='utf-8')
            os.replace(tmp,self.library_path)
            return True
        except Exception as e:
            self.status.set('Ошибка сохранения базы образцов: '+str(e))
            if not quiet: messagebox.showerror('База образцов','Не удалось сохранить базу образцов:\n'+str(e))
            return False
    def _library_entry_by_id(self,eid):
        for e in self.sample_library:
            if e.get('id')==eid: return e
        return None
    def _library_index_by_id(self,eid):
        for i,e in enumerate(self.sample_library):
            if e.get('id')==eid: return i
        return None
    def _find_library_by_file(self,file_path):
        if not file_path: return None
        key=os.path.normcase(os.path.abspath(file_path))
        for e in self.sample_library:
            if e.get('file') and os.path.normcase(os.path.abspath(e['file']))==key: return e
        return None
    def _register_library_entry(self,profile,file_path,name=None,description=None):
        """Добавляет образец в общую базу или обновляет существующий (по пути файла)."""
        absfile=os.path.abspath(file_path) if file_path else ''
        now=datetime.datetime.now().isoformat(timespec='seconds')
        existing=self._find_library_by_file(absfile) if absfile else None
        if existing is not None:
            existing['profile']=profile; existing['file']=absfile
            existing['file_name']=pathlib.Path(absfile).name if absfile else existing.get('file_name','')
            existing['type']=str(profile.get('type') or existing.get('type') or 'IDML')
            if name is not None: existing['name']=(str(name).strip() or existing.get('name') or 'Образец')
            if description is not None: existing['description']=str(description)
            existing['updated_at']=now
            return existing, False
        default_name=(name or (pathlib.Path(absfile).stem if absfile else '') or profile.get('source') or 'Образец')
        entry={'id':uuid.uuid4().hex[:10],'name':str(default_name).strip() or 'Образец','description':'' if description is None else str(description),'file':absfile,
               'file_name':pathlib.Path(absfile).name if absfile else str(profile.get('source') or ''),
               'type':str(profile.get('type') or 'IDML'),'profile':profile,'added_at':now,'updated_at':now}
        self.sample_library.append(entry)
        return entry, True
    def _migrate_legacy_sample(self,item,folder):
        if not isinstance(item,dict): return None
        profile=item.get('profile') if isinstance(item.get('profile'),dict) else None
        name=str(item.get('name') or '')
        stored_path=str(item.get('path') or '')
        spath=self._resolve_path(stored_path,folder) if stored_path else ''
        exists=bool(spath and os.path.isfile(spath))
        if (not profile or not profile.get('width_mm')) and exists:
            try:
                profile=sample_lib.analyze_sample(spath); profile['source']=name or profile.get('source','')
            except Exception:
                profile=None
        if not isinstance(profile,dict) or not profile.get('width_mm'): return None
        existing=self._find_library_by_file(spath) if exists else None
        if existing is None and not exists:
            summary=profile.get('summary') or ''
            legacy_name=name or profile.get('source') or 'Образец'
            for e in self.sample_library:
                if not e.get('file') and e.get('name')==legacy_name and (e.get('profile') or {}).get('summary')==summary:
                    existing=e; break
        if existing is not None: return existing
        entry,_=self._register_library_entry(profile,spath if exists else '',name=name or profile.get('source') or 'Образец',description='')
        return entry
    def _sample_summary(self,entry):
        return (entry.get('profile') or {}).get('summary') or ''
    def _sample_detail_text(self,entry):
        if not isinstance(entry,dict): return 'Профиль образца недоступен.'
        profile=entry.get('profile') if isinstance(entry.get('profile'),dict) else {}
        mg=profile.get('margins_mm') if isinstance(profile.get('margins_mm'),dict) else {}
        accent=profile.get('accent') if isinstance(profile.get('accent'),list) else []
        desc=(entry.get('description') or '').strip() or '— не заполнено (нажмите «Редактировать…»)'
        text=('Название: %s\nОписание: %s\n'
                'Файл: %s (%s) · страниц: %s · тип: %s\n'
                'Страница: %g×%g мм · поля: %g/%g/%g/%g мм · колонок: %s · межколонник: %g мм\n'
                'Заголовок: %g pt (%s) · текст: %g pt · акцент CMYK: [%s] · доля фото: %s\n'
                'Фото: %d (рамок: %d) · цитат: %d · блоков текста: %s' % (
            entry.get('name') or '—', desc, entry.get('file_name') or profile.get('source') or '—', entry.get('type') or profile.get('type') or '—', profile.get('pages','—'), profile.get('kind','—'),
            float(profile.get('width_mm') or 0), float(profile.get('height_mm') or 0),
            float(mg.get('top') or 0), float(mg.get('bottom') or 0), float(mg.get('left') or 0), float(mg.get('right') or 0),
            profile.get('columns','—'), float(profile.get('gutter_mm') or 0),
            float(profile.get('title_size') or 0), 'по центру' if str(profile.get('title_align')).lower()=='center' else 'слева',
            float(profile.get('body_size') or 0), ', '.join(str(int(round(x))) for x in accent) or '—', profile.get('photo_fraction','—'),
            len(profile.get('photo_boxes') or []), int((profile.get('counts') or {}).get('images') or 0),
            len(profile.get('quote_boxes') or []), (profile.get('counts') or {}).get('text_frames','—')))
        if profile.get('image_sample') or str(entry.get('type') or '').upper()=='IMAGE' or profile.get('type')=='IMAGE':
            sz=profile.get('image_size') or []
            sz_txt=('%d×%d px' % (int(sz[0]), int(sz[1]))) if isinstance(sz,list) and len(sz)>=2 else 'размер неизвестен'
            text+=('\nОбразец-картинка: %s (%s) — профиль построен по пропорциям картинки (широкий кадр — разворот 420×H, вертикальный — полоса W×420); '
                   'колонки, кегли и цвета — стандартные; используется как визуальный образец композиции.' % (sz_txt, profile.get('image_format') or '—'))
        return text
    def _refresh_sample_detail(self):
        source=getattr(self,'_sample_detail_source','project')
        if source=='library':
            sel=self.library_list.curselection() if hasattr(self,'library_list') else ()
            if sel and sel[0]<len(self.sample_library):
                self.sample_detail.set(self._sample_detail_text(self.sample_library[sel[0]])); return
        sel=self.sample_list.curselection() if hasattr(self,'sample_list') else ()
        if sel and sel[0]<len(self.samples):
            self.sample_detail.set(self._sample_detail_text(self.samples[sel[0]])); return
        if hasattr(self,'library_list'):
            lsel=self.library_list.curselection()
            if lsel and lsel[0]<len(self.sample_library):
                self.sample_detail.set(self._sample_detail_text(self.sample_library[lsel[0]])); return
        self.sample_detail.set('Выберите образец в базе или в списке проекта.')
    def _library_label(self,i,entry):
        in_project=any(s.get('id')==entry.get('id') for s in self.samples)
        mark='✓' if in_project else ' '
        name=entry.get('name') or entry.get('file_name') or 'Образец'
        suffix=' · шаблон' if entry.get('builtin') else ''
        return f'{mark} {i+1}. {name}{suffix} — {self._sample_summary(entry)}'
    def refresh_library(self,select=None):
        if not hasattr(self,'library_list'): return
        self._loading_library=True
        try:
            prev=list(self.library_list.curselection()); self.library_list.delete(0,'end')
            for i,e in enumerate(self.sample_library): self.library_list.insert('end',self._library_label(i,e))
            self.library_count.set(str(len(self.sample_library)))
            if self.sample_library:
                if select is None: select=prev[0] if prev else 0
                select=max(0,min(len(self.sample_library)-1,select))
                self.library_list.selection_set(select); self.library_list.see(select)
        finally:
            self._loading_library=False
    def refresh_samples(self,select=None):
        if not hasattr(self,'sample_list'): return
        self._loading_samples=True
        try:
            prev=list(self.sample_list.curselection()); self.sample_list.delete(0,'end')
            for i,e in enumerate(self.samples):
                self.sample_list.insert('end',f'{i+1}. {e.get("name") or "Образец"} — {self._sample_summary(e)}')
            self.sample_count.set(str(len(self.samples)))
            if self.samples:
                if select is None: select=prev[0] if prev and prev[0]<len(self.samples) else 0
                select=max(0,min(len(self.samples)-1,select))
                self.sample_list.selection_set(select); self.sample_list.see(select)
        finally:
            self._loading_samples=False
        self.refresh_library()
        self._refresh_sample_detail()
        self._sync_layout_mode_ui()
    def on_library_select(self,event=None):
        if getattr(self,'_loading_library',False): return
        self._sample_detail_source='library'; self._refresh_sample_detail()
    def on_sample_select(self,event=None):
        if getattr(self,'_loading_samples',False): return
        self._sample_detail_source='project'; self._refresh_sample_detail()
    def _apply_sample_geometry(self,profile):
        g=sample_lib.profile_geometry(profile)
        for k,v in [('kind',g['kind']),('width',g['width']),('height',g['height']),('columns',g['columns']),('margin',g['margin']),('gutter',g['gutter'])]:
            self.vars[k].set(str(v))
    # ---------- режим ИИ Арт-директора по образцу-картинке: макет повторяет образец ----------
    def _normalize_vision_layout(self,raw,spread=False):
        """Нормализует ответ ИИ-зрения по образцу-картинке в единый вид:
        title_boxes [{x,y,w,h, role: 'headline'|'deck'|'heading', text?}], text_boxes, photo_boxes, title_color.
        Понимает новый формат (headline, deck, headings с текстом рубрик) и старый (titles/headings без ролей);
        координаты в долях 0..1 и процентах 0..100, словари {x,y,w,h} и списки [x,y,w,h]; отбрасывает мелкие/некорректные области.
        spread=True — образец-разворот из двух страниц: рубрики блоков читаются постранично (сначала левая половина
        сверху вниз и слева направо, затем правая)."""
        if not isinstance(raw,dict): return None
        def num(v):
            if isinstance(v,bool): return None
            if isinstance(v,(int,float)):
                try: return float(v)
                except Exception: return None
            m=re.search(r'-?\d+(?:[.,]\d+)?',str(v or '').replace(',','.'))
            if not m: return None
            try: return float(m.group())
            except Exception: return None
        def norm_box(x,y,w,h):
            if None in (x,y,w,h): return None
            if max(abs(x),abs(y),abs(w),abs(h))>1.5:
                x/=100.0; y/=100.0; w/=100.0; h/=100.0
            x=max(0.0,min(1.0,x)); y=max(0.0,min(1.0,y)); w=max(0.0,min(1.0-x,w)); h=max(0.0,min(1.0-y,h))
            if w<0.012 or h<0.008: return None
            return {'x':round(x,4),'y':round(y,4),'w':round(w,4),'h':round(h,4)}
        def parse_items(src,kind):
            if src is None: return []
            if isinstance(src,dict): src=[src]
            out=[]
            if not isinstance(src,list): return out
            for b in src:
                txt=''; sub=''; role=''; main=None
                if isinstance(b,dict):
                    box=norm_box(num(b.get('x')),num(b.get('y')),num(b.get('w',b.get('width'))),num(b.get('h',b.get('height'))))
                    txt=str(b.get('text') or b.get('title') or b.get('label') or b.get('name') or '').strip()
                    sub=str(b.get('sub') or b.get('subtitle') or b.get('subtext') or '').strip()
                    role=str(b.get('role') or '').strip().lower()
                    if 'main' in b: main=bool(b.get('main'))
                elif isinstance(b,(list,tuple)) and len(b)>=4:
                    box=norm_box(num(b[0]),num(b[1]),num(b[2]),num(b[3]))
                else:
                    continue
                if not box: continue
                rec=dict(box)
                if txt: rec['text']=txt
                if sub: rec['sub']=sub
                r=role if role in ('headline','deck','heading') else (kind or 'heading')
                rec['role']=r
                if main is not None: rec['_main']=main
                out.append(rec)
            return out
        title_boxes=[]
        # новый формат: headline / deck / headings (рубрики над блоками с текстом)
        new_format=any(k in raw for k in ('headline','headings','block_headings','deck','subheadline'))
        if new_format:
            title_boxes+=parse_items(raw.get('headline'),'headline')
            deck_src=raw.get('deck') if raw.get('deck') is not None else raw.get('subheadline')
            if isinstance(deck_src,list):
                title_boxes+=parse_items(deck_src,'deck')
            elif deck_src: title_boxes+=parse_items(deck_src,'deck')
            hs=raw.get('headings') if raw.get('headings') is not None else raw.get('block_headings')
            title_boxes+=parse_items(hs,'heading')
        # старый/упрощённый формат: titles [/ title_boxes] без ролей — самый крупный по площади становится главным заголовком
        legacy_titles=raw.get('titles') if raw.get('titles') is not None else raw.get('title_boxes')
        if legacy_titles is not None and not new_format:
            items=parse_items(legacy_titles,'heading')
            if items:
                areas=[b['w']*b['h'] for b in items]
                max_i=max(range(len(items)),key=lambda k:areas[k])
                for k,b in enumerate(items):
                    if b.pop('_main',None) is True:
                        b['role']='headline'
                    elif b.get('role') not in ('headline','deck','heading'):
                        b['role']='heading'
                    elif k==max_i and not any(x.get('role')=='headline' for x in items):
                        b['role']='headline'
                if not any(b.get('role')=='headline' for b in items):
                    items[max_i]['role']='headline'
                title_boxes+=items
        for b in title_boxes: b.pop('_main',None)
        if title_boxes and not any(b.get('role')=='headline' for b in title_boxes):
            mi=max(range(len(title_boxes)),key=lambda k:title_boxes[k]['w']*title_boxes[k]['h'])
            title_boxes[mi]['role']='headline'
        mains=sorted([b for b in title_boxes if b.get('role')=='headline'],key=lambda b:(b['y'],b['x']))
        decks=sorted([b for b in title_boxes if b.get('role')=='deck'],key=lambda b:(b['y'],b['x']))
        rubs=self._order_heading_boxes([b for b in title_boxes if b.get('role') not in ('headline','deck')],spread=spread)
        title_boxes=mains+decks+rubs
        texts=parse_items(raw.get('texts') if raw.get('texts') is not None else raw.get('text_boxes'),'')
        for b in texts: b.pop('text',None); b.pop('_main',None); b.pop('role',None)
        photos=parse_items(raw.get('photos') if raw.get('photos') is not None else raw.get('photo_boxes'),'')
        for b in photos: b.pop('text',None); b.pop('_main',None); b.pop('role',None)
        photos.sort(key=lambda b:(b['y'],b['x'])); texts.sort(key=lambda b:(round(b['y']*50),b['x']))
        # рамка-плашка подзаголовка (deck) и главный заголовок уже выводятся отдельными рамками — если ИИ вернул их же
        # в texts, не создаём поверх них дублирующую текстовую колонку
        if texts and (mains or decks):
            kept=[]
            for t in texts:
                cx=t['x']+t['w']/2.0; cy=t['y']+t['h']/2.0; dup=False
                for r in (decks+mains):
                    if (r['x']-0.01)<=cx<=(r['x']+r['w']+0.01) and (r['y']-0.01)<=cy<=(r['y']+r['h']+0.01) and (t['w']*t['h'])<=1.6*(r['w']*r['h']):
                        dup=True; break
                if not dup: kept.append(t)
            texts=kept
        if not (title_boxes or texts or photos): return None
        for b in texts+photos:
            b.pop('sub',None)
        def cmyk(v):
            if isinstance(v,dict):
                v=[v.get('c'),v.get('m'),v.get('y'),v.get('k')]
            if isinstance(v,(list,tuple)) and len(v)==4:
                try: return [int(round(max(0.0,min(100.0,float(x))))) for x in v]
                except Exception: return None
            return None
        color=cmyk(raw.get('title_color'))
        n_head=sum(1 for b in title_boxes if b.get('role')=='headline'); n_deck=sum(1 for b in title_boxes if b.get('role')=='deck'); n_rub=sum(1 for b in title_boxes if b.get('role')=='heading')
        return {'schema':3,'title_boxes':title_boxes,'text_boxes':texts,'photo_boxes':photos,'columns':len(texts),'title_color':color or [0,0,0,100],
                'title_first_color':cmyk(raw.get('title_first_color')),'heading_color':cmyk(raw.get('heading_color')),'heading_color2':cmyk(raw.get('heading_color2')),
                'subhead_color':cmyk(raw.get('subhead_color')),'deck_bg':cmyk(raw.get('deck_bg')),'deck_color':cmyk(raw.get('deck_color')),
                'text_color':[0,0,0,100],'size_px':[],'source':'ai',
                'summary':'макет по образцу (ИИ): заголовков: %d, подзаголовков: %d, рубрик блоков: %d, текстовых колонок: %d, фото из образца: %d'%(n_head,n_deck,n_rub,len(texts),len(photos))}
    def _extract_brief_headings(self,text):
        """Короткие темы/рубрики из задания проекта (общего задания) — запасной источник названий блоков,
        если ИИ-зрение не вернуло текст рубрик образца."""
        out=[]
        for raw in str(text or '').splitlines():
            s=' '.join(str(raw).replace('\u00a0',' ').split()).strip(' -–—•\t.,;')
            if not s or len(s)>70: continue
            if re.search(r'\bполоса\b|полосы|знак|фото|рубл|декабр|ноябр|январ|феврал|март|апрел|\bмая\b|июн|июл|август|сентябр|октябр|сдач|вычитк|вёрстк|верстк|типограф|развозк|разъезд|смена|смены|планирование|тема выпуска|тема\s*\|',s,re.I): continue
            head=s.split('|')[0].strip(' -–—•\t.,;')
            if not head or len(head)<3 or len(head)>44: continue
            low=head.lower()
            if low in [x.lower() for x in out]: continue
            out.append(head)
        return out[:60]
    def _order_heading_boxes(self,boxes,spread=False):
        """Рубрики над блоками в порядке чтения газетной полосы/разворота: ряды сверху вниз, внутри ряда — слева направо.
        Рубрики одного ряда группируются по близости y (допуск зависит от высоты рамки): ИИ-зрение возвращает y
        соседних рубрик с разбросом в несколько десятых процента, и простая сортировка по y перемешала бы колонки.
        Для разворота (spread=True) страницы читаются по очереди: сначала все ряды левой половины (центр рамки левее 0.5),
        затем правой — как в газетном развороте (стр. 2, затем стр. 3)."""
        items=[b for b in (boxes or []) if isinstance(b,dict)]
        if len(items)<=1: return items
        heights=sorted(max(float(b.get('h') or 0),1e-6) for b in items)
        tol=max(0.02,min(0.06,heights[len(heights)//2]*1.6))
        def order_rows(group):
            rows=[]
            for b in sorted(group,key=lambda z:float(z.get('y') or 0)):
                by=float(b.get('y') or 0); hit=None
                for row in rows:
                    if abs(by-row['y0'])<=tol: hit=row; break
                if hit is None: rows.append({'y0':by,'items':[b]})
                else: hit['items'].append(b)
            res=[]
            for row in sorted(rows,key=lambda r:r['y0']):
                res.extend(sorted(row['items'],key=lambda z:(float(z.get('x') or 0),float(z.get('y') or 0))))
            return res
        if spread:
            left=[b for b in items if float(b.get('x') or 0)+float(b.get('w') or 0)/2.0<0.5]
            right=[b for b in items if float(b.get('x') or 0)+float(b.get('w') or 0)/2.0>=0.5]
            return order_rows(left)+order_rows(right)
        return order_rows(items)
    def _split_article_blocks(self,rows):
        """Размечает строки статьи для макета по образцу-картинке: короткие строки-рубрики над блоками («Урожай года»)
        получают kind 'heading' (их текст ставится в рамки рубрик над блоками), следующие за ними короткие подзаголовки
        («14 миллионов тонн зерна…») — kind 'sub' (цветная полужирная строка в начале текста блока), остальные — 'body'.
        Если в статье уже есть явные подзаголовки (## … / kind 'sub'), они считаются рубриками блоков.
        Возвращает (rows, headings, blocks, intro): blocks — [{'heading','deck','paras'}], intro — абзацы до первой рубрики."""
        src=[dict(r) for r in (rows or []) if str((r or {}).get('text') or '').strip()]
        def is_heading(s):
            s=str(s or '').strip()
            if not s or len(s)>34: return False
            if not re.match(r'^[A-Za-zА-Яа-яЁё«"“]',s): return False
            if re.search(r'[.!?…:;]$',s): return False
            return len(s.split())<=4
        def is_deck(s):
            s=str(s or '').strip()
            return bool(s) and len(s)<=120 and not re.search(r'[.!?…;]$',s)
        out=[]
        explicit=[r for r in src if r.get('kind')=='sub']
        if len(explicit)>=2:
            for r in src:
                if r.get('kind')=='sub': r['kind']='heading'
                out.append(r)
        else:
            i=0; n=len(src)
            while i<n:
                r=src[i]; txt=str(r.get('text') or '').strip()
                if r.get('kind')!='sub' and is_heading(txt) and i+1<n:
                    nxt=str(src[i+1].get('text') or '').strip()
                    if is_deck(nxt) or len(nxt)>=120:
                        r['kind']='heading'; out.append(r); i+=1
                        if i<n and src[i].get('kind')!='sub':
                            t2=str(src[i].get('text') or '').strip()
                            after_long=(i+1<n and len(str(src[i+1].get('text') or '').strip())>=120)
                            if is_deck(t2) and len(t2)<=100 and (after_long or i+1==n):
                                src[i]['kind']='sub'; out.append(src[i]); i+=1
                        continue
                out.append(r); i+=1
        headings=[]; blocks=[]; intro=[]; cur=None
        for r in out:
            txt=str(r.get('text') or '').strip()
            if not txt: continue
            if r.get('kind')=='heading':
                cur={'heading':txt,'deck':'','paras':[]}; blocks.append(cur); headings.append(txt)
            elif cur is None:
                intro.append(txt)
            elif r.get('kind')=='sub' and not cur['deck'] and not cur['paras']:
                cur['deck']=txt
            else:
                cur['paras'].append(txt)
        return out, headings, blocks, intro
    def _split_block_headings(self,rows):
        """Совместимость: (rows, headings) из _split_article_blocks."""
        out, headings, _blocks, _intro = self._split_article_blocks(rows)
        return out, headings
    def _associate_text_boxes(self,headings,tboxes,spread=False):
        """Привязывает текстовые области образца к рубрикам над блоками: область относится к ближайшей рубрике
        над ней в той же колонке (горизонтальное перекрытие ≥ 45%, рубрика выше текста). Области без рубрики
        над ними (вводный абзац под плашкой, шапка и т. п.) идут во вводный текст.
        Возвращает (assigned: {номер рубрики: [индексы областей]}, intro: [индексы областей]) — внутри групп в порядке чтения."""
        assigned={i: [] for i in range(len(headings or []))}; intro=[]
        for ti,t in enumerate(tboxes or []):
            try:
                tx=float(t.get('x') or 0); ty=float(t.get('y') or 0); tw=float(t.get('w') or 0)
            except (TypeError,ValueError): continue
            best=-1; best_y=-1.0
            for hi,h in enumerate(headings or []):
                try:
                    hx=float(h.get('x') or 0); hy=float(h.get('y') or 0); hw=float(h.get('w') or 0); hh=float(h.get('h') or 0)
                except (TypeError,ValueError): continue
                if spread:
                    if (1 if tx+tw/2.0>=0.5 else 0)!=(1 if hx+hw/2.0>=0.5 else 0): continue
                ox=max(0.0,min(tx+tw,hx+hw)-max(tx,hx)); overlap=ox/max(1e-6,min(tw,hw))
                if overlap<0.45: continue
                if hy>ty+0.005: continue
                if hy>best_y: best_y=hy; best=hi
            if best>=0: assigned[best].append(ti)
            else: intro.append(ti)
        def order(idxs):
            if len(idxs)<=1: return idxs
            sub=[dict(tboxes[ti],_i=ti) for ti in idxs]
            return [b['_i'] for b in self._order_heading_boxes(sub,spread=spread)]
        for hi in assigned: assigned[hi]=order(assigned[hi])
        return assigned, order(intro)
    def _heading_tokens(self,s):
        """Токены текста для сравнения рубрик/подзаголовков: слова длиннее 2 букв, первые 5 букв слова (грубый стемминг)."""
        s=str(s or '').lower().replace('ё','е'); out=set()
        for w in re.findall(r'[a-zа-я0-9]+',s):
            if len(w)<=2: continue
            out.add(w[:5] if len(w)>5 else w)
        return out
    def _text_sim(self,a,b):
        ta=self._heading_tokens(a); tb=self._heading_tokens(b)
        if not ta or not tb: return 0.0
        return len(ta&tb)/float(len(ta|tb))
    def _classify_heading_boxes(self,heading_boxes,blocks):
        """Отделяет рубрики блоков от подзаголовков блоков среди областей headings, которые вернуло ИИ-зрение
        (модель часто возвращает и рубрику «УРОЖАЙ ГОДА», и синий подзаголовок под ней «14 млн т зерна…» отдельными
        областями headings): если текст области сильнее похож на подзаголовок какого-либо блока статьи, чем на его
        рубрику, это область подзаголовка (role='subhead', поле _block — номер блока статьи), иначе — рубрика.
        Рубрикам привязывается sub — текст подзаголовка их блока (для сравнения при сопоставлении).
        Возвращает (rubrics, subheads, sub_by_block)."""
        rubrics=[]; subs=[]; sub_by_block={}
        for b in heading_boxes or []:
            txt=str(b.get('text') or '')
            best_h=(0.0,-1); best_d=(0.0,-1)
            for bi,blk in enumerate(blocks or []):
                sh=self._text_sim(txt,blk.get('heading') or '')
                if sh>best_h[0]: best_h=(sh,bi)
                sd=self._text_sim(txt,blk.get('deck') or '')
                if sd>best_d[0]: best_d=(sd,bi)
            if best_d[0]>=0.4 and best_d[0]>best_h[0]+0.05:
                rec=dict(b); rec['role']='subhead'; rec['_block']=best_d[1]; subs.append(rec)
                if best_d[1] not in sub_by_block and txt.strip(): sub_by_block[best_d[1]]=txt.strip()
            else:
                rubrics.append(dict(b))
        for rb in rubrics:
            txt=str(rb.get('text') or ''); bi=-1; best=0.0
            for k,blk in enumerate(blocks or []):
                sh=self._text_sim(txt,blk.get('heading') or '')
                if sh>best: best=sh; bi=k
            st=sub_by_block.get(bi) if best>=0.2 else None
            if st: rb['sub']=st
            elif not str(rb.get('sub') or '').strip(): rb.pop('sub',None)
        return rubrics, subs, sub_by_block
    def _make_sub_box(self,rubric,tbox,photos,spread=False):
        """Область подзаголовка блока, когда ИИ-зрение вернуло только рубрику (с текстом sub), без отдельной области
        subhead: промежуток между рубрикой и текстовой областью блока (по ширине — до ближайшего фото в этой полосе,
        чтобы подзаголовок не залезал на фото; для разворота — в пределах своей страницы)."""
        try:
            hx=float(rubric.get('x') or 0); hy=float(rubric.get('y') or 0); hw=float(rubric.get('w') or 0); hh=float(rubric.get('h') or 0)
            tx=float(tbox.get('x') or 0); ty=float(tbox.get('y') or 0); tw=float(tbox.get('w') or 0)
        except (TypeError,ValueError):
            return None
        top=hy+hh+0.002; bottom=ty-0.002; height=bottom-top
        if height<0.016: return None
        x0=hx; limit=min(1.0,tx+tw)
        if spread and (hx+hw/2.0)<0.5: limit=min(limit,0.496)
        for ph in photos or []:
            try:
                px=float(ph.get('x') or 0); py=float(ph.get('y') or 0); pw=float(ph.get('w') or 0); phh=float(ph.get('h') or 0)
            except (TypeError,ValueError): continue
            if py>=bottom or py+phh<=top: continue
            if px>=x0+0.01 and px<limit: limit=px-0.002
        avail=limit-x0
        width=avail if avail>=hw*0.6 else min(max(hw,0.05),tx+tw-x0)
        if width<0.03: return None
        return {'x':round(x0,4),'y':round(top,4),'w':round(width,4),'h':round(height,4),'role':'subhead'}
    def _match_blocks_to_headings(self,blocks,heading_boxes):
        """Сопоставляет блоки статей с рубриками образца по похожести текста: текст рубрики и подзаголовка блока,
        прочитанный ИИ-зрением с образца (headings[].text / headings[].sub), сравнивается с рубрикой и подзаголовком
        блока статьи (первые 5 букв слов, коэффициент Жаккара). Похожие пары закрепляются (лучшие совпадения первыми),
        оставшиеся блоки и рубрики распределяются по порядку чтения. Возвращает {номер рубрики: номер блока}."""
        n=len(heading_boxes or []); m=len(blocks or [])
        assigned={}
        if m<=0 or n<=0: return assigned
        sample_texts=[str(b.get('text') or '').strip() for b in heading_boxes]
        sample_subs=[str(b.get('sub') or '').strip() for b in heading_boxes]
        if not any(sample_texts) and not any(sample_subs):
            for k in range(min(m,n)): assigned[k]=k
            return assigned
        def score(bi,hi):
            sc=self._text_sim(blocks[bi].get('heading') or '',sample_texts[hi])
            if sample_subs[hi]: sc+=0.5*self._text_sim(blocks[bi].get('deck') or '',sample_subs[hi])
            return sc
        pairs=[]
        for bi in range(m):
            for hi in range(n):
                sc=score(bi,hi)
                if sc>=0.2: pairs.append((sc,bi,hi))
        pairs.sort(key=lambda z:(-z[0],z[1],z[2]))
        used_b=set(); used_h=set()
        for sc,bi,hi in pairs:
            if bi in used_b or hi in used_h: continue
            assigned[hi]=bi; used_b.add(bi); used_h.add(hi)
        rem_b=[bi for bi in range(m) if bi not in used_b]
        rem_h=[hi for hi in range(n) if hi not in used_h]
        for bi,hi in zip(rem_b,rem_h):
            assigned[hi]=bi; used_b.add(bi); used_h.add(hi)
        return assigned
    def _image_sample_layout(self,sample,ai_state=None,log_folder=None,photo_text_mode='ai'):
        """Разметка образца-картинки (области заголовков, текста-колонок, фото) и вырезание фото из образца.
        Если включён ИИ и есть ключ OpenAI/OpenRouter — сначала ИИ-зрение (ask_vision_layout); иначе/при ошибке — локальная
        эвристика analyze_image_layout. Результат кэшируется в <папка проекта>/image_samples/<ключ>/ (layout.json + photo_N.png).
        photo_text_mode — что делать с текстом образца на фото: 'ai' (ИИ-закрашивание фоном), 'local' (локальное
        размытие, только по явному выбору), 'none' (не удалять текст с фото)."""
        mode=str(photo_text_mode or 'ai').strip().lower()
        if mode not in ('ai','local','none'): mode='ai'
        path=pathlib.Path(str((sample or {}).get('file') or ''))
        if not path.is_file(): raise ValueError('Файл образца-картинки не найден: '+(str(path) or '—'))
        try:
            st=path.stat(); key=hashlib.md5((os.path.normcase(os.path.abspath(str(path)))+'|'+str(int(st.st_mtime_ns))+'|'+str(int(st.st_size))).encode('utf-8')).hexdigest()[:12]
        except OSError:
            key=hashlib.md5(str(path).encode('utf-8')).hexdigest()[:12]
        parent=self._export_parent_dir() or (pathlib.Path(self.project_dir) if getattr(self,'project_dir',None) else DATA)
        base=pathlib.Path(parent)/'image_samples'/key; layout_path=base/'layout.json'
        cached=None
        if layout_path.is_file():
            try:
                data=read_json(layout_path,None)
                crops=data.get('crops') or [] if isinstance(data,dict) else []
                if isinstance(data,dict) and data.get('layout') and all(pathlib.Path(c).is_file() for c in crops) and int(data.get('schema') or (data.get('layout') or {}).get('schema') or 0)>=3: cached=data
            except Exception:
                cached=None
        want_ai=bool(ai_state and ai_state.get('requested') and ai_state.get('active'))
        try: spread=(sample_lib.profile_geometry((sample or {}).get('profile') or {}).get('kind')=='Разворот')
        except Exception: spread=False
        def finalize(data):
            # фото пересоздаются, если кэш старый (crops_clean < 3) или выбран другой вариант «Текст на фото образца»;
            # разметка берётся из кэша, ИИ-зрение повторно не вызывается
            try:
                if int(data.get('crops_clean') or 0)<3 or str(data.get('crops_mode') or '')!=mode:
                    lay=data.get('layout') or {}
                    base_dir=pathlib.Path(data.get('base') or base)
                    crops,extra=self._crop_sample_photos(path,lay,base_dir,ai_state=ai_state if want_ai else None,log_folder=log_folder,text_mode=mode)
                    data['crops']=crops; data['crops_clean']=extra.get('crops_clean',3); data['crops_mode']=mode
                    data['layout']=lay
                    try: write_json(layout_path,data)
                    except Exception: pass
            except Exception:
                pass
            return data
        if cached is not None:
            src=str((cached.get('layout') or {}).get('source') or cached.get('source') or 'heuristic')
            if src=='ai' or not want_ai: return finalize(cached)
        if want_ai:
            for provider in list(ai_state.get('order') or []):
                if provider=='deepseek' or provider not in (ai_state.get('active') or []): continue
                k=ai_state.get('keys') or {}; keyv=k.get(provider); model=(ai_state.get('chosen_models') or {}).get(provider)
                if not keyv: continue
                ptitle=PROVIDER_LABELS[provider]
                self.status.set(f'Анализ образца-картинки (ИИ): {ptitle} / {model}…')
                try: self.w.update_idletasks()
                except Exception: pass
                if log_folder is not None: self.log_ai(log_folder,f'анализ образца-картинки: запрос {ptitle} / {model}')
                try:
                    raw=ai_api.ask_vision_layout(str(path),model,keyv,provider=provider)
                    lay=self._normalize_vision_layout(raw,spread=spread)
                    if lay is None: raise ValueError('ИИ не вернул области макета')
                    lay['source']='ai'; lay['provider']=provider; lay['model']=model
                    lay=self._merge_local_colors(lay,path)
                    base.mkdir(parents=True,exist_ok=True)
                    crops,extra=self._crop_sample_photos(path,lay,base,ai_state=ai_state,log_folder=log_folder,text_mode=mode)
                    data={'schema':3,'crops_clean':extra.get('crops_clean',3),'crops_mode':mode,'sample':str(path),'sample_name':str((sample or {}).get('name') or path.stem),'layout':lay,'crops':crops,'base':str(base),'source':'ai'}
                    try: write_json(layout_path,data)
                    except Exception: pass
                    if log_folder is not None: self.log_ai(log_folder,f'анализ образца-картинки: {ptitle} вернул области: заголовков {len(lay["title_boxes"])}, колонок {len(lay["text_boxes"])}, фото {len(lay["photo_boxes"])}')
                    return data
                except Exception as e:
                    if log_folder is not None:
                        msg=str(e) if isinstance(e,ai_api.AIError) else f'{type(e).__name__}: {e}'
                        self.log_ai(log_folder,f'анализ образца-картинки: {ptitle} недоступен ({msg}); пробуем дальше / локальный разбор')
            if log_folder is not None: self.log_ai(log_folder,'анализ образца-картинки: ИИ-зрение недоступно — используется локальный разбор картинки (эвристика)')
        analysis=sample_lib.analyze_image_layout(str(path)); analysis['source']='heuristic'
        analysis=self._merge_local_colors(analysis,path)
        base.mkdir(parents=True,exist_ok=True)
        crops,extra=self._crop_sample_photos(path,analysis,base,ai_state=ai_state,log_folder=log_folder,text_mode=mode)
        analysis['schema']=3
        data={'schema':3,'crops_clean':extra.get('crops_clean',3),'crops_mode':mode,'sample':str(path),'sample_name':str((sample or {}).get('name') or path.stem),'layout':analysis,'crops':crops,'base':str(base),'source':'heuristic'}
        try: write_json(layout_path,data)
        except Exception: pass
        return data
    def _image_models_for(self,provider,keyv):
        """Модели провайдера с выводом изображений (кэш на время запуска): OpenRouter — /models?output_modalities=image,
        OpenAI — gpt-image-1 и т. п. Используются, когда выбранная пользователем модель не умеет редактировать картинки."""
        cache=getattr(self,'_image_models_cache',None)
        if cache is None: cache={}; self._image_models_cache=cache
        if provider not in cache:
            try: cache[provider]=list(ai_api.list_image_models(keyv,provider))
            except Exception: cache[provider]=[]
        return cache[provider]
    def _ai_clean_sample(self,path,base,ai_state,log_folder=None):
        """ИИ-удаление всего текста с картинки-образца: модель, редактирующая изображения (ai.remove_text_ai), закрашивает
        буквы и плашки фоновым изображением и возвращает очищенную картинку — она сохраняется в base/sample_clean.png.
        Для каждого провайдера (OpenAI/OpenRouter, DeepSeek пропускается): сначала выбранная пользователем модель; если
        она не поддерживает вывод изображений (HTTP 404 «No endpoints found that support the requested output
        modalities», ответ без картинки и т. п.) — автоматически подбираются модели этого провайдера с выводом
        изображений (ai.list_image_models; для OpenRouter — /models?output_modalities=image) и пробуются по порядку
        (до 3 моделей). Провайдер с ошибкой баланса/квоты, ключа или сети пропускается. Возвращает (clean_path|None, provider, model)."""
        if not (ai_state and ai_state.get('requested') and ai_state.get('active')): return None,'',''
        out=base/'sample_clean.png'
        for provider in list(ai_state.get('order') or []):
            if provider=='deepseek' or provider not in (ai_state.get('active') or []): continue
            keyv=(ai_state.get('keys') or {}).get(provider); chosen=(ai_state.get('chosen_models') or {}).get(provider)
            if not keyv or not chosen: continue
            ptitle=PROVIDER_LABELS[provider]
            cands=[chosen]; tried=set(); discovered=False; attempts=0; idx=0
            while idx<len(cands) and attempts<4:
                model=cands[idx]; idx+=1
                if not model or model in tried: continue
                tried.add(model); attempts+=1
                self.status.set(f'Очистка образца от текста (ИИ): {ptitle} / {model}…')
                try: self.w.update_idletasks()
                except Exception: pass
                if log_folder is not None: self.log_ai(log_folder,f'очистка образца от текста (ИИ): запрос {ptitle} / {model}')
                try:
                    data_bytes,mime=ai_api.remove_text_ai(str(path),model,keyv,provider=provider)
                    base.mkdir(parents=True,exist_ok=True); out.write_bytes(data_bytes)
                    try:
                        from PIL import Image
                        with Image.open(str(out)) as chk: chk.verify()
                    except Exception as bad:
                        try: out.unlink()
                        except Exception: pass
                        raise ai_api.AIError(f'ИИ вернул не изображение: {bad}',502)
                    if log_folder is not None: self.log_ai(log_folder,f'очистка образца от текста (ИИ): {ptitle} / {model} вернул очищенное изображение ({len(data_bytes)} байт, {mime})')
                    return out,provider,model
                except Exception as e:
                    msg=str(e) if isinstance(e,ai_api.AIError) else f'{type(e).__name__}: {e}'
                    low=msg.lower(); code=getattr(e,'code',None)
                    if log_folder is not None: self.log_ai(log_folder,f'очистка образца от текста (ИИ): {ptitle} / {model} недоступен ({msg}); пробуем дальше / без очистки')
                    if isinstance(e,(ai_api.AIBalanceError,ai_api.AIRateLimitError,ai_api.AIAuthError,ai_api.AINetworkError)):
                        break   # баланс/квота/лимит/ключ/сеть — другие модели этого провайдера не помогут
                    if not isinstance(e,ai_api.AIError) or isinstance(e,ai_api.AIResponseError):
                        no_img=(code==502) or ('не вернула изображение' in low)
                    else:
                        no_img=(code in (400,404,422,502)) or ('modalities' in low) or ('no endpoints' in low) or ('не найден' in low) or ('не поддерживает' in low) or ('не вернула изображение' in low)
                    if no_img and not discovered:
                        discovered=True
                        models=[m for m in self._image_models_for(provider,keyv) if m not in tried]
                        if log_folder is not None:
                            if models: self.log_ai(log_folder,f'очистка образца от текста (ИИ): {ptitle} — модели с выводом изображений: '+', '.join(models[:6])+'; пробуем их для закрашивания текста')
                            else: self.log_ai(log_folder,f'очистка образца от текста (ИИ): {ptitle} — модели с выводом изображений не найдены')
                        for m in models[:3]: cands.append(m)
                        continue
                    if no_img: continue
                    break
        return None,'',''
    def _crop_sample_photos(self,path,layout,base,ai_state=None,log_folder=None,text_mode='ai'):
        """Вырезает фото из образца с учётом выбранного варианта «Текст на фото образца» (text_mode):
          'ai'    — ИИ-редактирование образца (remove_text_ai: буквы закрашиваются фоновым изображением), очищенная
                    картинка кэшируется (clean_image) и переиспользуется; если ИИ недоступен/выключен/не вернул картинку —
                    фото берутся из исходного образца КАК ЕСТЬ: текст не удаляется и фон НЕ размывается;
          'local' — локальное закрашивание текстовых областей (эвристика, размытие) — только по явному выбору;
          'none'  — не удалять текст с фото: фото из исходного образца без очистки.
        Поля разметки: photo_text_mode, cleaned_photos (индексы фото, где текст удалён), clean_source ('ai'/'local'/'none'),
        clean_provider/clean_model/clean_image (кэш очищенной ИИ картинки). Возвращает (crops, {'crops_clean':3, 'crops_mode':mode})."""
        mode=str(text_mode or 'ai').strip().lower()
        if mode not in ('ai','local','none'): mode='ai'
        clean_path=None; cprov=''; cmodel=''
        if mode=='ai':
            try:
                old_img=pathlib.Path(str(layout.get('clean_image') or ''))
                if str(layout.get('clean_image') or '') and old_img.is_file() and layout.get('clean_provider'):
                    clean_path=old_img; cprov=str(layout.get('clean_provider') or ''); cmodel=str(layout.get('clean_model') or '')
            except Exception:
                clean_path=None
            if clean_path is None and ai_state is not None:
                clean_path,cprov,cmodel=self._ai_clean_sample(path,base,ai_state,log_folder=log_folder)
            if clean_path:
                layout['clean_provider']=cprov; layout['clean_model']=cmodel; layout['clean_image']=str(clean_path)
            elif log_folder is not None:
                self.log_ai(log_folder,'очистка образца от текста (ИИ): недоступна — фото используются как есть, текст на фото не удаляется (локальное размытие не применяется)')
        ink=sample_lib.layout_ink_boxes(layout,pad=0.02)
        if mode=='none' or (mode=='ai' and not clean_path):
            ink_for_crop=None; clean_mode='local'   # без очистки: кропы из исходного образца как есть
        else:
            ink_for_crop=ink; clean_mode='ai' if clean_path else 'local'
        src=clean_path or path
        crops,cleaned=sample_lib.crop_image_sample_ex(str(src),layout.get('photo_boxes') or [],base,ink_for_crop,clean_mode=clean_mode)
        cleaned_idx=[i for i,f in enumerate(cleaned) if f]
        layout['cleaned_photos']=cleaned_idx
        layout['photo_text_mode']=mode
        if clean_path:
            layout['clean_source']='ai'
        elif mode=='local' and cleaned_idx:
            layout['clean_source']='local'
        else:
            layout['clean_source']='none'
        if log_folder is not None:
            if clean_path and cleaned_idx:
                self.log_ai(log_folder,'очистка фото от текста образца: фото вырезаны из очищенного ИИ образца (текст был на %d из %d фото)' % (len(cleaned_idx),len(cleaned)))
            elif clean_path:
                self.log_ai(log_folder,'очистка фото от текста образца: фото вырезаны из очищенного ИИ образца (текста на фото не было)')
            elif mode=='local' and cleaned_idx:
                self.log_ai(log_folder,'очистка фото от текста образца: удалены фрагменты текста на %d из %d фото (локальное закрашивание)' % (len(cleaned_idx),len(cleaned)))
            elif mode=='none':
                self.log_ai(log_folder,'очистка фото от текста образца: не выполняется (выбрано «Не удалять текст с фото») — фото из образца как есть')
            else:
                self.log_ai(log_folder,'очистка фото от текста образца: не выполнялась — ИИ-закрашивание недоступно, текст на фото образца остался')
        return crops,{'crops_clean':3,'crops_mode':mode}
    def _merge_local_colors(self,lay,path):
        """Дополняет цвета разметки образца локальными замерами по картинке (samples.detect_layout_colors):
        цвет подзаголовков блоков (на образце — синий), рубрик и их второго цвета, плашки под главным заголовком,
        главного заголовка (в т. ч. двухцветного) — если ИИ их не вернул или вернул чёрный title_color при цветном заголовке."""
        try: cols=sample_lib.detect_layout_colors(str(path),lay)
        except Exception: cols={}
        if not cols: return lay
        if cols.get('title_first_color') and cols.get('title_color'):
            # двухцветный главный заголовок образца (например, «Вспомнить все:» красным, продолжение синим):
            # замер по картинке точнее одного title_color от ИИ
            lay['title_first_color']=cols['title_first_color']; lay['title_color']=cols['title_color']
        elif cols.get('title_color'):
            cur=lay.get('title_color')
            try: cur_black=bool(cur) and [int(x) for x in cur]==[0,0,0,100]
            except Exception: cur_black=False
            if not cur or cur_black: lay['title_color']=cols['title_color']
        for k in ('heading_color','heading_color2','subhead_color','deck_bg','deck_color'):
            if cols.get(k) and not lay.get(k): lay[k]=cols[k]
        return lay
    def add_samples(self):
        """Читает файлы InDesign (INDD/INDT/IDML) и картинки образцов макета (JPG/PNG/TIFF/BMP/WEBP) и добавляет/обновляет образцы в общей базе (без добавления в проект)."""
        paths=filedialog.askopenfilenames(title='Добавить файлы в базу образцов (InDesign или картинки макетов)',filetypes=[('Образцы: InDesign и картинки','*.indd *.indt *.idml *.jpg *.jpeg *.jfif *.png *.tif *.tiff *.bmp *.webp'),('Образцы InDesign','*.indd *.indt *.idml'),('Картинки образцов (JPG, PNG, TIFF, BMP, WEBP)','*.jpg *.jpeg *.jfif *.png *.tif *.tiff *.bmp *.webp'),('InDesign','*.indd *.indt'),('IDML','*.idml'),('Все файлы','*.*')])
        if not paths: return
        added=0; updated=0; errors=[]; first_idx=None
        for path in paths:
            try:
                profile=sample_lib.analyze_sample(path)
            except Exception as e:
                errors.append(f'{pathlib.Path(path).name}: {e}'); continue
            entry,is_new=self._register_library_entry(profile,path)
            if is_new: added+=1
            else: updated+=1
            if first_idx is None: first_idx=self._library_index_by_id(entry['id'])
        if added or updated:
            self._save_library()
            self._sample_detail_source='library'
            self.refresh_library(select=first_idx)
            self.refresh_samples()
            parts=[f'добавлено в базу: {added}' if added else '',f'обновлено: {updated}' if updated else '',f'ошибок: {len(errors)}' if errors else '']
            self.status.set('База образцов — '+', '.join(p for p in parts if p)+'; выберите образцы и нажмите «← В проект»')
        if errors:
            messagebox.showwarning('База образцов','Не удалось разобрать файлы:\n'+'\n'.join(errors))
    def add_library_to_project(self,event=None):
        sel=self.library_list.curselection()
        if not sel:
            messagebox.showinfo('Образцы','Выберите образец в базе (можно несколько с Ctrl/Shift).'); return 'break'
        existing={s.get('id') for s in self.samples}; was_empty=not self.samples; added_entries=[]; skipped=0
        for row in sel:
            if row>=len(self.sample_library): continue
            entry=self.sample_library[row]
            if entry.get('id') in existing: skipped+=1; continue
            self.samples.append(entry); existing.add(entry.get('id')); added_entries.append(entry)
        if not added_entries:
            self.status.set('Выбранные образцы уже в проекте'); return 'break'
        if was_empty: self._apply_sample_geometry(added_entries[0].get('profile') or {})
        self._sample_detail_source='project'
        self.refresh_samples(select=len(self.samples)-1)
        status=f'В проект добавлено образцов: {len(added_entries)}'+(f'; уже были в проекте: {skipped}' if skipped else '')
        if was_empty: status+=f'; параметры макета применены по образцу: {added_entries[0].get("name") or ""}'
        self.status.set(status)
        return 'break'
    def refresh_library_entry(self):
        sel=self.library_list.curselection()
        if not sel or sel[0]>=len(self.sample_library):
            messagebox.showinfo('База образцов','Выберите образец в базе.'); return
        entry=self.sample_library[sel[0]]; file_path=entry.get('file') or ''
        if not file_path or not os.path.isfile(file_path):
            messagebox.showerror('База образцов','Файл образца не найден:\n'+(file_path or entry.get('file_name') or '—')+'\nПрофиль в базе сохранён и продолжает использоваться.'); return
        try:
            profile=sample_lib.analyze_sample(file_path)
        except Exception as e:
            messagebox.showerror('База образцов','Не удалось повторно разобрать файл:\n'+str(e)); return
        entry['profile']=profile; entry['type']=str(profile.get('type') or entry.get('type') or 'IDML'); entry['file_name']=pathlib.Path(file_path).name; entry['updated_at']=datetime.datetime.now().isoformat(timespec='seconds')
        self._save_library()
        self._sample_detail_source='library'; self.refresh_library(select=sel[0]); self.refresh_samples()
        self.status.set('Образец обновлён из файла: '+(entry.get('name') or entry.get('file_name') or ''))
    def _update_library_meta(self,entry_id,name=None,description=None):
        entry=self._library_entry_by_id(entry_id)
        if entry is None: return False
        if name is not None:
            new_name=str(name).strip()
            if new_name: entry['name']=new_name
        if description is not None: entry['description']=str(description).strip()
        entry['updated_at']=datetime.datetime.now().isoformat(timespec='seconds')
        self._save_library()
        self.refresh_samples()
        self.status.set('Образец сохранён: '+(entry.get('name') or ''))
        return True
    def edit_library_entry_dialog(self):
        sel=self.library_list.curselection(); entry=None
        if sel and sel[0]<len(self.sample_library): entry=self.sample_library[sel[0]]
        elif self.samples: entry=self.samples[0]
        if entry is None:
            messagebox.showinfo('База образцов','Сначала добавьте файлы в базу образцов или выберите запись.'); return
        dlg=tk.Toplevel(self.w); dlg.title('Редактировать образец'); dlg.transient(self.w); dlg.geometry('560x360'); dlg.minsize(440,300)
        body=ttk.Frame(dlg,padding=12); body.pack(fill='both',expand=True)
        ttk.Label(body,text='Название образца:',style='Card.TLabel').pack(anchor='w')
        name_var=tk.StringVar(value=entry.get('name') or ''); name_entry=ttk.Entry(body,textvariable=name_var); name_entry.pack(fill='x',pady=(2,8))
        ttk.Label(body,text='Описание (назначение, особенности вёрстки, для каких материалов использовать):',style='Card.TLabel').pack(anchor='w')
        desc_box=tk.Text(body,height=7,wrap='word',undo=True,bg=FIELD_BG,fg=TEXT,insertbackground=ACCENT,relief='flat',highlightthickness=1,highlightbackground=BORDER,highlightcolor=ACCENT,padx=8,pady=6,font=FONT)
        desc_box.pack(fill='both',expand=True,pady=(2,8)); desc_box.insert('1.0',entry.get('description') or '')
        ttk.Label(body,text=f'Файл: {entry.get("file_name") or "—"} · {self._sample_summary(entry)}',style='CardMuted.TLabel',wraplength=520,justify='left').pack(anchor='w')
        def save(event=None):
            self._update_library_meta(entry['id'],name_var.get(),desc_box.get('1.0','end-1c'))
            self._sample_detail_source='library'; self._refresh_sample_detail(); dlg.destroy(); return 'break'
        def cancel(event=None): dlg.destroy(); return 'break'
        btns=ttk.Frame(dlg,padding=(12,0,12,12)); btns.pack(fill='x')
        ttk.Button(btns,text='Сохранить',command=save,style='Accent.TButton').pack(side='right',padx=(6,0))
        ttk.Button(btns,text='Отмена',command=cancel,style='TButton').pack(side='right')
        dlg.bind('<Escape>',cancel); name_entry.bind('<Return>',save)
        dlg.grab_set(); name_entry.focus_set(); self.w.wait_window(dlg)
    def delete_library_entry(self):
        sel=self.library_list.curselection()
        if not sel or sel[0]>=len(self.sample_library): return
        i=sel[0]; entry=self.sample_library[i]; eid=entry.get('id')
        if entry.get('builtin') or entry.get('key')==NEWSPAPER_TEMPLATE_KEY or eid==NEWSPAPER_TEMPLATE_ID:
            messagebox.showinfo('База образцов','Встроенный шаблон газеты удалить нельзя. Его можно отредактировать, обновить из файла или заменить файлы шаблона в папке templates.'); return
        del self.sample_library[i]
        self.samples=[s for s in self.samples if s.get('id')!=eid]
        self._save_library()
        self._sample_detail_source='library'
        self.refresh_samples()
        self.refresh_library(select=min(i,len(self.sample_library)-1) if self.sample_library else None)
        self._refresh_sample_detail()
        self.status.set('Образец удалён из базы: '+(entry.get('name') or entry.get('file_name') or ''))
    def remove_sample(self):
        sel=self.sample_list.curselection()
        if not sel or sel[0]>=len(self.samples): return
        i=sel[0]; removed=self.samples[i]; name=removed.get('name') or ''; del self.samples[i]
        self._sample_detail_source='project'
        self.refresh_samples(min(i,len(self.samples)-1) if self.samples else None)
        self.status.set('Образец убран из проекта: '+name)
    def move_sample(self,delta):
        sel=self.sample_list.curselection()
        if len(sel)!=1: return
        i=sel[0]; j=i+delta
        if 0<=j<len(self.samples):
            self.samples[i],self.samples[j]=self.samples[j],self.samples[i]
            self._sample_detail_source='project'; self.refresh_samples(j)
    def clear_samples(self):
        if not self.samples: return
        self.samples=[]; self._sample_detail_source='project'; self.refresh_samples()
        self.status.set('Выбор образцов проекта очищен (записи в базе сохранены)')
    def apply_selected_sample(self):
        sel=self.sample_list.curselection()
        if not sel or sel[0]>=len(self.samples):
            messagebox.showinfo('Образцы','Выберите образец в списке «Образцы текущего проекта» (сначала добавьте его из базы кнопкой «← В проект»).'); return
        s=self.samples[sel[0]]; self._apply_sample_geometry(s.get('profile') or {})
        self.status.set('Параметры макета применены по образцу: '+str(s.get('name') or s.get('file_name') or ''))
    # ---------- текст образца на фото: выпадающий список «Текст на фото образца» ----------
    def _photo_text_mode(self):
        """Код выбранного варианта: 'ai' (ИИ-закрашивание фоном), 'local' (локальное размытие), 'none' (не удалять текст)."""
        try:
            idx=int(self.photo_text_box.current())
        except Exception:
            idx=0
        if idx<0 or idx>=len(PHOTO_TEXT_MODES): idx=0
        return PHOTO_TEXT_MODES[idx][0]
    def set_photo_text_mode(self,code):
        """Установить вариант обработки текста на фото образца (для загрузки проекта, настроек и тестов)."""
        code=str(code or 'ai').strip().lower()
        keys=[k for k,_t in PHOTO_TEXT_MODES]
        if code not in keys: code='ai'
        try:
            self.photo_text_box.current(keys.index(code))
        except Exception:
            pass
        return code
    def _on_photo_text_mode_changed(self,event=None):
        code=self._photo_text_mode(); label=PHOTO_TEXT_LABELS.get(code,'')
        self.status.set('Текст на фото образца: '+label)
        try:
            self.settings['photo_text_mode']=code
            write_json(SETTINGS,self.settings)
        except Exception:
            pass
        try:
            if self.project_dir: self.save_project(quiet=True)
        except Exception:
            pass
        return code
    # ---------- режим оформления: «по шаблону проекта» ИЛИ «по образцу» (или по настройкам макета) ----------
    def _layout_mode(self):
        if self.use_template.get(): return 'template'
        if self.use_samples.get(): return 'samples'
        return 'settings'
    def _on_layout_mode_changed(self):
        """Переключатель «Делать макет»: режимы взаимоисключающие — по шаблону проекта, по образцу или по настройкам макета."""
        mode=self.layout_mode.get()
        if mode=='template': self.use_template.set(True); self.use_samples.set(False)
        elif mode=='samples': self.use_template.set(False); self.use_samples.set(True)
        else: self.use_template.set(False); self.use_samples.set(False)
        self._on_samples_changed()
        if mode=='samples' and not self.samples:
            self.status.set('Режим «По образцу»: добавьте образцы в «Образцы текущего проекта» (ниже)')
    def _sync_layout_mode_ui(self):
        """Приводит переключатель режима, подсказку и строку о шаблоне в соответствие с флагами use_template/use_samples."""
        if not hasattr(self,'layout_mode'): return
        mode=self._layout_mode()
        try:
            if self.layout_mode.get()!=mode: self.layout_mode.set(mode)
        except Exception: pass
        hints={'template':'Газета копирует оформление шаблона из папки templates проекта. База образцов не используется.',
               'samples':'Газета строится по выбранным образцам из списка «Образцы текущего проекта» (ниже).',
               'settings':'Газета строится по размерам, колонкам и полям, указанным ниже (тип макета, размеры страницы, колонки, поля, межколонник, число вариантов).'}
        try:
            self.layout_mode_hint.set(hints.get(mode,''))
        except Exception: pass
        self._apply_mode_sections(mode)
        self._update_template_mode_info()
    def _apply_mode_sections(self,mode):
        """Показывает только элементы, относящиеся к выбранному режиму: «По шаблону проекта» — блок шаблона, «По образцу» — база и список образцов, «По настройкам макета» — параметры макета (перенесены сюда с отдельной вкладки)."""
        try:
            tb=getattr(self,'template_block',None); ss=getattr(self,'samples_section',None); mb=getattr(self,'mode_box',None); st=getattr(self,'settings_section',None)
            if mode=='template':
                if ss is not None and ss.winfo_manager(): ss.pack_forget()
                if st is not None and st.winfo_manager(): st.pack_forget()
                if tb is not None and not tb.winfo_manager(): tb.pack(fill='x',pady=(0,4),after=mb)
            elif mode=='samples':
                if tb is not None and tb.winfo_manager(): tb.pack_forget()
                if st is not None and st.winfo_manager(): st.pack_forget()
                if ss is not None and not ss.winfo_manager(): ss.pack(fill='both',expand=True,after=mb)
            else:
                if tb is not None and tb.winfo_manager(): tb.pack_forget()
                if ss is not None and ss.winfo_manager(): ss.pack_forget()
                if st is not None and not st.winfo_manager(): st.pack(fill='both',expand=True,after=mb)
        except Exception:
            pass
    def _update_template_mode_info(self):
        """Строка о текущем шаблоне проекта в блоке «Шаблон проекта (папка templates)» (файл, тип, размер, число страниц)."""
        if not hasattr(self,'template_info'): return
        try:
            folder=self._export_parent_dir()
            if folder is None:
                self.template_info.set('Проект не выбран — создайте или откройте проект; шаблон хранится в папке templates проекта.'); return
            self._ensure_project_templates(folder)
            dest=self._project_templates_dir(folder); prof,name=self._project_template_profile_info()
            clone=self._template_clone_source(); fname=clone.name if clone is not None else 'newspaper_template.idml'
            if self._is_default_project_template(dest): kind_txt='встроенный шаблон'
            else:
                info=self._template_source_info(dest); src=str(info.get('source_name') or '')
                kind_txt='пользовательский шаблон'+((' — '+src) if src else '')
            w=prof.get('width_mm'); h=prof.get('height_mm')
            try: dims=f'{float(w):g}×{float(h):g} мм'
            except Exception: dims='размер ?'
            pages=prof.get('pages','?'); k=str(prof.get('kind') or '')
            info_txt=f'templates\\{fname} · {kind_txt} · {dims} · стр.: {pages}'+(f' · {k}' if k else '')
            lw=self._template_links_warning()
            if lw: info_txt+=' · ВНИМАНИЕ: папка Links шаблона не найдена — нажмите «Шаблон INDD…» и выберите файл шаблона заново'
            self.template_info.set(info_txt)
        except Exception as e:
            self.template_info.set('Шаблон проекта: '+str(e))
    def _on_samples_changed(self):
        if self.use_template.get():
            self.status.set('Макеты будут создаваться по шаблону проекта (папка templates)')
        elif self.samples and self.use_samples.get():
            self.status.set('Образцы будут использованы при создании макетов')
        else:
            self.status.set('Шаблон и образцы отключены — используются настройки макета')
        self._sync_layout_mode_ui()
    # ---------- ИИ-настройки, модели, ключи ----------
    def _load_settings(self,saved):
        saved=saved if isinstance(saved,dict) else {}
        old_models=saved.get('models') if isinstance(saved.get('models'),dict) else {}
        if 'provider' in saved or 'models' in saved:
            provider=str(saved.get('provider') or ai_api.DEFAULT_PROVIDER).strip().lower(); models=dict(old_models)
        else:
            # 0.3.4: {'model': 'gpt-4.1-mini'}. Ключ OpenAI остаётся в api.dpapi,
            # основным провайдером становится DeepSeek.
            provider=ai_api.DEFAULT_PROVIDER; models={}
            if saved.get('model'): models['openai']=str(saved['model'])
        if provider not in ai_api.PROVIDERS: provider=ai_api.DEFAULT_PROVIDER
        normalized={}
        for p in ai_api.PROVIDER_ORDER:
            normalized[p]=str(models.get(p) or '').strip() or ai_api.default_model(p)
        ptm=str(saved.get('photo_text_mode') or 'ai').strip().lower()
        if ptm not in PHOTO_TEXT_LABELS: ptm='ai'
        return {'provider':provider,'models':normalized,'last_project':str(saved.get('last_project') or ''),'last_issue':str(saved.get('last_issue') or ''),'photo_text_mode':ptm}
    def _load_model_cache(self,raw):
        cache={}
        if isinstance(raw,dict):
            if isinstance(raw.get('providers'),dict):
                for p in ai_api.PROVIDER_ORDER:
                    entry=raw['providers'].get(p)
                    if isinstance(entry,dict) and isinstance(entry.get('models'),list):
                        models=[str(m) for m in entry['models'] if m]
                        if models: cache[p]={'models':models,'checked':str(entry.get('checked') or '')}
            elif isinstance(raw.get('models'),list):
                # Формат 0.3.4 относился только к OpenAI.
                models=[str(m) for m in raw['models'] if m]
                if models: cache['openai']={'models':models,'checked':str(raw.get('checked') or '')}
        return cache
    def models_for(self,provider):
        entry=self.model_cache.get(provider)
        return list(entry['models']) if entry and entry.get('models') else ai_api.recommended_models(provider)
    def current_provider(self):
        name=str(self.vars.get('provider').get()).strip().lower() if 'provider' in self.vars else ai_api.DEFAULT_PROVIDER
        return name if name in ai_api.PROVIDERS else ai_api.DEFAULT_PROVIDER
    def update_api_info(self):
        provider=self.current_provider(); title=PROVIDER_LABELS[provider]
        if ai_api.load_key(KEY_FILES[provider]):
            self.api_info.set(f'{title}: ключ сохранён; нажмите «Проверить API» для обновления списка моделей.')
        else:
            self.api_info.set(f'{title}: API-ключ не сохранён. Нажмите «API-ключ», чтобы сохранить и проверить.')
    def save_settings(self):
        provider=self.current_provider()
        self.settings['provider']=provider; self.settings['models'][provider]=self.vars['model'].get()
        # вариант «Текст на фото образца» из загружаемого проекта не должен затирать общую настройку по умолчанию
        if not getattr(self,'_loading_project',False):
            try: self.settings['photo_text_mode']=self._photo_text_mode()
            except Exception: pass
        write_json(SETTINGS,self.settings)
    def provider_changed(self,event=None):
        provider=self.current_provider(); values=self.models_for(provider)
        model=self.settings['models'].get(provider) or ai_api.default_model(provider)
        if model not in values: values=[model]+values
        self.model_box.configure(values=values); self.vars['model'].set(model)
        self.save_settings(); self.update_api_info()
    def model_changed(self,event=None):
        self.save_settings()
    def choose_model(self):
        provider=self.current_provider(); title=PROVIDER_LABELS[provider]; models=self.models_for(provider)
        if not models:
            messagebox.showinfo('Выбор модели',f'Список моделей {title} пуст. Нажмите «Проверить API».'); return
        current=self.vars['model'].get()
        dlg=tk.Toplevel(self.w); dlg.title(f'Выбор модели — {title}'); dlg.transient(self.w); dlg.geometry('620x480'); dlg.minsize(460,320)
        top=ttk.Frame(dlg,padding=8); top.pack(fill='x')
        ttk.Label(top,text=f'Провайдер: {title}. Моделей в списке: {len(models)}. Начните вводить часть названия для поиска.').pack(anchor='w')
        query=tk.StringVar(value=''); ent=ttk.Entry(top,textvariable=query); ent.pack(fill='x',pady=(6,0))
        body=ttk.Frame(dlg,padding=(8,0,8,0)); body.pack(fill='both',expand=True)
        lst=tk.Listbox(body,exportselection=False,activestyle='dotbox',font=('Consolas',10)); lst.pack(side='left',fill='both',expand=True)
        sb=ttk.Scrollbar(body,command=lst.yview); sb.pack(side='right',fill='y'); lst.configure(yscrollcommand=sb.set)
        shown=[]
        def refresh(*_):
            q=query.get().strip().lower(); lst.delete(0,'end'); shown.clear()
            for m in models:
                if not q or q in m.lower(): shown.append(m); lst.insert('end',m)
            if current in shown:
                idx=shown.index(current); lst.selection_set(idx); lst.see(idx)
            elif shown:
                lst.selection_set(0); lst.see(0)
        def accept(event=None):
            sel=lst.curselection()
            if not sel: return 'break'
            self.vars['model'].set(shown[sel[0]]); self.save_settings(); self.status.set(f'Модель {title}: {shown[sel[0]]}'); dlg.destroy(); return 'break'
        def cancel(event=None):
            dlg.destroy(); return 'break'
        query.trace_add('write',refresh)
        lst.bind('<Double-Button-1>',accept); lst.bind('<Return>',accept); ent.bind('<Return>',accept)
        dlg.bind('<Escape>',cancel)
        btns=ttk.Frame(dlg,padding=8); btns.pack(fill='x')
        ttk.Button(btns,text='Выбрать',command=accept).pack(side='right',padx=2)
        ttk.Button(btns,text='Отмена',command=cancel).pack(side='right',padx=2)
        refresh(); dlg.grab_set(); ent.focus_set(); self.w.wait_window(dlg)
    def key(self):
        provider=self.current_provider(); title=PROVIDER_LABELS[provider]
        k=simpledialog.askstring('API-ключ '+title,f'API-ключ {title} (хранится через Windows DPAPI):',show='*',parent=self.w)
        if not k or not k.strip(): return
        try:
            ai_api.save_key(KEY_FILES[provider],k)
        except Exception as e:
            messagebox.showerror('Ошибка сохранения ключа',str(e)); return
        self.status.set(f'Ключ {title} сохранён; проверяю…'); self.w.update_idletasks(); self.check_api()
    def check_api(self):
        provider=self.current_provider(); title=PROVIDER_LABELS[provider]; key=ai_api.load_key(KEY_FILES[provider])
        if not key:
            self.update_api_info(); messagebox.showwarning('Проверка API',f'Сначала сохраните API-ключ {title} кнопкой «API-ключ».'); return False
        self.status.set(f'Проверка API {title}…'); self.api_info.set(f'{title}: проверка ключа и загрузка моделей…'); self.w.update_idletasks()
        current=self.vars['model'].get()
        try:
            models=ai_api.check_key(key,provider=provider,current=current)
        except ai_api.AIError as e:
            self.api_info.set(f'{title}: API недоступен: {e}'); self.status.set(f'{title}: API недоступен — будет использован резервный или локальный движок')
            messagebox.showwarning('Проверка API',str(e)+'\n\nПри создании макета будет использован резервный провайдер (если сохранён его ключ) или локальный движок.'); return False
        except Exception as e:
            self.api_info.set(f'{title}: ошибка проверки API: {e}'); self.status.set('Ошибка проверки API'); messagebox.showerror('Проверка API',str(e)); return False
        self.model_cache[provider]={'models':list(models),'checked':datetime.datetime.now().isoformat(timespec='seconds')}
        write_json(MODELS_CACHE,{'providers':self.model_cache})
        if self.current_provider()==provider:
            self.model_box.configure(values=models)
            if current not in models: self.vars['model'].set(models[0])
            self.save_settings()
        elif self.settings['models'].get(provider) not in models:
            self.settings['models'][provider]=models[0]; write_json(SETTINGS,self.settings)
        chosen=self.settings['models'][provider]
        self.api_info.set(f'{title}: ключ действителен. Доступно чат-моделей: {len(models)}. Выбрана: {chosen}'); self.status.set(f'API {title} готов')
        messagebox.showinfo('Проверка API',f'Провайдер: {title}\nКлюч действителен.\nДоступно чат-моделей: {len(models)}.\nВыбрана модель: {chosen}')
        return True
    # ---------- буфер, файлы, фото ----------
    def clip_action(self,w,action):
        w.focus_set()
        if action=='Paste':
            try: value=self.w.clipboard_get()
            except tk.TclError: return 'break'
            if isinstance(w,tk.Text):
                if w.tag_ranges('sel'): w.delete('sel.first','sel.last')
                w.insert('insert',value)
            else:
                if w.selection_present(): w.delete('sel.first','sel.last')
                w.insert('insert',value.replace('\r',' ').replace('\n',' '))
        elif action=='SelectAll':
            if isinstance(w,tk.Text): w.tag_add('sel','1.0','end-1c')
            else: w.selection_range(0,'end')
        else: w.event_generate('<<'+action+'>>')
        return 'break'
    def clipboard_bind(self,w):
        menu=tk.Menu(w,tearoff=False)
        for label,action in [('Вырезать','Cut'),('Копировать','Copy'),('Вставить','Paste'),('Выделить всё','SelectAll')]: menu.add_command(label=label,command=lambda a=action:self.clip_action(w,a))
        def popup(e):
            w.focus_set(); menu.tk_popup(e.x_root,e.y_root); return 'break'
        w.bind('<Button-3>',popup)
        def key(e):
            # Windows virtual-key codes are independent of keyboard layout.
            action={65:'SelectAll',67:'Copy',86:'Paste',88:'Cut'}.get(e.keycode)
            if action: return self.clip_action(w,action)
        w.bind('<Control-KeyPress>',key)
        w.bind('<Shift-Insert>',lambda e:self.clip_action(w,'Paste'))
    def load_text(self,w):
        path=filedialog.askopenfilename(filetypes=[('Текст','*.txt *.md'),('Все файлы','*.*')])
        if not path: return
        try:
            raw=pathlib.Path(path).read_bytes()
            try: value=raw.decode('utf-8-sig')
            except UnicodeDecodeError: value=raw.decode('cp1251')
            parsed=parse_article(value)
            if not self.vars['title'].get().strip() and parsed['title']!='Без заголовка':
                self.vars['title'].set(parsed['title']); self.title_changed()
            if w.get('1.0','end-1c').strip() and not messagebox.askyesno('Загрузка','Заменить текущий текст?'): return
            w.delete('1.0','end'); w.insert('1.0',value)
        except Exception as e: messagebox.showerror('Ошибка чтения',str(e))
    def _read_word_dialog(self,title,parent=None):
        """Диалог выбора документа Word и чтение текста. Возвращает (path, text) или (None, None); ошибки показывает сам."""
        if parent is not None: path=filedialog.askopenfilename(title=title,filetypes=WORD_FILETYPES,parent=parent)
        else: path=filedialog.askopenfilename(title=title,filetypes=WORD_FILETYPES)
        if not path: return None, None
        name=pathlib.Path(path).name; prev_status=self.status.get()
        self.status.set(f'Чтение документа Word: {name}…')
        try: self.w.update_idletasks()
        except Exception: pass
        try:
            text=(read_word_text(path) or '').strip()
        except Exception as e:
            self.status.set(prev_status); msg='Не удалось прочитать документ «'+name+'»:\n'+str(e)
            if parent is not None: messagebox.showerror('Загрузка задания из Word',msg,parent=parent)
            else: messagebox.showerror('Загрузка задания из Word',msg)
            return None, None
        if not text:
            self.status.set(prev_status); msg='В документе «'+name+'» не найден текст.'
            if parent is not None: messagebox.showinfo('Загрузка задания из Word',msg,parent=parent)
            else: messagebox.showinfo('Загрузка задания из Word',msg)
            return None, None
        self.status.set(prev_status)
        return path, text
    def _word_insert_text(self,w,text,file_name,parent=None,prompt_title='Загрузка задания из Word'):
        """Вставляет текст из Word в поле w: заменяет или добавляет в конец (с вопросом, если поле не пустое). Возвращает 'replace'/'append'/None."""
        cur=w.get('1.0','end-1c'); mode='replace'
        if cur.strip():
            q='В поле уже есть текст.\n\nДа — заменить его текстом из файла «'+file_name+'».\nНет — добавить текст из файла в конец.\nОтмена — ничего не менять.'
            ans=messagebox.askyesnocancel(prompt_title,q,parent=parent) if parent is not None else messagebox.askyesnocancel(prompt_title,q)
            if ans is None: return None
            mode='replace' if ans else 'append'
        if mode=='replace':
            w.delete('1.0','end'); w.insert('1.0',text)
        else:
            sep=''
            if cur and not cur.endswith('\n'): sep='\n\n'
            elif cur.endswith('\n') and not cur.endswith('\n\n'): sep='\n'
            w.insert('end',sep+text)
        try: w.focus_set(); w.see('end')
        except Exception: pass
        return mode
    def load_word_text_to(self,key):
        """Загружает текст задания из документа Word (.docx или .doc) в поле «Задание к статье» / «Задание макету (общее)»."""
        w=self.texts.get(key)
        if w is None: return
        title='Загрузить задание к статье из Word' if key=='brief' else 'Загрузить общее задание из Word'
        path,text=self._read_word_dialog(title)
        if path is None: return
        name=pathlib.Path(path).name; prev_status=self.status.get()
        try: mode=self._word_insert_text(w,text,name,prompt_title='Загрузка задания из Word')
        except Exception as e:
            self.status.set(prev_status); messagebox.showerror('Загрузка задания из Word','Не удалось вставить текст:\n'+str(e)); return
        if mode is None:
            self.status.set(prev_status); return
        self.status.set(f'Задание загружено из Word: {name}'+(' (добавлено в конец)' if mode=='append' else ''))
        try: self.sync_current_article()
        except Exception: pass
        self._refresh_brief_assigned_info()
    def _current_article_id(self):
        if self.article_pos is None or not (0<=self.article_pos<len(self.articles)): return None
        return self.articles[self.article_pos].get('id')
    def _add_photo_paths(self,paths,article_id=None):
        first=len(self.photos); added=0; duplicates=0
        self._ensure_photo_arrays()
        anchor=article_id if article_id is not None else self._current_article_id()
        known={os.path.normcase(os.path.abspath(p)) for p in self.photos}
        for path in paths:
            if not path or not os.path.isfile(path): continue
            key=os.path.normcase(os.path.abspath(path))
            if key in known: duplicates+=1; continue
            self.photos.append(path); self.photo_links.append(anchor); self.photo_extra_links.append([]); self.photo_main.append(False); self.photo_authors.append(''); known.add(key); added+=1
        if added: self.refresh_photos(first)
        return added, duplicates
    def _article_index_by_id(self,aid):
        if aid is None: return None
        for i,a in enumerate(self.articles):
            if a.get('id')==aid: return i
        return None
    def _photo_link_for(self,photo_index):
        if 0<=photo_index<len(self.photo_links): return self.photo_links[photo_index]
        return None
    def _photo_link_label(self,link):
        idx=self._article_index_by_id(link)
        if idx is None: return 'Авто (по всем статьям)'
        title=' '.join((self.articles[idx].get('title') or '').split()) or 'Без заголовка'
        if len(title)>32: title=title[:31]+'…'
        return f'Статья {idx+1}. {title}'
    # ---------- общие фото для нескольких статей («расшарить» фото) ----------
    def _photo_article_ids(self,photo_index):
        """Все статьи, к которым привязано фото (основная + дополнительные из «Статьи фото…»)."""
        self._ensure_photo_arrays()
        ids=[]; link=self._photo_link_for(photo_index)
        if self._article_index_by_id(link) is not None: ids.append(link)
        if 0<=photo_index<len(self.photo_extra_links):
            for aid in self.photo_extra_links[photo_index]:
                if aid not in ids and self._article_index_by_id(aid) is not None: ids.append(aid)
        return ids
    def _photo_article_indices(self,photo_index):
        return [i for i in (self._article_index_by_id(x) for x in self._photo_article_ids(photo_index)) if i is not None]
    def _set_photo_article_ids(self,photo_index,ids):
        """Привязывает фото к нескольким статьям: первая по порядку статей — основная, остальные — дополнительные."""
        self._ensure_photo_arrays(); order={a.get('id'):k for k,a in enumerate(self.articles)}; valid=[]
        for aid in (ids or []):
            if self._article_index_by_id(aid) is not None and aid not in valid: valid.append(aid)
        valid.sort(key=lambda x:order.get(x,999))
        self.photo_links[photo_index]=valid[0] if valid else None
        self.photo_extra_links[photo_index]=valid[1:] if len(valid)>1 else []
    def _photo_links_label(self,photo_index):
        idxs=self._photo_article_indices(photo_index)
        if not idxs: return 'Авто (по всем статьям)'
        parts=[]
        for idx in idxs:
            title=' '.join((self.articles[idx].get('title') or '').split()) or 'Без заголовка'
            if len(title)>26: title=title[:25]+'…'
            parts.append(f'{idx+1}. {title}')
        if len(parts)==1: return 'Статья '+parts[0]
        return 'Статьи: '+'; '.join(parts)
    def edit_photo_articles(self):
        """Диалог «Статьи фото…»: фото можно привязать сразу к нескольким статьям (общее фото для нескольких статей)."""
        selected=self._selected_photo_indices()
        if not selected:
            messagebox.showinfo('Статьи фото','Выберите фотографию (или несколько) в списке.'); return
        self._ensure_photo_arrays()
        cur=set(self._photo_article_ids(selected[0]))
        dlg=tk.Toplevel(self.w); dlg.title('Статьи фото'); dlg.transient(self.w); dlg.resizable(False,False); dlg.configure(background=BG)
        body=ttk.Frame(dlg,padding=12); body.pack(fill='both',expand=True)
        tk.Label(body,text='Отметьте статьи, к которым относится фото (можно несколько — фото станет общим для этих статей):',bg=BG,fg=MUTED,font=FONT_SMALL,justify='left',wraplength=430,anchor='w').pack(anchor='w',pady=(0,8))
        vars_=[]
        for i,a in enumerate(self.articles):
            title=' '.join((a.get('title') or '').split()) or 'Без заголовка'
            if len(title)>44: title=title[:43]+'…'
            v=tk.BooleanVar(value=(a.get('id') in cur))
            ttk.Checkbutton(body,text=f'{i+1}. {title}',variable=v,style='TCheckbutton').pack(anchor='w',pady=1)
            vars_.append((a.get('id'),v))
        if len(selected)>1: tk.Label(body,text=f'Будет применено к выбранным фото: {len(selected)}',bg=BG,fg=MUTED,font=FONT_SMALL).pack(anchor='w',pady=(8,0))
        btns=ttk.Frame(body); btns.pack(fill='x',pady=(10,0))
        res={'ok':False}
        def ok(event=None): res['ok']=True; dlg.destroy(); return 'break'
        def cancel(event=None): dlg.destroy(); return 'break'
        ttk.Button(btns,text='Применить',command=ok,style='Accent.TButton').pack(side='right',padx=(6,0)); ttk.Button(btns,text='Отмена',command=cancel,style='TButton').pack(side='right')
        dlg.bind('<Escape>',cancel); dlg.bind('<Return>',ok)
        dlg.update_idletasks()
        try:
            x=self.w.winfo_rootx()+max(30,(self.w.winfo_width()-dlg.winfo_reqwidth())//2); y=self.w.winfo_rooty()+max(30,(self.w.winfo_height()-dlg.winfo_reqheight())//3); dlg.geometry(f'+{x}+{y}')
        except Exception: pass
        dlg.grab_set()
        try: dlg.focus_force()
        except Exception: pass
        self.w.wait_window(dlg)
        if not res['ok']: return
        ids=[aid for aid,v in vars_ if v.get()]
        for gi in selected: self._set_photo_article_ids(gi,ids)
        self._refresh_photo_list_labels(selected)
        if ids:
            nums=[str(self._article_index_by_id(aid)+1) for aid in ids]
            self.status.set('Фото привязано к статьям: '+', '.join(nums)+(' (общее для выбранных статей)' if len(nums)>1 else ''))
        else:
            self.status.set('Фото — Авто (по всем статьям)')
    def _ensure_photo_arrays(self):
        """Выравнивает длину параллельных списков photo_links, photo_extra_links, photo_main и photo_authors по числу фотографий."""
        while len(self.photo_links)<len(self.photos): self.photo_links.append(None)
        if len(self.photo_links)>len(self.photos): del self.photo_links[len(self.photos):]
        if not hasattr(self,'photo_extra_links') or not isinstance(self.photo_extra_links,list): self.photo_extra_links=[]
        while len(self.photo_extra_links)<len(self.photos): self.photo_extra_links.append([])
        if len(self.photo_extra_links)>len(self.photos): del self.photo_extra_links[len(self.photos):]
        for k in range(len(self.photo_extra_links)):
            if not isinstance(self.photo_extra_links[k],list): self.photo_extra_links[k]=[]
        while len(self.photo_main)<len(self.photos): self.photo_main.append(False)
        if len(self.photo_main)>len(self.photos): del self.photo_main[len(self.photos):]
        while len(self.photo_authors)<len(self.photos): self.photo_authors.append('')
        if len(self.photo_authors)>len(self.photos): del self.photo_authors[len(self.photos):]
    def _photo_author_for(self,photo_index):
        if 0<=photo_index<len(self.photo_authors): return str(self.photo_authors[photo_index] or '').strip()
        return ''
    def _selected_photo_indices(self):
        try: selected=list(self.photo_list.curselection())
        except Exception: selected=[]
        return [self.photo_view[r] for r in selected if 0<=r<len(self.photo_view)]
    def _on_photo_author_changed(self,*args):
        """Сохраняет автора фото в модель сразу при вводе (для выбранного фото/выбранных фото)."""
        if getattr(self,'_loading_author',False): return
        selected=self._selected_photo_indices()
        if not selected: return
        self._ensure_photo_arrays()
        text=self.photo_author.get().strip()
        changed=False
        for gi in selected:
            if 0<=gi<len(self.photo_authors) and self.photo_authors[gi]!=text:
                self.photo_authors[gi]=text; changed=True
        if changed and not self._loading_project:
            try: self.status.set(('Автор фото: '+text) if text else 'Автор фото очищен')
            except Exception: pass
    def _on_photo_author_commit(self,event=None):
        if getattr(self,'_loading_author',False): return
        selected=self._selected_photo_indices()
        if not selected: return
        self._ensure_photo_arrays(); text=self.photo_author.get().strip()
        for gi in selected:
            if 0<=gi<len(self.photo_authors): self.photo_authors[gi]=text
        try: self._refresh_photo_list_labels(selected)
        except Exception: pass
    def _engine_photo_authors(self):
        """Словарь «путь фото → автор» для движков вёрстки (подписи к фото в газете)."""
        self._ensure_photo_arrays()
        return {p:self._photo_author_for(i) for i,p in enumerate(self.photos) if self._photo_author_for(i)}
    def _author_for_entry(self,photo_path):
        """Автор фото по пути из манифеста/отчёта: точное совпадение пути или имени файла (ч/б копии сохраняют имя)."""
        self._ensure_photo_arrays()
        p=str(photo_path or '')
        for i,ph in enumerate(self.photos):
            if ph==p: return self._photo_author_for(i)
        name=pathlib.Path(p).name
        if name:
            for i,ph in enumerate(self.photos):
                if pathlib.Path(ph).name==name: return self._photo_author_for(i)
        return ''
    def _is_main_photo(self,photo_index):
        return 0<=photo_index<len(self.photo_main) and bool(self.photo_main[photo_index])
    def _main_photo_paths(self):
        self._ensure_photo_arrays()
        return [p for i,p in enumerate(self.photos) if self.photo_main[i]]
    def _update_main_photo_button(self):
        if not hasattr(self,'main_photo_btn'): return
        try:
            selected=self.photo_list.curselection()
            if selected and selected[0]<len(self.photo_view) and self._is_main_photo(self.photo_view[selected[0]]):
                self.main_photo_btn.configure(text='Снять статус главной')
            else:
                self.main_photo_btn.configure(text='★ Сделать главной на полосе')
        except Exception:
            pass
    def toggle_main_photo(self):
        """Назначает выбранное фото главной фотографией полосы его статьи (или снимает статус). Фото «Авто» при этом привязывается к текущей статье."""
        selected=list(self.photo_list.curselection())
        if not selected or selected[0]>=len(self.photo_view):
            messagebox.showinfo('Главная фотография','Выберите фотографию в списке.'); return
        gi=self.photo_view[selected[0]]; self._ensure_photo_arrays()
        name=pathlib.Path(self.photos[gi]).name
        if self.photo_main[gi]:
            self.photo_main[gi]=False
            self._refresh_photo_list_labels([gi])
            self.status.set('Фото больше не главное: '+name); return
        ids=self._photo_article_ids(gi); cur=self._current_article_id()
        if not ids:
            if cur is None:
                messagebox.showinfo('Главная фотография','Сначала выберите статью.'); return
            self._set_photo_article_ids(gi,[cur]); ids=self._photo_article_ids(gi)
        art_idx=self._article_index_by_id(ids[0]) if ids else None
        if art_idx is None:
            messagebox.showinfo('Главная фотография','Фото не привязано к статье. Выберите статью и повторите.'); return
        # Главная фотография на полосе одна: у других фото этих же статей статус снимается.
        ids_set=set(ids)
        for k in range(len(self.photos)):
            if k!=gi and self._is_main_photo(k) and (ids_set & set(self._photo_article_ids(k))): self.photo_main[k]=False
        self.photo_main[gi]=True
        self._refresh_photo_list_labels([gi])
        self.status.set(f'Главная фотография статьи {art_idx+1}: {name}')
    def _view_photo_indices(self):
        """Фото текущей статьи (включая общие для нескольких статей), затем свободные («Авто»); фото других статей скрыты."""
        cur=self._current_article_id(); own=[]; auto=[]
        for i in range(len(self.photos)):
            ids=self._photo_article_ids(i)
            if cur is not None and cur in ids: own.append(i)
            elif not ids: auto.append(i)
        return own+auto
    def _photo_list_label(self,row,gi):
        label=f'{row+1}. {pathlib.Path(self.photos[gi]).name}'
        ids=self._photo_article_ids(gi)
        if self._is_main_photo(gi): label='★ '+label
        if not ids: label+='  ·  авто'
        elif len(ids)==1: label+=f'  →  Статья {self._article_index_by_id(ids[0])+1}'
        else: label+='  →  Статьи '+', '.join(str(self._article_index_by_id(x)+1) for x in ids)+'  (общее)'
        author=self._photo_author_for(gi)
        if author: label+='  ·  автор: '+(author if len(author)<=18 else author[:17]+'…')
        return label
    def _update_photo_count_label(self):
        total=len(self.photos); shown=len(self.photo_view)
        if total==0:
            self.photo_count.set('Фото: 0'); return
        if shown!=total and self.article_pos is not None and self.articles:
            idx=min(self.article_pos,len(self.articles)-1)
            title=' '.join((self.articles[idx].get('title') or '').split()) or 'Без заголовка'
            if len(title)>18: title=title[:17]+'…'
            self.photo_count.set(f'Фото: {shown} из {total} · Статья {idx+1}. {title}')
        else:
            self.photo_count.set(f'Фото: {total}')
    def _refresh_photo_list_labels(self,selected=None):
        # selected — глобальный индекс фото (int) или набор индексов; при None сохраняем текущее выделение.
        if selected is None:
            prev_rows=list(self.photo_list.curselection())
            desired={self.photo_view[r] for r in prev_rows if 0<=r<len(self.photo_view)}
        elif isinstance(selected,(list,tuple,set)): desired={i for i in selected if i is not None}
        else: desired={selected}
        self._ensure_photo_arrays()
        self.photo_view=self._view_photo_indices()
        self.photo_list.delete(0,'end')
        for row,gi in enumerate(self.photo_view): self.photo_list.insert('end',self._photo_list_label(row,gi))
        self._update_photo_count_label()
        rows=[r for r,gi in enumerate(self.photo_view) if gi in desired]
        if not rows and self.photo_view: rows=[0]
        for r in rows:
            self.photo_list.selection_set(r); self.photo_list.see(r)
        self.show_photo()
    def update_photo_article_ui(self):
        if not hasattr(self,'photo_list'): return
        self._refresh_photo_list_labels()
    def refresh_photos(self, index=None):
        self._ensure_photo_arrays()
        if self.photos and index is not None: index=min(len(self.photos)-1,index)
        self._refresh_photo_list_labels(index)
    def _set_photo_author_field(self,text):
        self._loading_author=True
        try: self.photo_author.set(text or '')
        finally: self._loading_author=False
    def show_photo(self,event=None):
        selected=self.photo_list.curselection(); self.thumbnail=None
        self.preview.configure(image='',text='Перетащите изображения в окно\nили выберите фото в списке',foreground=PREVIEW_FG)
        if not selected or selected[0]>=len(self.photo_view):
            self.photo_name.set('Фото не выбрано'); self._set_photo_author_field(''); self._update_main_photo_button(); return
        gi=self.photo_view[selected[0]]
        path=self.photos[gi]; name=pathlib.Path(path).name
        self._set_photo_author_field(self._photo_author_for(gi))
        link_line='Привязка: '+self._photo_links_label(gi)
        if self._is_main_photo(gi): link_line+='\n★ Главная фотография на полосе'
        try:
            from PIL import Image, ImageTk, ImageOps
            fmt=''
            with Image.open(path) as im:
                fmt=im.format or pathlib.Path(path).suffix.lstrip('.').upper()
                if getattr(im,'is_animated',False):
                    try: im.seek(0)
                    except Exception: pass
                im=ImageOps.exif_transpose(im); size=im.size
                has_alpha=im.mode in ('RGBA','LA') or (im.mode=='P' and 'transparency' in im.info)
                if has_alpha:
                    rgba=im.convert('RGBA'); bg=Image.new('RGB',rgba.size,(255,255,255)); bg.paste(rgba,mask=rgba.split()[-1]); work=bg
                else:
                    work=im.convert('RGB')
                work.thumbnail(PREVIEW_SIZE,Image.Resampling.LANCZOS)
                self.thumbnail=ImageTk.PhotoImage(work)
            self.preview.configure(image=self.thumbnail,text='')
            try:
                size_bytes=os.path.getsize(path); size_text=(f'{size_bytes/1024:.0f} КБ' if size_bytes<1048576 else f'{size_bytes/1048576:.1f} МБ')
            except OSError: size_text=''
            details=' · '.join(x for x in (f'{size[0]} × {size[1]} px',fmt,size_text) if x)
            self.photo_name.set(f'{name}\n{details}\n{link_line}')
        except Exception:
            self.photo_name.set(f'{name}\nпредпросмотр недоступен\n{link_line}')
            self.preview.configure(text=f'Предпросмотр недоступен\n{name}\nФайл остаётся в списке',foreground='#f0c36d',image='')
        self._update_main_photo_button()
    def pick(self):
        paths=filedialog.askopenfilenames(title='Добавить фотографии',filetypes=[('Изображения','*.jpg *.jpeg *.jfif *.png *.tif *.tiff *.bmp *.webp *.psd *.pdf'),('Все файлы','*.*')])
        if not paths: return
        added,duplicates=self._add_photo_paths(paths)
        if added:
            link=self._photo_link_for(len(self.photos)-1)
            self.status.set(f'Добавлено фото: {added} → {self._photo_link_label(link)}'+(f'; уже были в списке: {duplicates}' if duplicates else ''))
        elif duplicates: self.status.set('Выбранные фото уже есть в списке')
    def _setup_drag_drop(self):
        """Приём файлов из Проводника Windows через WM_DROPFILES (без внешних библиотек)."""
        if os.name!='nt': return
        try:
            user32=ctypes.windll.user32; shell32=ctypes.windll.shell32
            user32.GetParent.restype=wintypes.HWND; user32.GetParent.argtypes=[wintypes.HWND]
            hwnd=user32.GetParent(self.w.winfo_id()) or self.w.winfo_id()
            LRESULT=ctypes.c_ssize_t
            WNDPROC=ctypes.WINFUNCTYPE(LRESULT,wintypes.HWND,wintypes.UINT,wintypes.WPARAM,wintypes.LPARAM)
            set_long=getattr(user32,'SetWindowLongPtrW',user32.SetWindowLongW)
            set_long.restype=LRESULT; set_long.argtypes=[wintypes.HWND,ctypes.c_int,WNDPROC]
            call_prev=user32.CallWindowProcW; call_prev.restype=LRESULT
            call_prev.argtypes=[LRESULT,wintypes.HWND,wintypes.UINT,wintypes.WPARAM,wintypes.LPARAM]
            shell32.DragQueryFileW.argtypes=[wintypes.HANDLE,wintypes.UINT,wintypes.LPWSTR,wintypes.UINT]; shell32.DragQueryFileW.restype=wintypes.UINT
            shell32.DragFinish.argtypes=[wintypes.HANDLE]; shell32.DragFinish.restype=None
            shell32.DragAcceptFiles.argtypes=[wintypes.HWND,wintypes.BOOL]; shell32.DragAcceptFiles.restype=None
            def wndproc(h,msg,wparam,lparam):
                if msg==WM_DROPFILES:
                    try:
                        count=shell32.DragQueryFileW(wparam,0xFFFFFFFF,None,0); paths=[]
                        for idx in range(count):
                            length=shell32.DragQueryFileW(wparam,idx,None,0)
                            if not length: continue
                            buf=ctypes.create_unicode_buffer(length+1)
                            shell32.DragQueryFileW(wparam,idx,buf,length+1)
                            paths.append(buf.value)
                        shell32.DragFinish(wparam)
                        if paths: self._drop_queue.put(paths)
                    except Exception:
                        pass
                    return 0
                return call_prev(self._old_wndproc,h,msg,wparam,lparam)
            self._drop_proc=WNDPROC(wndproc)
            shell32.DragAcceptFiles(hwnd,True)
            self._old_wndproc=set_long(hwnd,GWLP_WNDPROC,self._drop_proc)
            self._drop_hwnd=hwnd
        except Exception:
            self._drop_hwnd=None
    def _poll_drops(self):
        self._poll_id=None
        if not self._alive: return
        try:
            while True:
                paths=self._drop_queue.get_nowait()
                try: self._handle_dropped_files(paths)
                except Exception as e: self.status.set('Ошибка обработки перетаскивания: '+str(e))
        except queue.Empty:
            pass
        try: self._poll_id=self.w.after(100,self._poll_drops)
        except tk.TclError: pass
    def _handle_dropped_files(self,paths):
        images=[]; docs=[]; others=[]
        for p in paths:
            if not p or not os.path.isfile(p): others.append(p); continue
            ext=pathlib.Path(p).suffix.lower()
            if ext in IMAGE_EXTS: images.append(p)
            elif ext in DOC_EXTS: docs.append(p)
            else: others.append(p)
        added=0; duplicates=0
        if images:
            added,duplicates=self._add_photo_paths(images)
            if added:
                link=self._photo_link_for(len(self.photos)-1)
                self.status.set(f'Добавлено фото: {added} → {self._photo_link_label(link)}'+(f'; уже были в списке: {duplicates}' if duplicates else ''))
            elif duplicates: self.status.set('Эти фото уже есть в списке')
        if docs:
            n=self._import_article_paths(docs)
            if n and not added: self.status.set(f'Загружено статей: {n}')
        if others and not images and not docs:
            names=', '.join(pathlib.Path(p).name or str(p) for p in others[:3])
            self.status.set('Неподдерживаемые файлы: '+names+(f' и ещё {len(others)-3}' if len(others)>3 else ''))
        elif others:
            self.status.set(self.status.get()+f'; пропущено файлов: {len(others)}')
    def remove_photos(self):
        selected=list(self.photo_list.curselection())
        if not selected: return
        globals_=[self.photo_view[r] for r in selected if 0<=r<len(self.photo_view)]
        if not globals_: return
        self._ensure_photo_arrays()
        for gi in sorted(globals_,reverse=True):
            if gi<len(self.photos): del self.photos[gi]
            if gi<len(self.photo_links): del self.photo_links[gi]
            if gi<len(self.photo_extra_links): del self.photo_extra_links[gi]
            if gi<len(self.photo_main): del self.photo_main[gi]
            if gi<len(self.photo_authors): del self.photo_authors[gi]
        self.photo_list.selection_clear(0,'end'); self.photo_view=[]
        self.refresh_photos()
        self.status.set(f'Удалено фото: {len(globals_)}')
    def move_photo(self,delta):
        selected=self.photo_list.curselection()
        if len(selected)!=1: return
        row=selected[0]; nr=row+delta
        if not (0<=row<len(self.photo_view) and 0<=nr<len(self.photo_view)): return
        gi=self.photo_view[row]; gj=self.photo_view[nr]
        if set(self._photo_article_ids(gi))!=set(self._photo_article_ids(gj)): return  # не смешиваем фото разных статей и «Авто»
        self._ensure_photo_arrays()
        self.photos[gi],self.photos[gj]=self.photos[gj],self.photos[gi]
        self.photo_links[gi],self.photo_links[gj]=self.photo_links[gj],self.photo_links[gi]
        self.photo_extra_links[gi],self.photo_extra_links[gj]=self.photo_extra_links[gj],self.photo_extra_links[gi]
        self.photo_main[gi],self.photo_main[gj]=self.photo_main[gj],self.photo_main[gi]
        if gi<len(self.photo_authors) and gj<len(self.photo_authors): self.photo_authors[gi],self.photo_authors[gj]=self.photo_authors[gj],self.photo_authors[gi]
        self.refresh_photos(gj)
    def clear_photos(self):
        indices=list(self.photo_view)
        if not indices:
            self.status.set('В списке нет фото для очистки'); return
        self._ensure_photo_arrays()
        drop=set(indices); keep_photos=[]; keep_links=[]; keep_extra=[]; keep_main=[]; keep_authors=[]
        for i,p in enumerate(self.photos):
            if i not in drop:
                keep_photos.append(p); keep_links.append(self._photo_link_for(i)); keep_extra.append(list(self.photo_extra_links[i]) if i<len(self.photo_extra_links) else []); keep_main.append(bool(self.photo_main[i])); keep_authors.append(self._photo_author_for(i))
        removed=len(self.photos)-len(keep_photos)
        self.photos=keep_photos; self.photo_links=keep_links; self.photo_extra_links=keep_extra; self.photo_main=keep_main; self.photo_authors=keep_authors
        self.photo_list.selection_clear(0,'end'); self.photo_view=[]
        self.refresh_photos()
        self.status.set(f'Очищено фото: {removed}')
    def pick_template(self):
        """Кнопка «Шаблон INDD…» (вкладка «Образцы» → блок «Шаблон проекта»): создаёт новый шаблон проекта из выбранного файла InDesign и заменяет им папку templates проекта."""
        path=filedialog.askopenfilename(title='Шаблон INDD — заменить шаблон проекта',filetypes=[('InDesign','*.indd *.indt'),('Все файлы','*.*')])
        if not path: return
        folder=self._export_parent_dir()
        if folder is None:
            folder=self._ensure_project_dir_for_export()
            if folder is None: return
        folder=pathlib.Path(folder)
        try:
            installed,prof=self._install_template_from_file(path,folder=folder,clear_samples=False)
        except Exception as e:
            self.status.set('Шаблон проекта не изменён')
            messagebox.showerror('Шаблон INDD','Не удалось создать шаблон из выбранного файла:\n'+str(e)); return
        self.template=str(installed); self._template_profile_cache=None
        try: self.use_template.set(True); self.use_samples.set(False)
        except Exception: pass
        self._sync_layout_mode_ui()
        if self.project_dir: self.save_project(quiet=True,force=True)
        try: rel=str(pathlib.Path(installed).relative_to(folder))
        except Exception: rel=str(installed)
        src_name=pathlib.Path(path).name
        self.status.set('Шаблон проекта заменён: '+rel+' (создан из «'+src_name+'»); включён флажок «Использовать шаблон проекта (папка templates)»')
        messagebox.showinfo('Шаблон INDD','Шаблон проекта заменён.\n\nСоздан из файла: '+src_name+'\nФайл шаблона проекта: '+str(installed)+'\nПрофиль: '+str(prof.get('summary') or '')+'\n\nНовые выпуски «Полоса»/«Разворот» будут создаваться по этому шаблону (флажок «Использовать шаблон проекта (папка templates)» включён). Оформление шаблона (маски, круги, логотип, карточки и готовые тексты) копируется в выпуск; заменяются заголовки, основной текст и фото статей проекта.')
    def clear(self):
        """«Сброс шаблона»: возвращает в проект встроенный шаблон из папки templates программы."""
        self._template_profile_cache=None; self.template=''
        folder=self._export_parent_dir()
        if folder is not None:
            try:
                self._ensure_project_templates(folder,overwrite=True)
            except Exception as e:
                messagebox.showerror('Сброс шаблона','Не удалось восстановить встроенный шаблон:\n'+str(e)); return
            try: self.use_template.set(True); self.use_samples.set(False)
            except Exception: pass
            self._sync_layout_mode_ui()
            if self.project_dir: self.save_project(quiet=True,force=True)
            self.status.set('Шаблон проекта сброшен к встроенному (templates скопирован из папки программы); включён флажок «Использовать шаблон проекта (папка templates)»')
        else:
            try: self.use_template.set(True); self.use_samples.set(False)
            except Exception: pass
            self._sync_layout_mode_ui()
            self.status.set('Шаблон проекта будет скопирован из встроенного при создании проекта')
    def log_ai(self,folder,text):
        try:
            with (pathlib.Path(folder)/'engine.log').open('a',encoding='utf-8') as f:
                f.write(f'{datetime.datetime.now()} AI: {text}\n')
        except Exception:
            pass
    def check(self): subprocess.Popen([str(ROOT/'01_check.cmd')],shell=True)
    def preflight(self):
        try: messagebox.showinfo('Проверка',str(run_js({'mode':'check'})))
        except Exception as e: messagebox.showerror('Ошибка',str(e))
    # ---------- индикация хода процесса: неактивная кнопка и прогресс справа от строки статуса ----------
    def _on_bottom_configure(self,event=None):
        """Подгоняет ширину области статуса под нижнюю панель, чтобы прогресс-бар справа всегда помещался."""
        try:
            if not hasattr(self,'bottom') or not hasattr(self,'status_box'): return
            W=int(event.width) if event is not None and getattr(event,'width',0) else int(self.bottom.winfo_width())
            if W<=1: return
            W-=24  # внутренние отступы нижней панели (padding (12,8)): слева и справа по 12 px
            if W<=1: return
            used=0
            for name in ('create_btn','preflight_btn','rebuild_btn','open_preview_btn','open_report_btn'):
                wdg=getattr(self,name,None)
                if wdg is not None: used+=int(wdg.winfo_reqwidth())+8
            used+=14
            busy=bool(self.progress_frame.winfo_manager())
            if busy:
                lbl_extra=8+int(self.progress_label.winfo_reqwidth())
                room=W-used-10-lbl_extra
                bar_len=int(max(50,min(160,room-80)))
                try:
                    if int(self.progress_bar.cget('length'))!=bar_len: self.progress_bar.configure(length=bar_len)
                except Exception: pass
                used+=10+bar_len+lbl_extra
            maxw=400 if busy else 440
            avail=max(80,min(maxw,W-used))
            if abs(int(self.status_box.cget('width'))-avail)>1:
                self.status_box.configure(width=avail)
                try: self.status_label.configure(wraplength=max(60,avail-4))
                except Exception: pass
                try: self.w.after_idle(self._fit_status_box)
                except Exception: pass
            self._fit_status_box()
        except Exception:
            pass
    def _on_status_changed(self,*_):
        try: self.w.after_idle(self._fit_status_box)
        except Exception: pass
    def _fit_status_box(self):
        """Высота области статуса подстраивается под длину сообщения (1–4 строки), чтобы текст не обрезался."""
        if getattr(self,'_fitting_status',False): return
        self._fitting_status=True
        try:
            if not hasattr(self,'status_box') or not hasattr(self,'status_label'): return
            h=max(36,min(68,int(self.status_label.winfo_reqheight())+4))
            if abs(int(self.status_box.cget('height'))-h)>1: self.status_box.configure(height=h)
        except Exception:
            pass
        finally:
            self._fitting_status=False
    def _begin_busy(self):
        """На время процесса делает кнопки действий неактивными и показывает прогресс-бар справа от строки статуса."""
        self._busy_depth=getattr(self,'_busy_depth',0)+1
        if self._busy_depth>1: return
        for name in ('create_btn','preflight_btn','rebuild_btn','open_preview_btn'):
            wdg=getattr(self,name,None)
            if wdg is not None:
                try: wdg.configure(state='disabled')
                except Exception: pass
        try:
            self.progress_var.set(0); self.progress_info.set('0%')
            if not self.progress_frame.winfo_manager():
                self.progress_frame.pack(side='left',padx=(10,0))
            self._on_bottom_configure()
        except Exception: pass
        try: self.w.update_idletasks()
        except Exception: pass
    def _end_busy(self):
        """Снимает блокировку кнопок и скрывает прогресс-бар после завершения (или ошибки) процесса."""
        self._busy_depth=max(0,getattr(self,'_busy_depth',0)-1)
        if self._busy_depth>0: return
        try:
            if self.progress_frame.winfo_manager(): self.progress_frame.pack_forget()
        except Exception: pass
        for name in ('create_btn','preflight_btn','rebuild_btn','open_preview_btn'):
            wdg=getattr(self,name,None)
            if wdg is not None:
                try: wdg.configure(state='normal')
                except Exception: pass
        try:
            self.progress_var.set(0); self.progress_info.set('')
            self._on_bottom_configure()
        except Exception: pass
        try: self.w.update_idletasks()
        except Exception: pass
    def _progress(self,done,total):
        """Обновляет прогресс-бар (проценты, дробные значения допустимы) и перерисовывает строку статуса."""
        if not hasattr(self,'progress_var'): return
        try:
            t=float(total or 0); d=float(done or 0)
            pct=0 if t<=0 else int(max(0.0,min(100.0,d/t*100.0)))
            if pct>=100 and d<t: pct=99
            self.progress_var.set(pct); self.progress_info.set(f'{pct}%')
        except Exception: pass
        try: self.w.update_idletasks()
        except Exception: pass
    def _export_parent_dir(self):
        """Выпуски всегда сохраняются в папку проекта (выбранную при создании или открытии проекта)."""
        p=getattr(self,'project_dir',None)
        if p:
            try:
                pp=pathlib.Path(p)
                if pp.is_dir(): return pp
            except Exception:
                pass
        return None
    def _ensure_project_dir_for_export(self):
        """Возвращает папку проекта для выпусков. Если проект ещё не привязан к папке, предлагает выбрать папку проекта и сохраняет в неё текущие данные."""
        parent=self._export_parent_dir()
        if parent is not None: return parent
        initial=''
        try:
            last=str(self.settings.get('last_project') or '')
            base=pathlib.Path(last).parent if last else None
            if base is not None and base.is_dir(): initial=str(base)
        except Exception:
            initial=''
        title='Папка проекта (в ней будут созданы файл проекта и выпуски)'
        chosen=filedialog.askdirectory(title=title,initialdir=initial) if initial else filedialog.askdirectory(title=title)
        if not chosen: return None
        folder=pathlib.Path(chosen)
        if not folder.is_dir():
            messagebox.showerror('Папка проекта','Папка не найдена:\n'+str(folder)); return None
        if (folder/PROJECT_FILENAME).exists():
            messagebox.showwarning('Папка проекта','В выбранной папке уже есть проект ('+PROJECT_FILENAME+').\nНажмите «Открыть проект» или выберите другую папку.')
            return None
        self.set_project_dir(folder); self.project_saved_at=''; self._last_snapshot=None
        try:
            self._ensure_project_templates(folder,overwrite=False)
        except Exception as e:
            messagebox.showerror('Папка проекта','Не удалось скопировать шаблон templates в папку проекта:\n'+str(e)); return None
        if not self.save_project(quiet=True,force=True):
            messagebox.showerror('Папка проекта','Не удалось сохранить проект в выбранную папку:\n'+str(folder)); return None
        return folder
    def _compose_variant_preview(self,folder,variant_index,kind):
        prev_dir=pathlib.Path(folder)/'previews'
        pages=[]
        if prev_dir.is_dir():
            for p in prev_dir.glob(f'variant_{variant_index+1}_page_*.jpg'):
                m=re.search(r'_page_(\d+)\.jpg$',p.name)
                if m: pages.append((int(m.group(1)),p))
        pages=[p for _,p in sorted(pages)]
        info={'variant':variant_index+1,'kind':kind,'pages':[p.as_posix() for p in pages],'image':None,'width':0,'height':0}
        if not pages: return info
        try:
            from PIL import Image, ImageDraw
            ims=[]
            for p in pages:
                with Image.open(p) as im:
                    ims.append(im.convert('RGB').copy())
            rows=[ims[i:i+2] for i in range(0,len(ims),2)]
            inner_gap=8 if kind=='Разворот' else 24
            row_gap=30; pad=28; bg=(226,232,241)
            row_widths=[sum(im.width for im in row)+inner_gap*(len(row)-1) for row in rows]
            max_w=max(row_widths)
            total_h=sum(max(im.height for im in row) for row in rows)+row_gap*(len(rows)-1)
            canvas=Image.new('RGB',(max_w+pad*2,total_h+pad*2),bg)
            draw=ImageDraw.Draw(canvas); y=pad
            for row in rows:
                row_w=sum(im.width for im in row)+inner_gap*(len(row)-1); x=pad+(max_w-row_w)//2
                row_h=max(im.height for im in row)
                for im in row:
                    draw.rectangle([x+4,y+5,x+im.width+5,y+im.height+6],fill=(188,197,212))
                    canvas.paste(im,(x,y))
                    draw.rectangle([x-1,y-1,x+im.width,y+im.height],outline=(130,142,160),width=1)
                    x+=im.width+inner_gap
                y+=row_h+row_gap
            out_path=prev_dir/f'variant_{variant_index+1}_preview.jpg'
            canvas.save(out_path,'JPEG',quality=88,optimize=True)
            info.update(image=out_path.as_posix(),width=canvas.width,height=canvas.height)
        except Exception:
            pass
        return info
    def _on_result_wheel(self,event):
        try:
            self.result_canvas.yview_scroll(-1 if event.delta>0 else 1,'units')
        except Exception:
            pass
    def _open_folder(self,folder):
        try: os.startfile(str(folder))
        except Exception as e: messagebox.showerror('Папка',str(e))
    # ---------- отчёт по выпуску (кнопка «Открыть отчёт») ----------
    def _issue_report_text(self,folder,details=''):
        """Сводный текст отчёта выпуска: сведения из манифеста, сводка (details) и отчёты всех вариантов
        (variant_N_report.txt). Возвращает '' если отчётов вариантов нет."""
        folder=pathlib.Path(folder)
        lines=['InDesign AI Studio '+VERSION+' — отчёт по выпуску','Папка выпуска: '+str(folder),'']
        man=read_json(folder/ISSUE_MANIFEST,None)
        if isinstance(man,dict):
            if man.get('app_version'): lines.append('Версия приложения: '+str(man.get('app_version')))
            if man.get('created_at'): lines.append('Создан: '+str(man.get('created_at')))
            if man.get('updated_at') and man.get('updated_at')!=man.get('created_at'): lines.append('Обновлён: '+str(man.get('updated_at')))
            arts=man.get('articles') or []
            if arts:
                lines.append('Статьи:')
                for a in arts:
                    if isinstance(a,dict): lines.append('  %s. %s' % (int(a.get('index',0))+1, a.get('title') or ''))
            vs=man.get('variants') or []
            if vs:
                lines.append('Варианты:')
                for v in vs:
                    if not isinstance(v,dict): continue
                    idx=v.get('index'); no=(int(idx)+1) if isinstance(idx,int) else '?'
                    lines.append('  Вариант %s: %s, страниц: %s, файл: %s' % (no, v.get('kind') or '—', v.get('pages') if v.get('pages') not in (None,'') else '—', v.get('file') or '—'))
            lines.append('')
        if details:
            lines.append('Сводка:')
            lines.extend(str(details).splitlines())
            lines.append('')
        reports=sorted(folder.glob('variant_*_report.txt'), key=lambda p: (len(p.name), p.name))
        n=0
        for f in reports:
            try: txt=f.read_text(encoding='utf-8',errors='replace')
            except Exception: continue
            n+=1
            lines.append('='*72)
            lines.append(f.name)
            lines.append('='*72)
            lines.append(txt.rstrip())
            lines.append('')
        if n==0: return ''
        return '\n'.join(lines)+'\n'
    def _ensure_issue_report(self,folder,details=''):
        """Создаёт/обновляет сводный отчёт выпуска <папка выпуска>/report.txt.
        Пересобирается, если отчёта нет, передан новый текст сводки details или отчёты вариантов/манифест новее отчёта."""
        try:
            folder=pathlib.Path(folder)
            if not folder.is_dir(): return None
            rp=folder/'report.txt'
            reports=[f for f in folder.glob('variant_*_report.txt') if f.is_file()]
            if not reports: return None
            need=bool(details) or (not rp.is_file())
            if not need:
                mt=rp.stat().st_mtime
                for f in reports+[folder/ISSUE_MANIFEST]:
                    try:
                        if f.is_file() and f.stat().st_mtime>mt+0.0005: need=True; break
                    except Exception: pass
            if need:
                txt=self._issue_report_text(folder,details)
                if not txt: return None
                rp.write_text(txt,encoding='utf-8-sig')
            return rp
        except Exception:
            return None
    def _open_report(self,folder=None,details=''):
        """Кнопка «Открыть отчёт»: открывает сводный отчёт report.txt выпуска (из окна превью — этот выпуск,
        из главного окна — самый свежий выпуск проекта); при необходимости отчёт пересобирается из variant_N_report.txt."""
        target=None
        if folder:
            target=pathlib.Path(folder)
        else:
            try:
                if getattr(self,'result_win',None) is not None and self.result_win.winfo_exists() and getattr(self,'result_folder',None):
                    target=pathlib.Path(self.result_folder)
            except Exception:
                target=None
            if target is None:
                try: target=self._latest_issue_preview_folder()
                except Exception: target=None
            if target is None:
                for cand in (getattr(self,'last_issue_dir',''),self.settings.get('last_issue') or ''):
                    try:
                        if not cand: continue
                        p=pathlib.Path(cand)
                        if p.is_dir(): target=p; break
                    except Exception: continue
        if target is None or not pathlib.Path(target).is_dir():
            messagebox.showinfo('Отчёт','Отчёт ещё не создан: сначала создайте выпуск кнопкой «Создать варианты и экспортировать».'); return None
        rp=self._ensure_issue_report(target,details)
        if rp is None:
            messagebox.showinfo('Отчёт','В папке выпуска нет отчётов вариантов: '+str(target)); return None
        try:
            os.startfile(str(rp))
            self.status.set('Открыт отчёт: '+str(rp))
        except Exception as e:
            messagebox.showerror('Отчёт','Не удалось открыть отчёт:\n'+str(e))
        return rp
    def _close_results(self):
        try: self.w.unbind_all('<MouseWheel>')
        except Exception: pass
        win=getattr(self,'result_win',None); self.result_win=None
        try:
            rid=getattr(self,'_result_resize_id',None)
            if rid is not None and win is not None: win.after_cancel(rid)
        except Exception: pass
        self._result_resize_id=None
        if win is not None:
            try: win.destroy()
            except Exception: pass
    def _on_result_canvas_configure(self,event=None):
        if getattr(self,'_rendering_results',False): return
        win=getattr(self,'result_win',None)
        if win is None: return
        try:
            if not win.winfo_exists(): return
            w=self.result_canvas.winfo_width()
        except Exception: return
        if abs(w-getattr(self,'_last_canvas_w',0))<12: return
        if self._result_resize_id:
            try: win.after_cancel(self._result_resize_id)
            except Exception: pass
        try: self._result_resize_id=win.after(120,self._render_results)
        except Exception: pass
    def _zoom_results(self,delta,reset=False):
        if reset: self.preview_zoom=1.0
        else: self.preview_zoom=max(0.45,min(2.5,getattr(self,'preview_zoom',1.0)+delta))
        self._render_results()
    def _render_results(self):
        win=getattr(self,'result_win',None)
        if win is None: return
        try:
            if not win.winfo_exists(): return
        except Exception: return
        self._result_resize_id=None; self._rendering_results=True
        try:
            inner=self.result_inner; canvas=self.result_canvas
            for child in list(inner.winfo_children()): child.destroy()
            self.result_photos=[]
            cw=canvas.winfo_width(); avail=max(320,cw-48); self._last_canvas_w=cw
            zoom=max(0.45,min(2.5,getattr(self,'preview_zoom',1.0)))
            target_w=max(220,min(2600,int(avail*zoom)))
            from PIL import Image, ImageTk
            max_w=target_w
            for p in self.result_previews:
                path=p.get('image')
                card=tk.Frame(inner,bg=BG); card.pack(fill='x',padx=22,pady=(8,14))
                cap=tk.Frame(card,bg=BG); cap.pack(fill='x')
                tk.Label(cap,text=f'Вариант {p.get("variant")} · {p.get("kind")} · страниц: {len(p.get("pages") or [])}',bg=BG,fg=TEXT,font=FONT_BOLD).pack(side='left')
                if path: tk.Label(cap,text='  '+pathlib.Path(path).name,bg=BG,fg=MUTED,font=FONT_SMALL).pack(side='left')
                if path and os.path.isfile(path):
                    with Image.open(path) as im:
                        im=im.convert('RGB'); w0,h0=im.size; new_w=target_w; new_h=max(1,int(round(h0*new_w/w0)))
                        if (new_w,new_h)!=im.size: im=im.resize((new_w,new_h),Image.Resampling.LANCZOS)
                        ph=ImageTk.PhotoImage(im.copy())
                    self.result_photos.append(ph)
                    tk.Label(card,image=ph,bg=BG,bd=0).pack(anchor='w',pady=(6,0))
                    max_w=max(max_w,new_w)
                else:
                    tk.Label(card,text='Превью недоступно',bg=BG,fg=MUTED,font=FONT_SMALL).pack(anchor='w',pady=(6,0))
            inner_w=max(avail,max_w+44)
            canvas.itemconfigure(self.result_window_id,width=inner_w)
            self.zoom_label.set(f'{int(round(zoom*100))}%')
            inner.update_idletasks()
            canvas.configure(scrollregion=canvas.bbox('all'))
            if zoom<=1.01:
                try: canvas.xview_moveto(0)
                except Exception: pass
        except Exception:
            pass
        finally:
            self._rendering_results=False
    def show_results_preview(self,folder,previews,details):
        valid=[p for p in previews if p.get('image') and os.path.isfile(p['image'])]
        if not valid: return False
        self._close_results()
        win=tk.Toplevel(self.w); self.result_win=win; win.title('Готово — превью вариантов'); win.geometry('1120x820'); win.minsize(760,540); win.configure(background=BG)
        try: win.transient(self.w)
        except Exception: pass
        self.result_previews=valid; self.result_folder=folder; self.preview_zoom=1.0; self._last_canvas_w=0; self._result_resize_id=None; self._rendering_results=False
        try: self._ensure_issue_report(folder,details)
        except Exception: pass
        win.protocol('WM_DELETE_WINDOW',self._close_results)
        header=tk.Frame(win,bg=CARD,highlightthickness=1,highlightbackground=BORDER); header.pack(fill='x',padx=12,pady=(12,6))
        top=tk.Frame(header,bg=CARD); top.pack(fill='x',padx=14,pady=(10,4))
        tk.Label(top,text='Готово: превью вариантов',bg=CARD,fg=TEXT,font=('Segoe UI Semibold',14)).pack(side='left')
        ttk.Button(top,text='Закрыть',command=self._close_results,style='TButton').pack(side='right')
        ttk.Button(top,text='Открыть папку',command=lambda:self._open_folder(folder),style='Accent.TButton').pack(side='right',padx=(0,6))
        ttk.Button(top,text='Открыть отчёт',command=lambda:self._open_report(self.result_folder),style='TButton').pack(side='right',padx=(0,6))
        ttk.Button(top,text='Пересобрать…',command=lambda:self.rebuild_dialog(self.result_folder),style='TButton').pack(side='right',padx=(0,6))
        ttk.Button(top,text='Импорт правок…',command=lambda:self.import_edits_dialog(self.result_folder),style='TButton').pack(side='right',padx=(0,6))
        zbar=tk.Frame(header,bg=CARD); zbar.pack(fill='x',padx=14,pady=(0,6))
        tk.Label(zbar,text='Масштаб:',bg=CARD,fg=MUTED,font=FONT_SMALL).pack(side='left')
        ttk.Button(zbar,text='−',command=lambda:self._zoom_results(-0.15),style='TButton',width=3).pack(side='left',padx=2)
        self.zoom_label=tk.StringVar(value='100%')
        tk.Label(zbar,textvariable=self.zoom_label,bg=CARD,fg=MUTED,font=FONT_SMALL).pack(side='left',padx=4)
        ttk.Button(zbar,text='+',command=lambda:self._zoom_results(0.15),style='TButton',width=3).pack(side='left',padx=2)
        ttk.Button(zbar,text='По ширине',command=lambda:self._zoom_results(0,reset=True),style='TButton').pack(side='left',padx=(6,0))
        tk.Label(zbar,text=f'Вариантов: {len(valid)} · файлы: {folder}',bg=CARD,fg=MUTED,font=FONT_SMALL).pack(side='right')
        tk.Label(header,text=details,bg=CARD,fg=MUTED,font=FONT_SMALL,justify='left',anchor='w',wraplength=1030).pack(fill='x',padx=14,pady=(0,10))
        cf=tk.Frame(win,bg=BG); cf.pack(fill='both',expand=True,padx=12,pady=(0,12))
        canvas=tk.Canvas(cf,bg=BG,highlightthickness=0,bd=0); vbar=ttk.Scrollbar(cf,orient='vertical',command=canvas.yview); hbar=ttk.Scrollbar(cf,orient='horizontal',command=canvas.xview)
        canvas.configure(yscrollcommand=vbar.set,xscrollcommand=hbar.set)
        canvas.grid(row=0,column=0,sticky='nsew'); vbar.grid(row=0,column=1,sticky='ns'); hbar.grid(row=1,column=0,sticky='ew'); cf.rowconfigure(0,weight=1); cf.columnconfigure(0,weight=1)
        inner=tk.Frame(canvas,bg=BG); self.result_inner=inner; self.result_canvas=canvas; self.result_window_id=canvas.create_window((0,0),anchor='nw',window=inner)
        inner.bind('<Configure>',lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',self._on_result_canvas_configure)
        win.bind('<Escape>',lambda e:self._close_results())
        try: self.w.bind_all('<MouseWheel>',self._on_result_wheel,add='+')
        except Exception: pass
        win.update_idletasks(); self._render_results()
        try: win.lift(); win.focus_force()
        except Exception: pass
        return True
    # ---------- генерация варианта, манифест выпуска и пересборка ----------
    def _new_ai_state(self):
        ai_requested=bool(self.ai.get()); primary=self.current_provider()
        order=[primary]+[p for p in ai_api.PROVIDER_ORDER if p!=primary]
        keys={p:ai_api.load_key(KEY_FILES[p]) for p in order}
        active=[p for p in order if keys[p]]; chosen_models={p:self.settings['models'][p] for p in order}
        return {'requested':ai_requested,'primary':primary,'order':order,'keys':keys,'active':active,'chosen_models':chosen_models,
                'ok':{p:0 for p in order},'models_used':{},'failed':{},'first_local':None,'total_slots':0}
    def _ai_provider_order_text(self,state):
        return ', '.join(f'{PROVIDER_LABELS[p]} ({"ключ есть" if state["keys"][p] else "ключа нет"})' for p in state['order'])
    # ---------- разбор задания (плана выпуска) с помощью ИИ ----------
    def _brief_payload(self,prepared,assigned_photos,general_brief,pages_hint=0):
        """Данные для ИИ: общее задание, статьи проекта (номер, заголовок, задание статьи, объём, фото) и число полос шаблона."""
        self._ensure_photo_arrays()
        authors=self._engine_photo_authors()
        arts=[]
        for j,item in enumerate(prepared):
            own_brief=item.get('brief') if item.get('brief_source')=='задание статьи' else ''
            ph=[]
            for p in (assigned_photos[j] if assigned_photos and j<len(assigned_photos) else []):
                ph.append({'file':pathlib.Path(p).name,'author':authors.get(p,'')})
            arts.append({'index':j+1,'title':item.get('title') or '','brief':str(own_brief or ''),'chars':sum(len(r.get('text') or '') for r in (item.get('rows') or [])),'lead':str(item.get('lead') or '')[:200],'page':int(item.get('page') or 0),'photos':ph})
        photos=[]
        id_to_idx={item.get('id'):j+1 for j,item in enumerate(prepared) if item.get('id')}
        for i,p in enumerate(self.photos):
            idxs=[id_to_idx[aid] for aid in self._photo_article_ids(i) if aid in id_to_idx]
            photos.append({'index':i+1,'file':pathlib.Path(p).name,'author':self._photo_author_for(i),'article':idxs[0] if idxs else 0,'articles':idxs})
        payload={'issue_brief':str(general_brief or '').strip(),'template':{'pages':int(pages_hint or 0)},'articles':arts,'photos':photos}
        return payload
    # ---------- номер и дата выпуска (из задания / плана ИИ) для шапки газеты ----------
    def _issue_date_from_parts(self,day,month,year):
        try:
            day=int(day); month=int(month); year=int(year)
            if year<100: year+=2000
            if not (1<=day<=31 and 1<=month<=12 and 2000<=year<=2100): return None
            return {'day':day,'month':month,'year':year,'date_text':f'{day} {RU_MONTHS[month]} {year}'}
        except Exception:
            return None
    def _parse_issue_date(self,value):
        """Дата выпуска из ответа ИИ: «21 декабря 2026», «21.12.2026», «2026-12-21» или {day,month,year}; None — если не распознана."""
        if value is None: return None
        if isinstance(value,dict):
            return self._issue_date_from_parts(value.get('day'),value.get('month',value.get('month_number')),value.get('year'))
        s=' '.join(str(value).split()).lower().replace('ё','е')
        m=re.search(r'(\d{1,2})\s+([а-я]+)\s+(\d{4})',s)
        if m:
            mon=RU_MONTHS_NUM.get(m.group(2))
            if mon: return self._issue_date_from_parts(m.group(1),mon,m.group(3))
        m=re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})',s)
        if m: return self._issue_date_from_parts(m.group(3),m.group(2),m.group(1))
        m=re.search(r'(?<!\d)(\d{1,2})[./](\d{1,2})[./](\d{2,4})(?!\d)',s)
        if m: return self._issue_date_from_parts(m.group(1),m.group(2),m.group(3))
        return None
    def _parse_issue_from_brief(self,brief):
        """Запасной разбор номера и даты выпуска из текста задания (работает и без ИИ):
        «Планирование выпуска газеты «…» №13», «13 смена 2026 года (02.12.26 — 22.12.26)» → № 13, 22 декабря 2026."""
        t=str(brief or ''); info={}
        if not t.strip(): return info
        m=re.search(r'№\s*(\d{1,4})(?:\s*\(\s*(\d{1,4})\s*\))?',t[:800]) or re.search(r'№\s*(\d{1,4})(?:\s*\(\s*(\d{1,4})\s*\))?',t)
        if m:
            try: info['number']=int(m.group(1))
            except Exception: pass
            if m.group(2):
                try: info['total']=int(m.group(2))
                except Exception: pass
        dd=None
        # 1) явная дата выхода/развозки/подписания номера: «21 декабря (понедельник) — развозка по лагерям»
        y_m=re.search(r'смен\w*\s+(\d{4})|(\d{4})\s+год',t,re.I) or re.search(r'\b(20\d{2})\b',t)
        year=None
        if y_m:
            g=next((x for x in y_m.groups() if x),None)
            try: year=int(g) if g else None
            except Exception: year=None
        m=re.search(r'(\d{1,2})\s+([а-яё]+)[^\n;.]{0,70}?(развозк|выход\w*\s+(?:газет|номер)|подписан\w*\s+номер|день\s+выхода)',t,re.I)
        if m and year: dd=self._parse_issue_date(f'{m.group(1)} {m.group(2)} {year}')
        # 2) диапазон дат смены «(02.12.26 — 22.12.26)» → дата окончания смены (день выпуска/разъезда)
        if dd is None:
            m=re.search(r'\(\s*(\d{1,2})[./](\d{1,2})[./](\d{2,4})\s*[—–\-]+\s*(\d{1,2})[./](\d{1,2})[./](\d{2,4})\s*\)',t)
            if m: dd=self._issue_date_from_parts(m.group(4),m.group(5),m.group(6))
        if dd is None:
            m=re.search(r'(\d{1,2})\s+([а-яё]+)\s+(\d{4})',t,re.I)
            if m: dd=self._parse_issue_date(m.group(0))
        if dd: info.update(dd)
        return info
    def _normalize_issue(self,raw_issue,general_brief=''):
        """Итоговые номер/дата выпуска: приоритет у ответа ИИ (raw_issue), недостающее — из текста задания."""
        base=self._parse_issue_from_brief(general_brief)
        info={'number':base.get('number'),'total':base.get('total')}
        if base.get('date_text'): info.update({k:base[k] for k in ('day','month','year','date_text')})
        if isinstance(raw_issue,dict):
            def ti(v):
                if isinstance(v,bool): return None
                if isinstance(v,(int,float)):
                    try: return int(v)
                    except Exception: return None
                m=re.search(r'\d+',str(v or ''))
                return int(m.group()) if m else None
            n=ti(raw_issue.get('number',raw_issue.get('no',raw_issue.get('issue'))))
            if n and 0<n<=9999: info['number']=n
            tot=ti(raw_issue.get('total',raw_issue.get('total_number')))
            if tot and 0<tot<=999999: info['total']=tot
            dv=raw_issue.get('date',raw_issue.get('date_text'))
            d=self._parse_issue_date(dv if dv is not None else raw_issue)
            if d: info.update(d)
        if info.get('number') is None and not info.get('date_text'): return None
        if not info.get('date_text'):
            for k in ('day','month','year'): info.pop(k,None)
        return info
    def _issue_info(self,general_brief,plan=None):
        """Номер и дата выпуска для шапки газеты: из плана ИИ (plan['issue']) с дополнением из текста задания; None — если не найдено."""
        ai_issue=plan.get('issue') if isinstance(plan,dict) and isinstance(plan.get('issue'),dict) else None
        return self._normalize_issue(ai_issue,general_brief)
    def _normalize_brief_plan(self,raw,n_articles,max_pages=0,general_brief=''):
        """Приводит ответ ИИ к плану: {'articles':[{article,page,order,rubric,heading,photo}], 'pages':[{page,rubric,materials}], 'notes', 'style'}.
        page — 0-based номер полосы шаблона (-1 — статья не сопоставлена с заданием/вне полос); article — 0-based индекс статьи."""
        if not isinstance(raw,dict) or n_articles<1: return None
        layout=raw.get('layout') if isinstance(raw.get('layout'),dict) else raw
        if not isinstance(layout,dict): return None
        def to_int(v):
            if isinstance(v,bool): return None
            if isinstance(v,(int,float)):
                try: return int(v)
                except Exception: return None
            m=re.search(r'-?\d+',str(v or ''))
            return int(m.group()) if m else None
        def clean_page(pg):
            if pg is None or pg<1: return -1
            if max_pages>0 and pg>max_pages: return -1
            return pg-1
        arts=[None]*n_articles
        def register(a_idx,pg,order,entry):
            if a_idx is None or not (0<=a_idx<n_articles): return
            cur=arts[a_idx]
            page0=clean_page(to_int(pg))
            order_v=to_int(order); order_v=order_v if order_v is not None and order_v>=0 else 0
            new={'article':a_idx,'page':page0,'order':order_v,'rubric':str(entry.get('rubric') or entry.get('theme') or '').strip(),'heading':str(entry.get('heading') or '').strip(),'photo':str(entry.get('photo') or entry.get('photoNote') or entry.get('photo_note') or '').strip()}
            if cur is None or (cur['page']<0 and new['page']>=0):
                arts[a_idx]=new
            else:
                for k in ('rubric','heading','photo'):
                    if not cur.get(k) and new.get(k): cur[k]=new[k]
        # 1) явное соответствие layout.articles
        for e in (layout.get('articles') or []):
            if not isinstance(e,dict): continue
            ai=to_int(e.get('article',e.get('index')))
            if ai is None or not (1<=ai<=n_articles): continue
            register(ai-1,e.get('page'),e.get('order',e.get('position')),e)
        # 2) полосы и материалы (если в articles чего-то нет — берём из pages.materials)
        pages=[]
        for pi,e in enumerate(layout.get('pages') or []):
            if not isinstance(e,dict): continue
            pg=to_int(e.get('page')); pg=pg if pg and pg>=1 else pi+1
            rubric=str(e.get('rubric') or e.get('theme') or '').strip()
            mats=e.get('materials') if isinstance(e.get('materials'),list) else (e.get('blocks') if isinstance(e.get('blocks'),list) else [])
            plist=[]
            for mi,m in enumerate(mats):
                if not isinstance(m,dict): continue
                art_i=to_int(m.get('article',m.get('index')))
                art_n=art_i if art_i and 1<=art_i<=n_articles else 0
                entry={'theme':str(m.get('theme') or '').strip(),'heading':str(m.get('heading') or '').strip(),'chars':to_int(m.get('chars')) or 0,'author':str(m.get('author') or '').strip(),'photo':str(m.get('photo') or '').strip(),'article':art_n}
                plist.append(entry)
                if art_n:
                    register(art_n-1,pg,mi,{'rubric':rubric,'heading':entry['heading'],'photo':entry['photo']})
            pages.append({'page':pg,'rubric':rubric,'materials':plist})
        for a in range(n_articles):
            if arts[a] is None: arts[a]={'article':a,'page':-1,'order':a,'rubric':'','heading':'','photo':''}
        # порядок внутри полосы: order из ответа; при равенстве — по номеру статьи
        by_page={}
        for a in arts:
            if a['page']>=0: by_page.setdefault(a['page'],[]).append(a)
        for pg,lst in by_page.items():
            lst.sort(key=lambda x:(x['order'],x['article']))
            for k,a in enumerate(lst): a['order']=k
        notes=str(layout.get('notes') or raw.get('notes') or raw.get('description') or '').strip()[:600]
        style=None
        try:
            src=dict(raw.get('style') or {}) if isinstance(raw.get('style'),dict) else {}
            for k in ('titleSize','bodySize','accent','photoFraction','description'):
                if k in raw and k not in src: src[k]=raw.get(k)
            if any(k in src for k in ('titleSize','bodySize','accent','photoFraction')):
                cand=dict(local_style(0)); cand.update({k:src[k] for k in ('titleSize','bodySize','accent','photoFraction') if k in src})
                style=normalize_style(cand)
        except Exception:
            style=None
        issue_raw=layout.get('issue') if isinstance(layout.get('issue'),dict) else (raw.get('issue') if isinstance(raw.get('issue'),dict) else None)
        issue=self._normalize_issue(issue_raw,general_brief)
        return {'articles':arts,'pages':pages,'notes':notes,'style':style,'issue':issue}
    def _run_brief_plan(self,prepared,assigned_photos,general_brief,pages_hint,ai_state,log_folder):
        """Просит ИИ разобрать задание (общее и задания статей) и вернуть план вёрстки. None — если заданий нет или ИИ недоступен."""
        if not ai_state.get('requested'): return None
        has_brief=bool(str(general_brief or '').strip()) or any(item.get('brief_source')=='задание статьи' and str(item.get('brief') or '').strip() for item in prepared)
        if not has_brief: return None
        state=ai_state.setdefault('brief',{'attempted':True,'ok':False,'provider':'','model':'','notes':''}); state['attempted']=True
        payload=self._brief_payload(prepared,assigned_photos,general_brief,pages_hint)
        for provider in list(ai_state['order']):
            if provider not in ai_state['active']: continue
            key=ai_state['keys'].get(provider); model=ai_state['chosen_models'].get(provider)
            if not key: continue
            ptitle=PROVIDER_LABELS[provider]
            self.status.set(f'Анализ задания (ИИ): {ptitle}…')
            try: self.w.update_idletasks()
            except Exception: pass
            self.log_ai(log_folder,f'анализ задания: запрос {ptitle} / {model}')
            try:
                raw=ai_api.ask_brief(payload,model,key,provider=provider)
                plan=self._normalize_brief_plan(raw,len(prepared),pages_hint or 0,general_brief)
                if plan is None: raise ValueError('ИИ вернул пустой план вёрстки')
                plan['provider']=provider; plan['model']=model
                state.update({'ok':True,'provider':provider,'model':model,'notes':plan.get('notes','')})
                matched=sum(1 for a in plan['articles'] if a['page']>=0)
                self.log_ai(log_folder,f'анализ задания: план получен ({ptitle}), полос в плане: {len(plan.get("pages") or [])}, статей сопоставлено: {matched} из {len(prepared)}'+(f'; {plan.get("notes")}' if plan.get('notes') else ''))
                return plan
            except Exception as e:
                if isinstance(e,ai_api.AIError): msg=str(e)
                else: msg=f'{type(e).__name__}: {e}'
                ai_state['failed'][provider]=msg
                try: ai_state['active'].remove(provider)
                except ValueError: pass
                self.log_ai(log_folder,f'анализ задания: {ptitle} недоступен ({msg}); исключён до конца запуска')
        self.log_ai(log_folder,'анализ задания: ИИ недоступен — используется обычное распределение статей')
        return None
    def _brief_plan_for_js(self,plan):
        if not isinstance(plan,dict): return None
        arts=[]
        for a in (plan.get('articles') or []):
            if not isinstance(a,dict): continue
            arts.append({'index':int(a.get('article',0)),'page':int(a.get('page',-1)),'order':int(a.get('order',0)),'rubric':str(a.get('rubric') or ''),'heading':str(a.get('heading') or ''),'photo':str(a.get('photo') or '')})
        pages=[]
        for p in (plan.get('pages') or []):
            if isinstance(p,dict): pages.append({'page':int(p.get('page',0) or 0),'rubric':str(p.get('rubric') or '')})
        return {'articles':arts,'pages':pages,'notes':str(plan.get('notes') or '')}
    def _remember_issue_dir(self,folder):
        self.last_issue_dir=str(pathlib.Path(folder)); self.settings['last_issue']=self.last_issue_dir
        write_json(SETTINGS,self.settings)
    def _prepare_layout_input(self,d):
        """Готовит статьи и привязку фото для движка (как в create). d дополняется полями legacy-режима."""
        general_brief=self.texts['general'].get('1.0','end-1c').strip()
        self.sync_current_article()
        articles=[{'id':a.get('id'),'title':a['title'].strip(),'lead':(a.get('lead') or '').strip(),'body':a['body'],'quotes':a['quotes'],'brief':a['brief'].strip(),'source':a.get('source',''),'page':self._parse_article_page(a.get('page'))} for a in self.articles]
        new_engine=d['kind'] in ('Полоса','Разворот')
        prepared=[]
        if new_engine:
            for idx,a in enumerate(articles):
                parsed=parse_article(a['body'],a['title'],a['quotes'])
                if not parsed['rows']: raise ValueError(f'Статья {idx+1}: добавьте основной текст')
                # Лид: явный текст из вкладки «Лид», иначе строка **…** в начале текста (parse_article);
                # если и её нет — движок шаблона возьмёт 1–2 первых предложения текста.
                lead=a['lead'] or parsed['subtitle']
                prepared.append({'id':a.get('id'),'title':parsed['title'],'subtitle':lead,'lead':lead,'parsed_subtitle':parsed['subtitle'],'rows':parsed['rows'],'quotes':parsed['quotes'],'brief':a['brief'] or general_brief,'brief_source':'задание статьи' if a['brief'] else 'общее задание макета','page':a.get('page')})
        else:
            body_all='\n\n'.join(a['body'] for a in articles if a['body'].strip())
            title_all=next((a['title'] for a in articles if a['title'].strip()),'Без заголовка')
            quotes_all='\n'.join(q for a in articles for q in parse_article(a['body'],a['title'],a['quotes'])['quotes'])
            first_brief=next((a['brief'] for a in articles if a['brief'].strip()),'')
            parsed=parse_article(body_all,title_all,quotes_all)
            lead_all=next((a['lead'] for a in articles if a['lead']),parsed['subtitle'])
            d['title']=title_all; d['body']=body_all; d['quotes']=quotes_all; d['brief']=first_brief or general_brief
            prepared=[{'title':title_all,'subtitle':lead_all,'lead':lead_all,'rows':parsed['rows'],'quotes':parsed['quotes'],'brief':d['brief'],'brief_source':'задание статьи' if first_brief else 'общее задание макета'}]
        assigned_photos=self._assigned_photos_for(prepared) if new_engine else None
        return new_engine,prepared,assigned_photos
    def _generate_variant(self,d,new_engine,prepared,assigned_photos,sample_mode,samples,i,folder,ai_state,log_folder=None,total_variants=None,brief_plan=None,on_progress=None,issue_info=None):
        """Создаёт один вариант (все статьи) в папке folder: .indd/.idml/.pdf, отчёт и превью. Возвращает результат и метаданные для манифеста."""
        folder=pathlib.Path(folder)
        log_folder=pathlib.Path(log_folder) if log_folder else folder
        total_variants=total_variants if total_variants is not None else d['variants']
        def report_progress(frac):
            if on_progress is not None:
                try: on_progress(float(frac))
                except Exception: pass
        ai_requested=ai_state['requested']; active=ai_state['active']; chosen_models=ai_state['chosen_models']
        profile=None; vkind=d['kind']; vgeo=None; vtemplate=None; sample_name=None
        image_sample_mode=False; image_sample_sample=None; image_lay={}; image_crops=[]
        base_style=normalize_style(local_style(i))
        # Источник стиля для «Полосы»/«Разворота»: при включённом флажке «Использовать шаблон проекта (папка templates)»
        # всегда используется шаблон проекта из <папка проекта>/templates; если флажок снят — явно выбранные образцы
        # (при включённом флажке «Использовать образцы»), иначе настройки макета.
        explicit=self._explicit_samples(samples)
        tpl_profile=None; tpl_name=None
        if new_engine and self.use_template.get():
            tpl_profile,tpl_name=self._project_template_profile_info()
        clone_src=None
        if tpl_profile is not None:
            profile=tpl_profile; vgeo=sample_lib.profile_geometry(profile); vkind=vgeo['kind']
            base_style=normalize_style(sample_lib.profile_style(profile))
            vtemplate=sample_lib.template_pattern(profile); sample_name=tpl_name
            # Пользовательский шаблон (не встроенный) копируется целиком: оформление, маски, логотип,
            # карточки и готовые тексты остаются из шаблона, заменяется только содержимое статей проекта.
            clone_src=self._template_clone_source()
        elif new_engine and sample_mode and self.use_samples.get() and explicit:
            sample=explicit[i%len(explicit)]; profile=sample.get('profile') or {}
            vgeo=sample_lib.profile_geometry(profile); vkind=vgeo['kind']
            base_style=normalize_style(sample_lib.profile_style(profile))
            vtemplate=sample_lib.template_pattern(profile); sample_name=str(sample.get('name') or profile.get('source') or 'образец')
            # Единственный образец в проекте — картинка: режим ИИ Арт-директора «макет по образцу-картинке»
            if len(explicit)==1 and (profile.get('image_sample') or str(sample.get('type') or '').upper()=='IMAGE'):
                image_sample_mode=True; image_sample_sample=sample
        clone_mode=clone_src is not None
        if clone_mode:
            # Шрифты оформления шаблона: в templates проекта и рядом с файлами выпуска
            try: self._ensure_project_document_fonts()
            except Exception: pass
            try: self._ensure_issue_document_fonts(folder)
            except Exception: pass
            ai_state['template_clone']=True
            self.log_ai(log_folder,'режим шаблона проекта: оформление, маски и готовые тексты копируются из шаблона; ИИ-стили не запрашиваются')
        elif image_sample_mode:
            self.log_ai(log_folder,f'режим образца-картинки «{sample_name}»: макет повторяет образец (фото вырезаются из образца, заголовок и текст — в областях образца); ИИ-стили не запрашиваются')
        else:
            ai_state['total_slots']+=len(prepared)
        if clone_mode: status_note=f' · шаблон «{sample_name}»'
        elif sample_mode: status_note=f' · образец «{sample_name}»'
        else: status_note=''
        self.status.set(f'Вариант {i+1} из {total_variants}'+status_note+'…')
        try: self.w.update_idletasks()
        except Exception: pass
        report_progress(0.0)
        variant_styles=[]
        for j,item in enumerate(prepared):
            style=dict(base_style); used=None
            slot_prefix=f'Вариант {i+1}'+(f', статья {j+1}' if new_engine else '')
            if clone_mode or image_sample_mode:
                variant_styles.append(style); continue
            while ai_requested and active:
                provider=active[0]; ptitle=PROVIDER_LABELS[provider]; model=chosen_models[provider]
                self.status.set(slot_prefix+f': запрос к {ptitle}…')
                try: self.w.update_idletasks()
                except Exception: pass
                self.log_ai(log_folder,f'{slot_prefix.lower()}: запрос {ptitle} / {model} ({item["brief_source"]})')
                try:
                    payload={'kind':vkind,'variant':i+1,'title':item['title'],'body':'\n'.join(r['text'] for r in item['rows']),'brief':item['brief']}
                    if new_engine:
                        payload['article']=j+1; payload['articlesTotal']=len(prepared)
                        if assigned_photos is not None: payload['photoCount']=len(assigned_photos[j])
                    if sample_mode and profile:
                        payload['sample']={'width_mm':profile.get('width_mm'),'height_mm':profile.get('height_mm'),'columns':profile.get('columns'),'kind':vkind,
                                           'title_size':profile.get('title_size'),'body_size':profile.get('body_size'),'accent':profile.get('accent'),'photo_fraction':profile.get('photo_fraction')}
                    a=ai_api.ask_ai(payload,model,ai_state['keys'][provider],provider=provider)
                    merged=dict(style); merged.update(a); style=normalize_style(merged)
                    ai_state['ok'][provider]+=1; ai_state['models_used'][provider]=model; used=provider
                    self.log_ai(log_folder,f'{slot_prefix.lower()}: {ptitle} вернул параметры оформления')
                    break
                except ai_api.AIError as e:
                    ai_state['failed'][provider]=str(e); active.remove(provider)
                    self.log_ai(log_folder,f'{slot_prefix.lower()}: {ptitle} недоступен ({e}); исключён до конца запуска')
                except ValueError as e:
                    ai_state['failed'][provider]='некорректные параметры: '+str(e); active.remove(provider)
                    self.log_ai(log_folder,f'{slot_prefix.lower()}: {ptitle} вернул некорректные параметры ({e}); исключён до конца запуска')
                except Exception as e:
                    ai_state['failed'][provider]='непредвиденная ошибка: '+str(e); active.remove(provider)
                    self.log_ai(log_folder,f'{slot_prefix.lower()}: {ptitle}: {type(e).__name__}: {e}; исключён до конца запуска')
            if ai_requested and used is None:
                if ai_state['first_local'] is None: ai_state['first_local']=(i+1,j+1)
                self.log_ai(log_folder,f'{slot_prefix.lower()}: локальный движок')
            variant_styles.append(style)
            report_progress(0.55*(j+1)/max(1,len(prepared)))
        variant_parts=None
        report_progress(0.05 if (clone_mode or image_sample_mode) else 0.55)
        if clone_mode:
            # В режиме шаблона все варианты одинаковы по оформлению и содержимому: вариант 2+ копируется
            # из variant_1 (файлы и превью), чтобы не открывать тяжёлый шаблон заново.
            reused=False
            if i>0 and (folder/'variant_1.indd').is_file() and (folder/'variant_1_report.txt').is_file():
                try:
                    shutil.copy2(folder/'variant_1.indd',folder/f'variant_{i+1}.indd')
                    for ext in ('.idml','.pdf'):
                        if (folder/f'variant_1{ext}').is_file(): shutil.copy2(folder/f'variant_1{ext}',folder/f'variant_{i+1}{ext}')
                    prev_dir=folder/'previews'
                    if prev_dir.is_dir():
                        for n in range(1,500):
                            p=prev_dir/f'variant_1_page_{n}.jpg'
                            if not p.exists(): break
                            shutil.copy2(p,prev_dir/f'variant_{i+1}_page_{n}.jpg')
                    result=(folder/'variant_1_report.txt').read_text(encoding='utf-8'); reused=True
                    self.log_ai(log_folder,f'вариант {i+1}: копия варианта 1 (режим шаблона проекта — варианты одинаковы)')
                    try: self._ensure_issue_document_fonts(folder)
                    except Exception: pass
                except Exception:
                    reused=False
            if not reused:
                cfg_articles=[]
                for j,item in enumerate(prepared):
                    cfg_articles.append({'title':item['title'],'subtitle':item['subtitle'],'rows':item['rows'],'quotes':item['quotes'],'page':int(item.get('page') or 0)})
                # Фото в стиле шаблона: если фото шаблона чёрно-белые — ставим ч/б копии фото статей
                photo_style,clone_assigned,clone_all_photos=self._prepare_clone_photos(assigned_photos)
                authors=self._engine_photo_authors()
                for orig,newp in zip(self.photos,clone_all_photos):
                    if orig in authors: authors[newp]=authors[orig]
                variant_cfg={'mode':'template','templateFile':clone_src.as_posix(),'linkDirs':[p.as_posix() for p in self._template_link_dirs()],
                             'articles':cfg_articles,'photos':clone_all_photos,'articlePhotos':clone_assigned,'mainPhotos':self._main_photo_paths(),
                             'photoAuthors':authors,'photoStyle':photo_style,'briefPlan':self._brief_plan_for_js(brief_plan),'issueInfo':issue_info,'folder':folder.as_posix(),'index':i}
                result=run_js(variant_cfg)
        elif new_engine:
            if image_sample_mode:
                # Режим ИИ Арт-директора по образцу-картинке: повторяем структуру образца —
                # вырезанные из образца фото на тех же местах, заголовок и текст — в областях образца.
                try:
                    isd=self._image_sample_layout(image_sample_sample,ai_state=ai_state,log_folder=log_folder,photo_text_mode=self._photo_text_mode())
                except Exception as e:
                    raise ValueError('Не удалось разобрать образец-картинку: '+str(e))
                image_lay=isd.get('layout') or {}; image_crops=isd.get('crops') or []
                image_layout_source='ai' if (isd.get('source')=='ai' or image_lay.get('source')=='ai') else 'heuristic'
                image_layout_label=('ИИ-зрение ('+PROVIDER_LABELS.get(image_lay.get('provider') or '','')+', модель '+(image_lay.get('model') or '')+')') if image_layout_source=='ai' else 'локальный разбор картинки (эвристика)'
                try: general_txt=self.texts['general'].get('1.0','end-1c') if hasattr(self,'texts') else ''
                except Exception: general_txt=''
                brief_headings=self._extract_brief_headings(general_txt)
                for item in prepared:
                    for h in self._extract_brief_headings(item.get('brief') or ''):
                        if h.lower() not in [x.lower() for x in brief_headings]: brief_headings.append(h)
                pboxes=[]; image_cleaned=set(image_lay.get('cleaned_photos') or [])
                for k,b in enumerate(image_lay.get('photo_boxes') or []):
                    if k<len(image_crops):
                        pboxes.append({'x':b.get('x',0),'y':b.get('y',0),'w':b.get('w',0),'h':b.get('h',0),'file':image_crops[k],'cleaned':k in image_cleaned})
                cfg_articles=[]; image_blocks=[]; image_intro_paras=[]
                for j,item in enumerate(prepared):
                    # рубрики блоков («Урожай года» и т. п.) — из строк статьи; подзаголовок на плашке — из строки **…** или лида;
                    # вводный абзац (лид) идёт в текст перед блоками
                    arows,aheads,ablocks,aintro=self._split_article_blocks(item.get('rows') or [])
                    deck=(item.get('parsed_subtitle') or '').strip() or (item.get('subtitle') or '').strip()
                    intro=(item.get('lead') or '').strip() if (item.get('parsed_subtitle') or '').strip() else ''
                    if intro and intro==deck: intro=''
                    image_blocks.extend(ablocks)
                    if intro: image_intro_paras.append(intro)
                    image_intro_paras.extend(aintro)
                    cfg_articles.append({'title':item['title'],'subtitle':deck,'intro':intro,'rows':arows,'quotes':item['quotes']})
                # Постатейная раскладка по блокам образца: каждая рубрика образца (по порядку чтения) получает максимально
                # похожий по тексту блок из статей (сравнение рубрики и подзаголовка с прочитанным ИИ-зрением текстом образца),
                # а текст блока — в текстовые области под этой рубрикой; вводный абзац — в области без рубрики над ними.
                raw_heading_boxes=[b for b in (image_lay.get('title_boxes') or []) if b.get('role')=='heading']
                image_tboxes=list(image_lay.get('text_boxes') or [])
                img_spread=(vkind=='Разворот')
                # ИИ-зрение часто возвращает и рубрику («УРОЖАЙ ГОДА»), и подзаголовок под ней («14 млн т зерна…»)
                # отдельными областями headings: отделяем подзаголовки блоков (role='subhead', синие) от рубрик
                rubrics,subheads,sub_by_block=self._classify_heading_boxes(raw_heading_boxes,image_blocks)
                image_heading_boxes=rubrics
                image_blocks_cfg=None; image_intro_cfg=None; image_blocks_meta=[]; image_text_mode='flow'
                if image_heading_boxes and image_tboxes and image_blocks:
                    assigned_t,intro_t=self._associate_text_boxes(image_heading_boxes,image_tboxes,spread=img_spread)
                    match=self._match_blocks_to_headings(image_blocks,image_heading_boxes)
                    # явные подзаголовки от ИИ уже привязаны к блокам; для блоков без отдельной области подзаголовка
                    # (ИИ вернул только рубрику с текстом sub) делаем область подзаголовка из промежутка между рубрикой
                    # и текстовой областью блока — тогда синий подзаголовок снова стоит над текстом, как в образце
                    have_sub=set(sb.get('_block') for sb in subheads if sb.get('_block') is not None)
                    for hi,h in enumerate(image_heading_boxes):
                        bi=match.get(hi)
                        if bi is None or bi in have_sub: continue
                        blk=image_blocks[bi]
                        if not str(blk.get('deck') or '').strip(): continue
                        txts=assigned_t.get(hi) or []
                        if not txts: continue
                        sbox=self._make_sub_box(h,image_tboxes[txts[0]],image_lay.get('photo_boxes') or [],spread=img_spread)
                        if sbox:
                            sbox['_block']=bi; subheads.append(sbox); have_sub.add(bi)
                    if subheads: subheads=self._order_heading_boxes(subheads,spread=img_spread)
                    sub_idx_by_block={}
                    for si,sb in enumerate(subheads):
                        bi=sb.get('_block')
                        if bi is not None and bi not in sub_idx_by_block: sub_idx_by_block[bi]=si
                    # постатейная раскладка — только если КАЖДЫЙ блок статей получил свою рубрику образца и текстовые области
                    # (иначе — общий поток текста, чтобы не потерять текст «лишних» блоков)
                    per_block_ok=bool(match) and len(match)==len(image_blocks) and all(bool(assigned_t.get(hi)) for hi in match) and (not image_intro_paras or bool(intro_t))
                    if per_block_ok:
                        image_blocks_cfg=[]
                        for hi,h in enumerate(image_heading_boxes):
                            bi=match.get(hi); txts=list(assigned_t.get(hi) or [])
                            if bi is not None:
                                blk=image_blocks[bi]; sbox=sub_idx_by_block.get(bi)
                                image_blocks_cfg.append({'index':hi,'box':hi,'heading':blk['heading'],'deck':blk['deck'],'paras':list(blk['paras']),'textBoxes':txts,'subBox':sbox})
                                image_blocks_meta.append({'box':hi,'heading':blk['heading'],'sample_heading':str(h.get('text') or ''),'textboxes':txts,'matched':True,'sub_box':sbox})
                            else:
                                image_blocks_meta.append({'box':hi,'heading':'','sample_heading':str(h.get('text') or ''),'textboxes':txts,'matched':False,'sub_box':None})
                        image_intro_cfg={'paras':list(image_intro_paras),'textBoxes':list(intro_t)}
                        image_text_mode='blocks'
                elif subheads:
                    subheads=self._order_heading_boxes(subheads,spread=img_spread)
                subheads_clean=[{k:v for k,v in sb.items() if not str(k).startswith('_')} for sb in subheads]
                image_title_boxes=[b for b in (image_lay.get('title_boxes') or []) if b.get('role')!='heading']+rubrics+subheads_clean
                image_colors={k:image_lay.get(k) for k in ('title_color','title_first_color','heading_color','heading_color2','subhead_color','deck_bg','deck_color') if image_lay.get(k)}
                image_clean_src=str(image_lay.get('clean_source') or 'none')
                image_photo_text_mode=str(image_lay.get('photo_text_mode') or self._photo_text_mode())
                image_clean_label=''; image_clean_prov=''; image_clean_model=''
                if image_clean_src=='ai':
                    image_clean_prov=str(image_lay.get('clean_provider') or ''); image_clean_model=str(image_lay.get('clean_model') or '')
                    image_clean_label='ИИ-закрашивание текста фоном ('+PROVIDER_LABELS.get(image_clean_prov,'')+', модель '+image_clean_model+')'
                elif image_clean_src=='local':
                    image_clean_label='локальное закрашивание текста (эвристика)'
                elif image_photo_text_mode=='none':
                    image_clean_label='не выполняется (выбрано «Не удалять текст с фото»)'
                elif image_photo_text_mode=='ai':
                    image_clean_label='не выполнялась — ИИ-закрашивание недоступно (текст на фото образца остался)'
                variant_cfg={'mode':'imageSample','folder':folder.as_posix(),'index':i,'kind':vkind,'width':vgeo['width'],'height':vgeo['height'],
                             'titleBoxes':image_title_boxes,'textBoxes':image_tboxes,'photoBoxes':pboxes,
                             'titleColor':image_lay.get('title_color') or [0,0,0,100],'titleFirstColor':image_lay.get('title_first_color'),
                             'headingColor':image_lay.get('heading_color'),'headingColor2':image_lay.get('heading_color2'),'subheadColor':image_lay.get('subhead_color'),
                             'deckBg':image_lay.get('deck_bg'),'deckColor':image_lay.get('deck_color'),
                             'articles':cfg_articles,'style':variant_styles[0] if variant_styles else dict(base_style),
                             'blocks':image_blocks_cfg,'introBlock':image_intro_cfg,
                             'briefHeadings':brief_headings,'layoutSource':image_layout_label,'cleanSource':image_clean_label,'sampleName':sample_name or '','sampleFile':pathlib.Path(str(image_sample_sample.get('file') or '')).as_posix()}
                result=run_js(variant_cfg)
            else:
                variant_parts=[split_rows(item['rows'],2 if vkind=='Разворот' else 1) for item in prepared]
                cfg_articles=[]
                plan_kick={}
                if isinstance(brief_plan,dict):
                    for a in (brief_plan.get('articles') or []):
                        if isinstance(a,dict):
                            k=str(a.get('heading') or a.get('rubric') or '').strip()
                            if k: plan_kick[int(a.get('article',-1))]=k[:60]
                for j,item in enumerate(prepared):
                    cfg_articles.append({'title':item['title'],'subtitle':item['subtitle'],'rows':item['rows'],'quotes':item['quotes'],'parts':variant_parts[j],'style':variant_styles[j],'kicker':plan_kick.get(j,''),'page':int(item.get('page') or 0)})
                variant_cfg=dict(d,mode='create',articles=cfg_articles,photos=self.photos,articlePhotos=assigned_photos,mainPhotos=self._main_photo_paths(),photoAuthors=self._engine_photo_authors(),template=self.template,folder=folder.as_posix(),index=i)
                if vgeo:
                    variant_cfg.update(kind=vkind,width=vgeo['width'],height=vgeo['height'],columns=vgeo['columns'],margin=vgeo['margin'],gutter=vgeo['gutter'],pattern=vtemplate)
                result=run_js(variant_cfg)
        else:
            result=run_js(dict(d,mode='create',style=variant_styles[0],photos=self.photos,mainPhotos=self._main_photo_paths(),photoAuthors=self._engine_photo_authors(),template=self.template,folder=folder.as_posix(),index=i))
        (folder/f'variant_{i+1}_report.txt').write_text(str(result),encoding='utf-8')
        if clone_mode:
            preview=self._compose_variant_preview(folder,i,vkind)
            clone_pages,page_starts,photo_map,slot_list,aux_list=self._parse_template_clone_report(str(result),len(prepared))
            if not clone_pages: clone_pages=max(page_starts)+1 if page_starts else 0
            for x in photo_map: x['author']=self._author_for_entry(x.get('photo'))
            photo_style='bw' if 'Стиль фото: чёрно-белый' in str(result) else 'color'
            meta={'index':i,'file':f'variant_{i+1}.indd','engine':'new','kind':vkind,'pages':clone_pages,
                  'article_ids':[item.get('id') or '' for item in prepared],
                  'articles':[{'index':j,'id':prepared[j].get('id') or '','title':prepared[j]['title'],'pages':1,'start':page_starts[j]} for j in range(len(prepared))],
                  'params':{'kind':vkind,'width':vgeo['width'] if vgeo else d['width'],'height':vgeo['height'] if vgeo else d['height'],'columns':vgeo['columns'] if vgeo else d['columns'],'margin':vgeo['margin'] if vgeo else d['margin'],'gutter':vgeo['gutter'] if vgeo else d['gutter'],'pattern':vtemplate,'sample':sample_name or '',
                            'template_clone':True,'template_file':clone_src.name,'template_photos':photo_map,'template_slots':slot_list,'template_aux':aux_list,'photo_style':photo_style,
                            'article_pages':[int(item.get('page') or 0) for item in prepared],
                            **({'issue':issue_info} if isinstance(issue_info,dict) else {})},
                  'article_styles':variant_styles}
        elif new_engine:
            preview=self._compose_variant_preview(folder,i,vkind)
            if image_sample_mode:
                meta={'index':i,'file':f'variant_{i+1}.indd','engine':'new','kind':vkind,'pages':1,
                      'article_ids':[item.get('id') or '' for item in prepared],
                      'articles':[{'index':j,'id':prepared[j].get('id') or '','title':prepared[j]['title'],'pages':(1 if j==0 else 0),'start':0} for j in range(len(prepared))],
                      'params':{'kind':vkind,'width':vgeo['width'] if vgeo else d['width'],'height':vgeo['height'] if vgeo else d['height'],'columns':vgeo['columns'] if vgeo else d['columns'],'margin':vgeo['margin'] if vgeo else d['margin'],'gutter':vgeo['gutter'] if vgeo else d['gutter'],'pattern':vtemplate,'sample':sample_name or '',
                                'image_sample':True,'sample_image':pathlib.Path(str(image_sample_sample.get('file') or '')).as_posix(),
                                'sample_photos':list(image_crops),'layout_source':image_layout_source,'layout_provider':image_lay.get('provider') or '','layout_model':image_lay.get('model') or '',
                                'layout_colors':image_colors,'sample_blocks':image_blocks_meta,'layout_text_mode':image_text_mode,
                                'photos_cleaned':sorted(image_cleaned),'photos_total':len(image_crops),
                                'clean_source':image_clean_src,'clean_provider':image_clean_prov,'clean_model':image_clean_model,'clean_label':image_clean_label,'photo_text_mode':image_photo_text_mode,
                                'sample_boxes':{'title':list(image_title_boxes),'text':list(image_lay.get('text_boxes') or []),'photo':list(image_lay.get('photo_boxes') or [])}},
                      'article_styles':variant_styles}
            else:
                ppa=[len(p) for p in variant_parts]; starts=[]; acc=0
                for n in ppa: starts.append(acc); acc+=n
                meta={'index':i,'file':f'variant_{i+1}.indd','engine':'new','kind':vkind,'pages':acc,
                      'article_ids':[item.get('id') or '' for item in prepared],
                      'articles':[{'index':j,'id':prepared[j].get('id') or '','title':prepared[j]['title'],'pages':ppa[j],'start':starts[j]} for j in range(len(prepared))],
                      'params':{'kind':vkind,'width':vgeo['width'] if vgeo else d['width'],'height':vgeo['height'] if vgeo else d['height'],'columns':vgeo['columns'] if vgeo else d['columns'],'margin':vgeo['margin'] if vgeo else d['margin'],'gutter':vgeo['gutter'] if vgeo else d['gutter'],'pattern':vtemplate,'sample':sample_name or ''},
                      'article_styles':variant_styles}
        else:
            preview=self._compose_variant_preview(folder,i,d['kind'])
            meta={'index':i,'file':f'variant_{i+1}.indd','engine':'legacy','kind':d['kind'],'pages':1,'article_ids':[],'articles':[],'params':{'kind':d['kind']},'article_styles':[]}
        report_progress(1.0)
        return {'result':result,'preview':preview,'vkind':vkind if new_engine else d['kind'],'sample_name':sample_name or '','meta':meta,'clone':clone_mode}

    def create(self):
        self._begin_busy()
        try:
            self.status.set('Подготовка к созданию выпуска…')
            self._progress(0,1)
            self.save_settings(); self.sync_current_article()
            if self.project_dir: self.save_project(quiet=True)
            d={k:v.get() for k,v in self.vars.items()}
            for k in ('width','height','margin','gutter'): d[k]=float(d[k])
            for k in ('columns','variants'): d[k]=int(d[k])
            if not (1<=d['variants']<=10): raise ValueError('Проверьте количество вариантов (1–10)')
            # Выпуски сохраняются только в папку проекта (выбранную при создании/открытии проекта);
            # там же находится папка templates с шаблоном проекта.
            parent=self._ensure_project_dir_for_export()
            if parent is None:
                self.status.set('Создание отменено')
                return
            self._ensure_project_templates(parent,overwrite=False)
            new_engine=d['kind'] in ('Полоса','Разворот')
            explicit=self._explicit_samples(self.samples)
            use_tpl=bool(new_engine and self.use_template.get())
            sample_mode=bool(new_engine and (use_tpl or (self.use_samples.get() and bool(explicit))))
            # Единственный образец-картинка: макет повторяет образец (разбор задания ИИ для раскладки не нужен)
            img_sample_only=bool(new_engine and not use_tpl and self.use_samples.get() and len(explicit)==1 and (((explicit[0].get('profile') or {}).get('image_sample')) or str(explicit[0].get('type') or '').upper()=='IMAGE'))
            if new_engine and self.use_samples.get() and not use_tpl and not explicit:
                # Режим «По образцу», а в «Образцах текущего проекта» пусто: не подменяем молча настройками макета
                self.status.set('Режим «По образцу»: в «Образцах текущего проекта» нет образцов — добавьте образец кнопкой «← В проект»')
                messagebox.showinfo('Образцы','Режим «По образцу»: в «Образцах текущего проекта» нет образцов.\n\nВыберите образец в «Базе образцов» и нажмите «← В проект» (для образца-картинки достаточно одного), либо переключите «Делать макет» на «По шаблону проекта» или «По настройкам макета».')
                return
            if use_tpl:
                self._project_template_profile_info()  # проверяем и кэшируем профиль шаблона проекта до создания папки выпуска
                try: self._ensure_project_document_fonts()  # шрифты исходного шаблона (Document fonts) в templates проекта
                except Exception: pass
            if not sample_mode:
                if not (1<=d['columns']<=12 and 0<d['width']<=1500 and 0<d['height']<=1500 and d['margin']>=0 and d['gutter']>=0 and d['width']-2*d['margin']-(d['columns']-1)*d['gutter']>10 and d['height']-2*d['margin']>30): raise ValueError('Проверьте размеры и сетку')
            new_engine,prepared,assigned_photos=self._prepare_layout_input(d)
            folder=parent/('Studio_'+datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')); folder.mkdir(parents=True,exist_ok=True)
            ai_state=self._new_ai_state(); total_slots=d['variants']*len(prepared)
            template_notes=[]; previews=[]; issue_variants=[]; clone_used=False
            if ai_state['requested']:
                self.log_ai(folder,'порядок провайдеров: '+self._ai_provider_order_text(ai_state))
            # Этапы прогресса: подготовка (1) + разбор задания ИИ (0/1) + варианты + завершение (1).
            plan_step=1 if (ai_state['requested'] and new_engine and not img_sample_only) else 0
            steps_total=1+plan_step+d['variants']+1
            self._progress(1,steps_total)
            # Разбор задания (плана выпуска) с помощью ИИ: полосы/порядок статей, рубрики, пожелания к фото, стиль.
            # Для образца-картинки раскладка берётся из образца, поэтому разбор задания не запрашивается.
            general_brief=self.texts['general'].get('1.0','end-1c').strip()
            brief_plan=None
            if ai_state['requested'] and new_engine and not img_sample_only:
                pages_hint=0
                if use_tpl and self._template_clone_source() is not None:
                    tpl_prof=(getattr(self,'_template_profile_cache',None) or {}).get('profile') or {}
                    try: pages_hint=int(tpl_prof.get('pages') or 0)
                    except Exception: pages_hint=0
                brief_plan=self._run_brief_plan(prepared,assigned_photos,general_brief,pages_hint,ai_state,folder)
            # Номер и дата выпуска для шапки газеты: из плана ИИ или (если ИИ не разбирал/не указал) из текста задания.
            issue_info=self._issue_info(general_brief,brief_plan)
            if plan_step: self._progress(1+plan_step,steps_total)
            for i in range(d['variants']):
                def on_var_progress(frac,base=1+plan_step+i,total=steps_total):
                    self._progress(base+frac,total)
                res=self._generate_variant(d,new_engine,prepared,assigned_photos,sample_mode,self.samples,i,folder,ai_state,log_folder=folder,total_variants=d['variants'],brief_plan=brief_plan,on_progress=on_var_progress,issue_info=issue_info)
                previews.append(res['preview']); issue_variants.append(res['meta']); template_notes.append(res['sample_name'] if sample_mode else '')
                if res.get('clone'): clone_used=True
                self._progress(1+plan_step+i+1,steps_total)
            self._write_issue_manifest(folder,d,prepared,issue_variants,brief_plan=brief_plan,issue_info=issue_info)
            self._remember_issue_dir(folder)
            self._progress(steps_total,steps_total)
            self.status.set('Готово: '+folder.name)
            details=f'Файлы и отчёты: {folder}'
            if ai_state['requested']:
                ai_ok=ai_state['ok']; models_used=ai_state['models_used']; failed=ai_state['failed']; first_local=ai_state['first_local']
                order=ai_state['order']; keys=ai_state['keys']; primary=ai_state['primary']
                lines=[]; used_providers=[p for p in order if ai_ok[p]>0]; total_ai=sum(ai_ok.values())
                if used_providers:
                    parts=[f'{PROVIDER_LABELS[p]} — стилей {ai_ok[p]} (модель {models_used.get(p)})' for p in used_providers]
                    if total_ai==total_slots:
                        lines.append(f'ИИ использован для всех вариантов и статей ({total_ai} {plural_ru(total_ai,"стиль","стиля","стилей")}): '+'; '.join(parts)+'.')
                    else:
                        lines.append(f'С ИИ создано стилей: {total_ai} из {total_slots} ('+'; '.join(parts)+').')
                        where=f'вариант {first_local[0]}'+(f', статья {first_local[1]}' if new_engine else '')
                        lines.append(f'Локально оформлено стилей: {total_slots-total_ai} (начиная с {where}).')
                for p in order:
                    if p in failed: lines.append(f'{PROVIDER_LABELS[p]} недоступен: {failed[p]}')
                    elif not keys[p] and (not used_providers or p==primary): lines.append(f'{PROVIDER_LABELS[p]}: API-ключ не сохранён.')
                if not used_providers:
                    lines.append('Оформление, маски и готовые тексты взяты из шаблона проекта — ИИ-стили в этом режиме не запрашиваются.' if clone_used else 'Все варианты созданы локальным движком.')
                if new_engine:
                    bstate=ai_state.get('brief') or {}
                    if brief_plan:
                        matched=sum(1 for a in brief_plan.get('articles') or [] if a.get('page',-1)>=0)
                        lines.append(f'Задание разобрано ИИ ({PROVIDER_LABELS.get(bstate.get("provider"),"")}, модель {bstate.get("model","")}): полос в плане: {len(brief_plan.get("pages") or [])}, статей сопоставлено с полосами/порядком: {matched} из {len(prepared)}.'+(f' Комментарий ИИ: {brief_plan.get("notes")}' if brief_plan.get('notes') else '')+(' План применён к вёрстке по шаблону.' if clone_used else ' Рубрики/названия материалов из плана использованы в колонтитулах статей.'))
                    elif bstate.get('attempted'):
                        lines.append('Задание не удалось разобрать через ИИ (провайдеры недоступны) — использовано обычное распределение статей.')
                details+='\n\n'+'\n'.join(lines)
            if sample_mode:
                by_name={}
                for k,nm in enumerate(template_notes): by_name.setdefault(nm,[]).append(k+1)
                parts=[f'{nm} — '+(f'вариант {vs[0]}' if len(vs)==1 else 'варианты '+', '.join(str(x) for x in vs)) for nm,vs in by_name.items()]
                details+='\n\n'+('Шаблон проекта: ' if clone_used else 'Шаблоны образцов: ')+'; '.join(parts)+'.'
            img_variants=[v for v in issue_variants if isinstance(v,dict) and (v.get('params') or {}).get('image_sample')]
            if img_variants:
                ip=img_variants[0].get('params') or {}
                src_txt=('ИИ-зрение ('+PROVIDER_LABELS.get(ip.get('layout_provider') or '','')+', модель '+(ip.get('layout_model') or '')+')') if ip.get('layout_source')=='ai' else 'локальный разбор картинки (эвристика)'
                details+='\n\nОбразец-картинка: макет повторяет образец — изображения вырезаны из образца и размещены как в образце; заголовок и текст статей — в областях образца. Разметка образца: '+src_txt+'.'
            if clone_used:
                details+='\n\nВарианты созданы по шаблону проекта: оформление шаблона (маски, круги, логотип, карточки, готовые тексты) сохранено, заменены заголовки, основной текст и фото статей проекта.'
                issue_line=self._issue_summary_text(issue_info,folder)
                if issue_line: details+='\n'+issue_line+'.'
                pages_line=self._article_pages_summary_text(folder)
                if pages_line: details+='\n'+pages_line+'.'
                links_warn=self._template_links_warning()
                if links_warn: details+='\n\nВНИМАНИЕ: '+links_warn
            if not self.show_results_preview(folder,previews,details):
                try: os.startfile(str(folder))
                except Exception: pass
                messagebox.showinfo('Готово',details)
        except Exception as e:
            self.status.set('Ошибка: '+str(e)[:200])
            messagebox.showerror('Ошибка',str(e))
        finally:
            self._end_busy()
    # ---------- манифест выпуска, пересборка статьи/варианта, диалог «Пересобрать…» ----------
    def _issue_summary_text(self,issue_info,folder=None):
        """Строка для итогового сообщения о номере/дате выпуска и обновлении шапки газеты по шаблону."""
        if not isinstance(issue_info,dict): return ''
        parts=[]
        if issue_info.get('number') is not None: parts.append(f'№ {issue_info["number"]}'+(f' ({issue_info["total"]})' if issue_info.get('total') else ''))
        if issue_info.get('date_text'): parts.append('от '+issue_info['date_text'])
        if not parts: return ''
        s='Выпуск из задания: '+' '.join(parts)
        if folder is not None:
            try:
                rep=(pathlib.Path(folder)/'variant_1_report.txt').read_text(encoding='utf-8',errors='replace')
                m=re.search(r'Номер и дата выпуска в шаблоне:\s*заменено записей:\s*(\d+)',rep)
                if m: s+=f' — в шапке газеты обновлено записей: {m.group(1)}'
                else: s+=' — в шапке шаблона подходящих надписей не найдено'
            except Exception: pass
        return s
    def _article_pages_summary_text(self,folder):
        """Строка для итогового сообщения: какие статьи поставлены на полосы по явно указанным номерам полос."""
        try:
            rep=(pathlib.Path(folder)/'variant_1_report.txt').read_text(encoding='utf-8',errors='replace')
            pairs=[]
            for l in rep.splitlines():
                if not l.startswith('Полоса статьи:'): continue
                m=re.search(r'статья=(\d+)\s+стр=(\d+)',l)
                if m:
                    pair=(int(m.group(1)),int(m.group(2)))
                    if pair not in pairs: pairs.append(pair)
            if not pairs: return ''
            return 'Статьи по номерам полос: '+', '.join(f'статья {a} → полоса {p}' for a,p in pairs)
        except Exception:
            return ''
    def _write_issue_manifest(self,folder,d,prepared,issue_variants,brief_plan=None,issue_info=None):
        now_iso=datetime.datetime.now().isoformat(timespec='seconds')
        manifest={'version':1,'created_at':now_iso,'updated_at':now_iso,'app_version':VERSION,'kind':d.get('kind',''),
                  'articles':[{'index':j,'id':prepared[j].get('id') or '','title':prepared[j]['title']} for j in range(len(prepared))],
                  'variants':issue_variants}
        if isinstance(brief_plan,dict): manifest['brief_plan']=brief_plan
        if isinstance(issue_info,dict): manifest['issue']=issue_info
        write_json(pathlib.Path(folder)/ISSUE_MANIFEST,manifest)
        return manifest
    def _issue_manifest(self,folder):
        raw=read_json(pathlib.Path(folder)/ISSUE_MANIFEST,None)
        if isinstance(raw,dict) and isinstance(raw.get('variants'),list): return raw
        return None
    def _issue_variant_infos(self,folder):
        """Варианты выпуска в папке: [{'no','file','pages','kind','engine','meta'}], manifest (или None)."""
        folder=pathlib.Path(folder); manifest=self._issue_manifest(folder); infos=[]
        if manifest is not None:
            for idx,meta in enumerate(manifest['variants']):
                if not isinstance(meta,dict): continue
                try: no=int(meta.get('index',idx))+1
                except Exception: no=idx+1
                if no<1: no=idx+1
                infos.append({'no':no,'file':folder/f'variant_{no}.indd','pages':meta.get('pages'),'kind':str(meta.get('kind') or ''),'engine':str(meta.get('engine') or ''),'meta':meta})
            infos.sort(key=lambda x:x['no']); return infos,manifest
        rx=re.compile(r'^variant_(\d+)\.indd$')
        for p in sorted(folder.glob('variant_*.indd')):
            m=rx.match(p.name)
            if m: infos.append({'no':int(m.group(1)),'file':p,'pages':None,'kind':'','engine':'','meta':None})
        infos.sort(key=lambda x:x['no']); return infos,None
    def _append_issue_log(self,folder,header,outdir):
        try:
            src=pathlib.Path(outdir)/'engine.log'
            with (pathlib.Path(folder)/'engine.log').open('a',encoding='utf-8') as f:
                f.write('\n=== '+header+' ('+datetime.datetime.now().isoformat(timespec='seconds')+') ===\n')
                if src.exists(): f.write(src.read_text(encoding='utf-8',errors='replace').rstrip()+'\n')
        except Exception:
            pass
    def _show_issue_previews(self,folder,note='',refresh_indices=()):
        folder=pathlib.Path(folder); infos,_=self._issue_variant_infos(folder)
        prev_dir=folder/'previews'; previews=[]; refresh=set(refresh_indices or ())
        fallback_kind=self.vars['kind'].get() if 'kind' in self.vars else ''
        for inf in infos:
            if not inf['file'].is_file(): continue
            no=inf['no']; i=no-1; kind=inf['kind'] or fallback_kind
            img=prev_dir/f'variant_{no}_preview.jpg'
            if i in refresh or not img.exists():
                info=self._compose_variant_preview(folder,i,kind)
            else:
                pages=sorted(prev_dir.glob(f'variant_{no}_page_*.jpg'))
                info={'variant':no,'kind':kind,'pages':[p.as_posix() for p in pages],'image':img.as_posix(),'width':0,'height':0}
            if info.get('image') and os.path.isfile(info['image']): previews.append(info)
        if not previews: return False
        details=f'Файлы и отчёты: {folder}'+(('\n\n'+note) if note else '')
        return self.show_results_preview(folder,previews,details)
    def _latest_issue_preview_folder(self):
        """Папка самого свежего выпуска с превью в папке проекта; иначе последний известный выпуск."""
        try:
            parent=self._export_parent_dir()
            if parent is not None:
                subs=sorted([p for p in parent.glob('Studio_*') if p.is_dir() and any(p.glob('variant_*.indd'))],key=lambda p:p.name,reverse=True)
                for s in subs:
                    pv=s/'previews'
                    if pv.is_dir() and any(pv.glob('variant_*_preview.jpg')): return s
                if subs: return subs[0]
        except Exception:
            pass
        for cand in (getattr(self,'last_issue_dir',''),self.settings.get('last_issue') or ''):
            try:
                if not cand: continue
                p=pathlib.Path(cand)
                if p.is_dir() and any(p.glob('variant_*.indd')): return p
            except Exception:
                pass
        return None
    def open_last_preview(self):
        """Кнопка «Открыть превью»: открывает окно превью последнего (самого свежего) выпуска."""
        folder=self._latest_issue_preview_folder()
        if folder is None:
            messagebox.showinfo('Превью','Превью пока нет: создайте выпуск кнопкой «Создать варианты и экспортировать».'); return None
        try:
            if getattr(self,'result_win',None) is not None and self.result_win.winfo_exists() and getattr(self,'result_folder',None) is not None and pathlib.Path(self.result_folder)==folder:
                try: self.result_win.deiconify(); self.result_win.lift(); self.result_win.focus_force()
                except Exception: pass
                self.status.set('Открыто превью: '+folder.name)
                return folder
            ok=self._show_issue_previews(folder)
        except Exception as e:
            messagebox.showerror('Превью','Не удалось открыть превью:\n'+str(e)); return None
        if not ok:
            messagebox.showinfo('Превью','В последнем выпуске не найдено превью вариантов: '+str(folder)); return None
        self.status.set('Открыто превью: '+folder.name)
        return folder
    def _prepare_loose_articles(self):
        """Статьи для частичной пересборки: без требования непустого текста у остальных статей."""
        general_brief=self.texts['general'].get('1.0','end-1c').strip()
        prepared=[]
        for a in self.articles:
            parsed=parse_article(a['body'],a['title'],a['quotes'])
            br=a['brief'].strip()
            lead=(a.get('lead') or '').strip() or parsed['subtitle']
            prepared.append({'id':a.get('id'),'title':parsed['title'],'subtitle':lead,'lead':lead,'parsed_subtitle':parsed['subtitle'],'rows':parsed['rows'],'quotes':parsed['quotes'],
                             'brief':br or general_brief,'brief_source':'задание статьи' if br else 'общее задание макета','page':self._parse_article_page(a.get('page'))})
        return prepared
    def _assigned_photos_for(self,prepared):
        """Фото по статьям: фото, привязанное к нескольким статьям (общее), попадает в список каждой из них."""
        assigned=[[] for _ in prepared]; id_to_idx={item.get('id'):i for i,item in enumerate(prepared)}; unassigned=[]
        for pi,path in enumerate(self.photos):
            targets=[id_to_idx[aid] for aid in self._photo_article_ids(pi) if aid in id_to_idx]
            if targets:
                for ai in targets: assigned[ai].append(path)
            else: unassigned.append(path)
        if unassigned:
            targets=[i for i in range(len(prepared)) if not assigned[i]]
            if not targets: targets=list(range(len(prepared)))
            for n,path in enumerate(unassigned): assigned[targets[n%len(targets)]].append(path)
        # Главная фотография статьи ставится первой в её списке: движок размещает её на первой странице полосы как ведущую.
        main_set=set(self._main_photo_paths())
        if main_set:
            for lst in assigned:
                pos=next((k for k,p in enumerate(lst) if p in main_set),None)
                if pos: lst.insert(0,lst.pop(pos))
        return assigned
    def rebuild_article_in_issue(self,folder,variant_no,article_index):
        """Пересобирает только страницы выбранной статьи в variant_N.indd; остальные страницы файла не изменяются."""
        self._begin_busy()
        try:
            self.status.set('Пересборка статьи…')
            self._progress(0,1)
            res=self._rebuild_article_in_issue_impl(folder,variant_no,article_index)
            self._progress(1,1)
            return res
        finally:
            self._end_busy()
    def _rebuild_article_in_issue_impl(self,folder,variant_no,article_index):
        folder=pathlib.Path(folder); variant_no=int(variant_no); article_index=int(article_index)
        if not folder.is_dir(): raise ValueError('Папка выпуска не найдена: '+str(folder))
        self.save_settings(); self.sync_current_article()
        if self.project_dir: self.save_project(quiet=True)
        prepared=self._prepare_loose_articles()
        if not (0<=article_index<len(prepared)): raise ValueError('Статья не найдена')
        target=prepared[article_index]
        if not target['rows']: raise ValueError(f'У статьи {article_index+1} нет основного текста для вёрстки.')
        ids=[item.get('id') or '' for item in prepared]
        manifest=self._issue_manifest(folder); infos,_=self._issue_variant_infos(folder)
        info=next((x for x in infos if x['no']==variant_no),None)
        if info is None or not info['file'].is_file(): raise ValueError(f'В папке выпуска нет файла variant_{variant_no}.indd.')
        meta=info['meta']
        if manifest is not None:
            if meta is None: raise ValueError(f'В файле {ISSUE_MANIFEST} нет сведений о варианте {variant_no}. Пересоберите вариант целиком.')
            if (meta.get('engine') or '')!='new':
                raise ValueError(f'Вариант {variant_no} («{meta.get("kind") or "старый движок"}») нельзя пересобрать по одной статье. Выберите режим «Вариант целиком».')
            m_ids=[str(x) for x in (meta.get('article_ids') or [])]
            if m_ids!=ids:
                raise ValueError(f'Состав или порядок статей изменился с момента создания выпуска (в выпуске {len(m_ids)} статей, сейчас {len(ids)}). Пересоберите вариант {variant_no} целиком.')
            params=dict(meta.get('params') or {})
            if params.get('image_sample'):
                raise ValueError(f'Вариант {variant_no} создан по образцу-картинке: он пересобирается только целиком — выберите режим «Вариант целиком».')
            if params.get('template_clone'):
                # Вариант создан копированием пользовательского шаблона: пересобираем содержимое статьи в её странице шаблона.
                return self._rebuild_article_template_clone(folder,variant_no,article_index,prepared,target,meta,manifest,params)
            kind=params.get('kind') if params.get('kind') in ('Полоса','Разворот') else str(meta.get('kind') or '')
            if kind not in ('Полоса','Разворот'): raise ValueError(f'Не удалось определить тип варианта {variant_no}. Пересоберите вариант целиком.')
            width=float(params.get('width') or 297); height=float(params.get('height') or 420); columns=int(params.get('columns') or 5)
            margin=float(params.get('margin') if params.get('margin') is not None else 15); gutter=float(params.get('gutter') if params.get('gutter') is not None else 4)
            pattern=params.get('pattern')
            ppa=[int(a.get('pages') or 0) for a in (meta.get('articles') or [])]
            if len(ppa)!=len(prepared) or any(n<1 for n in ppa) or sum(ppa)!=int(meta.get('pages') or 0):
                raise ValueError(f'Повреждены сведения о страницах варианта {variant_no} в {ISSUE_MANIFEST}. Пересоберите вариант целиком.')
            styles=[normalize_style(x) for x in (meta.get('article_styles') or []) if isinstance(x,dict)]
        else:
            kind=self.vars['kind'].get()
            if kind not in ('Полоса','Разворот'):
                raise ValueError(f'Выпуск создан прежней версией (без {ISSUE_MANIFEST}), а текущий тип макета — «{kind}». По одной статье можно пересобрать только «Полосу» и «Разворот»; пересоберите вариант целиком.')
            width=float(self.vars['width'].get()); height=float(self.vars['height'].get()); columns=int(self.vars['columns'].get())
            margin=float(self.vars['margin'].get()); gutter=float(self.vars['gutter'].get()); pattern=None
            ppa=[2 if kind=='Разворот' else 1]*len(prepared); styles=[]
        old_total=sum(ppa); start=sum(ppa[:article_index]); pages_count=ppa[article_index]
        page_from=start+1; page_to=start+pages_count
        assigned=self._assigned_photos_for(prepared)
        cfg_articles=[]
        for j,item in enumerate(prepared):
            st=normalize_style(styles[j]) if j<len(styles) else normalize_style(local_style(variant_no-1))
            cfg_articles.append({'title':item['title'],'subtitle':item['subtitle'],'rows':item['rows'],'quotes':item['quotes'],
                                 'parts':split_rows(item['rows'],2 if kind=='Разворот' else 1),'style':st})
        target_style=normalize_style(styles[article_index]) if article_index<len(styles) else normalize_style(local_style(variant_no-1))
        tmp=pathlib.Path(tempfile.mkdtemp(prefix='studio_rebuild_a_'))
        try:
            work=tmp/'work.indd'; shutil.copy2(info['file'],work)
            outdir=tmp/'out'; outdir.mkdir()
            pcfg={k:(v.get() if hasattr(v,'get') else v) for k,v in self.vars.items()}
            pcfg.update(kind=kind,width=width,height=height,columns=columns,margin=margin,gutter=gutter,mode='partial',onlyArticle=article_index,
                        workFile=work.as_posix(),articles=cfg_articles,photos=list(self.photos),articlePhotos=assigned,mainPhotos=self._main_photo_paths(),photoAuthors=self._engine_photo_authors(),pattern=pattern,folder=outdir.as_posix(),index=variant_no-1)
            try: result=run_js(pcfg)
            except Exception as e: raise RuntimeError(com_error_text(e))
            prev_dir=folder/'previews'; prev_dir.mkdir(exist_ok=True)
            for old in prev_dir.glob(f'variant_{variant_no}_page_*.jpg'):
                try: old.unlink()
                except OSError: pass
            tmp_prev=outdir/'previews'
            for newp in sorted(tmp_prev.glob(f'variant_{variant_no}_page_*.jpg')) if tmp_prev.is_dir() else []:
                shutil.copy2(newp,prev_dir/newp.name)
            replace_file_atomic(work,info['file'])
            for ext in ('.idml','.pdf'):
                src=outdir/f'variant_{variant_no}{ext}'
                if src.exists(): replace_file_atomic(src,folder/f'variant_{variant_no}{ext}')
            preview=self._compose_variant_preview(folder,variant_no-1,kind)
            now_iso=datetime.datetime.now().isoformat(timespec='seconds'); stamp=datetime.datetime.now().strftime('%d.%m.%Y %H:%M:%S')
            rep_text=f'Пересборка статьи {article_index+1} (страницы {page_from}–{page_to} из {old_total}), {stamp}:\n'+str(result)
            (folder/f'variant_{variant_no}_report.txt').write_text(rep_text,encoding='utf-8')
            self._append_issue_log(folder,f'partial rebuild variant {variant_no}, article {article_index+1}, pages {page_from}-{page_to}',outdir)
            if manifest is not None and meta is not None:
                entry=dict(meta)
                entry['articles']=[dict(x) for x in (meta.get('articles') or [])]
                if article_index<len(entry['articles']): entry['articles'][article_index]['title']=target['title']
                st_list=[dict(x) for x in (meta.get('article_styles') or []) if isinstance(x,dict)]
                while len(st_list)<len(prepared): st_list.append(normalize_style(local_style(variant_no-1)))
                st_list[article_index]=target_style
                entry['article_styles']=st_list; entry['last_article_rebuild']=now_iso
                new_variants=[]
                for k,x in enumerate(manifest['variants']):
                    try: xi=int(x.get('index',k))
                    except Exception: xi=k
                    new_variants.append(entry if xi==variant_no-1 else x)
                manifest['variants']=new_variants; manifest['updated_at']=now_iso; manifest['app_version']=VERSION
                write_json(folder/ISSUE_MANIFEST,manifest)
            res={'mode':'article','variant':variant_no,'article':article_index+1,'pages':[page_from,page_to],'total_pages':old_total,'kind':kind,'preview':preview,'report':str(result)}
            self._after_rebuild(folder,f'Статья {article_index+1} пересобрана в варианте {variant_no}: страницы {page_from}–{page_to} из {old_total}. Остальные страницы и варианты не изменены.',res)
            return res
        finally:
            shutil.rmtree(tmp,ignore_errors=True)
    def _rebuild_article_template_clone(self,folder,variant_no,article_index,prepared,target,meta,manifest,params):
        """Пересборка одной статьи в варианте, созданном по пользовательскому шаблону: меняются только заголовок, текст и фото этой статьи в рамках шаблона; остальное оформление и страницы не трогаются."""
        folder=pathlib.Path(folder); variant_no=int(variant_no); article_index=int(article_index)
        clone_src=self._template_clone_source()
        if clone_src is None:
            raise ValueError(f'Вариант {variant_no} создан по пользовательскому шаблону проекта, а сейчас в папке templates встроенный шаблон. Пересоберите вариант {variant_no} целиком.')
        infos,_=self._issue_variant_infos(folder)
        info=next((x for x in infos if x['no']==variant_no),None)
        if info is None or not info['file'].is_file(): raise ValueError(f'В папке выпуска нет файла variant_{variant_no}.indd.')
        total_pages=int(meta.get('pages') or 1)
        kind=str(meta.get('kind') or '') or 'Разворот'
        assigned=self._assigned_photos_for(prepared)
        cfg_articles=[{'title':it['title'],'subtitle':it['subtitle'],'rows':it['rows'],'quotes':it['quotes']} for it in prepared]
        fixed=[]; fixed_pages=set()
        for x in (params.get('template_photos') or []):
            if not isinstance(x,dict): continue
            try:
                if int(x.get('article',-1))==article_index:
                    fixed.append({'page':int(x.get('page',0)),'id':int(x.get('id',0)),'photo':str(x.get('photo') or '')})
                    fixed_pages.add(int(x.get('page',0)))
            except Exception:
                continue
        tpl_slots=params.get('template_slots') or []
        slot_list=[]
        for x in tpl_slots:
            if not isinstance(x,dict): continue
            try:
                if int(x.get('article',-1))==article_index:
                    slot_list.append({'article':article_index,'page':int(x.get('page',0)),'title':int(x.get('title',0) or 0),'body':int(x.get('body',0) or 0),'lead':int(x.get('lead',0) or 0)})
            except Exception:
                continue
        tpl_aux=params.get('template_aux') or []
        aux_list=[]; aux_pages=set()
        for x in tpl_aux:
            if not isinstance(x,dict): continue
            try:
                kind_a=str(x.get('kind') or ''); a=int(x.get('article',-1)); pgx=int(x.get('page',0)); phx=str(x.get('photo') or '')
                if kind_a=='clear':
                    aux_list.append({'page':pgx,'id':int(x.get('id',0)),'kind':'clear','index':0,'photo':''})
                elif a==article_index:
                    aux_list.append({'page':pgx,'id':int(x.get('id',0)),'kind':kind_a,'index':int(x.get('index',0) or 0),'photo':phx})
                    aux_pages.add(pgx)
            except Exception:
                continue
        pages_set=set(fixed_pages) | set(s['page'] for s in slot_list) | aux_pages
        pages_list=sorted(p+1 for p in pages_set if 0<=p<max(1,total_pages))
        start_page=pages_list[0] if pages_list else (article_index+1)
        end_page=pages_list[-1] if pages_list else start_page
        if len(pages_list)<=1: pages_text=f'страница {start_page} из {total_pages}'
        elif pages_list==list(range(pages_list[0],pages_list[-1]+1)): pages_text=f'страницы {pages_list[0]}–{pages_list[-1]} из {total_pages}'
        else: pages_text='страницы '+', '.join(str(x) for x in pages_list)+f' из {total_pages}'
        tmp=pathlib.Path(tempfile.mkdtemp(prefix='studio_rebuild_t_'))
        try:
            work=tmp/f'variant_{variant_no}.indd'; shutil.copy2(info['file'],work)
            try: self._ensure_issue_document_fonts(tmp)  # Document fonts рядом с рабочей копией, чтобы шрифты шаблона были активны
            except Exception: pass
            outdir=tmp/'out'; outdir.mkdir()
            authors_map={}
            for x in (params.get('template_photos') or []):
                if isinstance(x,dict):
                    p=str(x.get('photo') or '')
                    au=self._author_for_entry(p) if p else ''
                    if au: authors_map[p]=au
            pcfg={'mode':'template','onlyArticle':article_index,'workFile':work.as_posix(),'templateFile':clone_src.as_posix(),
                  'linkDirs':[p.as_posix() for p in self._template_link_dirs()],'articles':cfg_articles,'photos':list(self.photos),'articlePhotos':assigned,
                  'mainPhotos':self._main_photo_paths(),'photoAuthors':authors_map,'fixedPhotos':fixed,'slotList':slot_list,'auxList':aux_list,'folder':outdir.as_posix(),'index':variant_no-1}
            try: result=run_js(pcfg)
            except Exception as e: raise RuntimeError(com_error_text(e))
            prev_dir=folder/'previews'; prev_dir.mkdir(exist_ok=True)
            for old in prev_dir.glob(f'variant_{variant_no}_page_*.jpg'):
                try: old.unlink()
                except OSError: pass
            tmp_prev=outdir/'previews'
            for newp in sorted(tmp_prev.glob(f'variant_{variant_no}_page_*.jpg')) if tmp_prev.is_dir() else []:
                shutil.copy2(newp,prev_dir/newp.name)
            replace_file_atomic(work,info['file'])
            for ext in ('.idml','.pdf'):
                src=outdir/f'variant_{variant_no}{ext}'
                if src.exists(): replace_file_atomic(src,folder/f'variant_{variant_no}{ext}')
            try: self._ensure_issue_document_fonts(folder)
            except Exception: pass
            preview=self._compose_variant_preview(folder,variant_no-1,kind)
            now_iso=datetime.datetime.now().isoformat(timespec='seconds'); stamp=datetime.datetime.now().strftime('%d.%m.%Y %H:%M:%S')
            rep_text=f'Пересборка статьи {article_index+1} в шаблоне ({pages_text}; блоков текста: {len(slot_list)}), {stamp}:\n'+str(result)
            (folder/f'variant_{variant_no}_report.txt').write_text(rep_text,encoding='utf-8')
            self._append_issue_log(folder,f'partial template rebuild variant {variant_no}, article {article_index+1}, pages {pages_list}',outdir)
            if manifest is not None and meta is not None:
                entry=dict(meta); entry['articles']=[dict(x) for x in (meta.get('articles') or [])]
                if article_index<len(entry['articles']): entry['articles'][article_index]['title']=target['title']
                st_list=[dict(x) for x in (meta.get('article_styles') or []) if isinstance(x,dict)]
                while len(st_list)<len(prepared): st_list.append(normalize_style(local_style(variant_no-1)))
                st_list[article_index]=normalize_style(st_list[article_index] if article_index<len(st_list) else local_style(variant_no-1))
                entry['article_styles']=st_list; entry['last_article_rebuild']=now_iso
                new_variants=[]
                for k,x in enumerate(manifest['variants']):
                    try: xi=int(x.get('index',k))
                    except Exception: xi=k
                    new_variants.append(entry if xi==variant_no-1 else x)
                manifest['variants']=new_variants; manifest['updated_at']=now_iso; manifest['app_version']=VERSION
                write_json(folder/ISSUE_MANIFEST,manifest)
            res={'mode':'article','variant':variant_no,'article':article_index+1,'pages':[start_page,end_page],'total_pages':total_pages,'kind':kind,'preview':preview,'report':str(result)}
            self._after_rebuild(folder,f'Статья {article_index+1} пересобрана в варианте {variant_no} ({pages_text}, оформление шаблона сохранено).',res)
            return res
        finally:
            shutil.rmtree(tmp,ignore_errors=True)
    def rebuild_variant_in_issue(self,folder,variant_no):
        """Пересобирает выбранный вариант целиком по текущим данным проекта; остальные варианты выпуска не изменяются."""
        self._begin_busy()
        try:
            self.status.set('Пересборка варианта…')
            self._progress(0,1)
            res=self._rebuild_variant_in_issue_impl(folder,variant_no)
            self._progress(1,1)
            return res
        finally:
            self._end_busy()
    def _rebuild_variant_in_issue_impl(self,folder,variant_no):
        folder=pathlib.Path(folder); variant_no=int(variant_no)
        if not folder.is_dir(): raise ValueError('Папка выпуска не найдена: '+str(folder))
        infos,manifest=self._issue_variant_infos(folder)
        if not any(x['no']==variant_no for x in infos): raise ValueError(f'В папке выпуска нет варианта {variant_no}.')
        self.save_settings(); self.sync_current_article()
        if self.project_dir: self.save_project(quiet=True)
        d={k:(v.get() if hasattr(v,'get') else v) for k,v in self.vars.items()}
        for k in ('width','height','margin','gutter'): d[k]=float(d[k])
        d['columns']=int(d['columns'])
        new_engine=d['kind'] in ('Полоса','Разворот')
        explicit=self._explicit_samples(self.samples)
        use_tpl=bool(new_engine and self.use_template.get())
        if use_tpl:
            self._ensure_project_templates()
            self._project_template_profile_info()  # проверяем профиль шаблона проекта до пересборки
            try: self._ensure_project_document_fonts()
            except Exception: pass
        sample_mode=bool(new_engine and (use_tpl or (self.use_samples.get() and bool(explicit))))
        if new_engine and self.use_samples.get() and not use_tpl and not explicit:
            raise ValueError('Режим «По образцу»: в «Образцах текущего проекта» нет образцов — выберите образец в «Базе образцов» и нажмите «← В проект».')
        new_engine,prepared,assigned_photos=self._prepare_layout_input(d)
        if not sample_mode:
            if not (1<=d['columns']<=12 and 0<d['width']<=1500 and 0<d['height']<=1500 and d['margin']>=0 and d['gutter']>=0 and d['width']-2*d['margin']-(d['columns']-1)*d['gutter']>10 and d['height']-2*d['margin']>30):
                raise ValueError('Проверьте размеры и сетку')
        tmp=pathlib.Path(tempfile.mkdtemp(prefix='studio_rebuild_v_'))
        try:
            outdir=tmp/'out'; outdir.mkdir()
            ai_state=self._new_ai_state()
            if ai_state['requested']: self.log_ai(outdir,'порядок провайдеров: '+self._ai_provider_order_text(ai_state))
            plan_step=1 if (ai_state['requested'] and new_engine) else 0
            steps_total=1+plan_step+1+1
            self._progress(1,steps_total)
            brief_plan=None
            if ai_state['requested'] and new_engine:
                pages_hint=0
                if use_tpl and self._template_clone_source() is not None:
                    tpl_prof=(getattr(self,'_template_profile_cache',None) or {}).get('profile') or {}
                    try: pages_hint=int(tpl_prof.get('pages') or 0)
                    except Exception: pages_hint=0
                brief_plan=self._run_brief_plan(prepared,assigned_photos,self.texts['general'].get('1.0','end-1c').strip(),pages_hint,ai_state,outdir)
            issue_info=self._issue_info(self.texts['general'].get('1.0','end-1c').strip(),brief_plan)
            if plan_step: self._progress(1+plan_step,steps_total)
            def on_var_progress(frac,base=1+plan_step,total=steps_total):
                self._progress(base+frac,total)
            try: res=self._generate_variant(d,new_engine,prepared,assigned_photos,sample_mode,self.samples,variant_no-1,outdir,ai_state,log_folder=outdir,total_variants=1,brief_plan=brief_plan,on_progress=on_var_progress,issue_info=issue_info)
            except Exception as e: raise RuntimeError(com_error_text(e))
            self._progress(1+plan_step+1,steps_total)
            prev_dir=folder/'previews'; prev_dir.mkdir(exist_ok=True)
            for old in prev_dir.glob(f'variant_{variant_no}_page_*.jpg'):
                try: old.unlink()
                except OSError: pass
            tmp_prev=outdir/'previews'
            for newp in sorted(tmp_prev.glob(f'variant_{variant_no}_page_*.jpg')) if tmp_prev.is_dir() else []:
                shutil.copy2(newp,prev_dir/newp.name)
            for name in (f'variant_{variant_no}.indd',f'variant_{variant_no}.idml',f'variant_{variant_no}.pdf',f'variant_{variant_no}_report.txt'):
                src=outdir/name
                if src.exists(): replace_file_atomic(src,folder/name)
            try: self._ensure_issue_document_fonts(folder)
            except Exception: pass
            preview=self._compose_variant_preview(folder,variant_no-1,res['vkind'])
            now_iso=datetime.datetime.now().isoformat(timespec='seconds'); stamp=datetime.datetime.now().strftime('%d.%m.%Y %H:%M:%S')
            rep_text=f'Полная пересборка варианта {variant_no} ({res["vkind"]}), {stamp}:\n'+str(res['result'])
            (folder/f'variant_{variant_no}_report.txt').write_text(rep_text,encoding='utf-8')
            self._append_issue_log(folder,f'full rebuild variant {variant_no} ({res["vkind"]})',outdir)
            if manifest is not None:
                newmeta=dict(res['meta']); newmeta['last_full_rebuild']=now_iso
                variants=[]
                for k,x in enumerate(manifest['variants']):
                    try: xi=int(x.get('index',k))
                    except Exception: xi=k
                    if xi!=variant_no-1: variants.append(x)
                variants.append(newmeta); variants.sort(key=lambda x:int(x.get('index',0)) if str(x.get('index',0)).lstrip('-').isdigit() else 0)
                manifest['variants']=variants; manifest['updated_at']=now_iso; manifest['app_version']=VERSION
                manifest['articles']=[{'index':j,'id':prepared[j].get('id') or '','title':prepared[j]['title']} for j in range(len(prepared))]
                if isinstance(brief_plan,dict): manifest['brief_plan']=brief_plan
                if isinstance(issue_info,dict): manifest['issue']=issue_info
                if len(variants)==1: manifest['kind']=d.get('kind','')
                write_json(folder/ISSUE_MANIFEST,manifest)
            ret={'mode':'variant','variant':variant_no,'kind':res['vkind'],'articles':len(prepared),'preview':preview,'report':str(res['result'])}
            plan_note=''
            if isinstance(brief_plan,dict):
                matched=sum(1 for a in brief_plan.get('articles') or [] if a.get('page',-1)>=0)
                plan_note=f' Задание разобрано ИИ: статей сопоставлено {matched} из {len(prepared)}.'
            if isinstance(issue_info,dict):
                num_txt=(f' № {issue_info["number"]}' if issue_info.get('number') is not None else '')+(f' от {issue_info["date_text"]}' if issue_info.get('date_text') else '')
                plan_note+=(f' Выпуск из задания:{num_txt}.' if num_txt else '')
            links_warn=self._template_links_warning()
            if links_warn: plan_note+=' ВНИМАНИЕ: '+links_warn
            self._progress(steps_total,steps_total)
            self._after_rebuild(folder,f'Вариант {variant_no} («{res["vkind"]}») пересобран целиком: статей {len(prepared)}.{plan_note} Остальные варианты не изменены.',ret)
            return ret
        finally:
            shutil.rmtree(tmp,ignore_errors=True)
    def _default_issue_folder(self,folder=None):
        candidates=[]
        for cand in (folder,self.result_folder if getattr(self,'result_win',None) is not None else None,getattr(self,'last_issue_dir',''),self.settings.get('last_issue') or ''):
            if cand: candidates.append(cand)
        # самая свежая подпапка Studio_* в папке проекта
        try:
            parent=self._export_parent_dir()
            if parent is not None:
                subs=sorted([p for p in parent.glob('Studio_*') if p.is_dir() and any(p.glob('variant_*.indd'))],key=lambda p:p.name,reverse=True)
                candidates.extend(subs[:1])
        except Exception:
            pass
        for cand in candidates:
            try:
                p=pathlib.Path(cand)
                if p.is_dir() and any(p.glob('variant_*.indd')): return p.as_posix()
            except Exception:
                pass
        return ''
    def _variant_label(self,info):
        s=f'Вариант {info["no"]}'
        if info.get('kind'): s+=f' · {info["kind"]}'
        if info.get('pages'): s+=f' · {info["pages"]} стр.'
        return s
    def _after_rebuild(self,folder,note,res):
        folder=pathlib.Path(folder); self._remember_issue_dir(folder)
        try:
            self._show_issue_previews(folder,note,refresh_indices=[int(res.get('variant',1))-1])
        except Exception:
            pass
    def rebuild_dialog(self,folder=None):
        try:
            if self.rb_win is not None and self.rb_win.winfo_exists():
                self.rb_win.lift(); self.rb_win.focus_force(); return self.rb_win
        except Exception:
            pass
        self.sync_current_article()
        win=tk.Toplevel(self.w); self.rb_win=win
        win.title('Пересборка в готовом выпуске'); win.configure(background=BG); win.resizable(False,False)
        try: win.transient(self.w)
        except Exception: pass
        self.rb_folder=tk.StringVar(value=self._default_issue_folder(folder))
        self.rb_variant=tk.StringVar(value=''); self.rb_article=tk.StringVar(value=''); self.rb_mode=tk.StringVar(value='article')
        self.rb_info=tk.StringVar(value=''); self.rb_infos=[]; self.rb_manifest=None; self.rb_run_btn=None
        wrap=tk.Frame(win,bg=BORDER); wrap.pack(fill='both',expand=True,padx=14,pady=14)
        body=ttk.Frame(wrap,style='Card.TFrame',padding=16); body.pack(fill='both',expand=True,padx=1,pady=1)
        ttk.Label(body,text='Пересборка в готовом выпуске',style='CardTitle.TLabel',font=('Segoe UI Semibold',12)).grid(row=0,column=0,columnspan=3,sticky='w',pady=(0,2))
        ttk.Label(body,text='Можно пересобрать только страницы одной статьи (остальные страницы, включая ручные правки в InDesign, сохраняются) или вариант целиком (остальные варианты не трогаются).',style='CardMuted.TLabel',wraplength=660,justify='left').grid(row=1,column=0,columnspan=3,sticky='w',pady=(0,10))
        ttk.Label(body,text='Выпуск (папка)',style='Card.TLabel').grid(row=2,column=0,sticky='w',pady=3)
        ttk.Entry(body,textvariable=self.rb_folder,width=64).grid(row=2,column=1,sticky='ew',padx=(8,6),pady=3)
        ttk.Button(body,text='Другая папка…',command=self._rb_choose_folder,style='TButton').grid(row=2,column=2,sticky='w',pady=3)
        ttk.Label(body,text='Вариант',style='Card.TLabel').grid(row=3,column=0,sticky='w',pady=3)
        self.rb_variant_box=ttk.Combobox(body,textvariable=self.rb_variant,state='readonly',width=46); self.rb_variant_box.grid(row=3,column=1,sticky='w',padx=(8,6),pady=3); self.rb_variant_box.bind('<<ComboboxSelected>>',lambda e:self._rb_update_info())
        ttk.Label(body,text='Статья',style='Card.TLabel').grid(row=4,column=0,sticky='w',pady=3)
        labels=[self._article_label(i) for i in range(len(self.articles))]
        self.rb_article_box=ttk.Combobox(body,textvariable=self.rb_article,values=labels,state='readonly',width=46); self.rb_article_box.grid(row=4,column=1,sticky='w',padx=(8,6),pady=3); self.rb_article_box.bind('<<ComboboxSelected>>',lambda e:self._rb_update_info())
        cur=self.article_pos if isinstance(self.article_pos,int) and 0<=self.article_pos<len(labels) else 0
        self.rb_article.set(labels[cur] if labels else '')
        ttk.Label(body,text='Что пересобрать',style='Card.TLabel').grid(row=5,column=0,sticky='nw',pady=(8,3))
        modes=ttk.Frame(body,style='Card.TFrame'); modes.grid(row=5,column=1,columnspan=2,sticky='w',padx=(8,0),pady=(8,3))
        ttk.Radiobutton(modes,text='Только выбранную статью (её страницы; остальные страницы не трогаются)',variable=self.rb_mode,value='article',command=self._rb_update_info,style='Card.TRadiobutton').pack(anchor='w')
        ttk.Radiobutton(modes,text='Вариант целиком (все статьи; остальные варианты не трогаются)',variable=self.rb_mode,value='variant',command=self._rb_update_info,style='Card.TRadiobutton').pack(anchor='w',pady=(2,0))
        self.rb_info_label=ttk.Label(body,textvariable=self.rb_info,style='CardMuted.TLabel',wraplength=660,justify='left'); self.rb_info_label.grid(row=6,column=0,columnspan=3,sticky='w',pady=(10,4))
        btns=ttk.Frame(body,style='Card.TFrame'); btns.grid(row=7,column=0,columnspan=3,sticky='ew',pady=(10,0)); body.columnconfigure(1,weight=1)
        ttk.Button(btns,text='Отмена',command=self._rb_close,style='TButton').pack(side='right')
        self.rb_run_btn=ttk.Button(btns,text='Пересобрать',command=self._rb_run_click,style='Accent.TButton'); self.rb_run_btn.pack(side='right',padx=(0,6))
        self._rb_load_folder(self.rb_folder.get())
        win.protocol('WM_DELETE_WINDOW',self._rb_close)
        win.bind('<Escape>',lambda e:self._rb_close())
        win.update_idletasks()
        try:
            x=self.w.winfo_rootx()+max(30,(self.w.winfo_width()-win.winfo_reqwidth())//2); y=self.w.winfo_rooty()+max(30,(self.w.winfo_height()-win.winfo_reqheight())//3)
            win.geometry(f'+{x}+{y}')
        except Exception: pass
        win.grab_set()
        try: win.focus_force()
        except Exception: pass
        return win
    def _rb_close(self):
        win=getattr(self,'rb_win',None); self.rb_win=None; self.rb_run_btn=None
        if win is not None:
            try: win.grab_release()
            except Exception: pass
            try: win.destroy()
            except Exception: pass
    def _rb_choose_folder(self):
        initial=self.rb_folder.get().strip()
        if initial and not os.path.isdir(initial): initial=''
        chosen=filedialog.askdirectory(title='Папка готового выпуска (где лежат variant_N.indd)',initialdir=initial or None) if initial else filedialog.askdirectory(title='Папка готового выпуска (где лежат variant_N.indd)')
        if not chosen: return
        self._rb_load_folder(chosen)
    def _rb_load_folder(self,folder):
        self.rb_folder.set(str(folder or ''))
        infos=[]; manifest=None
        try:
            p=pathlib.Path(folder) if folder else None
            if p is not None and p.is_dir(): infos,manifest=self._issue_variant_infos(p)
        except Exception:
            infos=[]; manifest=None
        self.rb_infos=[x for x in infos if x['file'].is_file()]; self.rb_manifest=manifest
        vals=[self._variant_label(x) for x in self.rb_infos]
        if hasattr(self,'rb_variant_box'):
            try:
                self.rb_variant_box.configure(values=vals)
                self.rb_variant.set(vals[0] if vals else '')
            except Exception: pass
        self._rb_update_info()
    def _rb_selected_variant_no(self):
        cur=self.rb_variant.get()
        for inf in self.rb_infos:
            if self._variant_label(inf)==cur: return inf['no']
        return None
    def _rb_selected_article_index(self):
        labels=[self._article_label(i) for i in range(len(self.articles))]
        cur=self.rb_article.get()
        if cur in labels: return labels.index(cur)
        return self.article_pos if isinstance(self.article_pos,int) and 0<=self.article_pos<len(self.articles) else 0
    def _rb_plan_info(self):
        folder=self.rb_folder.get().strip(); mode=self.rb_mode.get()
        if not folder or not os.path.isdir(folder): return False,'Укажите папку готового выпуска (где лежат файлы variant_N.indd).',None
        vno=self._rb_selected_variant_no()
        if vno is None: return False,'В выбранной папке не найдены файлы variant_N.indd. Выберите папку выпуска.',None
        info=next(x for x in self.rb_infos if x['no']==vno); meta=info['meta']; manifest=self.rb_manifest
        n=len(self.articles); d_kind=self.vars['kind'].get() if 'kind' in self.vars else ''
        tpl_clone=bool(meta is not None and isinstance(meta.get('params'),dict) and meta['params'].get('template_clone'))
        if mode=='variant':
            if n<1: return False,'В проекте нет статей.',None
            text=(f'Вариант {vno} будет пересобран целиком по текущим данным проекта: статей {n}, тип «{d_kind}». '
                  +(f'Вариант создан по шаблону проекта — при пересборке оформление снова берётся из текущего шаблона. ' if tpl_clone else '')
                  +f'Файлы variant_{vno}.indd, .idml, .pdf и его превью обновятся; остальные варианты выпуска не изменятся. '
                  f'Ручные правки в файлах варианта {vno} будут потеряны.')
            return True,text,{'mode':'variant','vno':vno}
        if manifest is not None:
            if meta is None or (meta.get('engine') or '')!='new':
                k=str(meta.get('kind') or '') if meta else ''
                return False,f'Вариант {vno}'+(f' («{k}»)' if k else '')+' нельзя пересобрать по одной статье: он создан старым движком («Коллаж»/«Открытка») или без сведений о страницах. Выберите «Вариант целиком».',None
            m_ids=[str(x) for x in (meta.get('article_ids') or [])]; ids=[a.get('id') or '' for a in self.articles]
            if m_ids!=ids:
                return False,f'Состав или порядок статей изменился с момента создания выпуска (в выпуске {len(m_ids)} статей, сейчас {len(ids)}). Пересоберите вариант {vno} целиком.',None
            ppa=[int(x.get('pages') or 0) for x in (meta.get('articles') or [])]
        else:
            if d_kind not in ('Полоса','Разворот'):
                return False,f'Выпуск создан прежней версией (без {ISSUE_MANIFEST}), а текущий тип макета — «{d_kind}». По одной статье можно пересобрать только «Полосу» и «Разворот»; выберите «Вариант целиком».',None
            ppa=[2 if d_kind=='Разворот' else 1]*n
        a=self._rb_selected_article_index()
        if a is None or not (0<=a<len(ppa)): return False,'Выберите статью для пересборки.',None
        start=sum(ppa[:a]); cnt=ppa[a]; total=sum(ppa)
        tpl_pages=[]; tpl_slots_cnt=0
        if tpl_clone and meta is not None:
            total=int(meta.get('pages') or total)
            tp=meta.get('params') or {}
            pgset=set()
            for x in (tp.get('template_slots') or []):
                if isinstance(x,dict) and str(x.get('article',-1))==str(a):
                    try: pgset.add(int(x.get('page',0))+1)
                    except Exception: pass
            for x in (tp.get('template_aux') or []):
                if isinstance(x,dict) and str(x.get('article',-1))==str(a) and str(x.get('kind') or '') in ('heading','quote'):
                    try: pgset.add(int(x.get('page',0))+1)
                    except Exception: pass
            for x in (tp.get('template_photos') or []):
                if isinstance(x,dict) and str(x.get('article',-1))==str(a):
                    try: pgset.add(int(x.get('page',0))+1)
                    except Exception: pass
            tpl_pages=sorted(x for x in pgset if 1<=x<=max(1,total))
            tpl_slots_cnt=sum(1 for x in (tp.get('template_slots') or []) if isinstance(x,dict) and str(x.get('article',-1))==str(a))
            if tpl_pages: start=tpl_pages[0]-1; cnt=1
            else: start=0
        title=self.articles[a]['title'].strip() if self.articles[a]['title'].strip() else 'Без заголовка'
        if tpl_clone:
            if len(tpl_pages)<=1: pg_text=f'страница {start+1} из {total}'
            elif tpl_pages==list(range(tpl_pages[0],tpl_pages[-1]+1)): pg_text=f'страницы {tpl_pages[0]}–{tpl_pages[-1]} из {total}'
            else: pg_text='страницы '+', '.join(str(x) for x in tpl_pages)+f' из {total}'
            text=(f'Вариант {vno} создан по шаблону проекта · статья {a+1} «{title}» → {pg_text} (блоков текста в шаблоне: {tpl_slots_cnt}). '
                  f'Будут обновлены все блоки этой статьи в шаблоне (заголовки, лиды, основной текст, доп. заголовки, цитаты) и её фото в рамках шаблона; оформление (маски, круги, логотип, карточки), остальные статьи и страницы файла останутся как в выпуске. '
                  f'Внимание: при ручной правке текста или фото в рамках этой статьи правки будут потеряны.')
        else:
            text=(f'Вариант {vno} · статья {a+1} «{title}» → страницы {start+1}–{start+cnt} из {total}. '
                  f'Будут пересобраны только эти страницы по текущему тексту, цитатам и фото статьи; геометрия, образец и оформление — как в выпуске. '
                  f'Остальные страницы файла (включая ручные правки в InDesign) останутся без изменений; на пересобираемых страницах ручные правки будут потеряны.')
        if manifest is None: text+=' Выпуск создан прежней версией: параметры макета берутся из текущих настроек проекта, стиль — локальный для этого варианта.'
        return True,text,{'mode':'article','vno':vno,'article':a,'page_from':start+1,'page_to':start+cnt,'total_pages':total}
    def _rb_update_info(self):
        if getattr(self,'rb_win',None) is None: return
        try:
            allowed,text,data=self._rb_plan_info()
            self.rb_info.set(text)
            try: self.rb_info_label.configure(foreground=('#b91c1c' if not allowed else MUTED))
            except Exception: pass
            if self.rb_run_btn is not None:
                try: self.rb_run_btn.configure(state=('normal' if allowed else 'disabled'))
                except Exception: pass
        except Exception:
            pass
    def _rb_run_click(self):
        allowed,text,data=self._rb_plan_info()
        if not allowed or not data:
            messagebox.showwarning('Пересборка',text,parent=self.rb_win); return
        folder=self.rb_folder.get().strip()
        if data['mode']=='article':
            q_title=f'Пересобрать статью {data["article"]+1} в варианте {data["vno"]}?'
            q_text=f'Будут пересобраны страницы {data["page_from"]}–{data["page_to"]} из {data["total_pages"]} файла variant_{data["vno"]}.indd. Ручные правки на этих страницах будут потеряны; остальные страницы и варианты выпуска не изменятся.'
        else:
            q_title=f'Пересобрать вариант {data["vno"]} целиком?'
            q_text=f'Файлы variant_{data["vno"]}.indd, .idml, .pdf и превью будут заменены новыми по текущим данным проекта. Ручные правки в файлах этого варианта будут потеряны; остальные варианты не изменятся.'
        if not messagebox.askyesno(q_title,q_text,parent=self.rb_win): return
        btn=self.rb_run_btn
        if btn is not None:
            try: btn.configure(state='disabled')
            except Exception: pass
        try:
            self.w.configure(cursor='watch')
            try: self.w.update_idletasks()
            except Exception: pass
            if data['mode']=='article':
                res=self.rebuild_article_in_issue(folder,data['vno'],data['article'])
                msg=f'Статья {res["article"]} пересобрана в варианте {res["variant"]}: страницы {res["pages"][0]}–{res["pages"][1]} из {res["total_pages"]}. Остальные страницы и варианты не изменены.'
            else:
                res=self.rebuild_variant_in_issue(folder,data['vno'])
                msg=f'Вариант {res["variant"]} («{res["kind"]}») пересобран целиком: статей {res["articles"]}. Остальные варианты не изменены.'
            self.status.set(msg)
            self._rb_close()
            messagebox.showinfo('Пересборка',msg+'\n\nПапка выпуска: '+str(folder))
        except Exception as e:
            messagebox.showerror('Пересборка','Не удалось пересобрать:\n'+str(e),parent=self.rb_win if self.rb_win is not None else None)
        finally:
            try: self.w.configure(cursor='')
            except Exception: pass
            if self.rb_win is not None: self._rb_update_info()


    # ---------- импорт ручных правок из INDD обратно в статьи проекта ----------
    def read_issue_edits(self,folder,variant_no):
        """Читает заголовки, подзаголовки, основной текст и цитаты статей из variant_N.indd (скрытно через InDesign)."""
        folder=pathlib.Path(folder); variant_no=int(variant_no)
        if not folder.is_dir(): raise ValueError('Папка выпуска не найдена: '+str(folder))
        path=folder/f'variant_{variant_no}.indd'
        if not path.is_file(): raise ValueError(f'В папке выпуска нет файла variant_{variant_no}.indd.')
        log=pathlib.Path(tempfile.gettempdir())/'studio_import_edits.log'
        try: raw=run_import_js({'file':path.as_posix(),'tracePath':log.as_posix()})
        except Exception as e: raise RuntimeError(com_error_text(e))
        parsed=parse_import_payload(str(raw or ''))
        if not parsed:
            raise ValueError(f'В файле variant_{variant_no}.indd не найдены статьи нового движка («Полоса»/«Разворот») со стилями Studio … . Импорт правок доступен только для вариантов, созданных новым движком.')
        return parsed
    def preview_import_edits(self,folder,variant_no):
        """Сравнивает содержимое статей в файле выпуска с проектом; возвращает список изменений (без применения)."""
        self.sync_current_article()
        extracted=self.read_issue_edits(folder,variant_no)
        changes=[]; notes=[]
        def norm(s): return ' '.join(str(s or '').split())
        for n in sorted(extracted):
            item=extracted[n]; idx=n-1
            if idx<0 or idx>=len(self.articles):
                notes.append(f'Статья {n} из файла пропущена: в проекте {len(self.articles)} статей.')
                continue
            a=self.articles[idx]
            cur=parse_article(a['body'],a['title'],a['quotes'])
            cur_title=a['title'].strip(); cur_sub=(a.get('lead') or '').strip() or cur['subtitle'] or ''
            cur_rows=[(r['kind'],r['text']) for r in cur['rows']]
            cur_quotes=list(cur['quotes'] or [])
            new_title=str(item.get('title') or '').strip()
            new_sub=str(item.get('subtitle') or '')
            new_rows=[('sub' if kind=='S' else 'body',text) for kind,text in (item.get('paras') or []) if str(text or '').strip()]
            new_quotes=[str(q).strip() for q in (item.get('quotes') or []) if str(q).strip()]
            fields=[]; upd={}
            if new_title and norm(new_title)!=norm(cur_title):
                fields.append('заголовок'); upd['title']=new_title
            rows_diff=bool(item.get('has_main')) and [(k,norm(t)) for k,t in new_rows]!=[(k,norm(t)) for k,t in cur_rows]
            sub_diff=bool(item.get('has_main')) and norm(new_sub)!=norm(cur_sub)
            if rows_diff or sub_diff:
                blocks=[]
                if new_sub.strip(): blocks.append('**'+new_sub.strip()+'**')
                for k,t in new_rows: blocks.append(('## ' if k=='sub' else '')+t)
                upd['body']='\n\n'.join(blocks)
                if rows_diff:
                    desc='текст'
                    if len(new_rows)!=len(cur_rows): desc+=f' ({len(cur_rows)}→{len(new_rows)} абз.)'
                    fields.append(desc)
                if sub_diff: fields.append('подзаголовок (лид)'); upd['lead']=new_sub.strip()
            if sorted(norm(q) for q in cur_quotes if norm(q))!=sorted(norm(q) for q in new_quotes if norm(q)):
                uniq=[]
                for q in new_quotes:
                    if q not in uniq: uniq.append(q)
                upd['quotes']='\n'.join(uniq)
                desc='цитаты'
                if len(uniq)!=len(cur_quotes): desc+=f' ({len(cur_quotes)}→{len(uniq)})'
                fields.append(desc)
            if fields:
                changes.append({'index':idx,'number':n,'title':new_title or cur_title,'fields':fields,'updates':upd,'rows_before':len(cur_rows),'rows_after':len(new_rows),'quotes_before':len(cur_quotes),'quotes_after':len(new_quotes)})
        return {'folder':str(folder),'variant':int(variant_no),'extracted':len(extracted),'changes':changes,'notes':notes}
    def apply_import_edits(self,preview):
        """Применяет изменения из preview_import_edits к статьям проекта, обновляет редактор и сохраняет проект."""
        changes=preview.get('changes') or []
        c_title=c_body=c_quotes=0
        for ch in changes:
            idx=ch['index']; upd=ch['updates']
            if not (0<=idx<len(self.articles)): continue
            a=self.articles[idx]
            if 'title' in upd: a['title']=upd['title']; c_title+=1
            if 'lead' in upd: a['lead']=upd['lead']
            if 'body' in upd: a['body']=upd['body']; c_body+=1
            if 'quotes' in upd: a['quotes']=upd['quotes']; c_quotes+=1
        try:
            sel=self.article_pos if isinstance(self.article_pos,int) and 0<=self.article_pos<len(self.articles) else 0
            self._refresh_article_list(sel)
        except Exception:
            pass
        saved=False
        if changes and self.project_dir:
            saved=bool(self.save_project(quiet=True,force=True))
        return {'articles':len(changes),'titles':c_title,'bodies':c_body,'quotes':c_quotes,'saved':saved,'notes':list(preview.get('notes') or [])}
    def _import_changes_text(self,preview):
        lines=[]
        for ch in preview.get('changes') or []:
            lines.append(f'• Статья {ch["number"]} «{ch["title"][:70]}»: '+', '.join(ch['fields']))
        for n in preview.get('notes') or []:
            lines.append('• '+n)
        return '\n'.join(lines)
    def import_edits_dialog(self,folder=None):
        try:
            if getattr(self,'ie_win',None) is not None and self.ie_win.winfo_exists():
                self.ie_win.lift(); self.ie_win.focus_force(); return self.ie_win
        except Exception:
            pass
        self.sync_current_article()
        win=tk.Toplevel(self.w); self.ie_win=win
        win.title('Импорт правок из INDD'); win.configure(background=BG); win.resizable(False,False)
        try: win.transient(self.w)
        except Exception: pass
        self.ie_folder=tk.StringVar(value=self._default_issue_folder(folder))
        self.ie_variant=tk.StringVar(value=''); self.ie_info=tk.StringVar(value='')
        self.ie_infos=[]; self.ie_manifest=None; self.ie_run_btn=None; self.ie_variant_box=None; self.ie_info_label=None
        wrap=tk.Frame(win,bg=BORDER); wrap.pack(fill='both',expand=True,padx=14,pady=14)
        body=ttk.Frame(wrap,style='Card.TFrame',padding=16); body.pack(fill='both',expand=True,padx=1,pady=1)
        ttk.Label(body,text='Импорт правок из INDD',style='CardTitle.TLabel',font=('Segoe UI Semibold',12)).grid(row=0,column=0,columnspan=3,sticky='w',pady=(0,2))
        ttk.Label(body,text='Ручные правки заголовков, текста, подзаголовков и выносных цитат, сделанные в готовом выпуске InDesign, переносятся обратно в статьи проекта. Фото, задания и оформление не импортируются.',style='CardMuted.TLabel',wraplength=640,justify='left').grid(row=1,column=0,columnspan=3,sticky='w',pady=(0,10))
        ttk.Label(body,text='Выпуск (папка)',style='Card.TLabel').grid(row=2,column=0,sticky='w',pady=3)
        ttk.Entry(body,textvariable=self.ie_folder,width=60).grid(row=2,column=1,sticky='ew',padx=(8,6),pady=3)
        ttk.Button(body,text='Другая папка…',command=self._ie_choose_folder,style='TButton').grid(row=2,column=2,sticky='w',pady=3)
        ttk.Label(body,text='Вариант',style='Card.TLabel').grid(row=3,column=0,sticky='w',pady=3)
        self.ie_variant_box=ttk.Combobox(body,textvariable=self.ie_variant,state='readonly',width=46); self.ie_variant_box.grid(row=3,column=1,sticky='w',padx=(8,6),pady=3); self.ie_variant_box.bind('<<ComboboxSelected>>',lambda e:self._ie_update_info())
        self.ie_info_label=ttk.Label(body,textvariable=self.ie_info,style='CardMuted.TLabel',wraplength=640,justify='left'); self.ie_info_label.grid(row=4,column=0,columnspan=3,sticky='w',pady=(10,4))
        btns=ttk.Frame(body,style='Card.TFrame'); btns.grid(row=5,column=0,columnspan=3,sticky='ew',pady=(10,0)); body.columnconfigure(1,weight=1)
        ttk.Button(btns,text='Отмена',command=self._ie_close,style='TButton').pack(side='right')
        self.ie_run_btn=ttk.Button(btns,text='Импортировать',command=self._ie_run_click,style='Accent.TButton'); self.ie_run_btn.pack(side='right',padx=(0,6))
        self._ie_load_folder(self.ie_folder.get())
        win.protocol('WM_DELETE_WINDOW',self._ie_close); win.bind('<Escape>',lambda e:self._ie_close())
        win.update_idletasks()
        try:
            x=self.w.winfo_rootx()+max(30,(self.w.winfo_width()-win.winfo_reqwidth())//2); y=self.w.winfo_rooty()+max(30,(self.w.winfo_height()-win.winfo_reqheight())//3)
            win.geometry(f'+{x}+{y}')
        except Exception: pass
        win.grab_set()
        try: win.focus_force()
        except Exception: pass
        return win
    def _ie_close(self):
        win=getattr(self,'ie_win',None); self.ie_win=None; self.ie_run_btn=None
        if win is not None:
            try: win.grab_release()
            except Exception: pass
            try: win.destroy()
            except Exception: pass
    def _ie_choose_folder(self):
        initial=self.ie_folder.get().strip()
        if initial and not os.path.isdir(initial): initial=''
        chosen=filedialog.askdirectory(title='Папка готового выпуска (где лежат variant_N.indd)',initialdir=initial or None) if initial else filedialog.askdirectory(title='Папка готового выпуска (где лежат variant_N.indd)')
        if not chosen: return
        self._ie_load_folder(chosen)
    def _ie_load_folder(self,folder):
        self.ie_folder.set(str(folder or ''))
        infos=[]; manifest=None
        try:
            p=pathlib.Path(folder) if folder else None
            if p is not None and p.is_dir(): infos,manifest=self._issue_variant_infos(p)
        except Exception:
            infos=[]; manifest=None
        self.ie_infos=[x for x in infos if x['file'].is_file()]; self.ie_manifest=manifest
        vals=[self._variant_label(x) for x in self.ie_infos]
        if self.ie_variant_box is not None:
            try:
                self.ie_variant_box.configure(values=vals); self.ie_variant.set(vals[0] if vals else '')
            except Exception: pass
        self._ie_update_info()
    def _ie_selected_variant_no(self):
        cur=self.ie_variant.get()
        for inf in self.ie_infos:
            if self._variant_label(inf)==cur: return inf['no']
        return None
    def _ie_plan_info(self):
        folder=self.ie_folder.get().strip()
        if not folder or not os.path.isdir(folder): return False,'Укажите папку готового выпуска (где лежат файлы variant_N.indd).',None
        vno=self._ie_selected_variant_no()
        if vno is None: return False,'В выбранной папке не найдены файлы variant_N.indd. Выберите папку выпуска.',None
        info=next(x for x in self.ie_infos if x['no']==vno); meta=info['meta']
        if self.ie_manifest is not None and meta is not None and (meta.get('engine') or '')=='legacy':
            return False,f'Вариант {vno} («{meta.get("kind") or "старый движок"}») создан старым движком («Коллаж»/«Открытка»). Импорт правок поддерживается только для вариантов «Полоса» и «Разворот» нового движка.',None
        text=(f'Из файла variant_{vno}.indd будут прочитаны заголовки, тексты, подзаголовки и выносные цитаты статей (стили Studio …) и сравнены с текущим проектом (статей {len(self.articles)}). '
              f'Изменённые статьи будут обновлены; неизменённые останутся как есть. Фото, задания, образцы и оформление не импортируются. Несохранённые правки в полях редактора текущей статьи сначала сохраняются в проект.')
        return True,text,{'vno':vno}
    def _ie_update_info(self):
        if getattr(self,'ie_win',None) is None: return
        try:
            allowed,text,data=self._ie_plan_info(); self.ie_info.set(text)
            try: self.ie_info_label.configure(foreground=('#b91c1c' if not allowed else MUTED))
            except Exception: pass
            if self.ie_run_btn is not None:
                try: self.ie_run_btn.configure(state=('normal' if allowed else 'disabled'))
                except Exception: pass
        except Exception:
            pass
    def _ie_run_click(self):
        allowed,text,data=self._ie_plan_info()
        if not allowed or not data:
            messagebox.showwarning('Импорт правок',text,parent=self.ie_win); return
        folder=self.ie_folder.get().strip(); vno=data['vno']; btn=self.ie_run_btn
        if btn is not None:
            try: btn.configure(state='disabled')
            except Exception: pass
        try:
            self.status.set(f'Чтение variant_{vno}.indd…')
            try: self.w.update_idletasks()
            except Exception: pass
            preview=self.preview_import_edits(folder,vno)
        except Exception as e:
            if self.ie_win is not None: self._ie_update_info()
            self.status.set('Импорт правок не выполнен')
            messagebox.showerror('Импорт правок','Не удалось прочитать правки из файла:\n'+str(e),parent=self.ie_win if self.ie_win is not None else None)
            return
        if not preview['changes']:
            self.status.set('Импорт правок: изменений не найдено')
            note=('\n\n'+self._import_changes_text(preview)) if preview.get('notes') else ''
            messagebox.showinfo('Импорт правок','Изменений не найдено: текст статей в файле variant_%d.indd совпадает с проектом.' % vno+note,parent=self.ie_win)
            self._ie_update_info(); return
        details=self._import_changes_text(preview)
        q=('В variant_%d.indd найдены изменения:\n\n' % vno)+details+'\n\nПрименить изменения к проекту? Несохранённые правки в полях текущей статьи в редакторе будут заменены данными из файла. Задания, фото и оформление статей не изменяются.'
        if not messagebox.askyesno('Импорт правок',q,parent=self.ie_win):
            self._ie_update_info(); return
        hdr=('Импортированы правки из variant_%d.indd: статей %d (заголовки — %d, текст — %d, цитаты — %d).' % (vno,len(preview['changes']),sum(1 for c in preview['changes'] if 'title' in c['updates']),sum(1 for c in preview['changes'] if 'body' in c['updates']),sum(1 for c in preview['changes'] if 'quotes' in c['updates'])))
        try:
            summ=self.apply_import_edits(preview)
        except Exception as e:
            messagebox.showerror('Импорт правок','Не удалось применить изменения:\n'+str(e),parent=self.ie_win); self._ie_update_info(); return
        self.status.set(hdr+(f' Проект сохранён: {pathlib.Path(self.project_dir).name}' if summ.get('saved') else ''))
        self._ie_close()
        msg=hdr+('\nПроект сохранён.' if summ.get('saved') else '\nПроект не привязан к папке — сохраните его кнопкой «Сохранить».')+'\n\n'+details
        messagebox.showinfo('Импорт правок',msg)


def replace_file_atomic(src,dst):
    """Копирует src во временный файл рядом с dst и атомарно заменяет dst."""
    src=pathlib.Path(src); dst=pathlib.Path(dst)
    tmp=dst.with_name(dst.name+'.rebuild.tmp')
    shutil.copy2(src,tmp)
    os.replace(tmp,dst)


def com_error_text(exc):
    """Текст ошибки COM/ExtendScript без служебной обёртки pywin32."""
    info=getattr(exc,'excepinfo',None)
    try:
        if info and len(info)>2 and info[2]: return str(info[2])
    except Exception:
        pass
    args=getattr(exc,'args',None)
    try:
        if args and len(args)>=3 and isinstance(args[2],(tuple,list)) and len(args[2])>=3 and args[2][2]: return str(args[2][2])
    except Exception:
        pass
    return str(exc)

if __name__=='__main__': Studio().w.mainloop()
