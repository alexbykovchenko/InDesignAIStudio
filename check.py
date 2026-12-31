import sys, platform, pathlib, traceback
from datetime import datetime
root=pathlib.Path(__file__).resolve().parent
out=root/'diagnostics'; out.mkdir(exist_ok=True)
log=[]
def say(s):
    print(s,flush=True); log.append(str(s))
try:
    say(f'Python: {sys.version}; {platform.architecture()}')
    import win32com.client
    say('pywin32: OK')
    app=win32com.client.Dispatch('InDesign.Application')
    say(f'InDesign: {app.Version}')
    import json
    folder=out/ datetime.now().strftime('%Y%m%d_%H%M%S'); folder.mkdir()
    jsx='''var d=app.documents.add();
    try {
    d.documentPreferences.facingPages=false;
    d.documentPreferences.pageWidth='297 mm'; d.documentPreferences.pageHeight='420 mm';
    var p=d.pages[0]; p.marginPreferences.properties={top:'15 mm',bottom:'15 mm',left:'15 mm',right:'15 mm',columnCount:5,columnGutter:'4 mm'};
    var t=p.textFrames.add(); t.geometricBounds=['15 mm','15 mm','55 mm','282 mm']; t.contents='InDesign AI Studio — COM + JSX OK'; t.parentStory.pointSize=24;
    d.save(File(PATH+'/test.indd'));
    d.exportFile(ExportFormat.INDESIGN_MARKUP,File(PATH+'/test.idml'));
    d.exportFile(ExportFormat.PDF_TYPE,File(PATH+'/test.pdf'));
    } finally {d.close(SaveOptions.NO);}
    'OK';'''.replace('PATH', 'studioFolder')
    jsx='var studioFolder='+json.dumps(folder.as_posix(),ensure_ascii=True)+';\n'+jsx
    say(app.DoScript(jsx,1246973031))
    for ext in ('indd','idml','pdf'):
        f=folder/('test.'+ext); say(f'{f}: {f.stat().st_size} bytes' if f.exists() else f'MISSING: {f}')
except Exception:
    say(traceback.format_exc())
finally:
    (out/'report.txt').write_text('\n'.join(log),encoding='utf-8')
