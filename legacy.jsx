function exportPreviews(d){
 try{
  var pf=Folder(cfg.folder+'/previews'); if(!pf.exists) pf.create();
  var pref=app.jpegExportPreferences;
  pref.exportResolution=96; pref.jpegQuality=JPEGOptionsQuality.HIGH; pref.jpegColorSpace=JpegColorSpaceEnum.RGB;
  pref.jpegExportRange=ExportRangeOrAllPages.EXPORT_RANGE; pref.embedColorProfile=false; pref.antiAlias=true; pref.useDocumentBleeds=false;
  var n=d.pages.length;
  for(var pk=0;pk<n;pk++){
   pref.pageString=String(pk+1);
   d.exportFile(ExportFormat.JPG,File(pf.fsName+'/variant_'+(cfg.index+1)+'_page_'+(pk+1)+'.jpg'),false);
   trace("export preview page "+(pk+1));
  }
 }catch(e){ trace("preview export failed: "+e); }
}
function report(d){
 var r=[],i,s,l;
 for(i=0;i<d.stories.length;i++) if(d.stories[i].overflows) r.push('Переполнение текста: story '+i);
 for(i=0;i<d.links.length;i++){l=d.links[i]; if(l.status!=LinkStatus.NORMAL)r.push('Проблема ссылки: '+l.name);}
 for(i=0;i<d.fonts.length;i++) if(d.fonts[i].status!=FontStatus.INSTALLED)r.push('Шрифт: '+d.fonts[i].name);
 for(i=0;i<d.allGraphics.length;i++){try{var dpi=d.allGraphics[i].effectivePpi;if(dpi && Math.min(dpi[0],dpi[1])<200)r.push('Низкое разрешение: '+dpi.join(' x '));}catch(e){}}
 return r.length?r.join('\n'):'Базовая проверка: замечаний нет';
}
function mm(x){return x+' mm';}
function bounds(p,y,x,h,w){var b=p.bounds;return [b[0]+y*72/25.4,b[1]+x*72/25.4,b[0]+(y+h)*72/25.4,b[1]+(x+w)*72/25.4];}
function frame(p,y,x,h,w,txt,size,color,cols){var t=p.textFrames.add();t.geometricBounds=bounds(p,y,x,h,w);t.contents=txt;t.textFramePreferences.textColumnCount=cols||1;t.textFramePreferences.textColumnGutter=mm(cfg.gutter);t.parentStory.pointSize=size;if(color)t.parentStory.fillColor=color;return t;}
function photo(p,y,x,h,w,path){var r=p.rectangles.add();r.geometricBounds=bounds(p,y,x,h,w);r.strokeWeight=0;trace("place photo");r.place(File(path));r.fit(FitOptions.FILL_PROPORTIONALLY);r.fit(FitOptions.CENTER_CONTENT);return r;}
function photoAuthor(path){var m=cfg.photoAuthors||{};var a=m[path];return a?String(a):'';}
// Подпись к фото (автор из поля «Автор фото»): небольшой текстовый блок под фото, без переносов слов.
function photoCaption(p,y,x,w,txt,color){var c=frame(p,y,x,4.4,w,String(txt),7,null,1);try{c.parentStory.paragraphs.everyItem().hyphenation=false;}catch(e){};try{c.parentStory.fillColor=color;}catch(e){};c.textFramePreferences.ignoreWrap=false;c.textWrapPreferences.textWrapMode=TextWrapModes.BOUNDING_BOX_TEXT_WRAP;c.textWrapPreferences.textWrapOffset=[mm(1),mm(1),mm(1),mm(1)];return c;}
function main(){
 if(cfg.mode=='check'){if(!app.documents.length)throw Error('Нет открытого документа');return report(app.activeDocument);}
 trace("create/open document");
 var d=cfg.template?app.open(File(cfg.template),false,OpenOptions.OPEN_COPY):app.documents.add(false);
 var oldH=d.viewPreferences.horizontalMeasurementUnits,oldV=d.viewPreferences.verticalMeasurementUnits;
 try{
 trace("configure document");d.viewPreferences.horizontalMeasurementUnits=MeasurementUnits.POINTS;d.viewPreferences.verticalMeasurementUnits=MeasurementUnits.POINTS;
 var n=cfg.kind=='Разворот'?2:1;
 if(!cfg.template){d.documentPreferences.facingPages=(n==2);d.documentPreferences.pageWidth=mm(cfg.width);d.documentPreferences.pageHeight=mm(cfg.height);d.documentPreferences.pagesPerDocument=n; if(n==2){trace("arrange spread");d.spreads[0].allowPageShuffle=false; if(d.spreads.length>1)d.pages[1].move(LocationOptions.AFTER,d.pages[0]);}}
 else {n=d.pages.length;}
 var accent=d.colors.add({name:'Studio accent '+new Date().getTime(),model:ColorModel.PROCESS,space:ColorSpace.CMYK,colorValue:cfg.style.accent});
 var bodyStyle=d.paragraphStyles.add({name:"Studio Body "+new Date().getTime(),pointSize:cfg.style.bodySize,leading:cfg.style.bodySize*1.2});
 var titleStyle=d.paragraphStyles.add({name:"Studio Title "+new Date().getTime(),pointSize:cfg.style.titleSize,hyphenation:false});
 var quoteStyle=d.paragraphStyles.add({name:"Studio Quote "+new Date().getTime(),pointSize:cfg.style.bodySize+3,fillColor:accent});
 var prev=null, q=cfg.quotes.split(/\r?\n/), pics=cfg.photos, pi=0;
 for(var j=0;j<n;j++){
 var p=d.pages[j], b=p.bounds, W=(b[3]-b[1])*25.4/72,H=(b[2]-b[0])*25.4/72,m=cfg.margin,w=W-2*m,h=H-2*m,g=cfg.gutter;
 if(w<=10||h<=30)throw Error('Слишком большие поля для шаблона');
 p.marginPreferences.properties={top:mm(m),bottom:mm(m),left:mm(m),right:mm(m),columnCount:cfg.columns,columnGutter:mm(g)};
 if(cfg.kind=='Коллаж'){
 var count=pics.length;if(!count)throw Error('Добавьте фотографии');var c=Math.ceil(Math.sqrt(count)), rows=Math.ceil(count/c),cw=(w-(c-1)*g)/c,ch=(h-(rows-1)*g)/rows;
 for(var k=0;k<count;k++){
  var ix=cfg.index%2?count-1-k:k, ph=pics[ix], au=photoAuthor(ph);
  var py=m+Math.floor(k/c)*(ch+g), px=m+(k%c)*(cw+g), phH=au?Math.max(10,ch-5.2):ch;
  photo(p,py,px,phH,cw,ph);
  if(au) photoCaption(p,py+phH+0.6,px,cw,au,accent);
 }
 continue;
 }
 var y=m, titleH=Math.min(h*.18,Math.max(20,cfg.style.titleSize*.8));
 if(j==0){var head=frame(p,y,m,titleH,w,cfg.title,cfg.style.titleSize,accent,1);head.parentStory.paragraphs.everyItem().appliedParagraphStyle=titleStyle;y+=titleH+g;}
 var remaining=Math.ceil((pics.length-pi)/(n-j));
 var available=H-m-y;
 var t=frame(p,y,m,available,w,'',cfg.style.bodySize,null,cfg.kind=='Открытка'?1:cfg.columns);
 if(prev)prev.nextTextFrame=t;else t.contents=cfg.body;prev=t;
 t.parentStory.paragraphs.everyItem().appliedParagraphStyle=bodyStyle;
 var cw=(w-(cfg.columns-1)*g)/cfg.columns;
 var qs=[];for(var k=j;k<q.length;k+=n)if(q[k])qs.push(q[k]);
 var count=remaining+qs.length;
 var slot=count?available/count:available;
 for(var k=0;k<count;k++){
 var isPhoto=k<remaining; var idx=isPhoto?k:k-remaining;
 var span=cfg.columns>1?Math.min(cfg.columns-1, (isPhoto&&idx==0&&cfg.index%3==1)?3:2):1;
 var bw=span*cw+(span-1)*g;
 var bx=m+(((k+j+cfg.index)%2)?w-bw:0);
 var bh=Math.min(slot*.72,isPhoto?available*cfg.style.photoFraction:25);
 var by=y+k*slot+slot*.08;
 var obj;
 if(isPhoto){
  var phPath=pics[pi++]; obj=photo(p,by,bx,bh,bw,phPath);
  obj.textWrapPreferences.textWrapMode=TextWrapModes.BOUNDING_BOX_TEXT_WRAP;
  obj.textWrapPreferences.textWrapOffset=[mm(2),mm(2),mm(2),mm(2)];
  var phAu=photoAuthor(phPath);
  if(phAu){
   var capY=by+bh+0.6, capH=4.4; if(capY+capH>H-m) capY=Math.max(m, H-m-capH);
   photoCaption(p,capY,bx,bw,phAu,accent);
  }
  continue;
 }
 else {obj=frame(p,by,bx,bh,bw,qs[idx],cfg.style.bodySize+3,accent,1);obj.parentStory.paragraphs.everyItem().appliedParagraphStyle=quoteStyle;obj.textFramePreferences.ignoreWrap=true;}
 obj.textWrapPreferences.textWrapMode=TextWrapModes.BOUNDING_BOX_TEXT_WRAP;
 obj.textWrapPreferences.textWrapOffset=[mm(2),mm(2),mm(2),mm(2)];
 }

 }
 d.recompose();
 var base=cfg.folder+'/variant_'+(cfg.index+1);var result=report(d);
 d.viewPreferences.horizontalMeasurementUnits=oldH;d.viewPreferences.verticalMeasurementUnits=oldV;
 trace("save INDD");d.save(File(base+'.indd'));trace("export IDML");d.exportFile(ExportFormat.INDESIGN_MARKUP,File(base+'.idml'));trace("export PDF");d.exportFile(ExportFormat.PDF_TYPE,File(base+'.pdf'),false);trace("export previews");exportPreviews(d);return result;
 }finally{trace("close document");d.close(SaveOptions.NO);trace("document closed");}
}
trace("start engine");
return main();
