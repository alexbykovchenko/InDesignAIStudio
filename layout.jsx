function mm(x){return x*72/25.4;}
function box(p,y,x,h,w){var b=p.bounds;return [b[0]+mm(y),b[1]+mm(x),b[0]+mm(y+h),b[1]+mm(x+w)];}
function tf(p,y,x,h,w,txt,style){var t=p.textFrames.add();t.geometricBounds=box(p,y,x,h,w);t.contents=txt;t.textFramePreferences.ignoreWrap=true;t.parentStory.paragraphs.everyItem().appliedParagraphStyle=style;return t;}
function rect(p,y,x,h,w,fill){var r=p.rectangles.add();r.geometricBounds=box(p,y,x,h,w);r.strokeWeight=0;r.fillColor=fill;return r;}
// Автор фото (поле «Автор фото» в панели «Фотографии проекта»): подпись под фото в газете.
function authorOf(path){var m=cfg.photoAuthors||{};var a=m[path];return a?String(a):'';}
function captionH(text,widthMM,size){var chars=String(text||'').replace(/\s+/g,' ').length;var cpl=Math.max(10,Math.floor(widthMM/Math.max(1.2,size*0.5*25.4/72)));var lines=Math.max(1,Math.ceil(chars/cpl));return Math.max(4.2,lines*size*1.2*25.4/72+1.6);}
function addCaption(p,y,x,h,w,txt,style){
 var c=tf(p,y,x,h,w,txt,style);
 try{c.textFramePreferences.ignoreWrap=false;}catch(e){}
 try{c.parentStory.paragraphs.everyItem().hyphenation=false;}catch(e){}
 try{c.textWrapPreferences.textWrapMode=TextWrapModes.BOUNDING_BOX_TEXT_WRAP;c.textWrapPreferences.textWrapOffset=[mm(1.5),mm(1.5),mm(1.5),mm(1.5)];}catch(e){}
 return c;
}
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
// Геометрия фото и цитат для 6 композиционных вариантов движка.
function photoSpot(v,k,pg,c,cw,g,m,w){
 var span, right;
 if(v==0){span=Math.min(c,3); right=((k+pg)%2==1);}
 else if(v==1){span=Math.min(c,4); right=true;}
 else if(v==2){span=Math.min(c,2); right=((k+pg)%2==0);}
 else if(v==3){span=(k==0?c:Math.min(c,2)); right=(k==0?false:((k+pg)%2==1));}
 else if(v==4){span=Math.min(c,3); right=((k+pg)%3==0);}
 else {span=Math.min(c,2); right=true;}
 var bw=span*cw+(span-1)*g;
 return {span:span,bw:bw,x:(right?m+w-bw:m)};
}
function quoteSpot(v,k,pg,c,cw,g,m,w){
 var span=Math.min(c,2), right;
 if(v==0) right=((k+pg)%2==0);
 else if(v==1) right=false;
 else if(v==2) right=((k+pg)%2==1);
 else if(v==3) right=((k+pg)%2==0);
 else if(v==4) right=((k+pg)%2==1);
 else right=false;
 var bw=span*cw+(span-1)*g;
 return {span:span,bw:bw,x:(right?m+w-bw:m)};
}
function main(){
 trace("create/open document");
 // partial: пересборка страниц одной статьи в копии готового INDD (cfg.workFile); остальные страницы не трогаются.
 var partial=(cfg.mode=='partial'), onlyA=partial?cfg.onlyArticle:null;
 var d=partial?app.open(File(cfg.workFile),false):app.documents.add(false), warnings=[], articles=cfg.articles||[], nA=articles.length, m=cfg.margin, g=cfg.gutter, W=cfg.width, H=cfg.height, w=W-2*m, c=cfg.columns, cw=(w-(c-1)*g)/c, v=cfg.index%6, tpl=cfg.pattern||null;
 try{
  if(!nA) throw Error('Нет статей для вёрстки');
  var pagesPlan=[], a, j, k, p, total=0;
  for(a=0;a<nA;a++){
   var parts=articles[a].parts&&articles[a].parts.length?articles[a].parts:[articles[a].rows||[]];
   for(j=0;j<parts.length;j++){pagesPlan.push({article:a,part:j,partsCount:parts.length}); total++;}
  }
  if(!total) throw Error('Нет страниц для вёрстки');
  if(partial){
   if(onlyA===null||onlyA<0||onlyA>=nA) throw Error('Не выбрана статья для пересборки');
   if(d.pages.length!==total) throw Error('Файл выпуска не соответствует текущему проекту: страниц в файле '+d.pages.length+', ожидалось '+total+'. Пересоберите вариант целиком.');
   if(d.documentPreferences.facingPages!==(cfg.kind=='Разворот')) throw Error('Тип варианта в файле не совпадает с сохранёнными параметрами. Пересоберите вариант целиком.');
  }
  // Фото по статьям: если передана привязка articlePhotos (списки фото для каждой статьи),
  // используем её; иначе (прямой вызов движка) распределяем все cfg.photos поровну между статьями.
  var articlePhotos=[], allPhotos=cfg.photos||[], pp=0;
  for(a=0;a<nA;a++) articlePhotos.push([]);
  if(cfg.articlePhotos&&cfg.articlePhotos.length===nA){
   for(a=0;a<nA;a++){var aps=cfg.articlePhotos[a]||[]; for(var z=0;z<aps.length;z++) articlePhotos[a].push(aps[z]);}
  } else {
   var baseA=Math.floor(allPhotos.length/nA), extraA=allPhotos.length%nA;
   for(a=0;a<nA;a++){var cntA=baseA+(a<extraA?1:0); for(var z2=0;z2<cntA;z2++) articlePhotos[a].push(allPhotos[pp++]);}
  }
  var photoPos=[], photoAlloc=[], quoteAlloc=[];
  for(a=0;a<nA;a++){
   photoPos.push(0); photoAlloc.push([]); quoteAlloc.push([]);
   var partsN=articles[a].parts.length, countA=articlePhotos[a].length, basePartPhotos=Math.floor(countA/partsN), extraPartPhotos=countA%partsN;
   for(j=0;j<partsN;j++) photoAlloc[a].push(basePartPhotos+(j<extraPartPhotos?1:0));
   var qs=articles[a].quotes||[], qp=0;
   for(j=0;j<partsN;j++){var take=Math.ceil((qs.length-qp)/(partsN-j)); quoteAlloc[a].push(qs.slice(qp,qp+take)); qp+=take;}
  }
  trace("configure document");
  d.viewPreferences.horizontalMeasurementUnits=MeasurementUnits.POINTS; d.viewPreferences.verticalMeasurementUnits=MeasurementUnits.POINTS;
  if(!partial){
   var facing=(cfg.kind=='Разворот');
   d.documentPreferences.facingPages=facing; d.documentPreferences.pageWidth=mm(W); d.documentPreferences.pageHeight=mm(H); d.documentPreferences.pagesPerDocument=total;
   if(facing&&total>1){
    trace("arrange spreads");
    d.spreads.everyItem().allowPageShuffle=false;
    for(k=1;k<total;k+=2) d.pages[k].move(LocationOptions.AFTER,d.pages[k-1]);
   }
  }
  // Страницы для вёрстки: в обычном режиме — все, в partial — только страницы выбранной статьи (pg остаётся общим номером страницы выпуска).
  var jobs=[], jq;
  if(partial){
   for(jq=0;jq<total;jq++){
    if(pagesPlan[jq].article===onlyA){
     jobs.push({pg:jq,plan:pagesPlan[jq]});
     var cp=d.pages[jq];
     for(var ci=cp.pageItems.length-1;ci>=0;ci--){ try{cp.pageItems[ci].remove();}catch(e){} }
    }
   }
   if(!jobs.length) throw Error('В файле выпуска не найдено страниц выбранной статьи');
  } else {
   for(jq=0;jq<total;jq++) jobs.push({pg:jq,plan:pagesPlan[jq]});
  }
  var black=d.swatches.itemByName('Black'), none=d.swatches.itemByName('None'), styles=[];
  var styleIdx=[];
  if(partial) styleIdx.push(onlyA); else for(a=0;a<nA;a++) styleIdx.push(a);
  var styleNames=['Studio Kicker','Studio Title','Studio Deck','Studio Lead','Studio Body','Studio Subhead','Studio Quote','Studio Footer'];
  for(var si=0;si<styleIdx.length;si++){
   a=styleIdx[si];
   var st=articles[a].style, suffix=' '+(a+1);
   var accent;
   if(partial){
    // В готовом документе обновляем акцент и пересоздаём стили абзацев только этой статьи (её страницы уже очищены).
    accent=d.colors.itemByName('Studio Accent'+suffix);
    if(accent.isValid){ accent.colorValue=st.accent; } else { accent=d.colors.add({name:'Studio Accent'+suffix,model:ColorModel.PROCESS,space:ColorSpace.CMYK,colorValue:st.accent}); }
    for(var sn=0;sn<styleNames.length;sn++){ var oldPs=d.paragraphStyles.itemByName(styleNames[sn]+suffix); if(oldPs.isValid){ try{oldPs.remove(d.paragraphStyles[0]);}catch(e){} } }
   } else {
    accent=d.colors.add({name:'Studio Accent'+suffix,model:ColorModel.PROCESS,space:ColorSpace.CMYK,colorValue:st.accent});
   }
   var kicker=d.paragraphStyles.add({name:'Studio Kicker'+suffix,pointSize:8.5,leading:11,tracking:140,fillColor:accent,spaceAfter:0,hyphenation:false});
   var titleSize=st.titleSize, bodySize=st.bodySize;
   // Заголовки — без переносов слов (hyphenation:false), только перенос по словам/строкам.
   var title=d.paragraphStyles.add({name:'Studio Title'+suffix,pointSize:titleSize,leading:titleSize*1.02,tracking:-15,fillColor:accent,spaceAfter:0,hyphenation:false});
   // Отдельный стиль лида/подзаголовка под заголовком (Studio Deck; в шаблоне проекта лид оформляется стилем лида шаблона).
   var deckSize=Math.max(12,bodySize+1.5);
   var deck=d.paragraphStyles.add({name:'Studio Deck'+suffix,pointSize:deckSize,leading:deckSize*1.28,spaceAfter:0,fillColor:black,hyphenation:false});
   // Отдельный стиль подписи к фото (автор фото); заголовки и подписи — без переносов слов.
   var caption=d.paragraphStyles.add({name:'Studio Caption'+suffix,pointSize:7.5,leading:9,hyphenation:false,spaceAfter:0,fillColor:black});
   try{caption.justification=Justification.LEFT_ALIGN;}catch(e){}
   var leadSize=Math.max(13,Math.min(17,bodySize+4));
   var lead=d.paragraphStyles.add({name:'Studio Lead'+suffix,pointSize:leadSize,leading:leadSize*1.28,spaceAfter:5,fillColor:black});
   try{lead.dropCapCharacters=2; lead.dropCapLines=3;}catch(e){}
   var body=d.paragraphStyles.add({name:'Studio Body'+suffix,pointSize:bodySize,leading:bodySize*1.32,spaceAfter:3.5,hyphenation:true});
   var sub=d.paragraphStyles.add({name:'Studio Subhead'+suffix,pointSize:bodySize+3,leading:(bodySize+3)*1.18,spaceBefore:7,spaceAfter:4,fillColor:accent,tracking:5});
   var quoteSize=Math.max(15,Math.min(20,bodySize+5));
   var quote=d.paragraphStyles.add({name:'Studio Quote'+suffix,pointSize:quoteSize,leading:quoteSize*1.22,fillColor:accent});
   var footer=d.paragraphStyles.add({name:'Studio Footer'+suffix,pointSize:7.5,leading:9,tracking:25,fillColor:black,justification:Justification.RIGHT_ALIGN});
   styles[a]={accent:accent,kicker:kicker,body:body,sub:sub,title:title,deck:deck,lead:lead,quote:quote,footer:footer,caption:caption};
  }
  var pi=0, totalQi=0;
  for(var jq2=0; jq2<jobs.length; jq2++){
   var pg=jobs[jq2].pg, plan=jobs[jq2].plan; a=plan.article; j=plan.part; var art=articles[a], st=art.style, sty=styles[a], rows=art.parts[j]||[];
   p=d.pages[pg]; var y=m, prev=null, first=null, centered=((v==2||v==5)||(tpl&&tpl.centered));
   p.marginPreferences.properties={top:mm(m),bottom:mm(m),left:mm(m),right:mm(m),columnCount:c,columnGutter:mm(g)};
   trace("layout article "+(a+1)+" part "+(j+1)+" on page "+(pg+1));
   if(j==0){
    // Верхний блок полосы: рубрика «СТАТЬЯ N», крупный заголовок и акцентная линейка.
    // Рубрика/название материала из задания (план ИИ), иначе — стандартная рубрика «СТАТЬЯ N»
    var kickerTxt=(art.kicker&&String(art.kicker).replace(/^\s+|\s+$/g,'').length)?String(art.kicker):('СТАТЬЯ '+(a+1));
    var ktf=tf(p,y,m,5,w,kickerTxt,sty.kicker); if(centered) ktf.parentStory.paragraphs.everyItem().justification=Justification.CENTER_ALIGN;
    y+=5+2.5;
    var titleH=Math.max(28,st.titleSize*1.02);
    var ttf=tf(p,y,m,titleH,w,art.title,sty.title); if(centered) ttf.parentStory.paragraphs.everyItem().justification=Justification.CENTER_ALIGN;
    try{ttf.parentStory.paragraphs.everyItem().hyphenation=false;}catch(e){}
    y+=titleH+3;
    var ruleW=Math.min(28,w*.3), ruleX=centered?m+(w-ruleW)/2:m;
    rect(p,y,ruleX,1.1,ruleW,sty.accent); y+=1.1+Math.max(3,g*.9);
    if(art.subtitle){
     // Лид из вкладки «Лид» (или строка **…**): отдельный стиль, высота рамки — по числу строк (в т.ч. с переносами)
     var leadRaw=String(art.subtitle).replace(/\r?\n/g,'\r');
     var leadChars=String(art.subtitle).replace(/\r?\n/g,' ').length;
     var leadCPL=Math.max(20,Math.floor(w/Math.max(1.5,deckSize*0.1765)));
     var leadLines=Math.max(String(art.subtitle).split(/\r?\n/).length, Math.ceil(leadChars/leadCPL));
     var leadH=Math.max(9, leadLines*deckSize*1.28*25.4/72+2.5);
     tf(p,y,m,leadH,w,leadRaw,sty.deck); y+=leadH+g;
    }
   } else {
    tf(p,y,m,7,w,art.title,sty.kicker); y+=7+g;
   }
   var avail=H-m-y;
   if(avail<30) throw Error('Недостаточная высота полосы (статья '+(a+1)+', страница '+(pg+1)+')');
   var pcHere=photoAlloc[a][j]||0, qHere=quoteAlloc[a][j]||[], qcHere=qHere.length;
   // Если добавлен образец макета — фото и цитаты размещаются по его рамкам (нормализованным).
   var tplPhotos=null, tplQuotes=null;
   if(tpl){
    var pGroups=tpl.photo_pages||[], qGroups=tpl.quote_pages||[];
    if(!pGroups.length&&tpl.photo_boxes&&tpl.photo_boxes.length) pGroups=[tpl.photo_boxes];
    if(!qGroups.length&&tpl.quote_boxes&&tpl.quote_boxes.length) qGroups=[tpl.quote_boxes];
    if(pGroups.length) tplPhotos=pGroups[(pg+a)%pGroups.length];
    if(qGroups.length) tplQuotes=qGroups[(pg+a)%qGroups.length];
    // Если рамок в шаблоне меньше, чем фото/выносок на странице, первые размещаются по рамкам шаблона,
    // а остальные — встроенными средствами движка (фото не пропадают).
    if(!tplPhotos||!tplPhotos.length) tplPhotos=null;
    if(!tplQuotes||!tplQuotes.length) tplQuotes=null;
   }
   // Главная фотография полосы: первая фотография статьи, помеченная в проекте как главная (cfg.mainPhotos).
   // Без образца она занимает всю ширину полосы под заголовком, остальные блоки и текст идут ниже неё;
   // в образце макета главная фотография ставится в самую крупную рамку первой страницы.
   var mainList=cfg.mainPhotos||[];
   var heroPath=null;
   if(j==0 && pcHere>0 && articlePhotos[a].length && mainList.length){
    var candMain=articlePhotos[a][0];
    for(var mh=0;mh<mainList.length;mh++) if(mainList[mh]===candMain){ heroPath=candMain; break; }
   }
   if(heroPath && tplPhotos && tplPhotos.length){
    tplPhotos=tplPhotos.slice(0);
    tplPhotos.sort(function(A,B){ return (B.w*B.h)-(A.w*A.h); });
   }
   var areaY=y, areaAvail=avail, heroObj=null;
   if(heroPath && !(tplPhotos && tplPhotos.length)){
    var heroH=Math.min(avail*0.52,Math.max(mm(38),avail*st.photoFraction*1.45));
    heroH=Math.max(mm(30),Math.min(heroH,avail-mm(45)));
    heroObj=p.rectangles.add(); heroObj.geometricBounds=box(p,y,m,heroH,w); heroObj.strokeWeight=0; heroObj.fillColor=none;
    var heroPh=articlePhotos[a][photoPos[a]++];
    trace("place main photo "+(pi+1)); heroObj.place(File(heroPh)); heroObj.fit(FitOptions.FILL_PROPORTIONALLY); heroObj.fit(FitOptions.CENTER_CONTENT); pi++;
    areaY=y+heroH+Math.max(3,g); areaAvail=Math.max(mm(30),H-m-areaY);
    // Подпись к главному фото (автор из поля «Автор фото»)
    var heroAuthor=authorOf(heroPh);
    if(heroAuthor){
     var heroCapH=captionH(heroAuthor,w,7.5), heroCapY=y+heroH+1.0;
     if(heroCapY+heroCapH>H-m) heroCapY=Math.max(y+m, H-m-heroCapH);
     addCaption(p,heroCapY,m,heroCapH,w,heroAuthor,sty.caption);
     areaY=Math.max(areaY, Math.min(H-m-mm(45), heroCapY+heroCapH+Math.max(2,g*0.6)));
     areaAvail=Math.max(mm(30),H-m-areaY);
    }
   }
   var restPhotos=pcHere-(heroObj?1:0);
   var count=restPhotos+qcHere, slot=count?areaAvail/count:areaAvail;
   // Тонкие акцентные линейки между колонками (ниже главной фотографии, если она есть).
   if(c>1){
    for(k=1;k<c;k++){
     var lx=m+k*(cw+g)-g/2-0.07; rect(p,areaY,lx,areaAvail,0.14,sty.accent);
    }
   }
   var objects=[];
   for(k=0;k<count;k++){
    var isPhoto=k<restPhotos, obj, spot, bh, by, bx, bw, qh, phPath=null;
    if(isPhoto){
     var photoK=heroObj?k+1:k;
     if(tplPhotos&&tplPhotos[photoK]){
      var tb=tplPhotos[photoK];
      bw=Math.max(mm(15),Math.min(W,tb.w*W)); bx=Math.max(0,Math.min(W-bw,tb.x*W));
      bh=Math.max(mm(12),Math.min(areaAvail*0.85,tb.h*H));
      by=Math.max(areaY,Math.min(H-m-bh,tb.y*H));
     } else {
      spot=photoSpot(v,photoK,pg,c,cw,g,m,w);
      bh=Math.min(slot*.68,areaAvail*st.photoFraction); by=areaY+k*slot+slot*.08; bx=spot.x; bw=spot.bw;
     }
     phPath=articlePhotos[a][photoPos[a]++];
     obj=p.rectangles.add(); obj.geometricBounds=box(p,by,bx,bh,bw); obj.strokeWeight=0; obj.fillColor=none;
     trace("place photo "+pi); obj.place(File(phPath)); obj.fit(FitOptions.FILL_PROPORTIONALLY); obj.fit(FitOptions.CENTER_CONTENT); pi++;
     // Подпись под фото (автор из поля «Автор фото»)
     var phAuthor=authorOf(phPath);
     if(phAuthor){
      var capH=captionH(phAuthor,bw,7.5), capY=by+bh+1.0;
      if(capY+capH>H-m) capY=Math.max(m, H-m-capH);
      addCaption(p,capY,bx,capH,bw,phAuthor,sty.caption);
     }
    } else {
     var qk=k-restPhotos;
     if(tplQuotes&&tplQuotes[qk]){
      var qb=tplQuotes[qk];
      bw=Math.max(mm(15),Math.min(W,qb.w*W)); bx=Math.max(0,Math.min(W-bw,qb.x*W));
      qh=Math.max(mm(8),Math.min(areaAvail*0.6,qb.h*H));
      by=Math.max(areaY,Math.min(H-m-qh,qb.y*H));
      obj=tf(p,by,bx,qh,bw,qHere[qk],sty.quote);
     } else {
      spot=quoteSpot(v,qk,pg,c,cw,g,m,w);
      qh=Math.min(slot*.62,Math.max(26,slot*.5));
      obj=tf(p,areaY+k*slot+slot*.12,spot.x,qh,spot.bw,qHere[qk],sty.quote);
     }
     totalQi++;
    }
    obj.textWrapPreferences.textWrapMode=TextWrapModes.BOUNDING_BOX_TEXT_WRAP; obj.textWrapPreferences.textWrapOffset=[mm(2),mm(2),mm(2),mm(2)]; objects.push(obj);
   }
   var chars=0; for(k=0;k<rows.length;k++) chars+=rows[k].text.length;
   var estimated=Math.max(35,Math.min(areaAvail,chars/c/Math.max(8,cw*2.83/(st.bodySize*.53))*st.bodySize*1.32/2.83*1.35+18+(j==0?10:0)));
   var height=count?areaAvail:estimated;
   for(k=0;k<c;k++){
    var t=p.textFrames.add(); t.geometricBounds=box(p,areaY,m+k*(cw+g),height,cw); t.textFramePreferences.ignoreWrap=false;
    if(prev)prev.nextTextFrame=t; else first=t; prev=t;
   }
   var texts=[]; for(k=0;k<rows.length;k++) texts.push(rows[k].text);
   first.parentStory.contents=texts.join('\r');
   var story=first.parentStory; story.paragraphs.everyItem().appliedParagraphStyle=sty.body;
   if(j==0 && rows.length && rows[0].kind=='body' && rows[0].text.length>=60){
    story.paragraphs[0].appliedParagraphStyle=sty.lead;
   }
   for(k=0;k<rows.length;k++) if(rows[k].kind=='sub') story.paragraphs[k].appliedParagraphStyle=sty.sub;
   d.recompose();
   if(!count){while(story.overflows && height<areaAvail){height=Math.min(areaAvail,height+10); for(k=0;k<c;k++) story.textContainers[k].geometricBounds=box(p,areaY,m+k*(cw+g),height,cw); d.recompose();}}
   if(!chars) warnings.push('Статья '+(a+1)+': пустой основной текст на странице '+(pg+1));
   if(chars<2500&&!pcHere) warnings.push('Статья '+(a+1)+', полоса '+(pg+1)+': короткий материал без фото; свободное место ожидаемо.');
   if(m>=10) tf(p,H-m+3.2,m,5,w,'стр. '+(pg+1)+'  ·  '+art.title,sty.footer);
  }
  d.recompose();
  if(partial){
   // Проверяем переполнение только у историй пересобранных страниц; остальные страницы могли правиться вручную.
   var targetStories=[], q;
   for(q=0;q<jobs.length;q++){
    var tp=d.pages[jobs[q].pg];
    for(var tfz=0;tfz<tp.textFrames.length;tfz++){
     var tst=tp.textFrames[tfz].parentStory, known=false;
     for(var ts=0;ts<targetStories.length;ts++) if(targetStories[ts].id===tst.id){ known=true; break; }
     if(!known) targetStories.push(tst);
    }
   }
   for(q=0;q<targetStories.length;q++) if(targetStories[q].overflows) warnings.push('Переполнение текста статьи '+(onlyA+1));
   trace("save partial INDD"); d.save();
   var pbase=cfg.folder+'/variant_'+(cfg.index+1);
   trace("export partial IDML"); d.exportFile(ExportFormat.INDESIGN_MARKUP,File(pbase+'.idml'));
   trace("export partial PDF"); d.exportFile(ExportFormat.PDF_TYPE,File(pbase+'.pdf'),false);
   trace("export partial previews"); exportPreviews(d);
   return 'Пересобрана статья '+(onlyA+1)+' (страниц: '+jobs.length+' из '+d.pages.length+'); фото: '+pi+'; цитат: '+totalQi+'\n'+(warnings.length?warnings.join('\n'):'Базовая проверка: замечаний нет');
  }
  for(var i=0;i<d.stories.length;i++) if(d.stories[i].overflows) warnings.push('Переполнение story '+i);
  for(i=0;i<d.links.length;i++) if(d.links[i].status!=LinkStatus.NORMAL) warnings.push('Ссылка: '+d.links[i].name);
  for(i=0;i<d.fonts.length;i++) if(d.fonts[i].status!=FontStatus.INSTALLED) warnings.push('Шрифт: '+d.fonts[i].name);
  for(i=0;i<d.allGraphics.length;i++){try{var dpi=d.allGraphics[i].effectivePpi; if(dpi&&Math.min(dpi[0],dpi[1])<200) warnings.push('Низкое разрешение: '+dpi.join(' x '));}catch(e){}}
  var base=cfg.folder+'/variant_'+(cfg.index+1); trace("save INDD"); d.save(File(base+'.indd')); trace("export IDML"); d.exportFile(ExportFormat.INDESIGN_MARKUP,File(base+'.idml')); trace("export PDF"); d.exportFile(ExportFormat.PDF_TYPE,File(base+'.pdf'),false);
  trace("export previews"); exportPreviews(d);
  return 'Страниц: '+d.pages.length+'; разворотов: '+d.spreads.length+'; фото: '+pi+'; цитат: '+totalQi+'; статей: '+nA+'\n'+(warnings.length?warnings.join('\n'):'Базовая проверка: замечаний нет');
 } finally { trace("close document"); if(d.isValid) d.close(SaveOptions.NO); trace("document closed"); }
}
trace("start engine");
return main();
