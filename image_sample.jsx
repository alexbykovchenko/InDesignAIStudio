// Движок «макет по образцу-картинке» (0.44.0; 0.47.0 — цвета образца и постатейная раскладка по блокам):
// режим ИИ Арт-директора, когда в проекте выбран единственный образец в виде картинки. Повторяет структуру образца:
//   - вырезанные из образца фотографии/картинки ставятся в те же места (нормализованные рамки);
//   - главный заголовок — в область заголовка образца (с подгонкой кегля под рамку; двухцветный — как в образце);
//   - подзаголовок-плашка — в область deck (с цветным фоном плашки и цветом текста, как в образце);
//   - рубрики над каждым блоком — в области рубрик, постатейные блоки (рубрика + подзаголовок + абзацы) —
//     в текстовые области под своей рубрикой (кегль подгоняется для каждого блока отдельно);
//   - цвета: главный заголовок, рубрики, подзаголовки блоков (на образце — синие), плашка — из разметки/замеров образца.
function mm(x){return x*72/25.4;}
function trace(s){ try{ if(cfg.tracePath){ var f=File(cfg.tracePath); f.open('a'); f.writeln(String(s)); f.close(); } }catch(e){} }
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
function normBox(pg,b){
 var gb=pg.bounds, x0=gb[1], y0=gb[0], W=gb[3]-gb[1], H=gb[2]-gb[0];
 var bx=Math.max(0,Math.min(1,Number(b.x)||0)), by=Math.max(0,Math.min(1,Number(b.y)||0));
 var bw=Math.max(0.01,Math.min(1-bx,Number(b.w)||0.1)), bh=Math.max(0.01,Math.min(1-by,Number(b.h)||0.1));
 return [y0+by*H, x0+bx*W, y0+(by+bh)*H, x0+(bx+bw)*W];
}
function setParaSize(tf,size,leadingK){
 var ps=tf.parentStory.paragraphs;
 try{ ps.everyItem().pointSize=size; ps.everyItem().leading=size*(leadingK||1.06); }catch(e){}
}
function fitTitle(tf,startSize,minSize){
 var size=startSize, guard=0;
 setParaSize(tf,size,1.05);
 while(tf.overflows && size>minSize && guard<60){ size=Math.max(minSize,size-1); setParaSize(tf,size,1.05); guard++; }
 while(tf.overflows && size>5.5 && guard<100){ size=Math.max(5.5,size-0.5); setParaSize(tf,size,1.02); guard++; }
 return size;
}
function main(){
 var folder=cfg.folder||'', index=cfg.index||0;
 trace('image sample layout: start');
 var d=app.documents.add(false), warnings=[];
 try{
  var W=Number(cfg.width)||280, H=Number(cfg.height)||420;
  var titleBoxes=cfg.titleBoxes||[], textBoxes=cfg.textBoxes||[], photoBoxes=cfg.photoBoxes||[];
  var articles=cfg.articles||[], nA=articles.length;
  if(!nA) throw Error('Нет статей для вёрстки');
  d.viewPreferences.horizontalMeasurementUnits=MeasurementUnits.POINTS; d.viewPreferences.verticalMeasurementUnits=MeasurementUnits.POINTS;
  d.documentPreferences.facingPages=false; d.documentPreferences.pageWidth=mm(W); d.documentPreferences.pageHeight=mm(H); d.documentPreferences.pagesPerDocument=1;
  var p=d.pages[0];
  try{ p.marginPreferences.properties={top:0,bottom:0,left:0,right:0}; }catch(e){}
  var black=d.swatches.itemByName('Black'), none=d.swatches.itemByName('None');
  function arr4(v){ try{ return (v && v.length===4)?v:null; }catch(e){ return null; } }
  var tc=arr4(cfg.titleColor)||[0,0,0,100];
  var accent=d.colors.add({name:'Studio Sample Accent',model:ColorModel.PROCESS,space:ColorSpace.CMYK,colorValue:tc});
  function mkColor(name,cmyk){ try{ return d.colors.add({name:name,model:ColorModel.PROCESS,space:ColorSpace.CMYK,colorValue:cmyk}); }catch(e){ return accent; } }
  // Цвета образца: заголовок (и его первая часть при двухцветном), рубрики блоков (и второй цвет рубрик),
  // подзаголовки блоков (синие на образце), плашка под главным заголовком (фон и цвет текста)
  var firstCol=arr4(cfg.titleFirstColor)?mkColor('Studio Sample Title First',cfg.titleFirstColor):null;
  var headCol=arr4(cfg.headingColor)?mkColor('Studio Sample Heading',cfg.headingColor):accent;
  var headCol2=arr4(cfg.headingColor2)?mkColor('Studio Sample Heading2',cfg.headingColor2):null;
  var subCol=arr4(cfg.subheadColor)?mkColor('Studio Sample Subhead',cfg.subheadColor):accent;
  var deckBgCol=arr4(cfg.deckBg)?mkColor('Studio Sample Deck BG',cfg.deckBg):null;
  var deckTxtCol=arr4(cfg.deckColor)?mkColor('Studio Sample Deck Text',cfg.deckColor):(deckBgCol?mkColor('Studio Sample Deck White',[0,0,0,0]):accent);
  var st=cfg.style||{};
  var titleSize=Math.max(12,Number(st.titleSize)||36), bodySize=Math.max(6,Number(st.bodySize)||11), subSize=bodySize+2;
  var titleStyle=d.paragraphStyles.add({name:'Studio ImageSample Title',pointSize:titleSize,leading:titleSize*1.05,tracking:-10,fillColor:accent,spaceAfter:0,hyphenation:false});
  try{ titleStyle.justification=Justification.LEFT_ALIGN; }catch(e){}
  try{ titleStyle.fontStyle='Bold'; }catch(e){}
  var bodyStyle=d.paragraphStyles.add({name:'Studio ImageSample Body',pointSize:bodySize,leading:bodySize*1.28,spaceAfter:3,fillColor:black,hyphenation:true});
  var subStyle=d.paragraphStyles.add({name:'Studio ImageSample Subhead',pointSize:subSize,leading:subSize*1.15,spaceBefore:2,spaceAfter:3,fillColor:subCol,hyphenation:false});
  try{ subStyle.fontStyle='Bold'; }catch(e){}
  var deckStyle=d.paragraphStyles.add({name:'Studio ImageSample Deck',pointSize:Math.max(9,bodySize+2),leading:(bodySize+2)*1.2,fillColor:deckTxtCol,spaceAfter:0,hyphenation:false});
  try{ deckStyle.fontStyle='Bold'; }catch(e){}
  var headingStyle=d.paragraphStyles.add({name:'Studio ImageSample Heading',pointSize:Math.max(9,bodySize+4),leading:(bodySize+4)*1.12,fillColor:headCol,spaceAfter:0,hyphenation:false});
  try{ headingStyle.fontStyle='Bold'; }catch(e){}
  var pi=0, photoLines=[], titleLines=[], textLines=[];
  // 1) Фото/картинки, вырезанные из образца, — в те же места страницы
  var pboxes=photoBoxes.slice(0);
  pboxes.sort(function(A,B){ return (A.y-B.y)||(A.x-B.x); });
  for(var i=0;i<pboxes.length;i++){
   var pb=pboxes[i]; if(!pb.file) continue;
   trace('image sample: place cropped photo '+(i+1));
   var fr=p.rectangles.add(); fr.geometricBounds=normBox(p,pb); fr.strokeWeight=0; fr.fillColor=none;
   try{ fr.place(File(pb.file)); fr.fit(FitOptions.FILL_PROPORTIONALLY); fr.fit(FitOptions.CENTER_CONTENT); }catch(e){ warnings.push('Не удалось разместить изображение из образца '+(i+1)+': '+e); }
   pi++;
   photoLines.push('Фото из образца: '+(i+1)+' ← '+pb.file+' (x='+Math.round(pb.x*100)+'%, y='+Math.round(pb.y*100)+'%, w='+Math.round(pb.w*100)+'%, h='+Math.round(pb.h*100)+'%)'+(pb.cleaned?' — текст образца удалён':''));
  }
  // 2) Заголовок, подзаголовок и рубрики над каждым блоком — в областях образца
  var tbsAll=titleBoxes.slice(0);
  function tArea(b){ return (Number(b.w)||0)*(Number(b.h)||0); }
  var hasRoles=false; for(var ri0=0;ri0<tbsAll.length;ri0++){ if(tbsAll[ri0]&&tbsAll[ri0].role){ hasRoles=true; break; } }
  if(!hasRoles && tbsAll.length){
   // старый формат без ролей: самый крупный по площади заголовок — главный, остальные — рубрики блоков
   var mi=0; for(var ri1=1;ri1<tbsAll.length;ri1++){ if(tArea(tbsAll[ri1])>tArea(tbsAll[mi])) mi=ri1; }
   for(var ri2=0;ri2<tbsAll.length;ri2++) tbsAll[ri2].role=(ri2===mi?'headline':'heading');
  }
  var tbs=tbsAll.slice(0);
  var headlineBoxes=[], deckBoxes=[], headingBoxes=[], subheadBoxes=[];
  for(var ri3=0; ri3<tbs.length; ri3++){ var rb=tbs[ri3], rl=String(rb.role||''); if(rl=='headline') headlineBoxes.push(rb); else if(rl=='deck') deckBoxes.push(rb); else if(rl=='subhead') subheadBoxes.push(rb); else headingBoxes.push(rb); }
  headlineBoxes.sort(function(A,B){ return (A.y-B.y)||(A.x-B.x); });
  deckBoxes.sort(function(A,B){ return (A.y-B.y)||(A.x-B.x); });
  // headingBoxes уже в порядке чтения (страницы/ряды сверху вниз, слева направо) — из разметки образца
  // рубрики блоков из статей («Урожай года» и т. п.) — каждая короткая строка-рубрика становится заголовком над блоком
  var articleHeadings=[];
  for(var ah0=0; ah0<nA; ah0++){
   var hrows=(articles[ah0].rows||[]);
   for(var ah1=0; ah1<hrows.length; ah1++){
    if(hrows[ah1].kind=='heading'){ var aht=String(hrows[ah1].text||'').replace(/^\s+|\s+$/g,''); if(aht) articleHeadings.push(aht); }
   }
  }
  // Постатейная раскладка по блокам образца (cfg.blocks): каждая рубрика образца получает свой блок статьи
  // (текст блока выводится в текстовые области под этой рубрикой); иначе — старый общий поток текста.
  var blockMode=!!(cfg.blocks && cfg.blocks.length && cfg.introBlock);
  var blockByBox={};
  if(blockMode){ for(var bb0=0; bb0<cfg.blocks.length; bb0++){ blockByBox[Number(cfg.blocks[bb0].box)]=cfg.blocks[bb0]; } }
  var briefHeadings=cfg.briefHeadings||[], artHi=0, briefHi=0, headingCounter=0, deckCounter=0, headingLines=[];
  // главный заголовок — название статьи (для нескольких статей — по одному в каждую область заголовка)
  for(var hb=0; hb<headlineBoxes.length; hb++){
   var htxt=(hb<nA)?String(articles[hb].title||''):String(headlineBoxes[hb].text||'');
   var frH=p.textFrames.add(); frH.geometricBounds=normBox(p,headlineBoxes[hb]); frH.textFramePreferences.ignoreWrap=true;
   try{ frH.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
   frH.contents=(htxt?htxt:' '); frH.parentStory.paragraphs.everyItem().appliedParagraphStyle=titleStyle;
   var hmm=headlineBoxes[hb].h*H; var hs=Math.max(8,Math.min(160,hmm/0.3528*0.95));
   var hu=fitTitle(frH,hs,Math.max(6,hs*0.32));
   if(htxt && firstCol){
    // двухцветный заголовок как в образце: часть до двоеточия (или первое слово) — цветом первой части
    var ci=htxt.indexOf(':'); if(ci<=0){ ci=htxt.indexOf(' '); }
    if(ci>0 && ci<htxt.length-1){ try{ frH.parentStory.characters.itemByRange(0,ci).fillColor=firstCol; }catch(e){} }
   }
   if(htxt) titleLines.push('Заголовок: рамка '+(hb+1)+' ← «'+htxt+'» ('+hu.toFixed(1)+' pt)');
   else { try{ frH.contents=''; }catch(e){} }
  }
  // подзаголовок/лид под главным заголовком (например, строка на цветной плашке)
  for(var db=0; db<deckBoxes.length; db++){
   var dtxt=(db==0 && nA>=1 && articles[0].subtitle)?String(articles[0].subtitle):String(deckBoxes[db].text||'');
   if(dtxt && deckBgCol){
    // цветная плашка под подзаголовком (как в образце): прямоугольник цвета фона плашки
    try{ var bgR=p.rectangles.add(); bgR.geometricBounds=normBox(p,deckBoxes[db]); bgR.fillColor=deckBgCol; bgR.strokeWeight=0; bgR.strokeColor=none; }catch(e){}
   }
   var frD=p.textFrames.add(); frD.geometricBounds=normBox(p,deckBoxes[db]); frD.textFramePreferences.ignoreWrap=true;
   try{ frD.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
   frD.contents=(dtxt?dtxt:' '); frD.parentStory.paragraphs.everyItem().appliedParagraphStyle=deckStyle;
   var dmm=deckBoxes[db].h*H; var ds=Math.max(7,Math.min(80,dmm/0.3528*0.85));
   var du=fitTitle(frD,ds,Math.max(5.5,ds*0.35));
   if(dtxt) titleLines.push('Подзаголовок: рамка '+(++deckCounter)+' ← «'+dtxt+'» ('+du.toFixed(1)+' pt)');
   else { try{ frD.contents=''; }catch(e){} }
  }
  // рубрики/заголовки над каждым блоком: в постатейном режиме — рубрика своего блока из статьи; в общем потоке —
  // из статей (в порядке чтения), затем из задания (cfg.briefHeadings), затем текст, прочитанный ИИ-зрением с образца
  for(var gb=0; gb<headingBoxes.length; gb++){
   var blk=blockMode?blockByBox[gb]:null;
   var gtxt='';
   if(blk) gtxt=String(blk.heading||'');
   if(!gtxt && !blockMode){
    if(artHi<articleHeadings.length) gtxt=String(articleHeadings[artHi++]||'');
    if(!gtxt && briefHi<briefHeadings.length) gtxt=String(briefHeadings[briefHi++]||'');
   }
   if(!gtxt && blockMode && briefHi<briefHeadings.length) gtxt=String(briefHeadings[briefHi++]||'');
   if(!gtxt) gtxt=String(headingBoxes[gb].text||'').replace(/^\s+|\s+$/g,'');
   var frG=p.textFrames.add(); frG.geometricBounds=normBox(p,headingBoxes[gb]); frG.textFramePreferences.ignoreWrap=true;
   try{ frG.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
   frG.contents=(gtxt?gtxt:''); frG.parentStory.paragraphs.everyItem().appliedParagraphStyle=headingStyle;
   var gmm=headingBoxes[gb].h*H; var gs=Math.max(6,Math.min(90,gmm/0.3528*0.95));
   if(gtxt){
    var gu=fitTitle(frG,gs,Math.max(5.5,gs*0.4));
    if(headCol2){
     // как в образце: первое слово рубрики — цветом рубрик, остальные — вторым (тёмным) цветом
     var sp=gtxt.indexOf(' ');
     if(sp>0){ try{ var chs=frG.parentStory.characters; chs.itemByRange(0,sp-1).fillColor=headCol; chs.itemByRange(sp,gtxt.length-1).fillColor=headCol2; }catch(e){} }
    }
    headingLines.push('Рубрика блока: рамка '+(++headingCounter)+' ← «'+gtxt+'» ('+gu.toFixed(1)+' pt)');
   } else { try{ frG.contents=''; }catch(e){} }
  }
  // Подзаголовки блоков (на образце — синие, отдельной строкой под рубрикой): в постатейном режиме — подзаголовок
  // своего блока статьи в его области subhead; в общем потоке — текст, прочитанный с образца
  var blockSubCounter=0;
  function placeBlockSub(box, txt){
   txt=String(txt||'').replace(/^\s+|\s+$/g,'');
   if(!txt) return;
   var frS=p.textFrames.add(); frS.geometricBounds=normBox(p,box); frS.textFramePreferences.ignoreWrap=true;
   try{ frS.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
   frS.contents=txt; frS.parentStory.paragraphs.everyItem().appliedParagraphStyle=subStyle;
   var smm=box.h*H; var ss=Math.max(7,Math.min(60,smm/0.3528*0.62));
   var su=fitTitle(frS,ss,Math.max(5.5,ss*0.3));
   headingLines.push('Подзаголовок блока: рамка '+(++blockSubCounter)+' ← «'+txt+'» ('+su.toFixed(1)+' pt)');
  }
  if(blockMode){
   for(var sbk=0; sbk<cfg.blocks.length; sbk++){
    var bk=cfg.blocks[sbk]; if(bk.subBox===null||bk.subBox===undefined) continue;
    var sbx=subheadBoxes[Number(bk.subBox)]; if(sbx) placeBlockSub(sbx, bk.deck);
   }
  } else {
   for(var sbl=0; sbl<subheadBoxes.length; sbl++){ placeBlockSub(subheadBoxes[sbl], subheadBoxes[sbl].text); }
  }
  // 3) Текст: постатейно по блокам образца (каждый блок — в своих текстовых областях) или общим потоком
  var colCount=0;
  function makeChain(boxIdxs){
   var first=null, prev=null, arr=[];
   for(var x=0;x<boxIdxs.length;x++){
    var tb=textBoxes[boxIdxs[x]]; if(!tb) continue;
    var frX=p.textFrames.add(); frX.geometricBounds=normBox(p,tb); frX.textFramePreferences.ignoreWrap=true;
    try{ frX.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
    if(first===null) first=frX; else { try{ prev.nextTextFrame=frX; }catch(e){} }
    prev=frX; arr.push(frX);
   }
   return {first:first,last:prev,frames:arr};
  }
  function fillAndFit(chain,parts){
   var first=chain.first, last=chain.last; if(!first) return {size:bodySize,overflow:false};
   var txts=[]; for(var q=0;q<parts.length;q++) txts.push(parts[q].text);
   first.contents=txts.length?txts.join('\r'):' ';
   var story=first.parentStory;
   for(var qi=0; qi<parts.length && qi<story.paragraphs.length; qi++){
    var kd=parts[qi].kind;
    try{ story.paragraphs[qi].appliedParagraphStyle=(kd=='title'?titleStyle:(kd=='sub'?subStyle:bodyStyle)); }catch(e){}
   }
   try{ story.paragraphs.everyItem().hyphenation=false; }catch(e){}
   for(var qi2=0; qi2<parts.length && qi2<story.paragraphs.length; qi2++){ if(parts[qi2].kind=='body'){ try{ story.paragraphs[qi2].hyphenation=true; }catch(e){} } }
   function setSizes(sz){
    for(var qj=0; qj<parts.length && qj<story.paragraphs.length; qj++){
     var pr=story.paragraphs[qj], k=parts[qj].kind;
     try{
      if(k=='sub'){ pr.pointSize=sz+1.5; pr.leading=(sz+1.5)*1.15; }
      else if(k=='title'){ pr.pointSize=sz+2; pr.leading=(sz+2)*1.15; }
      else { pr.pointSize=sz; pr.leading=sz*1.28; }
     }catch(e){}
    }
   }
   var sz=bodySize, guard=0; setSizes(sz); d.recompose();
   while(last && last.overflows && sz>5.6 && guard<40){ sz=Math.max(5.5,sz-0.5); setSizes(sz); d.recompose(); guard++; }
   return {size:sz,overflow:!!(last && last.overflows)};
  }
  if(blockMode){
   var groups=[], intro=cfg.introBlock||{};
   if(intro.textBoxes && intro.textBoxes.length && intro.paras && intro.paras.length){
    var ip=[]; for(var ip0=0; ip0<intro.paras.length; ip0++){ if(String(intro.paras[ip0]||'')) ip.push({kind:'body',text:String(intro.paras[ip0])}); }
    if(ip.length) groups.push({name:'Вводный текст',isIntro:true,texts:intro.textBoxes,parts:ip});
   }
   for(var bi=0; bi<cfg.blocks.length; bi++){
    var bl=cfg.blocks[bi]; if(!bl.textBoxes || !bl.textBoxes.length) continue;
    var bp=[]; if(bl.deck && (bl.subBox===null || bl.subBox===undefined)) bp.push({kind:'sub',text:String(bl.deck)});
    var bps=bl.paras||[]; for(var bp0=0; bp0<bps.length; bp0++){ if(String(bps[bp0]||'')) bp.push({kind:'body',text:String(bps[bp0])}); }
    if(!bp.length) continue;
    groups.push({name:String(bl.heading||('Блок '+(bi+1))),isIntro:false,texts:bl.textBoxes,parts:bp});
   }
   var minSz=0, maxSz=0, firstSize=true, totalFrames=0, perLines=[];
   for(var g=0; g<groups.length; g++){
    var gr=groups[g]; var chain=makeChain(gr.texts); if(!chain.first) continue;
    var res=fillAndFit(chain,gr.parts); totalFrames+=chain.frames.length;
    if(firstSize){ minSz=res.size; maxSz=res.size; firstSize=false; } else { if(res.size<minSz) minSz=res.size; if(res.size>maxSz) maxSz=res.size; }
    var reduced=(res.size<bodySize-0.01)?(' (уменьшен с '+bodySize.toFixed(1)+' pt)'):'';
    if(gr.isIntro){
     if(res.overflow) warnings.push('Вводный текст не помещается полностью в свою область образца (переполнение)');
     perLines.push('Вводный текст: рамок-колонок '+chain.frames.length+', кегль '+res.size.toFixed(1)+' pt'+reduced);
    } else {
     if(res.overflow) warnings.push('Текст блока «'+gr.name+'» не помещается полностью в свою область образца (переполнение)');
     perLines.push('Блок «'+gr.name+'»: рамок-колонок '+chain.frames.length+', кегль '+res.size.toFixed(1)+' pt'+reduced+(res.overflow?' — не помещается полностью':''));
    }
   }
   colCount=totalFrames;
   var sizeTxt=firstSize?'—':((Math.abs(maxSz-minSz)<0.01)?(minSz.toFixed(1)+' pt'):(minSz.toFixed(1)+'–'+maxSz.toFixed(1)+' pt'));
   textLines.push('Текст: рамок-колонок '+totalFrames+', кегль '+sizeTxt);
   for(var pl=0; pl<perLines.length; pl++) textLines.push(perLines[pl]);
  } else {
   var parts=[], artHSeen=0;
   for(var aj=0; aj<nA; aj++){
    var art=articles[aj];
    if(aj>=headlineBoxes.length) parts.push({kind:'title',text:String(art.title||'')});
    if(aj==0 && art.intro) parts.push({kind:'body',text:String(art.intro)});
    if(aj==0 && art.subtitle && !deckBoxes.length) parts.push({kind:'body',text:String(art.subtitle)});
    var rows=art.rows||[];
    for(var r=0;r<rows.length;r++){
     var rk=String(rows[r].kind||'body'), rt=String(rows[r].text||'');
     if(!rt) continue;
     if(rk=='heading'){
      // рубрика уже выведена в рамку над блоком; если областей-рубрик в образце меньше, чем рубрик в статье,
      // оставшиеся рубрики выводим в тексте цветным подзаголовком, чтобы не потерять текст
      var hIdx=artHSeen++;
      if(hIdx<artHi) continue;
      parts.push({kind:'sub',text:rt}); continue;
     }
     parts.push({kind:(rk=='sub'?'sub':'body'),text:rt});
    }
   }
   var xbs=textBoxes.slice(0);
   xbs.sort(function(A,B){ return (Math.round(A.y*100)-Math.round(B.y*100))||(A.x-B.x); });
   if(!xbs.length){ xbs=[{x:0.08,y:0.35,w:0.84,h:0.55}]; warnings.push('В образце не найдены текстовые области — текст размещён в нижней части страницы'); }
   if(!tbs.length){ warnings.push('В образце не найдена область заголовка — заголовок выведен в начале текста'); }
   var firstFrame=null, prevFrame=null;
   for(var xb=0; xb<xbs.length; xb++){
    var frX=p.textFrames.add(); frX.geometricBounds=normBox(p,xbs[xb]); frX.textFramePreferences.ignoreWrap=true;
    try{ frX.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
    if(firstFrame===null) firstFrame=frX; else { try{ prevFrame.nextTextFrame=frX; }catch(e){} }
    prevFrame=frX;
   }
   var texts=[]; for(var q=0;q<parts.length;q++) texts.push(parts[q].text);
   firstFrame.contents=texts.length?texts.join('\r'):' ';
   var story=firstFrame.parentStory;
   for(var qi=0; qi<parts.length && qi<story.paragraphs.length; qi++){
    var kd=parts[qi].kind;
    try{ story.paragraphs[qi].appliedParagraphStyle=(kd=='title'?titleStyle:(kd=='sub'?subStyle:bodyStyle)); }catch(e){}
   }
   try{ story.paragraphs.everyItem().hyphenation=(false); }catch(e){}
   try{ for(var pi2=0; pi2<parts.length && pi2<story.paragraphs.length; pi2++){ if(parts[pi2].kind=='body'){ story.paragraphs[pi2].hyphenation=true; } } }catch(e){}
   // подгонка кегля основного текста, чтобы весь текст поместился в областях образца
   d.recompose();
   var sizeTry=bodySize, guard=0;
   while(prevFrame && prevFrame.overflows && sizeTry>5.6 && guard<30){ sizeTry=Math.max(5.5,sizeTry-0.5); try{ bodyStyle.pointSize=sizeTry; bodyStyle.leading=sizeTry*1.28; }catch(e){} d.recompose(); guard++; }
   if(prevFrame && prevFrame.overflows) warnings.push('Текст статей не помещается полностью в текстовые области образца (переполнение) — уменьшите тексты или увеличьте области');
   else if(Math.abs(sizeTry-bodySize)>0.01) textLines.push('Кегль текста уменьшен до '+sizeTry.toFixed(1)+' pt, чтобы текст поместился в области образца');
   textLines.unshift('Текст: рамок-колонок '+xbs.length+', кегль '+sizeTry.toFixed(1)+' pt');
   colCount=xbs.length;
  }
  // 4) сохранение и экспорт
  d.recompose();
  var base=folder+'/variant_'+(index+1);
  trace('image sample: save INDD'); d.save(File(base+'.indd'));
  trace('image sample: export IDML'); d.exportFile(ExportFormat.INDESIGN_MARKUP,File(base+'.idml'));
  trace('image sample: export PDF'); d.exportFile(ExportFormat.PDF_TYPE,File(base+'.pdf'),false);
  trace('image sample: previews'); exportPreviews(d);
  var titleBoxCount=headlineBoxes.length+deckBoxes.length+headingBoxes.length;
  var rep='Макет по образцу-картинке: страниц: 1; заголовков: '+titleBoxCount+'; текстовых колонок: '+colCount+'; фото из образца: '+pi+'; статей: '+nA+'; размер: '+W+'×'+H+' мм\n';
  if(cfg.layoutSource) rep+='Разметка образца: '+String(cfg.layoutSource)+'\n';
  if(cfg.cleanSource && pi>0) rep+='Очистка фото от текста образца: '+String(cfg.cleanSource)+'\n';
  if(blockMode) rep+='Раскладка текста: по блокам образца (каждый блок — в своих областях)\n';
  if(headingBoxes.length || deckBoxes.length || subheadBoxes.length) rep+='Рубрик блоков: '+headingBoxes.length+'; подзаголовков: '+deckBoxes.length+' (заполнено рубрик: '+headingCounter+')'+(subheadBoxes.length?'; подзаголовков блоков: '+subheadBoxes.length:'')+'\n';
  rep+=(warnings.length?warnings.join('\n'):'Базовая проверка: замечаний нет')+'\n';
  if(titleLines.length) rep+=titleLines.join('\n')+'\n';
  if(headingLines.length) rep+=headingLines.join('\n')+'\n';
  if(textLines.length) rep+=textLines.join('\n')+'\n';
  if(photoLines.length) rep+=photoLines.join('\n')+'\n';
  return rep;
 } finally { trace('image sample: close document'); if(d && d.isValid) d.close(SaveOptions.NO); }
}
trace('image sample engine start');
return main();
