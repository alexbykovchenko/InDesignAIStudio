// Движок «по шаблону проекта» (0.27.0): шаблон копируется целиком.
// Оформление (маски, круги, стрелки, логотип, карточки, линейки) остаётся из шаблона,
// а тексты статей и фото заменяются содержимым проекта:
//   - на каждой странице шаблона находятся основные сюжеты (связки рамок основного текста), их заголовки и лиды;
//   - блоки статей распределяются по статьям проекта по кругу: (номер страницы + номер блока на странице) % статей;
//   - дополнительные короткие заголовки (рубрики, карточки «Читайте в номере» и т.п.) заменяются названиями статей;
//   - цитаты заменяются цитатами (или фразами из текста) статей;
//   - подписи, имена авторов и прочие мелкие «служебные» тексты шаблона очищаются;
//   - фото статьи ставятся в существующие фото-рамки шаблона (с масками и обводкой).
// Режим partial (cfg.onlyArticle) пересобирает содержимое одной статьи в готовом файле по сохранённым id рамок.
function tBaseName(p){ var s=String(p||'').replace(/\\/g,'/'); var i=s.lastIndexOf('/'); return i>=0?s.substring(i+1):s; }
function tNormStem(name){ return tBaseName(name).replace(/\.[^.]+$/,'').replace(/^\s+|\s+$/g,'').replace(/\s+/g,' ').toLowerCase(); }
function tRect(it){ var b=it.geometricBounds; return [b[0],b[1],b[2],b[3]]; } // [y0,x0,y1,x1]
function tRectDist(a,b){
 var dx=0, dy=0;
 if(a[3]<b[1]) dx=b[1]-a[3]; else if(b[3]<a[1]) dx=a[1]-b[3];
 if(a[2]<b[0]) dy=b[0]-a[2]; else if(b[2]<a[0]) dy=a[0]-b[2];
 return Math.sqrt(dx*dx+dy*dy);
}
function tExportPreviews(d){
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
// Формат абзаца: снимаем с исходного абзаца шаблона, чтобы новый текст выглядел так же.
function tCaptureFmt(p){
 var f={};
 try{ f.style=p.appliedParagraphStyle; }catch(e){}
 try{ f.size=p.pointSize; }catch(e){}
 try{ var ld=p.leading; f.leading=(ld>0 && ld<3000)?ld:null; }catch(e){ f.leading=null; }
 try{ f.font=p.appliedFont; }catch(e){}
 try{ f.fontStyle=p.fontStyle; }catch(e){}
 try{ f.justification=p.justification; }catch(e){}
 try{ f.fill=p.fillColor; }catch(e){}
 try{ f.tracking=p.tracking; }catch(e){}
 try{ f.hyphenation=p.hyphenation; }catch(e){}
 return f;
}
function tApplyFmt(p,f,bold){
 if(!f) return;
 try{ if(f.style) p.appliedParagraphStyle=f.style; }catch(e){}
 // Сначала гарнитура и начертание (стиль абзаца сбрасывает шрифт на стандартный), затем кегль и остальное.
 try{ if(f.font) p.appliedFont=f.font; }catch(e){}
 try{ if(f.fontStyle) p.fontStyle=f.fontStyle; }catch(e){}
 try{ if(f.size) p.pointSize=f.size; }catch(e){}
 try{ if(f.leading) p.leading=f.leading; }catch(e){}
 try{ if(f.justification!==undefined && f.justification!==null) p.justification=f.justification; }catch(e){}
 try{ if(f.fill) p.fillColor=f.fill; }catch(e){}
 try{ if(f.tracking!==undefined && f.tracking!==null) p.tracking=f.tracking; }catch(e){}
 try{ if(f.hyphenation!==undefined && f.hyphenation!==null) p.hyphenation=f.hyphenation; }catch(e){}
 if(bold){ try{ if(String(f.fontStyle)!='Bold') p.fontStyle='Bold'; }catch(e){} }
}
function tDominantFmt(story){
 var ps=story.paragraphs, best=-1, bestLen=-1;
 for(var i=0;i<ps.length;i++){
  var t=''; try{ t=String(ps[i].contents); }catch(e){}
  if(t.length>bestLen){ bestLen=t.length; best=i; }
 }
 if(best<0) return null;
 return tCaptureFmt(ps[best]);
}
// Строка выходит за правый край страницы или своей рамки?
function tStoryTooWide(story){
 try{
  var lines=story.lines;
  for(var i=0;i<lines.length;i++){
   var ln=lines[i], tf=null;
   try{ tf=ln.parentTextFrames[0]; }catch(e){}
   if(!tf) continue;
   var fb=tf.geometricBounds, lim=fb[3]+1;
   try{ var pg=tf.parentPage; if(pg){ var pb=pg.bounds; if(pb[3]<fb[3]) lim=pb[3]-2; } }catch(e){}
   if(ln.endHorizontalOffset>lim) return true;
  }
 }catch(e){ return false; }
 return false;
}
// Заменяет текст истории, сохраняя оформление; если не помещается — плавно уменьшает кегль (до minRatio).
function tFillStory(story, paras, subFlags, fmt, d, minRatio, label, warnings, limitPage, noHyphen){
 if(!fmt) fmt={};
 var text=[]; for(var i=0;i<paras.length;i++) text.push(paras[i]);
 story.contents=text.join('\r');
 var size=fmt.size||10, lead=fmt.leading||null, ratio=lead?lead/size:null;
 var ps=story.paragraphs;
 for(i=0;i<ps.length;i++) tApplyFmt(ps[i],fmt,subFlags&&subFlags[i]);
 // Заголовки — без переносов слов (только перенос по словам/строкам).
 if(noHyphen){ for(i=0;i<ps.length;i++){ try{ ps[i].hyphenation=false; }catch(e){} } }
 // Если рамка шаблона выходит за правый край страницы (запас под обрез), сужаем строки отступом справа,
 // чтобы текст не уходил за край полосы и не обрезался.
 if(limitPage){
  for(i=0;i<ps.length;i++){
   try{
    var contL=null, cts=ps[i].parentTextFrames;
    if(cts && cts.length) contL=cts[0]; else if(story.textContainers.length) contL=story.textContainers[0];
    if(contL){
     var fbL=contL.geometricBounds, pgL=contL.parentPage;
     if(pgL){ var pbL=pgL.bounds; if(fbL[3]>pbL[3]-1) ps[i].rightIndent=(fbL[3]-pbL[3])+2; }
    }
   }catch(e){}
  }
 }
 d.recompose();
 var minSize=Math.max(5.5,size*(minRatio||0.66)), guard=0, shrunk=false;
 while((story.overflows || (limitPage && tStoryTooWide(story))) && size>minSize+0.01 && guard<90){
  size=Math.max(minSize,size-0.25); shrunk=true; guard++;
  var ps2=story.paragraphs;
  for(var k=0;k<ps2.length;k++){
   try{ ps2[k].pointSize=size; }catch(e){}
   if(ratio){ try{ ps2[k].leading=size*ratio; }catch(e){} }
  }
  d.recompose();
 }
 if(story.overflows) warnings.push(label+': текст не помещается в рамки шаблона (переполнение) — сократите текст или увеличьте рамки в шаблоне');
 else if(limitPage && tStoryTooWide(story)) warnings.push(label+': строка выходит за край страницы шаблона — сократите текст');
 else if(shrunk) warnings.push(label+': кегль уменьшен до '+size.toFixed(2).replace(/\.?0+$/,'')+' pt, чтобы текст поместился в рамки шаблона');
 return size;
}
function tLinkName(it){
 try{ var g=it.allGraphics[0]; if(g.itemLink) return String(g.itemLink.name); }catch(e){}
 return '';
}
var T_DECOR=/logo|логотип|волн|wave|анонс|anons|орнамент|pattern|decor|иконк|icon|стрелк|arrow|фон|background|рамк|frame|баннер|banner|плашк|badge|placeholder|заглушк/i;
function tIsDecorLink(name){ return T_DECOR.test(String(name||'')); }
function tRectPage(pg){ var b=pg.bounds; return [b[0],b[1],b[2],b[3]]; }
// Фото-рамки страницы (крупные овалы, прямоугольники, полигоны с картинками; без декора).
// Из одинаковых картинок на одной странице берётся самая крупная (остальные — «сателлиты», см. tAllGraphicFrames).
function tCollectPhotoSlots(pg,pageIdx){
 var res=[], b0=tRectPage(pg);
 var pageW=b0[3]-b0[1], pageH=b0[2]-b0[0], pageArea=pageW*pageH||1;
 var lists=[pg.ovals, pg.rectangles, pg.polygons], kinds=['oval','rect','poly'];
 for(var li=0;li<lists.length;li++){
  var items=lists[li];
  for(var i=0;i<items.length;i++){
   var it=items[i], has=false;
   try{ has=it.allGraphics && it.allGraphics.length>0; }catch(e){}
   if(!has) continue;
   var b=tRect(it), w=b[3]-b[1], h=b[2]-b[0], area=w*h, frac=area/pageArea;
   if(w<=0||h<=0) continue;
   var ln=tLinkName(it);
   if(tIsDecorLink(ln)) continue;
   if(kinds[li]=='poly' && frac<0.01) continue;
   if(frac<0.004) continue;
   res.push({item:it, area:area, frac:frac, link:ln, linkKey:tNormStem(ln), pageIndex:pageIdx, page:pg, kind:kinds[li], uid:'p'+pageIdx+'_'+it.id});
  }
 }
 res.sort(function(A,B){ return B.area-A.area; });
 var out=[], seen={};
 for(i=0;i<res.length;i++){
  var key=res[i].linkKey;
  if(key){ if(seen[key]) continue; seen[key]=true; }
  out.push(res[i]);
 }
 return out;
}
function tAllGraphicFrames(pg){
 var res=[], lists=[pg.ovals, pg.rectangles, pg.polygons];
 for(var li=0;li<lists.length;li++){
  var items=lists[li];
  for(var i=0;i<items.length;i++){
   var it=items[i], has=false;
   try{ has=it.allGraphics && it.allGraphics.length>0; }catch(e){}
   if(!has) continue;
   res.push({item:it, id:it.id, linkKey:tNormStem(tLinkName(it))});
  }
 }
 return res;
}
var T_SERVICE=/^(читайте в номере|содержание|в номере|читайте также|смотрите также|продолжение|начало|см\.\s*стр\.)[:!.\s№0-9–—\-]*$/i;
var T_FOOTER=/(газета|зарегистр|учредител|издател|редакц|главн\w*\s+редактор|телефон|e-mail|@|подписан|заказ\s*№|отпечатан|распростран|адрес)/i;
// Полный разбор страницы шаблона: блоки статей (основной текст + заголовок + лид), цитаты,
// дополнительные заголовки (рубрики/карточки), подписи/имена на очистку и защищённые элементы оформления.
function tAnalyzeTextPage(pg,pageIdx){
 var pageRect=tRectPage(pg), pageH=pageRect[2]-pageRect[0], pageW=pageRect[3]-pageRect[1];
 var diag=Math.sqrt(pageW*pageW+pageH*pageH)||400, penalty=diag*0.16, tol=diag*0.006;
 var tfs=tPageTextFrames(pg), frames=[], storyInfo=[], byStory={};
 var i, tf, st;
 for(i=0;i<tfs.length;i++){
  tf=tfs[i]; st=null;
  try{ st=tf.parentStory; }catch(e){ continue; }
  if(!st) continue;
  var raw=''; try{ raw=String(tf.contents); }catch(e){}
  var par=null; try{ par=st.paragraphs[0]; }catch(e){}
  var sz=0; try{ sz=par.pointSize; }catch(e){}
  var trimmed=raw.replace(/^\s+|\s+$/g,'');
  var rec={tf:tf, story:st, storyId:st.id, raw:raw, trimmed:trimmed, len:trimmed.length, size:sz, rect:tRect(tf)};
  frames.push(rec);
  if(!byStory[st.id]){ byStory[st.id]={story:st, chars:String(st.contents).length, onPage:0, minTop:1e9}; storyInfo.push(byStory[st.id]); }
  byStory[st.id].onPage+=rec.len;
  var relTop=rec.rect[0]-pageRect[0];
  if(relTop<byStory[st.id].minTop) byStory[st.id].minTop=relTop;
 }
 function isFooterStory(si){ try{ return si.minTop>pageH*0.85 && T_FOOTER.test(String(si.story.contents)); }catch(e){ return false; } }
 var blocks=[], b, blk;
 // 1) основные сюжеты: истории не короче 120 знаков с кеглем основного текста.
 // Кегль основного текста определяем по самой мелкой из длинных историй страницы:
 // лиды, цитаты и крупные рубрики набраны заметно крупнее (обычно на 3+ pt) и в блоки не попадают.
 var minDom=1e9;
 for(i=0;i<storyInfo.length;i++){
  if(storyInfo[i].chars<120 || tIsAuthorList(String(storyInfo[i].story.contents)) || isFooterStory(storyInfo[i])) continue;
  var dom0=tDominantFmt(storyInfo[i].story), sz0=(dom0&&dom0.size)||10;
  if(sz0<minDom) minDom=sz0;
 }
 var bodyLimit=(minDom<1e8?minDom+1.6:11.6);
 for(i=0;i<storyInfo.length;i++){
  var si=storyInfo[i];
  if(si.chars<120 || tIsAuthorList(String(si.story.contents)) || isFooterStory(si)) continue;
  var dom=tDominantFmt(si.story), bsz=(dom&&dom.size)||10;
  if(bsz>bodyLimit) continue;
  var anchor=null, anchorFrame=null;
  for(var c=0;c<si.story.textContainers.length;c++){
   var cont=si.story.textContainers[c], cp=null;
   try{ cp=cont.parentPage; }catch(e){}
   if(cp && cp.id==pg.id){ anchor=tRect(cont); anchorFrame=cont; break; }
  }
  if(!anchor){
   for(i2=0;i2<frames.length;i2++){ if(frames[i2].storyId==si.story.id){ anchor=frames[i2].rect; anchorFrame=frames[i2].tf; break; } }
  }
  if(!anchor) continue;
  blk={story:si.story, chars:si.chars, charsOnPage:si.onPage, bodyFmt:dom, bodySize:bsz, anchor:anchor, anchorFrame:anchorFrame, titleFrame:null, titleFmt:null, titleSize:0, leadFrame:null, leadFmt:null, rank:0, pageIndex:pageIdx, article:0};
  blocks.push(blk);
 }
 var i2;
 blocks.sort(function(A,B){ return (B.charsOnPage-A.charsOnPage) || (B.chars-A.chars); });
 for(b=0;b<blocks.length;b++) blocks[b].rank=b;
 var used={};
 for(b=0;b<blocks.length;b++){ for(i=0;i<frames.length;i++){ if(frames[i].storyId==blocks[b].story.id) used[frames[i].tf.id]=true; } }
 // 2) базовая защита: пустые рамки, номера страниц, служебные подписи, крупная шапка (>= 55 pt)
 var prot={}, claimed={}, k;
 for(i=0;i<frames.length;i++){
  var fr=frames[i];
  if(used[fr.tf.id]) continue;
  if(!fr.len){ prot[fr.tf.id]='empty'; continue; }
  if(/^\d{1,2}\+?$/.test(fr.trimmed)){ prot[fr.tf.id]='number'; continue; }
  if(T_SERVICE.test(fr.trimmed)){ prot[fr.tf.id]='label'; continue; }
  if(fr.size>=55){ prot[fr.tf.id]='masthead'; continue; }
 }
 // 3) заголовки блоков: жадное сопоставление «блок — рамка» (сначала самые близкие пары)
 var pairs=[];
 for(b=0;b<blocks.length;b++){
  var bl=blocks[b], minTitle=Math.max(bl.bodySize*1.35, 11);
  for(i=0;i<frames.length;i++){
   var f=frames[i];
   if(used[f.tf.id] || prot[f.tf.id]) continue;
   var t=f.trimmed;
   if(t.length<3 || t.length>160) continue;
   if(/^[0-9\s.,:;–—\-]+$/.test(t)) continue;
   var tsz=0; try{ tsz=f.story.paragraphs[0].pointSize; }catch(e){}
   if(!tsz || tsz<minTitle || tsz>=55) continue;
   var dist=tRectDist(f.rect, bl.anchor);
   if(dist>diag*1.1) continue;
   var above=(f.rect[2]<=bl.anchor[0]+tol);
   var ov=Math.min(f.rect[3],bl.anchor[3])-Math.max(f.rect[1],bl.anchor[1]);
   var minW=Math.min(f.rect[3]-f.rect[1], bl.anchor[3]-bl.anchor[1])||1;
   var good=above && ov/minW>=0.3;
   var score=dist+(good?0:penalty)-(tsz>=bl.bodySize*2?2:0);
   pairs.push({b:b, fi:i, score:score});
  }
 }
 pairs.sort(function(A,B){ return A.score-B.score; });
 for(k=0;k<pairs.length;k++){
  var pr=pairs[k], blk3=blocks[pr.b], fr3=frames[pr.fi];
  if(blk3.titleFrame || claimed[fr3.tf.id]) continue;
  blk3.titleFrame=fr3.tf; blk3.titleSize=fr3.size;
  try{ blk3.titleFmt=tCaptureFmt(fr3.story.paragraphs[0]); }catch(e){ blk3.titleFmt=null; }
  claimed[fr3.tf.id]='title';
 }
 // 4) лиды/подзаголовки: рамка среднего кегля рядом с заголовком (снизу или над ним)
 var lpairs=[];
 for(b=0;b<blocks.length;b++){
  var bl4=blocks[b]; if(!bl4.titleFrame) continue;
  var tr=tRect(bl4.titleFrame), lo=bl4.bodySize*1.1, hi=bl4.titleSize*0.82;
  if(hi<lo) continue;
  for(i=0;i<frames.length;i++){
   var f4=frames[i];
   if(used[f4.tf.id] || prot[f4.tf.id] || claimed[f4.tf.id]) continue;
   if(f4.storyId==bl4.story.id || f4.storyId==bl4.titleFrame.parentStory.id) continue;
   if(f4.len<60 || f4.len>420) continue;
   var lsz=0; try{ lsz=f4.story.paragraphs[0].pointSize; }catch(e){}
   if(!lsz || lsz<lo || lsz>hi) continue;
   var ldist=tRectDist(f4.rect, tr);
   if(ldist>diag*0.35) continue;
   var below=(f4.rect[0]>=tr[2]-tol);
   var lscore=ldist+(below?0:penalty);
   if(lscore>=penalty*0.9) continue;
   lpairs.push({b:b, fi:i, score:lscore});
  }
 }
 lpairs.sort(function(A,B){ return A.score-B.score; });
 for(k=0;k<lpairs.length;k++){
  var lp=lpairs[k], blk5=blocks[lp.b], fr5=frames[lp.fi];
  if(blk5.leadFrame || claimed[fr5.tf.id]) continue;
  blk5.leadFrame=fr5.tf;
  try{ blk5.leadFmt=tCaptureFmt(fr5.story.paragraphs[0]); }catch(e){ blk5.leadFmt=null; }
  claimed[fr5.tf.id]='lead';
 }
 // 5) защита выходных данных внизу страницы, очистка подписей/имён, защита шапки/рубрик вверху
 var clears=[];
 for(i=0;i<frames.length;i++){
  var f5=frames[i];
  if(used[f5.tf.id] || prot[f5.tf.id] || claimed[f5.tf.id]) continue;
  var top=f5.rect[0]-pageRect[0];
  if(top>pageH*0.88 && f5.size<=10.5 && T_FOOTER.test(f5.trimmed)){ prot[f5.tf.id]='footer'; continue; }
  var words=f5.trimmed.split(/\s+/).length;
  var fullTxt=''; try{ fullTxt=String(f5.story.contents); }catch(e){}
  var cap=(f5.size<=9.6) || tIsAuthorList(fullTxt) || (/[:：]$/.test(f5.trimmed) && f5.len<=70 && words<=6);
  if(cap && f5.len<=420){ clears.push({frame:f5.tf, story:f5.story, rect:f5.rect, fmt:tCaptureFmt(f5.story.paragraphs[0])}); claimed[f5.tf.id]='clear'; continue; }
 }
 // 6) цитаты: рамки с крупным белым текстом (на тёмных плашках, в т.ч. внутри групп) — до защиты шапки
 var quotes=[], aux=[];
 for(i=0;i<frames.length;i++){
  var f7=frames[i];
  if(used[f7.tf.id] || prot[f7.tf.id] || claimed[f7.tf.id] || !f7.len) continue;
  var white=false;
  try{ var fc=f7.story.texts[0].fillColor; if(fc && String(fc.name)=='Paper') white=true; }catch(e){}
  if(f7.size>=11.4 && f7.len>=40 && f7.len<=1500 && white){
   quotes.push({frame:f7.tf, story:f7.story, fmt:tCaptureFmt(f7.story.paragraphs[0]), rect:f7.rect});
   claimed[f7.tf.id]='quote';
  }
 }
 for(i=0;i<frames.length;i++){
  var f6=frames[i];
  if(used[f6.tf.id] || prot[f6.tf.id] || claimed[f6.tf.id]) continue;
  var top6=f6.rect[0]-pageRect[0];
  if(top6<pageH*0.22){ prot[f6.tf.id]='header'; continue; }
 }
 for(i=0;i<frames.length;i++){
  var f7b=frames[i];
  if(used[f7b.tf.id] || prot[f7b.tf.id] || claimed[f7b.tf.id] || !f7b.len) continue;
  if(f7b.len>170 && f7b.size<14){
   quotes.push({frame:f7b.tf, story:f7b.story, fmt:tCaptureFmt(f7b.story.paragraphs[0]), rect:f7b.rect});
   claimed[f7b.tf.id]='quote';
  }
 }
 // 7) дополнительные короткие заголовки (рубрики, карточки, мини-заголовки) — заменяются названиями статей
 for(i=0;i<frames.length;i++){
  var f8=frames[i];
  if(used[f8.tf.id] || prot[f8.tf.id] || claimed[f8.tf.id] || !f8.len) continue;
  if(f8.len<=170){
   // порядок сверху вниз, слева направо
   aux.push({frame:f8.tf, fmt:tCaptureFmt(f8.story.paragraphs[0]), rect:f8.rect, storyId:f8.storyId});
   claimed[f8.tf.id]='aux';
  }
 }
 aux.sort(function(A,B){ return (A.rect[0]-B.rect[0]) || (A.rect[1]-B.rect[1]); });
 return {blocks:blocks, quotes:quotes, aux:aux, clears:clears, frames:frames, prot:prot};
}
// Список авторов/участников вида «Имя Фамилия, 15 лет, Регион; …» — это подпись, а не текст статьи.
function tIsAuthorList(text){
 var s=String(text||'');
 return s.length<=420 && /\d{1,2}\s*лет/.test(s) && /;/.test(s);
}
// Предложения из текста (без regex lookbehind — ExtendScript его не поддерживает).
function tSentences(txt){
 var res=[], cur='', i, ch;
 for(i=0;i<txt.length;i++){
  ch=txt.charAt(i); cur+=ch;
  if(ch=='.'||ch=='!'||ch=='?'||ch=='…'){
   var nx=txt.charAt(i+1);
   if(nx=='' || nx==' ' || nx=='\t' || nx=='\r' || nx=='\n'){ var s=cur.replace(/^\s+|\s+$/g,''); if(s) res.push(s); cur=''; }
  }
 }
 var last=cur.replace(/^\s+|\s+$/g,''); if(last) res.push(last);
 return res;
}
// Лид статьи: подзаголовок (**…**), иначе 1–2 первых предложения основного текста (до ~160 знаков).
function tArticleLead(art){
 var sub=String(art.subtitle||'').replace(/^\s+|\s+$/g,'');
 if(sub) return sub;
 var rows=art.rows||[], out='', r, z;
 for(r=0;r<rows.length;r++){
  if(rows[r].kind=='sub') continue;
  var txt=String(rows[r].text||'').replace(/^\s+|\s+$/g,''); if(!txt) continue;
  var sents=tSentences(txt);
  for(z=0;z<sents.length;z++){
   var s=sents[z];
   if(out && out.length+s.length>160) break;
   out+= (out?' ':'')+s;
   if(out.length>=70) break;
  }
  if(out.length>=70) break;
 }
 if(out.length>200){ out=out.substring(0,200); var sp=out.lastIndexOf(' '); if(sp>100) out=out.substring(0,sp); out=out.replace(/[,;:\-–—\s]+$/,'')+'…'; }
 return out;
}
// Цитата статьи: из списка цитат статьи или подходящее предложение из текста.
function tArticleQuote(art, idx){
 var qs=art.quotes||[];
 if(qs.length){ var q=String(qs[idx%qs.length]||'').replace(/^\s+|\s+$/g,''); if(q) return q; }
 var rows=art.rows||[], cands=[], r, z;
 for(r=0;r<rows.length;r++){
  if(rows[r].kind=='sub') continue;
  var txt=String(rows[r].text||'').replace(/^\s+|\s+$/g,''); if(!txt) continue;
  var sents=tSentences(txt);
  for(z=0;z<sents.length;z++){ var s=sents[z]; if(s.length>=40 && s.length<=96) cands.push(s); }
 }
 if(!cands.length){
  for(r=0;r<rows.length;r++){
   if(rows[r].kind=='sub') continue;
   var txt2=String(rows[r].text||'').replace(/^\s+|\s+$/g,''); if(!txt2) continue;
   var sents2=tSentences(txt2);
   for(z=0;z<sents2.length;z++){ var s2=sents2[z]; if(s2.length>96 && s2.length<=125) cands.push(s2); }
  }
 }
 if(!cands.length){
  // нет коротких предложений — берём первое подходящее и обрезаем до ~120 знаков
  for(r=0;r<rows.length && !cands.length;r++){
   if(rows[r].kind=='sub') continue;
   var t2=String(rows[r].text||'').replace(/^\s+|\s+$/g,'');
   if(t2.length>=30){
    if(t2.length>120){ t2=t2.substring(0,120); var sp=t2.lastIndexOf(' '); if(sp>70) t2=t2.substring(0,sp); t2=t2.replace(/[,;:\-–—\s]+$/,'')+'…'; }
    cands.push(t2);
   }
  }
 }
 if(!cands.length) return '';
 return cands[idx%cands.length];
}
// ---------- подписи к фото (автор из поля «Автор фото») ----------
function tMm(v){ return v*72/25.4; }
function tAuthorOf(path){ var m=cfg.photoAuthors||{}; var a=m[path]; return a?String(a):''; }
function tOverlapFrac(a,b){
 var ix=Math.min(a[3],b[3])-Math.max(a[1],b[1]); var iy=Math.min(a[2],b[2])-Math.max(a[0],b[0]);
 if(ix<=0||iy<=0) return 0;
 var ia=ix*iy, aa=(a[2]-a[0])*(a[3]-a[1])||1, ab=(b[2]-b[0])*(b[3]-b[1])||1;
 return ia/Math.min(aa,ab);
}
function tCaptionHeightMM(text,widthMM,size){
 var chars=String(text||'').replace(/\s+/g,' ').length;
 var cpl=Math.max(10,Math.floor(widthMM/Math.max(1.2,size*0.5*25.4/72)));
 var lines=Math.max(1,Math.ceil(chars/cpl));
 return Math.max(4.2, lines*size*1.2*25.4/72+1.6);
}
// Свободное место для новой подписи под фото: сначала под фото целиком, затем под правой/левой частью,
// и в крайнем случае — внутри нижней части фото (белым текстом).
function tFindCaptionRect(pg, pr, capH, occupied, ignoreId){
 var pb=tRectPage(pg), w=pr[3]-pr[1], top=pr[2]+tMm(1.2);
 function free(r){
  if(r[1]<pb[1] || r[3]>pb[3] || r[0]<pb[0] || r[2]>pb[2]) return false;
  for(var i=0;i<occupied.length;i++){ var o=occupied[i]; if(o.id==ignoreId) continue; if(tOverlapFrac(r,o.rect)>0.12) return false; }
  return true;
 }
 var cands=[
  [top, pr[1], top+capH, pr[3]],
  [top, pr[3]-w*0.55, top+capH, pr[3]],
  [top, pr[1], top+capH, pr[1]+w*0.55],
  [top, pr[3]-w*0.4, top+capH, pr[3]],
  [top, pr[1]+w*0.15, top+capH, pr[1]+w*0.85]
 ];
 for(var i=0;i<cands.length;i++){ if(free(cands[i])) return {rect:cands[i], inside:false}; }
 // под фото нет места — внутри нижней части фото
 var capH2=Math.min(capH, (pr[2]-pr[0])*0.28);
 var iy=pr[2]-capH2-Math.max(tMm(2), capH2*0.35);
 return {rect:[iy, pr[1]+w*0.08, iy+capH2, pr[3]-w*0.08], inside:true};
}
function tFillCaptionStory(story, text, fmtBase, d, label, warnings){
 var f={};
 if(fmtBase){ f.style=fmtBase.style; f.font=fmtBase.font; f.fontStyle=fmtBase.fontStyle; f.fill=fmtBase.fill; f.tracking=fmtBase.tracking; }
 f.size=(fmtBase&&fmtBase.size)||8; if(f.size<6) f.size=6; if(f.size>10.5) f.size=10.5;
 f.leading=Math.round(f.size*1.2*10)/10;
 f.justification=Justification.LEFT_ALIGN; f.hyphenation=false;
 return tFillStory(story,[String(text)],null,f,d,0.7,label,warnings,true);
}
function tFindItemById(pg,id){
 try{
  for(var i=0;i<pg.pageItems.length;i++){ if(pg.pageItems[i].id==id) return pg.pageItems[i]; }
 }catch(e){}
 // рамки внутри сгруппированных объектов (например, цитата в овале)
 try{
  for(var g=0;g<pg.groups.length;g++){
   var its=pg.groups[g].allPageItems;
   for(var k=0;k<its.length;k++){ if(its[k].id==id) return its[k]; }
  }
 }catch(e){}
 return null;
}
// Все текстовые рамки страницы, включая рамки внутри групп (pg.textFrames их не возвращает).
function tPageTextFrames(pg){
 var res=[], seen={}, i, it;
 for(i=0;i<pg.textFrames.length;i++){ it=pg.textFrames[i]; if(!seen[it.id]){ seen[it.id]=true; res.push(it); } }
 try{
  for(var g=0;g<pg.groups.length;g++){
   var its=pg.groups[g].allPageItems;
   for(i=0;i<its.length;i++){
    it=its[i]; if(seen[it.id]) continue;
    var isTF=false;
    try{ isTF=(it.constructor.name=='TextFrame'); }catch(e){}
    if(isTF){ seen[it.id]=true; res.push(it); }
   }
  }
 }catch(e){}
 return res;
}
function tPlacePhoto(frame, path, label, warnings){
 try{
  frame.place(File(path));
  frame.fit(FitOptions.FILL_PROPORTIONALLY);
  frame.fit(FitOptions.CENTER_CONTENT);
  return true;
 }catch(e){
  warnings.push(label+': не удалось разместить фото «'+tBaseName(path)+'» в рамке шаблона: '+e);
  return false;
 }
}
function tLinkOk(ln){
 try{
  if(ln.status==LinkStatus.NORMAL) return true;
  if(typeof LinkStatus.LINK_EMBEDDED!='undefined' && ln.status==LinkStatus.LINK_EMBEDDED) return true;
  var fp=String(ln.filePath||''); if(!fp) return true;
 }catch(e){ return true; }
 return false;
}
function tRelink(d, warnings){
 var dirs=cfg.linkDirs||[], missing=[];
 for(var i=0;i<d.links.length;i++){
  var ln=d.links[i];
  if(tLinkOk(ln)) continue;
  var fixed=false;
  for(var j=0;j<dirs.length && !fixed;j++){
   try{
    var f=File(dirs[j]+'/'+ln.name);
    if(f.exists){ ln.relink(f); if(tLinkOk(ln)) fixed=true; }
   }catch(e){}
  }
  if(!fixed) missing.push(ln.name);
 }
 if(missing.length) warnings.push('Не найдены изображения шаблона ('+missing.length+'): '+missing.join(', ')+'. Скопируйте папку Links исходного шаблона в папку templates проекта или переустановите шаблон кнопкой «Шаблон INDD».');
}
function tDuplicatePage(d, srcIdx){
 var src=d.pages[srcIdx];
 try{ src.duplicate(LocationOptions.AT_END); return d.pages.length-1; }catch(e){ throw Error('Не удалось добавить страницу шаблона для дополнительной статьи: '+e); }
}
// Заполняет один текстовый блок (заголовок + лид + основной текст) данными статьи.
function tFillBlock(d, blk, art, aIdx, pi, warnings){
 var titleFrame=blk.titleFrame||null, leadFrame=blk.leadFrame||null, bodyStory=blk.bodyStory||blk.story||null;
 if(titleFrame){
  var tfmt=blk.titleFmt||tDominantFmt(titleFrame.parentStory);
  tFillStory(titleFrame.parentStory,[String(art.title||'')],null,tfmt,d,0.5,'Статья '+(aIdx+1)+', заголовок (стр. '+(pi+1)+')',warnings,true,true);
 } else warnings.push('Статья '+(aIdx+1)+' (стр. '+(pi+1)+'): на странице шаблона не найден заголовок — заменён только основной текст');
 var lead=tArticleLead(art);
 if(leadFrame){
  if(lead){
   var lfmt=blk.leadFmt||tDominantFmt(leadFrame.parentStory);
   // лид из вкладки «Лид» может быть в несколько строк — каждая строка отдельным абзацем в стиле лида шаблона
   var rawL=String(lead).split(/\r?\n/), lparas=[];
   for(var li=0;li<rawL.length;li++){ var lt=rawL[li].replace(/^\s+|\s+$/g,''); if(lt) lparas.push(lt); }
   if(!lparas.length) lparas=[String(lead).replace(/^\s+|\s+$/g,'')];
   tFillStory(leadFrame.parentStory,lparas,null,lfmt,d,0.6,'Статья '+(aIdx+1)+', лид (стр. '+(pi+1)+')',warnings,true);
  }
  else { try{ leadFrame.parentStory.contents=''; }catch(e){} }
 }
 if(bodyStory){
  var rows=art.rows||[], paras=[], subs=[], r, z;
  for(r=0;r<rows.length;r++){
   var parts=String(rows[r].text||'').split(/\r?\n/);
   for(z=0;z<parts.length;z++){ var pt=parts[z].replace(/^\s+|\s+$/g,''); if(!pt) continue; paras.push(pt); subs.push(rows[r].kind=='sub'); }
  }
  if(paras.length){ var bfmt=blk.bodyFmt||tDominantFmt(bodyStory); tFillStory(bodyStory,paras,subs,bfmt,d,0.66,'Статья '+(aIdx+1)+', основной текст (стр. '+(pi+1)+')',warnings,false); }
  else warnings.push('Статья '+(aIdx+1)+': пустой основной текст');
 } else warnings.push('Статья '+(aIdx+1)+' (стр. '+(pi+1)+'): на странице шаблона не найден блок основного текста');
}
// Разбивает цитату на короткие строки (для белых цитат внутри кругов/плашек, как в шаблоне).
function tShortLines(text,maxChars){
 var words=String(text||'').replace(/\s+/g,' ').replace(/^\s+|\s+$/g,'').split(' ');
 var lines=[], cur='';
 for(var i=0;i<words.length;i++){
  var w=words[i]; if(!w) continue;
  if(cur && (cur.length+1+w.length)>maxChars){ lines.push(cur); cur=w; }
  else cur=cur?(cur+' '+w):w;
 }
 if(cur) lines.push(cur);
 return lines;
}
// Тёмная фигура (круг/плашка/прямоугольник) под белой цитатой: в неё затем вписывается текст цитаты.
function tFindBackdrop(pg, frame){
 try{
  var fb=frame.geometricBounds, cx=(fb[0]+fb[2])/2, cy=(fb[1]+fb[3])/2, fArea=Math.abs((fb[2]-fb[0])*(fb[3]-fb[1]))||1;
  var shapes=[], lists=[pg.ovals, pg.rectangles, pg.polygons], li, i;
  for(li=0;li<lists.length;li++) for(i=0;i<lists[li].length;i++) shapes.push(lists[li][i]);
  // все объекты страницы (включая вложенные/привязанные фигуры, которых нет в pg.ovals/rectangles/polygons)
  try{
   var ap=pg.allPageItems;
   for(i=0;i<ap.length;i++){ var cna=''; try{ cna=ap[i].constructor.name; }catch(e){} if(cna=='Oval'||cna=='Rectangle'||cna=='Polygon') shapes.push(ap[i]); }
  }catch(e){}
  try{
   for(var g=0;g<pg.groups.length;g++){
    var its=pg.groups[g].allPageItems;
    for(i=0;i<its.length;i++){ var cn=''; try{ cn=its[i].constructor.name; }catch(e){} if(cn=='Oval'||cn=='Rectangle'||cn=='Polygon') shapes.push(its[i]); }
   }
  }catch(e){}
  // фигуры с родительской страницы (master page): например, тёмный круг под белой цитатой может быть на мастере
  try{
   var mi=pg.masterPageItems;
   for(i=0;i<mi.length;i++){ var cn2=''; try{ cn2=mi[i].constructor.name; }catch(e){} if(cn2=='Oval'||cn2=='Rectangle'||cn2=='Polygon') shapes.push(mi[i]); }
  }catch(e){}
  var best=null, bestArea=1e18;
  for(i=0;i<shapes.length;i++){
   var s=shapes[i], b=null; try{ b=s.geometricBounds; }catch(e){ continue; }
   if(cx<b[0]||cx>b[2]||cy<b[1]||cy>b[3]) continue;
   var dark=false;
   try{
    var fc=s.fillColor;
    if(fc && fc.isValid){
     var nm=String(fc.name);
     if(nm=='Black') dark=true;
     else if(nm!='Paper' && nm!='None' && nm!='[None]' && nm!='[Paper]'){
      var cv=fc.colorValue;
      if(cv && cv.length){
       if(cv.length==4){ if((cv[0]+cv[1]+cv[2]+cv[3])>=50) dark=true; }
       else if(cv.length==3){ if((cv[0]+cv[1]+cv[2])<=480) dark=true; }
      }
     }
    }
   }catch(e){}
   if(!dark) continue;
   var area=Math.abs((b[2]-b[0])*(b[3]-b[1]));
   if(area>=fArea*0.35 && area<=fArea*4 && area<bestArea){ bestArea=area; best=s; }
  }
  return best;
 }catch(e){ return null; }
}
function tFillQuote(story, text, fmt, d, label, warnings, frame, pgHint){
 var size=(fmt&&fmt.size)||12, white=false;
 try{ white=!!(fmt && fmt.fill && String(fmt.fill.name)=='Paper'); }catch(e){}
 if(!white) return tFillStory(story,[text],null,fmt,d,0.6,label,warnings,true);
 var f2={style:fmt.style,font:fmt.font,fontStyle:fmt.fontStyle,size:fmt.size,leading:fmt.leading,justification:fmt.justification,fill:fmt.fill,tracking:fmt.tracking,hyphenation:false};
 var ns=Math.min(size,10.5);
 if(fmt.leading && ns<size) f2.leading=Math.round(fmt.leading*(ns/size)*10)/10;
 f2.size=ns; f2.hyphenation=false;
 var pg=pgHint||null; if(!pg){ try{ pg=frame.parentPage; }catch(e){} }
 var bd=pg?tFindBackdrop(pg, frame):null;
 if(bd){
  // Белая цитата на тёмной фигуре (круг, овал, плашка): вписываем рамку текста в фигуру (74% от её размера,
  // по центру) и центрируем по вертикали — тогда весь текст виден на тёмном фоне, как в шаблоне.
  var bb=bd.geometricBounds, rw=bb[3]-bb[1], rh=bb[2]-bb[0], k=0.74;
  var iw=rw*k, ih=rh*k;
  try{
   frame.geometricBounds=[bb[0]+(rh-ih)/2, bb[1]+(rw-iw)/2, bb[0]+(rh+ih)/2, bb[1]+(rw+iw)/2];
   frame.textFramePreferences.verticalJustification=VerticalJustification.CENTER_ALIGN;
   frame.textFramePreferences.insetSpacing=[0,0,0,0];
  }catch(e){}
  return tFillStory(story,[text],null,f2,d,0.75,label,warnings,false);
 }
 var fw=0; try{ fw=frame.geometricBounds[3]-frame.geometricBounds[1]; }catch(e){}
 var cpl=Math.max(8, Math.round((fw/(0.62*size))*0.64));
 var lines=tShortLines(text,cpl);
 return tFillStory(story,lines,null,f2,d,0.7,label,warnings,true);
}
// Заполняет служебный/дополнительный текст (заголовок-рубрику, цитату) или очищает подпись.
function tApplyAux(d, ax, art, warnings, aIdx, fmt){
 var pg=d.pages[ax.page]; if(!pg) return false;
 var it=tFindItemById(pg, ax.id); if(!it) return false;
 var story=null; try{ story=it.parentStory; }catch(e){}
 if(!story) return false;
 if(ax.kind=='heading'){
  tFillStory(story,[String(art.title||'')],null,fmt||tDominantFmt(story),d,0.55,'Статья '+(aIdx+1)+', доп. заголовок (стр. '+(ax.page+1)+')',warnings,true,true);
  return true;
 }
 if(ax.kind=='quote'){
  var qt=tArticleQuote(art, ax.index||0);
  if(qt) tFillQuote(story, qt, fmt||tDominantFmt(story), d, 'Статья '+(aIdx+1)+', цитата (стр. '+(ax.page+1)+')', warnings, it, pg);
  else { try{ story.contents=''; }catch(e){} }
  return true;
 }
 if(ax.kind=='caption'){
  var auth=tAuthorOf(ax.photo);
  if(auth) tFillCaptionStory(story, auth, fmt||tDominantFmt(story), d, 'Статья '+(aIdx+1)+', подпись к фото (стр. '+(ax.page+1)+')', warnings);
  else { try{ story.contents=''; }catch(e){} }
  return true;
 }
 if(ax.kind=='clear'){ try{ story.contents=''; }catch(e){} return true; }
 return false;
}
// ---------- номер и дата выпуска в шапке/колонтитулах/выходных данных шаблона (0.33.0) ----------
var T_RU_MONTHS=['','января','февраля','марта','апреля','мая','июня','июля','августа','сентября','октября','ноября','декабря'];
var T_RU_MONTH_RE='(январ[яь]|феврал[яь]|марта?|апрел[яь]|ма[яй]|июн[яь]|июл[яь]|августа?|сентябр[яь]|октябр[яь]|ноябр[яь]|декабр[яь])';
function tPad2(n){ return (n<10?'0':'')+n; }
function tIssueTransformCore(core, issue){
 var s=String(core||''); var changed=false;
 if(!issue) return {text:s,changed:false};
 var day=issue.day, mon=issue.month, year=issue.year, num=issue.number, tot=issue.total, nm='';
 if(day!==undefined && day!==null && day!=='' && mon!==undefined && mon!==null && mon!=='' && T_RU_MONTHS[Number(mon)]) nm=T_RU_MONTHS[Number(mon)];
 if(nm){
  var reDM=new RegExp('(\\d{1,2})([ \\u00A0]+)'+T_RU_MONTH_RE,'i');
  var m=s.match(reDM);
  if(m){
   var mo=m[3], newM=nm;
   if(mo.charAt(0)!==mo.charAt(0).toLowerCase() && mo.charAt(0)===mo.charAt(0).toUpperCase()) newM=nm.charAt(0).toUpperCase()+nm.substring(1);
   var sd=String(Number(day));
   var s2=s.substring(0,m.index)+sd+m[2]+newM+s.substring(m.index+m[0].length);
   if(s2!==s){ s=s2; changed=true; }
  } else {
   var reM=new RegExp(T_RU_MONTH_RE,'i');
   if(reM.test(s)){ var s3=s.replace(reM,nm); if(s3!==s){ s=s3; changed=true; } }
  }
 }
 if(year!==undefined && year!==null && year!==''){
  var reY=/\b(19|20)\d{2}\b/;
  if(reY.test(s)){ var s4=s.replace(reY, String(Number(year))); if(s4!==s){ s=s4; changed=true; } }
 }
 if(num!==undefined && num!==null && num!==''){
  var mN=s.match(/(№\s*)(\d+)(\s*\(\s*(\d+)\s*\))?/);
  if(mN){
   var oldN=parseInt(mN[2],10), oldT=mN[4]?parseInt(mN[4],10):null, newN=parseInt(num,10), newT=null;
   if(tot!==undefined && tot!==null && tot!=='') newT=parseInt(tot,10);
   else if(oldT && !isNaN(oldN) && !isNaN(newN) && newN>0){ var calc=oldT+(newN-oldN); if(calc>0) newT=calc; }
   var paren=mN[3]||''; if(paren && newT) paren=' ('+newT+')';
   var rep=mN[1]+String(newN)+paren;
   var s5=s.substring(0,mN.index)+rep+s.substring(mN.index+mN[0].length);
   if(s5!==s){ s=s5; changed=true; }
  }
 }
 if(nm && year && /Номер\s+подписан/i.test(s)){
  var mD=s.match(/(\d{1,2})\.(\d{1,2})\.(\d{2,4})/);
  if(mD){
   var yy=String(Number(year)); if(mD[3].length===2) yy=yy.substring(2);
   var ddS=mD[1].length===2?tPad2(Number(day)):String(Number(day));
   var mmS=mD[2].length===2?tPad2(Number(mon)):String(Number(mon));
   var s6=s.substring(0,mD.index)+(ddS+'.'+mmS+'.'+yy)+s.substring(mD.index+mD[0].length);
   if(s6!==s){ s=s6; changed=true; }
  }
 }
 return {text:s,changed:changed};
}
function tApplyIssue(d, issue, lines){
 if(!issue) return 0;
 var hasNum=(issue.number!==undefined && issue.number!==null && issue.number!=='');
 var hasDate=(issue.day!==undefined && issue.day!==null && issue.month!==undefined && issue.month!==null);
 if(!hasNum && !hasDate) return 0;
 var changedStories=0, monthRe=new RegExp(T_RU_MONTH_RE,'i');
 for(var si=0; si<d.stories.length; si++){
  var st=d.stories[si], full='';
  try{ full=String(st.contents); }catch(e){ continue; }
  var coreAll=full.replace(/^\s+|\s+$/g,''); if(!coreAll || coreAll.length>240) continue;
  if(/заказ\s*№|тираж|отпечатан|зарегистр|роскомнадзор|распространяется|\bПИ\s*[ФС№]/i.test(coreAll)) continue;
  var isSign=/^Номер\s+подписан/i.test(coreAll);
  var isHeader=(/№\s*\d+/.test(coreAll) && monthRe.test(coreAll) && /\b(19|20)\d{2}\b/.test(coreAll));
  var isNumHeader=(/№\s*\d+/.test(coreAll) && /\d{1,2}\.\d{1,2}\.\d{2,4}/.test(coreAll));
  if(!isSign && !isHeader && !isNumHeader) continue;
  var paras=st.paragraphs, offs=[], pos=0, k;
  for(k=0;k<paras.length;k++){ var ptxt=String(paras[k].contents); offs.push({start:pos,len:ptxt.length}); pos+=ptxt.length; }
  var repls=[];
  for(k=0;k<paras.length;k++){
   var pt=String(paras[k].contents), pc=pt.replace(/[\r\n]+$/,'');
   var tr=tIssueTransformCore(pc, issue);
   if(tr.changed && tr.text!==pc) repls.push({start:offs[k].start, len:pc.length, text:tr.text});
  }
  if(!repls.length) continue;
  var oldFlat=coreAll.replace(/[\r\n]+/g,' | '), any=false;
  for(k=repls.length-1;k>=0;k--){
   var r=repls[k]; if(r.len<=0) continue;
   try{ st.characters.itemByRange(r.start, r.start+r.len-1).contents=r.text; any=true; }catch(e){ lines.push('Выпуск: не удалось заменить текст (история '+st.id+': '+e+')'); }
  }
  if(any){
   changedStories++;
   var newFlat=''; try{ newFlat=String(st.contents).replace(/^\s+|\s+$/g,'').replace(/[\r\n]+/g,' | '); }catch(e){}
   lines.push('Выпуск в шаблоне: id='+st.id+' «'+oldFlat+'» → «'+newFlat+'»');
  }
 }
 return changedStories;
}
function main(){
 var onlyA=(cfg.onlyArticle===0 || (cfg.onlyArticle!==undefined && cfg.onlyArticle!==null && cfg.onlyArticle!==''))?cfg.onlyArticle:null;
 var warnings=[], articles=cfg.articles||[], nA=articles.length;
 if(!nA) throw Error('Нет статей для вёрстки');
 var partial=(onlyA!==null), d=null;
 if(partial){ trace('template fill: open work file '+cfg.workFile); d=app.open(File(cfg.workFile),false); }
 else { trace('template fill: open template '+cfg.templateFile); d=app.open(File(cfg.templateFile),false); }
 try{
  d.viewPreferences.horizontalMeasurementUnits=MeasurementUnits.POINTS;
  d.viewPreferences.verticalMeasurementUnits=MeasurementUnits.POINTS;
  tRelink(d,warnings);
  var pageFrames=[], pagePhotoSlots=[], pi, i;
  for(pi=0;pi<d.pages.length;pi++){ pageFrames[pi]=tAllGraphicFrames(d.pages[pi]); pagePhotoSlots[pi]=tCollectPhotoSlots(d.pages[pi],pi); }
  var photosPlaced=0, mapLines=[], slotLines=[], auxLines=[], quoteCount=0;
  // Размещает фото в рамке и во всех её «сателлитах» (мелких фрагментах той же картинки на странице).
  function placeWithSatellites(slotItem, linkKey, pageIdx, path, label){
   if(!tPlacePhoto(slotItem,path,label,warnings)) return 0;
   var cnt=1, frames=pageFrames[pageIdx]||[];
   if(linkKey){
    for(var q=0;q<frames.length;q++){
     var fr=frames[q];
     if(fr.id==slotItem.id) continue;
     if(fr.linkKey!=linkKey) continue;
     var tg=null; try{ tg=fr.item; }catch(e){ tg=null; }
     if(!tg) continue;
     try{ if(!tg.isValid) continue; }catch(e){}
     if(tPlacePhoto(tg,path,label,warnings)) cnt++;
    }
   }
   return cnt;
  }
  var base=cfg.folder+'/variant_'+(cfg.index+1);
  // ================= ЧАСТИЧНАЯ ПЕРЕСБОРКА ОДНОЙ СТАТЬИ В ГОТОВОМ ФАЙЛЕ =================
  if(partial){
   var art=articles[onlyA]||{}, slots=cfg.slotList||[], auxs=cfg.auxList||[];
   for(i=0;i<slots.length;i++){
    var sl=slots[i], pg=d.pages[sl.page];
    if(!pg){ warnings.push('Страница '+(sl.page+1)+' не найдена в файле варианта'); continue; }
    var titleFrame=sl.title?tFindItemById(pg,sl.title):null; if(titleFrame && !titleFrame.parentStory) titleFrame=null;
    var leadFrame=sl.lead?tFindItemById(pg,sl.lead):null; if(leadFrame && !leadFrame.parentStory) leadFrame=null;
    var bodyFrame=sl.body?tFindItemById(pg,sl.body):null; var bodyStory=(bodyFrame && bodyFrame.parentStory)?bodyFrame.parentStory:null;
    trace('template partial: block page '+(sl.page+1)+' textFrame='+(bodyFrame?bodyFrame.id:'none'));
    tFillBlock(d,{titleFrame:titleFrame,leadFrame:leadFrame,bodyStory:bodyStory},art,onlyA,sl.page,warnings);
   }
   if(!slots.length) warnings.push('В файле варианта не найдены рамки статьи '+(onlyA+1)+' — пересоберите вариант целиком');
   for(i=0;i<auxs.length;i++) tApplyAux(d, auxs[i], art, warnings, onlyA, null);
   var fixed=cfg.fixedPhotos||[];
   for(i=0;i<fixed.length;i++){
    var fx=fixed[i], fpg=d.pages[fx.page];
    if(!fpg){ warnings.push('Страница '+(fx.page+1)+' не найдена'); continue; }
    var fr=tFindItemById(fpg,fx.id);
    if(!fr){ warnings.push('Рамка шаблона #'+fx.id+' не найдена на странице '+(fx.page+1)); continue; }
    var cntF=placeWithSatellites(fr,tNormStem(tLinkName(fr)),fx.page,fx.photo,'Статья '+(onlyA+1));
    if(cntF){ photosPlaced++; mapLines.push('Статья '+(onlyA+1)+', стр. '+(fx.page+1)+', рамка '+fx.id+' ← '+fx.photo); }
   }
   try{
    var missFontsP=[];
    for(i=0;i<d.fonts.length;i++){ var foP=d.fonts[i]; if(foP.status!=FontStatus.INSTALLED){ var fnP=String(foP.name).replace(/\t/g,' '); if(missFontsP.join('|').indexOf(fnP)<0) missFontsP.push(fnP); } }
    if(missFontsP.length) warnings.push('Шрифты шаблона не установлены в системе ('+missFontsP.length+'): '+missFontsP.join(', ')+'. Папка Document fonts скопирована в templates проекта и в папку выпуска — при открытии выпуска в InDesign шрифты подключатся автоматически; на превью и в PDF при генерации может использоваться замена шрифтов.');
   }catch(e){}
   try{ for(i=0;i<d.links.length;i++){ var lkP=d.links[i]; if(!tLinkOk(lkP)) warnings.push('Ссылка шаблона не найдена: '+lkP.name); } }catch(e){}
   d.recompose();
   trace('template partial: save work file'); d.save();
   trace('template partial: export IDML'); d.exportFile(ExportFormat.INDESIGN_MARKUP,File(base+'.idml'));
   trace('template partial: export PDF'); d.exportFile(ExportFormat.PDF_TYPE,File(base+'.pdf'),false);
   trace('template partial: previews'); tExportPreviews(d);
   return 'Пересобрана статья '+(onlyA+1)+' (блоков текста в шаблоне: '+slots.length+', оформление шаблона сохранено); фото: '+photosPlaced+'\n'+(warnings.length?warnings.join('\n'):'Базовая проверка: замечаний нет')+(mapLines.length?'\n'+mapLines.join('\n'):'');
  }
  // ================= ПОЛНОЕ СОЗДАНИЕ ВАРИАНТА ПО ШАБЛОНУ =================
  var T=d.pages.length, pageInfo=[];
  for(pi=0;pi<T;pi++){ pageInfo.push(tAnalyzeTextPage(d.pages[pi],pi)); }
  function countBlocks(){ var n=0; for(var q=0;q<pageInfo.length;q++) if(pageInfo[q]) n+=pageInfo[q].blocks.length; return n; }
  // Если статей проекта больше, чем блоков основного текста в шаблоне, добавляем копии последней содержательной страницы.
  var guard=0;
  while(countBlocks()<nA && guard<20){
   var srcIdx=-1;
   for(var q2=pageInfo.length-1;q2>=0;q2--) if(pageInfo[q2] && pageInfo[q2].blocks.length){ srcIdx=q2; break; }
   if(srcIdx<0) break;
   var newIdx=tDuplicatePage(d, srcIdx), pgNew=d.pages[newIdx];
   pageFrames[newIdx]=tAllGraphicFrames(pgNew); pagePhotoSlots[newIdx]=tCollectPhotoSlots(pgNew,newIdx);
   pageInfo[newIdx]=tAnalyzeTextPage(pgNew,newIdx);
   warnings.push('Статья: в шаблоне не хватило страниц с текстом — добавлена копия страницы '+(srcIdx+1)+' шаблона для дополнительной статьи');
   guard++;
  }
  // Распределение блоков по статьям:
  // 1) если у статьи указан номер полосы (articles[a].page = 1..T) — статья ставится только на блоки этой полосы (по порядку статей);
  // 2) если ИИ разобрал задание (cfg.briefPlan) — остальные статьи по плану (статья → полоса/порядок) в свободные блоки полосы;
  // 3) лишние явные/плановые статьи — в свободные блоки других полос; остальные свободные блоки — по кругу:
  //    на полосе с явными статьями — среди них, иначе среди статей без номера полосы; если номеров полос нет ни у кого —
  //    как раньше: (страница + порядковый номер блока на странице) % статей; блоки без статей очищаются.
  var planLines=[], explicitLines=[];
  var hasExplicitPages=false, explicitByPage={}, explicitIndex={};
  for(a=0;a<nA;a++){
   var pgRaw=(articles[a]&&articles[a].page!==undefined&&articles[a].page!==null)?articles[a].page:0;
   var pgA=Number(pgRaw)||0;
   if(pgA>=1){
    if(pgA<=pageInfo.length && pageInfo[pgA-1]){
     hasExplicitPages=true;
     if(!explicitByPage[pgA-1]) explicitByPage[pgA-1]=[];
     explicitByPage[pgA-1].push({index:a, order:a, seq:a, explicit:true, rubric:'', heading:articles[a].title||'', photo:''});
     explicitIndex[a]=true;
    } else {
     warnings.push('Статья '+(a+1)+': указана полоса '+pgA+', но в шаблоне '+pageInfo.length+' полос — статья распределена автоматически');
    }
   }
  }
  var placedArts={}, blocksByArticle=[], primaryPage=[], hasRank0=[], pageArts=[], a, bi, b;
  for(a=0;a<nA;a++){ blocksByArticle.push([]); primaryPage.push(-1); hasRank0.push(false); }
  for(pi=0;pi<pageInfo.length;pi++){
   pageArts.push([]);
   var pgiR=pageInfo[pi]; if(!pgiR) continue;
   for(bi=0;bi<pgiR.blocks.length;bi++){ pgiR.blocks[bi].article=-1; pgiR.blocks[bi].planned=false; pgiR.blocks[bi].planEntry=null; }
  }
  function tAssignBlock(pi, bi, artIdx, planned, entry){
   var pgiA=pageInfo[pi]; if(!pgiA) return; var blkA=pgiA.blocks[bi]; if(!blkA) return;
   blkA.article=artIdx; blkA.planned=!!planned; blkA.planEntry=entry||null;
   if(artIdx>=0){ placedArts[artIdx]=true; var paList=pageArts[pi], hasA=false; for(var z=0;z<paList.length;z++){ if(paList[z]===artIdx){ hasA=true; break; } } if(!hasA) paList.push(artIdx); }
  }
  // 1) явные номера полос
  var extraExplicit=[];
  for(pi=0;pi<pageInfo.length;pi++){
   var pgiE=pageInfo[pi]; if(!pgiE) continue;
   var elist=explicitByPage[pi]||[]; elist.sort(function(A,B){ return (A.order-B.order)||(A.seq-B.seq); });
   for(var kE=0;kE<elist.length;kE++){
    if(kE<pgiE.blocks.length) tAssignBlock(pi, kE, elist[kE].index, true, elist[kE]);
    else extraExplicit.push(elist[kE]);
   }
  }
  // 2) план ИИ (для статей, не размещённых по явному номеру полосы)
  var planArts=(cfg.briefPlan&&cfg.briefPlan.articles)?cfg.briefPlan.articles:[], extraPlanned=[];
  var planByPage={};
  for(var pai=0;pai<planArts.length;pai++){
   var pa=planArts[pai]; if(!pa) continue;
   var paiIdx=Number(pa.index), paPage=Number(pa.page);
   if(!(paiIdx>=0 && paiIdx<nA)) continue;
   if(placedArts[paiIdx] || explicitIndex[paiIdx]) continue;
   var entryP={index:paiIdx, order:Number(pa.order)||0, seq:pai, rubric:pa.rubric||'', heading:pa.heading||'', photo:pa.photo||''};
   if(paPage>=0 && paPage<pageInfo.length && pageInfo[paPage]){
    if(!planByPage[paPage]) planByPage[paPage]=[];
    planByPage[paPage].push(entryP);
   } else extraPlanned.push(entryP);
  }
  for(pi=0;pi<pageInfo.length;pi++){
   var pgiP=pageInfo[pi]; if(!pgiP) continue;
   var plist=planByPage[pi]||[]; plist.sort(function(A,B){ return (A.order-B.order)||(A.seq-B.seq); });
   var freeIdx=[]; for(bi=0;bi<pgiP.blocks.length;bi++){ if(!pgiP.blocks[bi].planned) freeIdx.push(bi); }
   var usedFree=0;
   for(var kp=0;kp<plist.length;kp++){
    var itP=plist[kp]; if(placedArts[itP.index]) continue;
    if(usedFree<freeIdx.length){ tAssignBlock(pi, freeIdx[usedFree], itP.index, true, itP); usedFree++; }
    else extraPlanned.push(itP);
   }
  }
  // 3) лишние явные/плановые статьи — в свободные блоки других полос; затем круг
  var extraQueue=extraExplicit.concat(extraPlanned), freeArts=[]; for(a=0;a<nA;a++){ if(!explicitIndex[a]) freeArts.push(a); }
  var extraPos=0;
  for(pi=0;pi<pageInfo.length;pi++){
   var pgiQ=pageInfo[pi]; if(!pgiQ) continue;
   var cycPoolPos=0, freePoolPos=0;
   for(bi=0;bi<pgiQ.blocks.length;bi++){
    var blkQ=pgiQ.blocks[bi]; if(blkQ.planned) continue;
    if(extraPos<extraQueue.length){ var exQ=extraQueue[extraPos++]; tAssignBlock(pi, bi, exQ.index, true, exQ); }
    else if(hasExplicitPages){
     var pool=(explicitByPage[pi]&&explicitByPage[pi].length)?explicitByPage[pi]:null;
     if(pool && pool.length){ var pick=pool[cycPoolPos % pool.length]; cycPoolPos++; tAssignBlock(pi, bi, pick.index, false, null); }
     else if(freeArts.length){ var pick2=freeArts[freePoolPos % freeArts.length]; freePoolPos++; tAssignBlock(pi, bi, pick2, false, null); }
     else { blkQ.article=-1; blkQ.planned=false; blkQ.planEntry=null; }
    }
    else { tAssignBlock(pi, bi, (pi+blkQ.rank)%nA, false, null); }
   }
  }
  for(pi=0;pi<pageInfo.length;pi++){
   var pgi=pageInfo[pi]; if(!pgi) continue;
   for(bi=0;bi<pgi.blocks.length;bi++){
    var blk=pgi.blocks[bi];
    if(blk.article===undefined || blk.article===null || blk.article<0) continue;
    blocksByArticle[blk.article].push(blk);
    if(blk.rank===0 && !hasRank0[blk.article]){ hasRank0[blk.article]=true; primaryPage[blk.article]=pi; }
    else if(primaryPage[blk.article]<0) primaryPage[blk.article]=pi;
    if(blk.planned && blk.planEntry){
     if(blk.planEntry.explicit) explicitLines.push('Полоса статьи: статья='+(blk.article+1)+' стр='+(pi+1)+' блок='+(blk.rank+1));
     else planLines.push('План задания (ИИ): статья='+(blk.article+1)+' стр='+(pi+1)+' блок='+(blk.rank+1)+' порядок='+(blk.planEntry.order+1)+(blk.planEntry.heading?' («'+blk.planEntry.heading+'»)':''));
    }
   }
  }
  // Фото: все фото-рамки шаблона
  var allSlots=[];
  for(pi=0;pi<pagePhotoSlots.length;pi++) if(pagePhotoSlots[pi]) allSlots=allSlots.concat(pagePhotoSlots[pi]);
  var photosByArticle=cfg.articlePhotos||[], assign=[], usedSlot={}, unplaced=[];
  for(a=0;a<nA;a++) assign.push([]);
  for(a=0;a<nA;a++){
   var list=photosByArticle[a]||[], placedIdx={}, p;
   // 1) точное совпадение имени файла фото с именем картинки рамки шаблона
   for(p=0;p<list.length;p++){
    var stem=tNormStem(list[p]); if(!stem) continue;
    var best=null;
    for(var s=0;s<allSlots.length;s++){
     var slt=allSlots[s]; if(usedSlot[slt.uid]) continue;
     var ls=tNormStem(slt.link);
     if(ls && ls==stem && (!best || slt.area>best.area)) best=slt;
    }
    if(best){ usedSlot[best.uid]=true; placedIdx[p]=true; assign[a].push({slot:best, photo:list[p]}); }
   }
   // 2) остальные фото статьи — в самые крупные свободные рамки страницы её главного блока (затем других страниц статьи)
   var tryPages=[], seenPg={}, candPg=[];
   if(primaryPage[a]>=0) candPg.push(primaryPage[a]);
   var bpages=[]; for(var k=0;k<blocksByArticle[a].length;k++) bpages.push(blocksByArticle[a][k].pageIndex);
   bpages.sort(function(x,y){ return x-y; });
   for(k=0;k<bpages.length;k++) candPg.push(bpages[k]);
   for(k=0;k<candPg.length;k++){ var cx=candPg[k]; if(cx>=0 && cx<pagePhotoSlots.length && !seenPg[cx]){ seenPg[cx]=true; tryPages.push(cx); } }
   for(p=0;p<list.length;p++){
    if(placedIdx[p]) continue;
    var got=null;
    for(var tp=0;tp<tryPages.length && !got;tp++){
     var ps=pagePhotoSlots[tryPages[tp]]||[];
     for(s=0;s<ps.length;s++){ if(!usedSlot[ps[s].uid]){ got=ps[s]; break; } }
    }
    if(got){ usedSlot[got.uid]=true; assign[a].push({slot:got, photo:list[p]}); }
    else unplaced.push({article:a, photo:list[p]});
   }
  }
  // Подписи к фото: автор из поля «Автор фото» → в ближайшую рамку подписи/кредита шаблона,
  // а если рядом такой нет — новая подпись под фото (или внутри нижней части фото белым текстом).
  var captionMap={}, captionsCount=0, newOcc=[];
  function occupiedRects(pi){
   var occ=[], pgi=pageInfo[pi], oi, oj;
   if(pgi){ for(oi=0;oi<pgi.frames.length;oi++) occ.push({id:pgi.frames[oi].tf.id, rect:pgi.frames[oi].rect}); }
   var frs=pageFrames[pi]||[];
   for(oj=0;oj<frs.length;oj++){ try{ occ.push({id:frs[oj].id, rect:tRect(frs[oj].item)}); }catch(e){} }
   var ex=newOcc[pi]||[];
   for(oj=0;oj<ex.length;oj++) occ.push({id:-1, rect:ex[oj]});
   return occ;
  }
  function baseCaptionFmt(pi){
   var pgi=pageInfo[pi], best=null, oi, cf;
   if(pgi){ for(oi=0;oi<pgi.clears.length;oi++){ cf=pgi.clears[oi].fmt; if(cf && cf.size && cf.size<=12 && (!best || cf.size>best.size)) best=cf; } }
   if(best) return best;
   for(var p2=0;p2<pageInfo.length;p2++){ var pg2=pageInfo[p2]; if(!pg2) continue; for(oi=0;oi<pg2.clears.length;oi++){ cf=pg2.clears[oi].fmt; if(cf && cf.size && cf.size<=12) return cf; } }
   return null;
  }
  for(a=0;a<nA;a++){
   var asgC=assign[a]||[];
   for(i=0;i<asgC.length;i++){
    var asC=asgC[i], auC=tAuthorOf(asC.photo); if(!auC) continue;
    var pgIc=asC.slot.pageIndex, pgiC=pageInfo[pgIc], photoRect=tRect(asC.slot.item);
    var bestCl=null, bestD=1e18;
    if(pgiC){
     for(var ciC=0;ciC<pgiC.clears.length;ciC++){
      var clC=pgiC.clears[ciC]; if(clC.usedCaption) continue;
      var dC=tRectDist(clC.rect, photoRect);
      if(dC<bestD){ bestD=dC; bestCl=clC; }
     }
    }
    if(bestCl && bestD<=tMm(8)){
     bestCl.usedCaption=true;
     captionMap[pgIc+'_'+bestCl.frame.id]={article:a, photo:asC.photo, text:auC};
    } else {
     var pgC=d.pages[pgIc], fmtB=baseCaptionFmt(pgIc), capSize=(fmtB&&fmtB.size&&fmtB.size<=12)?fmtB.size:8;
     if(capSize<7) capSize=7; if(capSize>10) capSize=10;
     var photoW=(photoRect[3]-photoRect[1])/72*25.4;
     var capH=tMm(tCaptionHeightMM(auC, photoW, capSize));
     var pos=tFindCaptionRect(pgC, photoRect, capH, occupiedRects(pgIc), asC.slot.item.id);
     var fNew={style:(fmtB?fmtB.style:null),font:(fmtB?fmtB.font:null),fontStyle:(fmtB?fmtB.fontStyle:null),size:capSize,fill:(fmtB?fmtB.fill:null),tracking:(fmtB?fmtB.tracking:null),justification:Justification.LEFT_ALIGN,hyphenation:false};
     if(pos.inside){ try{ fNew.fill=d.swatches.itemByName('Paper'); }catch(e){} }
     var newTf=pgC.textFrames.add(); newTf.geometricBounds=pos.rect; newTf.textFramePreferences.ignoreWrap=true;
     try{ newTf.textFramePreferences.insetSpacing=[0,0,0,0]; }catch(e){}
     trace('template fill: new caption for '+tBaseName(asC.photo)+' on page '+(pgIc+1));
     tFillCaptionStory(newTf.parentStory, auC, fNew, d, 'Статья '+(a+1)+', подпись к фото (стр. '+(pgIc+1)+')', warnings);
     if(!newOcc[pgIc]) newOcc[pgIc]=[];
     newOcc[pgIc].push(pos.rect);
     captionsCount++;
     auxLines.push('Служебный текст: id='+newTf.id+' стр='+(pgIc+1)+' статья='+(a+1)+' вид=подпись фото='+asC.photo);
    }
   }
  }
  // Замена текстов
  for(pi=0;pi<pageInfo.length;pi++){
   var pgi2=pageInfo[pi]; if(!pgi2) continue;
   var pagePlaced=pageArts[pi]||[];
   for(bi=0;bi<pgi2.blocks.length;bi++){
    var blk2=pgi2.blocks[bi], artIdx=blk2.article, art2=articles[artIdx]||{};
    if(artIdx===undefined || artIdx===null || artIdx<0){
     // полоса без статей (все статьи закреплены за другими полосами) — очищаем блок
     try{ if(blk2.titleFrame) blk2.titleFrame.parentStory.contents=''; }catch(e){}
     try{ if(blk2.leadFrame) blk2.leadFrame.parentStory.contents=''; }catch(e){}
     try{ blk2.story.contents=''; }catch(e){}
     auxLines.push('Служебный текст: id='+(blk2.anchorFrame?blk2.anchorFrame.id:0)+' стр='+(pi+1)+' статья=0 вид=очистка');
     continue;
    }
    trace('template fill: block '+bi+' on page '+(pi+1)+' -> article '+(artIdx+1));
    tFillBlock(d, {titleFrame:blk2.titleFrame, leadFrame:blk2.leadFrame, bodyStory:blk2.story, titleFmt:blk2.titleFmt, leadFmt:blk2.leadFmt, bodyFmt:blk2.bodyFmt}, art2, artIdx, pi, warnings);
    slotLines.push('Блок статьи: статья='+(artIdx+1)+' стр='+(pi+1)+' заголовок='+(blk2.titleFrame?blk2.titleFrame.id:0)+' текст='+(blk2.anchorFrame?blk2.anchorFrame.id:0)+' лид='+(blk2.leadFrame?blk2.leadFrame.id:0));
   }
   // дополнительные заголовки (рубрики, карточки)
   for(var aj=0;aj<pgi2.aux.length;aj++){
    var ax=pgi2.aux[aj], axArt=-1;
    if(hasExplicitPages){ if(pagePlaced.length) axArt=pagePlaced[aj % pagePlaced.length]; }
    else axArt=(pi+pgi2.blocks.length+aj)%nA;
    if(axArt<0){
     if(tApplyAux(d, {page:pi, id:ax.frame.id, kind:'clear'}, {}, warnings, 0, ax.fmt))
      auxLines.push('Служебный текст: id='+ax.frame.id+' стр='+(pi+1)+' статья=0 вид=очистка');
     continue;
    }
    var axArtObj=articles[axArt]||{};
    if(tApplyAux(d, {page:pi, id:ax.frame.id, kind:'heading'}, axArtObj, warnings, axArt, ax.fmt))
     auxLines.push('Служебный текст: id='+ax.frame.id+' стр='+(pi+1)+' статья='+(axArt+1)+' вид=заголовок');
   }
   // цитаты
   for(var qj=0;qj<pgi2.quotes.length;qj++){
    var qt=pgi2.quotes[qj], qArt=-1;
    if(hasExplicitPages){ if(pagePlaced.length) qArt=pagePlaced[qj % pagePlaced.length]; }
    else qArt=(pi+qj)%nA;
    if(qArt<0){
     if(tApplyAux(d, {page:pi, id:qt.frame.id, kind:'clear'}, {}, warnings, 0, qt.fmt))
      auxLines.push('Служебный текст: id='+qt.frame.id+' стр='+(pi+1)+' статья=0 вид=очистка');
     continue;
    }
    var qArtObj=articles[qArt]||{};
    if(tApplyAux(d, {page:pi, id:qt.frame.id, kind:'quote', index:qj}, qArtObj, warnings, qArt, qt.fmt)){
     quoteCount++;
     auxLines.push('Служебный текст: id='+qt.frame.id+' стр='+(pi+1)+' статья='+(qArt+1)+' вид=цитата номер='+qj);
    }
   }
   // подписи к фото (автор из поля «Автор фото») — в рамки подписей шаблона; остальные подписи/имена очищаем
   for(var cj=0;cj<pgi2.clears.length;cj++){
    var cl=pgi2.clears[cj], ck=pi+'_'+cl.frame.id;
    if(captionMap[ck]){
     var cm=captionMap[ck];
     tFillCaptionStory(cl.story, cm.text, cl.fmt, d, 'Статья '+(cm.article+1)+', подпись к фото (стр. '+(pi+1)+')', warnings);
     captionsCount++;
     auxLines.push('Служебный текст: id='+cl.frame.id+' стр='+(pi+1)+' статья='+(cm.article+1)+' вид=подпись фото='+cm.photo);
    } else {
     try{ cl.story.contents=''; }catch(e){}
     auxLines.push('Служебный текст: id='+cl.frame.id+' стр='+(pi+1)+' статья=0 вид=очистка');
    }
   }
  }
  // Размещение фото
  for(a=0;a<nA;a++){
   var asg=assign[a]||[];
   for(i=0;i<asg.length;i++){
    var as=asg[i];
    if(placeWithSatellites(as.slot.item, as.slot.linkKey, as.slot.pageIndex, as.photo, 'Статья '+(a+1))){
     photosPlaced++;
     mapLines.push('Статья '+(a+1)+', стр. '+(as.slot.pageIndex+1)+', рамка '+as.slot.item.id+' ← '+as.photo);
    }
   }
  }
  for(var up=0;up<unplaced.length;up++) warnings.push('Статья '+(unplaced[up].article+1)+': фото «'+tBaseName(unplaced[up].photo)+'» не размещено — на страницах шаблона для статьи не осталось свободных фото-рамок');
  // Шрифты и ссылки
  try{
   var missFonts=[];
   for(i=0;i<d.fonts.length;i++){
    var fo=d.fonts[i];
    if(fo.status!=FontStatus.INSTALLED){ var fn=String(fo.name).replace(/\t/g,' '); if(missFonts.join('|').indexOf(fn)<0) missFonts.push(fn); }
   }
   if(missFonts.length) warnings.push('Шрифты шаблона не установлены в системе ('+missFonts.length+'): '+missFonts.join(', ')+'. Папка Document fonts скопирована в templates проекта и в папку выпуска — при открытии выпуска в InDesign шрифты подключатся автоматически; на превью и в PDF при генерации может использоваться замена шрифтов.');
  }catch(e){}
  try{ for(i=0;i<d.links.length;i++){ var lk=d.links[i]; if(!tLinkOk(lk)) warnings.push('Ссылка шаблона не найдена: '+lk.name); } }catch(e){}
  // Номер и дата выпуска из задания/плана ИИ: шапка, колонтитулы на мастер-страницах, «Номер подписан …»
  var issueLines=[];
  if(cfg.issueInfo){
   try{ tApplyIssue(d, cfg.issueInfo, issueLines); }catch(eI){ warnings.push('Выпуск: не удалось обновить номер/дату в шаблоне ('+eI+')'); }
  }
  d.recompose();
  trace('template fill: save INDD'); d.save(File(base+'.indd'));
  trace('template fill: export IDML'); d.exportFile(ExportFormat.INDESIGN_MARKUP,File(base+'.idml'));
  trace('template fill: export PDF'); d.exportFile(ExportFormat.PDF_TYPE,File(base+'.pdf'),false);
  trace('template fill: previews'); tExportPreviews(d);
  var pagePairs=[];
  for(a=0;a<nA;a++){
   var fp=-1;
   for(pi=0;pi<pageInfo.length && fp<0;pi++){
    var pgi3=pageInfo[pi]; if(!pgi3) continue;
    for(bi=0;bi<pgi3.blocks.length;bi++) if(pgi3.blocks[bi].article===a){ fp=pi; break; }
   }
   pagePairs.push((a+1)+'→'+((fp>=0?fp:a)+1));
  }
  var rep='Страниц: '+d.pages.length+'; разворотов: '+d.spreads.length+'; фото: '+photosPlaced+'; подписей: '+captionsCount+'; цитат: '+quoteCount+'; статей: '+nA+'\n';
  if(cfg.photoStyle=='bw') rep+='Стиль фото: чёрно-белый (как в шаблоне) — фото статей переведены в ч/б\n';
  rep+=(warnings.length?warnings.join('\n'):'Базовая проверка: замечаний нет')+'\n';
  rep+='Соответствие статей страницам: '+pagePairs.join(', ')+'\n';
  if(mapLines.length) rep+='Размещение фото по рамкам шаблона:\n'+mapLines.join('\n')+'\n';
  if(slotLines.length) rep+=slotLines.join('\n')+'\n';
  if(auxLines.length) rep+=auxLines.join('\n')+'\n';
  if(explicitLines.length) rep+='Распределение по номерам полос:\n'+explicitLines.join('\n')+'\n';
  if(planLines.length) rep+=planLines.join('\n')+'\n';
  if(issueLines.length) rep+='Номер и дата выпуска в шаблоне: заменено записей: '+issueLines.length+'\n'+issueLines.join('\n')+'\n';
  return rep;
 } finally { trace('template fill: close document'); if(d && d.isValid) d.close(SaveOptions.NO); }
}
trace('start template fill engine');
return main();
