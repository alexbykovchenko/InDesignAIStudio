// Чтение текста статей из готового INDD (импорт ручных правок обратно в проект).
// Скрипт открывает файл скрытно, разбирает истории по стилям абзацев «Studio … N»
// и возвращает записи, разделённые \u001e (статьи) и \u001f (поля).
// Формат записи: A <n> [T <заголовок>] [D <подзаголовок>] [M] P <k> (S|B <абзац>)*k Q <m> (<цитата>)*m
function _ieClean(s){
 return String(s==null?'':s).replace(/\u00A0/g,' ').replace(/[\r\n\t]+/g,' ').replace(/ {2,}/g,' ').replace(/^ +| +$/g,'');
}
function _ieFix(s){ return String(s==null?'':s).replace(/[\u001e\u001f]/g,' '); }
function main(){
 var d=app.open(File(cfg.file),false), recs=[], err='';
 try{
  var i, j, k, st, p, nm, m, txt, pi;
  var arts={};
  function ensure(n){ n=String(n); if(!arts[n]) arts[n]={n:n,title:null,deck:null,hasMain:false,main:[],quotes:[]}; return arts[n]; }
  function pageInfo(story){
   var pg=99999, top=999999, left=999999;
   try{
    if(story.textContainers.length){
     var c=story.textContainers[0];
     try{ if(c.parentPage && c.parentPage.isValid) pg=c.parentPage.documentOffset; }catch(e){}
     try{ var gb=c.geometricBounds; top=gb[0]; left=gb[1]; }catch(e){}
    }
   }catch(e){}
   return {pg:pg, top:top, left:left};
  }
  var rx=/^Studio\s+(Title|Deck|Lead|Body|Subhead|Quote|Kicker|Footer)(?:\s+(\d+))?\s*$/i;
  for(i=0;i<d.stories.length;i++){
   st=d.stories[i];
   var paras=[];
   for(j=0;j<st.paragraphs.length;j++){
    p=st.paragraphs[j]; nm=''; try{ nm=String(p.appliedParagraphStyle.name); }catch(e){}
    txt=''; try{ txt=String(p.contents); }catch(e){}
    m=rx.exec(nm); var r=m?m[1].toLowerCase():''; var num=(m&&m[2])?m[2]:'';
    paras.push({role:r,num:num,text:_ieClean(txt)});
   }
   if(!paras.length) continue;
   var mainNums={}, hasMain=false, hasTitle=false, hasDeck=false, hasQuote=false;
   for(j=0;j<paras.length;j++){
    var pr=paras[j].role;
    if(pr=='lead'||pr=='body'||pr=='subhead'){ if(paras[j].num){ mainNums[paras[j].num]=true; hasMain=true; } }
    else if(pr=='title'&&paras[j].num) hasTitle=true;
    else if(pr=='deck'&&paras[j].num) hasDeck=true;
    else if(pr=='quote'&&paras[j].num) hasQuote=true;
   }
   pi=pageInfo(st);
   if(hasMain){
    for(var num2 in mainNums){
     var e=ensure(num2); e.hasMain=true; e.main.push({pg:pi.pg,top:pi.top,left:pi.left,paras:paras.slice(0)});
    }
   } else if(hasTitle){
    for(j=0;j<paras.length;j++) if(paras[j].role=='title'&&paras[j].num){
     var e2=ensure(paras[j].num), t=[];
     for(k=0;k<paras.length;k++) if(paras[k].text) t.push(paras[k].text);
     if(e2.title===null) e2.title=t.join(' ');
    }
   } else if(hasDeck){
    for(j=0;j<paras.length;j++) if(paras[j].role=='deck'&&paras[j].num){
     var e3=ensure(paras[j].num), dt=[];
     for(k=0;k<paras.length;k++) if(paras[k].text) dt.push(paras[k].text);
     if(e3.deck===null) e3.deck=dt.join(' ');
    }
   } else if(hasQuote){
    var qn='';
    for(j=0;j<paras.length;j++) if(paras[j].role=='quote'&&paras[j].num){ qn=paras[j].num; break; }
    if(qn){ var e4=ensure(qn); e4.quotes.push({pg:pi.pg,top:pi.top,left:pi.left,order:i,paras:paras.slice(0)}); }
   }
  }
  var nums=[]; for(var key in arts) nums.push(parseInt(key,10));
  nums.sort(function(x,y){return x-y;});
  for(i=0;i<nums.length;i++){
   var a=arts[String(nums[i])];
   a.main.sort(function(x,y){return x.pg-y.pg || x.top-y.top || x.left-y.left;});
   a.quotes.sort(function(x,y){return x.pg-y.pg || x.top-y.top || x.left-y.left || x.order-y.order;});
   var rec=['A',String(nums[i])];
   if(a.title!==null) rec.push('T',_ieFix(a.title));
   if(a.deck!==null) rec.push('D',_ieFix(a.deck));
   if(a.hasMain){
    rec.push('M');
    var pl=[];
    for(j=0;j<a.main.length;j++) for(k=0;k<a.main[j].paras.length;k++){
     var pp=a.main[j].paras[k];
     if(pp.text) pl.push([pp.role=='subhead'?'S':'B',_ieFix(pp.text)]);
    }
    rec.push('P',String(pl.length));
    for(j=0;j<pl.length;j++) rec.push(pl[j][0],pl[j][1]);
   }
   var ql=[];
   for(j=0;j<a.quotes.length;j++) for(k=0;k<a.quotes[j].paras.length;k++){ var qq=a.quotes[j].paras[k]; if(qq.text) ql.push(_ieFix(qq.text)); }
   rec.push('Q',String(ql.length));
   for(j=0;j<ql.length;j++) rec.push(ql[j]);
   recs.push(rec.join('\u001f'));
  }
  return recs.join('\u001e');
 } finally { if(d.isValid) d.close(SaveOptions.NO); }
}
return main();
