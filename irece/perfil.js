(function(){
var P=window.__PERFIL;if(!P)return;
var TODAS=['Serrinha','Jacobina','Irecê','Feira de Santana'];
var outras=P.bases.length<3?TODAS.filter(function(b){return P.bases.indexOf(b)<0}):[];
var emPainel=/painel\.html/.test(location.pathname)||!!document.querySelector('nav.tabs [data-t=fat]');
function txt(){
  var w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT),n,R=[];
  if(P.bases.length<3){var nm=P.nome;R=[[/as tr[êe]s bases de linha morta/g,'a base '+nm],[/as quatro bases da Bahia/g,'a base '+nm],[/\b3 bases\b/g,nm],[/Serrinha, Jacobina e Irec[êe]/g,nm],[/Bahia \(4 bases\)/g,nm.toUpperCase()],[/(a base \S+) implantaram/g,'$1 implantou'],[/(a base \S+) produziram/g,'$1 produziu']]}
  while(n=w.nextNode()){var v=n.nodeValue,o=v;R.forEach(function(r){v=v.replace(r[0],r[1])});if((!P.fin||P.fat===false)&&n.parentNode&&n.parentNode.id==='lead')v=v.replace(/ No faturamento.*$/,'');if(v!==o)n.nodeValue=v}
}
function limpa(){txt();
  if(!P.fin||P.fat===false){
    document.querySelectorAll('[data-t=fat],[data-p=fat],#rFat').forEach(function(e){e.remove()});
  }
  if(outras.length){
    document.querySelectorAll('button,.chip').forEach(function(b){
      var t=(b.textContent||'').trim();
      if(outras.some(function(o){return t===o||t.indexOf(o+' (')===0||t==='Feira'&&o==='Feira de Santana'})||/^(Todas as bases|3 bases|Todas \(Bahia\)|Todas \(4 bases\)|← Ranking geral Mariuá)/.test(t))b.style.display='none';
    });
    document.querySelectorAll('tr').forEach(function(r){
      var c=r.cells&&r.cells[0];if(!c)return;var t=(c.textContent||'').trim();
      if(outras.indexOf(t)>=0)r.style.display='none';
    });
  }
}
var tm=null;new MutationObserver(function(){clearTimeout(tm);tm=setTimeout(limpa,30)}).observe(document.documentElement,{childList:true,subtree:true});
limpa();
if(!emPainel){
  var h=document.createElement('div');
  h.style.cssText='font:500 12px system-ui;letter-spacing:.04em;text-transform:uppercase;color:#fff;background:#2f6fd6;display:inline-block;padding:3px 9px;border-radius:6px;margin:0 0 6px';
  h.textContent='Acesso: '+P.nome;
  var w=document.querySelector('.wrap')||document.body;w.insertBefore(h,w.firstChild);
}
})();
/* 12/12 14h20 (Alecio): permissão de FATURAMENTO – quem não tem (fin=false) não vê nenhum valor em R$ nem faturamento,
   em nenhuma aba, captura, impressão, PDF, Excel ou cópia. */
(function(){
var P=window.__PERFIL;if(!P||P.fin)return;
var RX=/R\$\s*-?\(?\s*[\d.]+(?:,\d+)?\)?/g,MK='R$ ••••',HX=/R\$|valor|fatur|medid|saldo a medir|perdido|custo/i;
function mascara(){
  var w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT),n;
  while(n=w.nextNode()){var v=n.nodeValue;if(v.indexOf('R$')>=0&&/\d/.test(v)){var o=v.replace(RX,MK);if(o!==v)n.nodeValue=o}}
  document.querySelectorAll('table').forEach(function(t){var hr=t.tHead&&t.tHead.rows[t.tHead.rows.length-1]||t.rows[0];if(!hr)return;
    var col=[];[].forEach.call(hr.cells,function(c,i){if(HX.test(c.textContent||''))col.push(i)});if(!col.length)return;
    [].forEach.call(t.rows,function(r){if(r===hr)return;col.forEach(function(i){var c=r.cells[i];if(c&&/\d/.test(c.textContent)&&c.textContent.indexOf('••••')<0)c.textContent='••••'})})});
}
var tm=null;new MutationObserver(function(){clearTimeout(tm);tm=setTimeout(mascara,40)}).observe(document.documentElement,{childList:true,subtree:true,characterData:true});
document.addEventListener('DOMContentLoaded',mascara);setTimeout(mascara,500);
var mkS=function(v){return typeof v==='string'?v.replace(RX,MK):v};
function wrapCopy(){var o=window.__copyExcel;if(!o||o.__sf)return;var f=function(tit,head,rows,tot,fonte){var c=(head||[]).map(function(h){return HX.test(String(h))});var m=function(r){return (r||[]).map(function(v,i){return c[i]&&typeof v==='number'?'':mkS(v)})};return o.call(this,tit,head,(rows||[]).map(m),tot?m(tot):tot,fonte)};f.__sf=1;window.__copyExcel=f}
function wrapXls(){var o=window.__xlsStyle;if(!o||o.__sf)return;var f=function(X,wb){try{(wb.SheetNames||[]).forEach(function(n){var ws=wb.Sheets[n];if(!ws||!ws['!ref'])return;var R=X.utils.decode_range(ws['!ref']);var hc={};
  for(var r=R.s.r;r<=Math.min(R.e.r,R.s.r+8);r++)for(var c=R.s.c;c<=R.e.c;c++){var x=ws[X.utils.encode_cell({r:r,c:c})];if(x&&x.t==='s'&&HX.test(String(x.v)))hc[c]=1}
  for(var r=R.s.r;r<=R.e.r;r++)for(var c=R.s.c;c<=R.e.c;c++){var a=X.utils.encode_cell({r:r,c:c}),x=ws[a];if(!x)continue;
   if(x.t==='n'&&(hc[c]||/R\$/.test(x.z||''))){ws[a]={t:'s',v:'••••'}}else if(x.t==='s'&&x.v&&String(x.v).indexOf('R$')>=0){x.v=mkS(String(x.v))}}})}catch(e){}return o.apply(this,arguments)};f.__sf=1;window.__xlsStyle=f}
wrapCopy();wrapXls();setTimeout(function(){wrapCopy();wrapXls()},800);
})();
