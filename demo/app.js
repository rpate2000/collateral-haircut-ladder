const baseline={day:119,requirement:200,addon:2,shock:3,cap:23,exclude:false};
const stress={day:119,requirement:200,addon:8,shock:15,cap:23,exclude:true};
const names={day:'Observation day',requirement:'Requirement',addon:'Additional haircut',shock:'Credit and equity price shock',cap:'Issuer cap',exclude:'Exclude listed equities'};
const labels=['Gross marked value','Eligible after haircut','Recognized after issuer cap','Surplus / shortfall'];
const rates=[.03,.05,.12,.24,.08];
const $=id=>document.getElementById(id);
const mil=new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
const f=v=>(v<0?'−':'')+'$'+mil.format(Math.abs(v)/1e6)+'M';
const pct=(x,max)=>Math.max(0,Math.min(100,100*x/max));
function evaluate(p){
  let gross=0;
  const elig=Array(5).fill(0);
  MARKS[p.day].forEach((c,k)=>{
    const value=c/100, a=Math.floor(k/5);
    gross+=value;
    if(!(p.exclude&&a===3))elig[k%5]+=value*(a===2||a===3?1-p.shock/100:1)*(1-Math.min(.95,rates[a]+p.addon/100));
  });
  const cap=p.requirement*1e6*p.cap/100;
  const recognized=elig.map(x=>Math.min(x,cap));
  const sum=a=>a.reduce((x,y)=>x+y,0);
  return {v:[gross,sum(elig),sum(recognized),sum(recognized)-p.requirement*1e6],elig,recognized,cap,req:p.requirement*1e6};
}
function el(tag,txt,cls){let n=document.createElement(tag);if(txt!==undefined)n.textContent=txt;if(cls)n.className=cls;return n;}
function row(name,value,total,max,target,note){
  const li=el('li'),h=el('div',undefined,'mark-label');
  h.append(el('strong',name),el('span',note||f(value)));
  const t=el('div',undefined,'track'),b=el('span',undefined,'bar');b.style.width=pct(value,max)+'%';t.append(b);
  if(total>value+.005){let m=el('span',undefined,'bar removed');m.style.left=pct(value,max)+'%';m.style.width=pct(total-value,max)+'%';t.append(m);}
  if(target!==null){let a=el('span',undefined,'target');a.style.left=Math.min(99.8,pct(target,max))+'%';t.append(a);}
  t.setAttribute('aria-hidden','true');li.append(h,t);return li;
}
let current=baseline,before=evaluate(baseline);
function paint(next,reason,restored=false){
  const nextResult=evaluate(next);
  $('dayvalue').textContent=next.day;
  const isFirst=reason==='Baseline';
  $('status').textContent=reason+(isFirst?' · frozen workbook baseline.':restored?' · compared with the prior view.':' · previous view → current view.');
  $('delta').replaceChildren(...labels.map((label,i)=>{
    const n=el('div'), d=nextResult.v[i]-before.v[i];
    const same=Math.abs(d)<.005;
    const value=isFirst?f(nextResult.v[i]):f(before.v[i])+' → '+f(nextResult.v[i])+' · '+(same?'unchanged':(d>0?'+':'')+f(d));
    n.append(el('dt',label),el('dd',value));return n;
  }));
  const [g,e,r,s]=nextResult.v, max=Math.max(g,nextResult.req);
  $('water').replaceChildren(row('Gross snapshot marks',g,g,max,nextResult.req),row('After valuation and haircut',e,g,max,nextResult.req,f(e)+' · '+f(g-e)+' removed'),row('After issuer cap',r,e,max,nextResult.req,f(r)+' · '+f(e-r)+' removed'),row('Collateral requirement',nextResult.req,nextResult.req,max,null,f(nextResult.req)),el('li',(s>=0?'Surplus: ':'Shortfall: ')+f(Math.abs(s))));
  const poolMax=Math.max(...nextResult.elig,1);
  $('pools').replaceChildren(...nextResult.elig.map((x,i)=>row('Pool '+String.fromCharCode(65+i),nextResult.recognized[i],x,poolMax,null,f(nextResult.recognized[i])+' recognized / '+f(x)+' eligible')));
  current=next;before=nextResult;
}
function inputs(p){for(const [k,v] of Object.entries(p))if(k==='exclude')$(k).checked=v;else $(k).value=v;}
Object.keys(names).forEach(k=>$(k).addEventListener('input',()=>{
  const inp=$(k);
  if(k!=='exclude'&&(!inp.value||!inp.validity.valid))return;
  const val=k==='exclude'?inp.checked:+inp.value;
  if(val===current[k])return;
  const show=v=>k==='exclude'?(v?'yes':'no'):String(v)+(k==='requirement'?'M USD':k==='addon'?' pp':k==='cap'||k==='shock'?'%':'');
  paint({...current,[k]:val},(k==='day'?'Scope/filter: ':'Scenario/policy: ')+names[k]+' '+show(current[k])+' → '+show(val));
}));
$('stress').onclick=()=>{const next={...current,addon:stress.addon,shock:stress.shock,exclude:true};inputs(next);paint(next,'Scenario/policy: combined stress (8 pp, 15% shock, equity excluded)');};
$('reset').onclick=()=>{inputs(baseline);paint({...baseline},'Baseline restored',true);};
$('export').onclick=()=>{
 const a=document.createElement('a'),header='issuer_pool,day,requirement_usd,extra_haircut_pp,price_shock_pct,issuer_cap_pct,equity_excluded,eligible_usd,recognized_usd';
 const rows=before.elig.map((v,i)=>['Pool '+String.fromCharCode(65+i),current.day,before.req,current.addon,current.shock,current.cap,current.exclude,v.toFixed(6),before.recognized[i].toFixed(6)].join(','));
 const url=URL.createObjectURL(new Blob([[header,...rows].join('\n')+'\n'],{type:'text/csv'}));a.href=url;a.download='issuer-evidence.csv';a.click();setTimeout(()=>URL.revokeObjectURL(url),2000);
};
paint(baseline,'Baseline');
