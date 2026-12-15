// Shared ranking and prize logic for the site and the admin page. Reads the global D (Sheet data).
const L=(()=>{
const n=v=>parseFloat(v)||0,has=v=>v!==undefined&&v!==null&&v!=="",O=v=>has(v)?n(v):999;
const SING=[25,20,15,10,5],OV=[50,45,40,35,30,25,20,15,10,5];
const cbRow=(r,p)=>(D.Countback||[]).find(x=>String(x.Round)===String(r)&&x.Player===p)||{};
const key=x=>[x.t,x.b,x.l6,x.l3,x.o].join("|");
function dayRows(r){return (D.Scores||[]).filter(s=>s.Round==r).map(s=>{const c=cbRow(r,s.Player),f=n(s.StablefordF9),b=n(s.StablefordB9);return{name:s.Player,f,b,t:f+b,l6:n(c.Last6),l3:n(c.Last3),o:O(c.Order),fo:O(c.F9Order),bo:O(c.B9Order)}})}
// daily order: total, then back 9, then last 6, then last 3, then manual order
function dayRank(r){const a=dayRows(r).sort((x,y)=>y.t-x.t||y.b-x.b||y.l6-x.l6||y.l3-x.l3||x.o-y.o);a.forEach((x,i)=>x.pos=i+1);return a}
function best(r,k,ok){const a=dayRows(r);if(!a.length)return null;const m=Math.max(...a.map(x=>x[k])),t=a.filter(x=>x[k]===m).sort((x,y)=>x[ok]-y[ok]);return{name:t[0].name,val:m,tie:t.length>1,open:t.length>1&&t[0][ok]===t[1][ok],names:t.map(x=>x.name)}}
// overall order: total, then latest round total, back 9, front 9, then manual order
function overall(upTo){const rs=[...new Set((D.Scores||[]).map(s=>String(s.Round)))].filter(r=>upTo===undefined||+r<=upTo).sort((a,b)=>a-b);if(!rs.length)return[];
 const last=rs[rs.length-1],tot={};(D.Scores||[]).filter(s=>rs.includes(String(s.Round))).forEach(s=>tot[s.Player]=(tot[s.Player]||0)+n(s.StablefordF9)+n(s.StablefordB9));
 const lr=Object.fromEntries(dayRows(last).map(x=>[x.name,x]));
 const a=Object.keys(tot).map(name=>{const l=lr[name]||{t:0,b:0,f:0};return{name,total:tot[name],lt:l.t,lb:l.b,lf:l.f,o:O(cbRow("Overall",name).Order)}}).sort((x,y)=>y.total-x.total||y.lt-x.lt||y.lb-x.lb||y.lf-x.lf||x.o-y.o);a.forEach((x,i)=>x.pos=i+1);return a}
const isSing=r=>{const R=(D.Rounds||[]).find(x=>x.Round==r);return String(r)==="4"||/singles/i.test((R&&R.Format)||"")};
const pairList=r=>{const o=[];(D.Matches||[]).filter(m=>m.Round==r).forEach(m=>{o.push(m.Highgate,m.Lodge)});return o};
const pairRank=r=>(D.PairScores||[]).filter(x=>x.Round==r&&has(x.Score)).map(x=>({pair:x.Pair,s:n(x.Score),o:O(x.Order)})).sort((a,b)=>b.s-a.s||a.o-b.o);
function prizes(){
 const tot={},add=(nm,a)=>{tot[nm]=(tot[nm]||0)+a},np=(D.Players||[]).length;
 const rounds=(D.Rounds||[]).map(R=>{const r=R.Round,rows=dayRank(r),e={round:r,course:R.Course,done:np>0&&rows.length>=np,places:[],pairs:[],f9:null,b9:null,flags:[],singles:isSing(r)};
  if(!e.done)return e;
  rows.slice(0,5).forEach((x,i)=>{e.places.push({name:x.name,amt:SING[i],pts:x.t,pos:i+1});add(x.name,SING[i])});
  if([0,1,2,3,4].some(i=>rows[i+1]&&key(rows[i])===key(rows[i+1])))e.flags.push("Tie in the top 5 needs countback");
  [["f","fo","f9","front"],["b","bo","b9","back"]].forEach(([k,ok,nm,w])=>{const x=best(r,k,ok);e[nm]=x;add(x.name,5);if(x.open)e.flags.push("Tie for the "+w+" 9 prize needs countback")});
  if(!e.singles){const pr=pairRank(r);
   if(pr.length>=2&&pr.length>=pairList(r).length){[[0,20],[1,10]].forEach(([i,a])=>{pr[i].pair.split(" & ").forEach(nm=>add(nm,a));e.pairs.push({pair:pr[i].pair,amt:a,pos:i+1})});
    if([0,1].some(i=>pr[i+1]&&pr[i].s===pr[i+1].s&&pr[i].o===pr[i+1].o))e.flags.push("Tie between pairs needs countback")}}
  return e});
 const ov=overall(),oe={done:rounds.length>0&&rounds.every(r=>r.done),list:[],flags:[]};
 if(oe.done){const k=x=>[x.total,x.lt,x.lb,x.lf,x.o].join("|");
  ov.forEach((x,i)=>{const a=i<10?OV[i]:(i===ov.length-1?5:0);if(a){oe.list.push({name:x.name,pos:i+1,pts:x.total,amt:a});add(x.name,a)}
   if(ov[i+1]&&k(x)===k(ov[i+1])&&(i<10||i+1>=ov.length-1)&&!oe.flags.length)oe.flags.push("Tie in the overall prizes needs countback")})}
 return{rounds,overall:oe,tot}}
return{dayRows,dayRank,best,overall,isSing,pairList,pairRank,prizes,cbRow,SING,OV};
})();
