/* ChemInsight Studio Web
   Versión web inspirada en el notebook de Colab del usuario.
   Cálculos principales en navegador: lectura robusta, detección, preprocesado, PCA, PLS-DA, LOO, VIP, ranking y exportación.
*/

const $ = (id) => document.getElementById(id);
let state = {
  workbook: null, rawRows: null, Xraw: null, samples: [], features: [], groups: [], detection: null, results: null
};

const EPS = 1e-12;

function setStatus(msg, type='idle') { const el=$('status'); el.textContent=msg; el.className=`status ${type}`; }
function sleep(ms=30){ return new Promise(resolve=>setTimeout(resolve, ms)); }
function resetProgress(){
  const panel=$('analysisProgress'); if(!panel) return;
  panel.classList.remove('hidden'); $('progressBar').style.width='0%'; $('progressPct').textContent='0%'; $('progressText').textContent='Preparando análisis.'; $('progressLog').innerHTML='';
}
function updateProgress(pct, text){
  const panel=$('analysisProgress'); if(!panel) return;
  panel.classList.remove('hidden');
  const safe=Math.max(0, Math.min(100, Math.round(pct)));
  $('progressBar').style.width=safe+'%'; $('progressPct').textContent=safe+'%'; $('progressText').textContent=text;
  const log=$('progressLog'); const row=document.createElement('div'); row.textContent=`${safe}% · ${text}`; log.appendChild(row); log.scrollTop=log.scrollHeight;
}
function finishProgress(text='Análisis completado.'){
  updateProgress(100, text);
}

function scrollToProgressPanel(){
  const panel=$('analysisProgress');
  if(!panel) return;
  requestAnimationFrame(()=>{
    try{ panel.scrollIntoView({behavior:'smooth', block:'start'}); }
    catch(e){ panel.scrollIntoView(true); }
  });
}

function fmt(x, d=3){ return Number.isFinite(x) ? Number(x).toFixed(d) : 'NA'; }
function escapeHtml(s){ return String(s).replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m])); }
function mean(a){ const v=a.filter(Number.isFinite); return v.length? v.reduce((x,y)=>x+y,0)/v.length : NaN; }
function median(a){ const v=a.filter(Number.isFinite).sort((x,y)=>x-y); if(!v.length) return NaN; const m=Math.floor(v.length/2); return v.length%2?v[m]:(v[m-1]+v[m])/2; }
function quantile(a, q){ const v=a.filter(Number.isFinite).sort((x,y)=>x-y); if(!v.length) return NaN; const pos=(v.length-1)*q; const lo=Math.floor(pos), hi=Math.ceil(pos); if(lo===hi) return v[lo]; return v[lo] + (v[hi]-v[lo])*(pos-lo); }
function sd(a){ const m=mean(a); const v=a.filter(Number.isFinite); if(v.length<2) return 0; return Math.sqrt(v.reduce((s,x)=>s+(x-m)**2,0)/(v.length-1)); }
function variance(a){ const m=mean(a); const v=a.filter(Number.isFinite); if(v.length<2) return 0; return v.reduce((s,x)=>s+(x-m)**2,0)/(v.length-1); }
function sum(a){ return a.reduce((s,x)=>s+(Number.isFinite(x)?x:0),0); }
function minFinite(a){ return Math.min(...a.filter(Number.isFinite)); }
function maxFinite(a){ return Math.max(...a.filter(Number.isFinite)); }
function unique(arr){ return [...new Set(arr.map(String))]; }
function transpose(A){
  if(!Array.isArray(A) || A.length===0) return [];
  if(!Array.isArray(A[0]) || A[0].length===0) return [];
  return A[0].map((_,i)=>A.map(r=>Array.isArray(r)?r[i]:undefined));
}
function dot(a,b){
  if(!Array.isArray(a) || !Array.isArray(b)) return 0;
  let s=0; const n=Math.min(a.length,b.length);
  for(let i=0;i<n;i++){ const x=a[i], y=b[i]; if(Number.isFinite(x) && Number.isFinite(y)) s+=x*y; }
  return s;
}
function matMul(A,B){
  if(!Array.isArray(A) || !A.length) return [];
  if(!Array.isArray(B) || !B.length) return A.map(_=>[]);
  const Bt=transpose(B);
  return A.map(r=>Bt.map(c=>dot(r,c)));
}
function matVec(A,v){ return A.map(r=>dot(r,v)); }
function outer(a,b){ return a.map(x=>b.map(y=>x*y)); }
function addMat(A,B,sign=1){ return A.map((r,i)=>r.map((x,j)=>x+sign*B[i][j])); }
function norm(v){ return Math.sqrt(dot(v,v)); }
function cloneMat(A){ return A.map(r=>r.slice()); }
function zeros(r,c){ return Array.from({length:r},()=>Array(c).fill(0)); }
function identity(n){ const I=zeros(n,n); for(let i=0;i<n;i++) I[i][i]=1; return I; }
function argMax(a){ if(!Array.isArray(a) || !a.length) return 0; let k=0; for(let i=1;i<a.length;i++) if(a[i]>a[k]) k=i; return k; }

function parseNumber(x){
  if(x===null || x===undefined) return NaN;
  if(typeof x === 'number') return Number.isFinite(x)?x:NaN;
  let s=String(x).trim();
  if(!s || ['na','n/a','nd','nan','null','-','trace','tr'].includes(s.toLowerCase())) return NaN;
  if(/^-?\d{1,3}(\.\d{3})+,\d+$/.test(s)) s=s.replace(/\./g,'').replace(',','.');
  else s=s.replace(',','.');
  const v=Number(s); return Number.isFinite(v)?v:NaN;
}
function normalizeHeader(x){ return String(x).trim().toLowerCase().replace(/[_-]/g,' '); }
function makeUnique(names){ const seen={}; return names.map(n=>{ let base=String(n||'Sin_nombre').trim()||'Sin_nombre'; seen[base]=(seen[base]||0)+1; return seen[base]===1?base:`${base}__${seen[base]}`; }); }
function numericFraction(values){ const n=values.length || 1; return values.map(parseNumber).filter(Number.isFinite).length/n; }

function rowsFromSheet(workbook){
  const first = workbook.SheetNames[0];
  const ws = workbook.Sheets[first];
  return XLSX.utils.sheet_to_json(ws, {defval:null, raw:false});
}
function guessOrientation(rows){
  if(!rows.length) throw new Error('La hoja está vacía.');
  const cols=Object.keys(rows[0]); const first=cols[0]; const firstName=normalizeHeader(first);
  let numericAfter=0; for(const c of cols.slice(1)){ if(numericFraction(rows.map(r=>r[c]))>=0.70) numericAfter++; }
  const sampleLike=['sample','muestra'].some(k=>firstName.includes(k));
  const compoundLike=['library','compound','compuesto','m/z','mz'].some(k=>firstName.includes(k));
  if(sampleLike && numericAfter>=2) return 'samples_rows';
  if(compoundLike) return 'compounds_rows';
  if(rows.length > Math.max(10, cols.length*2)) return 'compounds_rows';
  return 'samples_rows';
}
function detectCompoundColumn(cols){
  const preferred=['library/id','library id','library','compound','compound name','compuesto','nombre compuesto','name','id','m/z','mz'];
  const norm=cols.map(normalizeHeader);
  for(const key of preferred){ const idx=norm.indexOf(key); if(idx>=0) return cols[idx]; }
  for(let i=0;i<cols.length;i++){ if(/library|compound|compuesto|mz|m\/z/.test(norm[i])) return cols[i]; }
  return cols[0];
}
function detectSampleColumn(cols){
  const preferred=['sample','sample name','muestra','nombre muestra','id','name']; const norm=cols.map(normalizeHeader);
  for(const key of preferred){ const idx=norm.indexOf(key); if(idx>=0) return cols[idx]; }
  return cols[0];
}
function cleanMatrix(X, features){
  const n=X.length, p=X[0]?.length||0; const keep=[];
  for(let j=0;j<p;j++){
    const col=X.map(r=>r[j]); if(col.every(v=>!Number.isFinite(v))) continue;
    const med=median(col); const filled=col.map(v=>Number.isFinite(v)?v:med); if(sd(filled)>1e-12) keep.push(j);
  }
  return {X:X.map(r=>keep.map(j=>r[j])), features:keep.map(j=>features[j])};
}
function readChemRows(rows){
  const forced=$('orientation').value; const orientation = forced==='auto' ? guessOrientation(rows) : forced;
  const cols=Object.keys(rows[0]);
  let X=[], samples=[], features=[], idCol;
  if(orientation==='compounds_rows'){
    idCol=detectCompoundColumn(cols);
    const compoundNames=makeUnique(rows.map((r,i)=>r[idCol]||`Compuesto_${i+1}`));
    const metadata=new Set([normalizeHeader(idCol),'pk','rt','retention time','cas','formula','match','similarity','score','area']);
    const sampleCols=[];
    for(const c of cols){ if(c===idCol) continue; if(metadata.has(normalizeHeader(c))) continue; if(numericFraction(rows.map(r=>r[c]))>=0.70) sampleCols.push(c); }
    if(sampleCols.length<2) throw new Error('No encuentro suficientes columnas numéricas de muestras.');
    samples=sampleCols.map(String); features=compoundNames;
    X=sampleCols.map(c=>rows.map(r=>parseNumber(r[c])));
  } else {
    idCol=detectSampleColumn(cols);
    samples=makeUnique(rows.map((r,i)=>r[idCol]||`Muestra_${i+1}`));
    const numCols=[]; for(const c of cols){ if(c===idCol) continue; if(numericFraction(rows.map(r=>r[c]))>=0.70) numCols.push(c); }
    if(numCols.length<2) throw new Error('No encuentro suficientes columnas numéricas de compuestos/variables.');
    features=makeUnique(numCols.map(String));
    X=rows.map(r=>numCols.map(c=>parseNumber(r[c])));
  }
  const cleaned=cleanMatrix(X, features); X=cleaned.X; features=cleaned.features;
  if(X.length<2 || features.length<2) throw new Error('La matriz final necesita al menos 2 muestras y 2 variables.');
  return {X, samples, features, orientation, idCol};
}

function detectDataType(X){
  const vals=X.flat().filter(Number.isFinite); if(!vals.length) throw new Error('No hay valores numéricos válidos.');
  const minVal=minFinite(vals), maxVal=maxFinite(vals), rowSums=X.map(r=>sum(r));
  const allClose=(target, rtol, atol)=>rowSums.every(s=>Math.abs(s-target)<=atol+rtol*Math.abs(target));
  const med=median(rowSums), relSd=sd(rowSums)/Math.max(Math.abs(med), EPS);
  let dtype, sampleNorm, transform, scaling, reason;
  if(minVal>=-1e-9 && maxVal<=100.0001 && allClose(100,0.01,0.5)){
    dtype='relative_percent'; sampleNorm='percent_to_proportion'; transform='arcsin_sqrt'; scaling='autoscale'; reason='Las muestras suman aproximadamente 100; se interpretan como porcentajes.';
  } else if(minVal>=-1e-9 && maxVal<=1.0001 && allClose(1,0.01,0.01)){
    dtype='relative_proportion'; sampleNorm='none'; transform='arcsin_sqrt'; scaling='autoscale'; reason='Las muestras suman aproximadamente 1; se interpretan como proporciones.';
  } else if(minVal>=-1e-9 && med>0 && relSd<0.02 && maxVal<=100.0001){
    dtype='relative_compositional'; sampleNorm='total'; transform='arcsin_sqrt'; scaling='autoscale'; reason='Las sumas por muestra son casi constantes; se interpretan como datos composicionales.';
  } else {
    dtype='absolute'; sampleNorm='none'; transform='log10'; scaling='pareto'; reason='Las muestras no parecen porcentajes/proporciones; se interpretan como valores absolutos.';
  }
  return {dtype, sampleNorm, transform, scaling, minVal, maxVal, medianRowSum:med, meanRowSum:mean(rowSums), sdRowSum:sd(rowSums), reason};
}
function getFinalPreprocessing(detection){
  let dtype=$('dataMode').value==='auto'?detection.dtype:$('dataMode').value;
  let sampleNorm=$('normalization').value==='auto'?detection.sampleNorm:$('normalization').value;
  let transform=$('transform').value==='auto'?detection.transform:$('transform').value;
  let scaling=$('scaling').value==='auto'?detection.scaling:$('scaling').value;
  if($('dataMode').value!=='auto' && $('normalization').value==='auto' && $('transform').value==='auto' && $('scaling').value==='auto'){
    if(dtype==='absolute'){ sampleNorm='none'; transform='log10'; scaling='pareto'; }
    if(dtype==='relative_percent'){ sampleNorm='percent_to_proportion'; transform='arcsin_sqrt'; scaling='autoscale'; }
    if(dtype==='relative_proportion'){ sampleNorm='none'; transform='arcsin_sqrt'; scaling='autoscale'; }
  }
  return {dtype, sampleNorm, transform, scaling};
}
function autoGroups(samples){ return samples.map(s=>{ s=String(s).trim(); if(s.includes('-')) return s.split('-')[0].trim()||'Grupo_1'; const m=s.match(/^([A-Za-z]+\d*|\d+[A-Za-z]*)/); return m?m[1]:'Grupo_1'; }); }

class Preprocessor{
  constructor(opts){ this.sampleNorm=opts.sampleNorm; this.transform=opts.transform; this.scaling=opts.scaling; }
  fitTransform(X){ this.fit(X); return this.transformMatrix(X); }
  fit(X){
    if(!Array.isArray(X) || !X.length || !Array.isArray(X[0]) || !X[0].length) throw new Error('La matriz de entrada está vacía o no tiene suficientes columnas numéricas. Revisa la hoja, la orientación o los encabezados.');
    let A=this.sampleNormalize(cloneMat(X)); A=this.applyTransform(A);
    if(!A.length || !A[0] || !A[0].length) throw new Error('La matriz queda vacía tras el preprocesado. Revisa normalización/transformación.');
    const p=A[0].length; this.impute=[];
    for(let j=0;j<p;j++){ const col=A.map(r=>r[j]); this.impute[j]=median(col); for(let i=0;i<A.length;i++) if(!Number.isFinite(A[i][j])) A[i][j]=this.impute[j]; }
    this.center=[]; this.scale=[];
    for(let j=0;j<p;j++){ const col=A.map(r=>r[j]); const m=mean(col); const s=sd(col)||1; this.center[j]=(this.scaling==='none')?0:m; if(this.scaling==='autoscale') this.scale[j]=s; else if(this.scaling==='pareto') this.scale[j]=Math.sqrt(s)||1; else this.scale[j]=1; }
  }
  transformMatrix(X){
    if(!Array.isArray(X) || !X.length || !Array.isArray(X[0]) || !X[0].length) throw new Error('No hay datos suficientes para transformar.');
    let A=this.sampleNormalize(cloneMat(X)); A=this.applyTransform(A);
    if(!A.length || !A[0] || !A[0].length) throw new Error('La matriz transformada está vacía.');
    const p=A[0].length;
    for(let i=0;i<A.length;i++) for(let j=0;j<p;j++){ if(!Number.isFinite(A[i][j])) A[i][j]=this.impute[j]; if(this.scaling!=='none') A[i][j]=(A[i][j]-this.center[j])/this.scale[j]; }
    return A;
  }
  sampleNormalize(A){
    if(this.sampleNorm==='total') return A.map(r=>{ const s=sum(r); return r.map(v=>Number.isFinite(v)&&s>0?v/s:NaN); });
    if(this.sampleNorm==='percent_to_proportion') return A.map(r=>r.map(v=>Number.isFinite(v)?v/100:NaN));
    return A;
  }
  applyTransform(A){
    const vals=A.flat().filter(v=>Number.isFinite(v)&&v>0); const minPos=vals.length?Math.min(...vals):1; const c=minPos*0.5;
    if(this.transform==='none') return A;
    if(this.transform==='sqrt') return A.map(r=>r.map(v=>Number.isFinite(v)?Math.sqrt(Math.max(v,0)):NaN));
    if(this.transform==='log10') return A.map(r=>r.map(v=>Number.isFinite(v)?Math.log10(Math.max(v,0)+c):NaN));
    if(this.transform==='arcsin_sqrt') return A.map(r=>r.map(v=>Number.isFinite(v)?Math.asin(Math.sqrt(Math.min(Math.max(v,0),1))):NaN));
    if(this.transform==='clr'){
      return A.map(r=>{ const positive=r.map(v=>Number.isFinite(v)&&v>0?v:c); const logs=positive.map(Math.log); const gm=mean(logs); return logs.map(v=>v-gm); });
    }
    return A;
  }
}

function covariance(A){ validateFiniteMatrix(A, 'matriz de covarianza'); const n=A.length, p=A[0].length; const C=zeros(p,p); for(let i=0;i<n;i++) for(let a=0;a<p;a++) for(let b=a;b<p;b++) C[a][b]+=A[i][a]*A[i][b]; for(let a=0;a<p;a++) for(let b=a;b<p;b++){ C[a][b]/=Math.max(n-1,1); C[b][a]=C[a][b]; } return C; }
function eigenPowerSym(C, k){
  let A=cloneMat(C); const p=A.length; const vals=[], vecs=[];
  for(let comp=0; comp<Math.min(k,p); comp++){
    let v=Array.from({length:p},(_,i)=>((i+comp)%7+1)/7); let nv=norm(v); v=v.map(x=>x/nv);
    for(let it=0;it<350;it++){ let Av=matVec(A,v); let n=norm(Av); if(n<EPS) break; let v2=Av.map(x=>x/n); const diff=norm(v2.map((x,i)=>x-v[i])); v=v2; if(diff<1e-9) break; }
    const lambda=dot(v,matVec(A,v)); if(lambda<EPS) break;
    vals.push(lambda); vecs.push(v);
    const ov=outer(v,v); for(let i=0;i<p;i++) for(let j=0;j<p;j++) A[i][j]-=lambda*ov[i][j];
  }
  return {values:vals, vectors:vecs};
}
function validateFiniteMatrix(A, label='matriz'){
  if(!A || !A.length || !A[0] || !A[0].length) throw new Error(`La ${label} está vacía.`);
  for(let i=0;i<A.length;i++) for(let j=0;j<A[i].length;j++) if(!Number.isFinite(A[i][j])) throw new Error(`La ${label} contiene valores no numéricos tras el preprocesado. Revisa la normalización o la transformación.`);
}
function columnVariance(A, j){ if(!Array.isArray(A) || !A.length) return NaN; const col=A.map(r=>Array.isArray(r)?r[j]:NaN); const m=mean(col); return mean(col.map(x=>Number.isFinite(x)&&Number.isFinite(m)?(x-m)**2:NaN)); }
function pca(A, maxComp=5){
  validateFiniteMatrix(A, 'matriz PCA');
  const n=A.length, p=A[0].length, comps=Math.max(1, Math.min(maxComp, n-1, p));
  const totalSS=A.reduce((s,r)=>s+r.reduce((a,x)=>a+x*x,0),0);
  if(totalSS<EPS) throw new Error('El PCA no puede calcularse porque la matriz procesada no tiene variación. Prueba otra transformación/escalado o revisa que las muestras no sean idénticas.');
  // PCA robusto para química: evita construir la matriz p×p cuando hay muchas variables.
  // Se diagonaliza la matriz de similitud entre muestras K = X·Xᵀ/(n-1).
  const K=zeros(n,n);
  for(let i=0;i<n;i++) for(let j=i;j<n;j++){
    const v=dot(A[i],A[j])/Math.max(n-1,1); K[i][j]=v; K[j][i]=v;
  }
  const eig=eigenPowerSym(K, comps);
  if(!eig.values.length) throw new Error('El PCA no ha encontrado componentes válidos. Revisa si todas las muestras son casi iguales.');
  const scores=zeros(n,eig.values.length);
  for(let a=0;a<eig.values.length;a++){
    const scale=Math.sqrt(Math.max(eig.values[a]*(n-1),0));
    for(let i=0;i<n;i++) scores[i][a]=eig.vectors[a][i]*scale;
  }
  const loadings=zeros(p,eig.values.length);
  for(let a=0;a<eig.values.length;a++){
    const denom=Math.sqrt(Math.max(eig.values[a]*(n-1),EPS));
    for(let j=0;j<p;j++) loadings[j][a]=dot(A.map(r=>r[j]), eig.vectors[a])/denom;
  }
  const totalVar=totalSS/Math.max(n-1,1);
  const explained=eig.values.map(v=>100*v/(totalVar||EPS));
  return {scores, loadings, explained, eigenvalues:eig.values};
}


function euclidean(a,b){ let ss=0; const n=Math.min(a.length,b.length); for(let i=0;i<n;i++){ const d=(Number.isFinite(a[i])?a[i]:0)-(Number.isFinite(b[i])?b[i]:0); ss+=d*d; } return Math.sqrt(ss); }
function avgLinkageDistance(c1,c2, baseD){ let total=0, count=0; for(const i of c1.members) for(const j of c2.members){ const a=Math.min(i,j), b=Math.max(i,j); total += baseD[`${a},${b}`] ?? 0; count++; } return count?total/count:0; }
function hierarchicalCluster(matrix, labels, method='average'){
  if(!Array.isArray(matrix) || matrix.length<2) return null;
  const n=matrix.length;
  const baseD={};
  for(let i=0;i<n;i++) for(let j=i+1;j<n;j++) baseD[`${i},${j}`]=euclidean(matrix[i],matrix[j]);
  let nextId=n;
  let clusters=labels.map((label,i)=>({id:i,label:String(label),members:[i],height:0,size:1,left:null,right:null}));
  const merges=[];
  while(clusters.length>1){
    let bestI=0,bestJ=1,bestD=Infinity;
    for(let i=0;i<clusters.length;i++) for(let j=i+1;j<clusters.length;j++){
      const d=avgLinkageDistance(clusters[i],clusters[j],baseD);
      if(d<bestD){ bestD=d; bestI=i; bestJ=j; }
    }
    const a=clusters[bestI], b=clusters[bestJ];
    const node={id:nextId++, label:`Cluster_${nextId}`, members:a.members.concat(b.members), height:bestD, size:a.size+b.size, left:a, right:b};
    merges.push({Paso:merges.length+1, Cluster_A:a.label||`C${a.id}`, Cluster_B:b.label||`C${b.id}`, Distancia:bestD, Elementos:node.size});
    clusters=clusters.filter((_,idx)=>idx!==bestI && idx!==bestJ);
    clusters.push(node);
  }
  const root=clusters[0];
  const leaves=[];
  function collectLeaves(node){ if(!node.left && !node.right){ leaves.push(node); return; } collectLeaves(node.left); collectLeaves(node.right); }
  collectLeaves(root);
  const xpos={}; leaves.forEach((leaf,i)=>{ xpos[leaf.id]=i; });
  const traces=[];
  function nodeX(node){ if(!node.left && !node.right) return xpos[node.id]; return (nodeX(node.left)+nodeX(node.right))/2; }
  function addNode(node){
    if(!node.left || !node.right) return;
    addNode(node.left); addNode(node.right);
    const xl=nodeX(node.left), xr=nodeX(node.right), yl=node.left.height||0, yr=node.right.height||0, yh=node.height||0;
    traces.push({x:[xl,xl,xr,xr], y:[yl,yh,yh,yr], mode:'lines', type:'scatter', line:{width:1.5,color:'#64748b'}, hoverinfo:'skip', showlegend:false});
  }
  addNode(root);
  const maxHeight=root.height||1;
  return {root, leaves, merges, traces, labels:leaves.map(l=>l.label), order:leaves.map(l=>l.members[0]), maxHeight};
}
function buildDendrograms(Xproc, samples, features, groups, vipRows){
  const sampleTree=hierarchicalCluster(Xproc, samples);
  let varIdx=[];
  const seen=new Set();
  (vipRows||[]).forEach(v=>{ const ix=features.indexOf(v.Compuesto); if(ix>=0 && !seen.has(ix) && varIdx.length<40){ seen.add(ix); varIdx.push(ix); } });
  if(varIdx.length<2){
    const vars=features.map((f,j)=>({j, v:columnVariance(Xproc,j)})).sort((a,b)=>(b.v||0)-(a.v||0));
    for(const o of vars){ if(!seen.has(o.j) && varIdx.length<40){ seen.add(o.j); varIdx.push(o.j); } }
  }
  const varMatrix=varIdx.map(j=>Xproc.map(r=>r[j]));
  const varLabels=varIdx.map(j=>features[j]);
  const variableTree=varMatrix.length>=2 ? hierarchicalCluster(varMatrix, varLabels) : null;
  return {sampleTree, variableTree, variableIndices:varIdx, method:'average linkage', distance:'Euclidean'};
}
function plotDendrogram(divId, tree, title, groupsForLeaves=null){
  const el=$(divId);
  if(!tree || !tree.traces || !tree.traces.length){ el.innerHTML='<p class="small">No hay elementos suficientes para crear el dendrograma.</p>'; return; }
  const traces=tree.traces.slice();
  if(groupsForLeaves){
    const leafGroups=tree.order.map(i=>groupsForLeaves[i]||'');
    traces.push({x:tree.labels.map((_,i)=>i), y:tree.labels.map(_=>0), text:tree.labels.map((l,i)=>`${l}<br>Grupo: ${leafGroups[i]}`), mode:'markers', type:'scatter', marker:{size:8}, name:'Muestras', hovertemplate:'%{text}<extra></extra>'});
  }
  Plotly.newPlot(divId,traces,{title, xaxis:{tickmode:'array',tickvals:tree.labels.map((_,i)=>i),ticktext:tree.labels,tickangle:-45,showgrid:false,zeroline:false}, yaxis:{title:'Distancia',rangemode:'tozero'}, margin:{t:55,l:70,r:20,b:150}, showlegend:false}, {responsive:true});
}

function oneHot(y, classes){ return y.map(g=>classes.map(c=>g===c?1:0)); }
function invert(A){
  const n=A.length; let M=A.map((r,i)=>r.concat(identity(n)[i]));
  for(let i=0;i<n;i++){
    let pivot=i; for(let r=i+1;r<n;r++) if(Math.abs(M[r][i])>Math.abs(M[pivot][i])) pivot=r;
    if(Math.abs(M[pivot][i])<1e-10) M[pivot][i]=1e-10;
    [M[i],M[pivot]]=[M[pivot],M[i]]; const div=M[i][i]; for(let j=0;j<2*n;j++) M[i][j]/=div;
    for(let r=0;r<n;r++){ if(r===i) continue; const f=M[r][i]; for(let j=0;j<2*n;j++) M[r][j]-=f*M[i][j]; }
  }
  return M.map(r=>r.slice(n));
}
function plsRegression(X, Y, nComp){
  validateFiniteMatrix(X, 'matriz PLS-DA');
  validateFiniteMatrix(Y, 'matriz de grupos PLS-DA');
  let E=cloneMat(X), F=cloneMat(Y);
  const n=X.length, p=X[0].length, m=Y[0].length;
  const A=Math.max(0, Math.min(Number(nComp)||0, n-1, p));
  const W=[], P=[], Q=[], T=[];
  if(A<1){
    return {B:zeros(p,m), W:zeros(p,0), P:zeros(p,0), Q:zeros(m,0), T:zeros(n,0), nComp:0, warning:'No hay grados de libertad suficientes para estimar componentes PLS.'};
  }
  for(let a=0;a<A;a++){
    let u=F.map(r=>r[0]); if(norm(u)<EPS) u=F.map(r=>r[argMax(r)]||0);
    let w,t,q,uNew;
    for(let it=0; it<200; it++){
      const Et=transpose(E);
      if(!Et.length) break;
      w=Et.map(col=>dot(col,u)); let nw=norm(w); if(nw<EPS) break; w=w.map(x=>x/nw);
      t=matVec(E,w); const tt=dot(t,t)||EPS;
      const Ft=transpose(F); if(!Ft.length) break;
      q=Ft.map(col=>dot(col,t)/tt); const qq=dot(q,q)||EPS;
      uNew=matVec(F,q).map(x=>x/qq);
      if(norm(uNew.map((x,i)=>x-u[i]))<1e-9){ u=uNew; break; } u=uNew;
    }
    if(!w || !t || norm(t)<EPS) break;
    const tt=dot(t,t)||EPS; const pvec=transpose(E).map(col=>dot(col,t)/tt); const qvec=transpose(F).map(col=>dot(col,t)/tt);
    E=addMat(E, outer(t,pvec), -1); F=addMat(F, outer(t,qvec), -1);
    W.push(w); P.push(pvec); Q.push(qvec); T.push(t);
  }
  if(!W.length){
    return {B:zeros(p,m), W:zeros(p,0), P:zeros(p,0), Q:zeros(m,0), T:zeros(n,0), nComp:0, warning:'El modelo PLS-DA no encontró componentes estables. Puede deberse a grupos con una sola muestra, variables constantes o datos degenerados.'};
  }
  const Wm=transpose(W), Pm=transpose(P), Qm=transpose(Q);
  let B;
  try{
    const PtW=matMul(transpose(Pm),Wm); const invPtW=invert(PtW); B=matMul(matMul(Wm,invPtW), transpose(Qm));
  }catch(e){
    B=zeros(p,m);
  }
  // Scores reales de NIPALS: cada columna es el vector t estimado tras deflación.
  // Antes se usaba X*Wm; en matrices con muchas variables y pocas muestras podía
  // comprimir LV2 o dibujar una segunda componente artificialmente plana.
  const scores=transpose(T);
  const tVariance=T.map(t=>variance(t));
  return {B, W:Wm, P:Pm, Q:Qm, T:scores, nComp:W.length, tVariance};
}
function predictPLS(model,X){ if(!model || !model.B || !model.B.length) return X.map(_=>[]); return matMul(X, model.B); }
function majorityClass(y){
  const counts={}; y.forEach(g=>counts[g]=(counts[g]||0)+1);
  return Object.entries(counts).sort((a,b)=>b[1]-a[1])[0]?.[0] || 'Grupo_1';
}
function evaluateLOO(Xraw, y, nComp, ppOpts){
  const classes=unique(y); const preds=[], Ypred=[];
  if(classes.length<2){
    const maj=majorityClass(y);
    return {acc:NaN, bacc:NaN, q2:NaN, preds:y.map(_=>maj), Ypred:y.map(_=>classes.map(c=>c===maj?1:0)), warning:'LOO no disponible con menos de dos grupos.'};
  }
  for(let i=0;i<Xraw.length;i++){
    const trainX=Xraw.filter((_,idx)=>idx!==i), trainY=y.filter((_,idx)=>idx!==i);
    const cls=unique(trainY);
    let aligned, pred;
    try{
      if(trainX.length<2 || cls.length<2){
        pred=majorityClass(trainY);
        aligned=classes.map(c=>c===pred?1:0);
      } else {
        const pre=new Preprocessor(ppOpts); const Xtr=pre.fitTransform(trainX); const Xte=pre.transformMatrix([Xraw[i]]);
        validateFiniteMatrix(Xtr, 'fold LOO');
        const Ytr=oneHot(trainY, cls); const model=plsRegression(Xtr,Ytr,Math.min(nComp,Xtr.length-1,Xtr[0].length)); const s=(predictPLS(model,Xte)[0] || []);
        aligned=classes.map(c=>{ const ix=cls.indexOf(c); return ix>=0?(Number.isFinite(s[ix])?s[ix]:0):-1e9; });
        pred=classes[argMax(aligned)];
      }
    }catch(e){
      pred=majorityClass(trainY);
      aligned=classes.map(c=>c===pred?1:0);
    }
    Ypred.push(aligned); preds.push(pred);
  }
  const acc=preds.filter((p,i)=>p===y[i]).length/y.length;
  const bal=classes.map(c=>{ const idx=y.map((g,i)=>g===c?i:-1).filter(i=>i>=0); return idx.length?idx.filter(i=>preds[i]===y[i]).length/idx.length:NaN; }).filter(Number.isFinite);
  const bacc=mean(bal); const Ytrue=oneHot(y, classes); const yMean=transpose(Ytrue).map(mean);
  let press=0,tss=0; for(let i=0;i<y.length;i++) for(let j=0;j<classes.length;j++){ press+=(Ytrue[i][j]-Ypred[i][j])**2; tss+=(Ytrue[i][j]-yMean[j])**2; }
  const q2=1-press/(tss||EPS); return {acc, bacc, q2, preds, Ypred};
}
function confusion(y,preds,classes){ const M=zeros(classes.length,classes.length); y.forEach((g,i)=>{ M[classes.indexOf(g)][classes.indexOf(preds[i])]++; }); return M; }
function calculateVIP(model, features){
  const W=model?.W || []; const T=model?.T || []; const Q=model?.Q || [];
  const p=features.length, h=(W[0]||[]).length; const vip=[]; let total=0; const s=[];
  if(!h){ return features.map(f=>({Compuesto:f, VIP:0})); }
  for(let a=0;a<h;a++){ const t=T.map(r=>r[a]); const q=Q.map(r=>r[a]||0); const val=dot(t,t)*dot(q,q); s.push(val); total+=val; }
  for(let i=0;i<p;i++){ let val=0; for(let a=0;a<h;a++){ const wcol=W.map(r=>r[a]); const weight=((W[i]?.[a]||0)/(norm(wcol)||EPS))**2; val += s[a]*weight; } vip.push({Compuesto:features[i], VIP:Math.sqrt(p*val/(total||EPS))}); }
  return vip.sort((a,b)=>b.VIP-a.VIP);
}
function anovaF(values, groups){ const cls=unique(groups); const overall=mean(values); let ssb=0, ssw=0, n=0; for(const c of cls){ const v=values.filter((_,i)=>groups[i]===c && Number.isFinite(values[i])); n+=v.length; const m=mean(v); ssb+=v.length*(m-overall)**2; ssw+=v.reduce((s,x)=>s+(x-m)**2,0); } const dfb=cls.length-1, dfw=n-cls.length; return dfb>0&&dfw>0?(ssb/dfb)/(ssw/dfw||EPS):NaN; }
function minmax(arr, invert=false){ const vals=arr.filter(Number.isFinite); if(!vals.length) return arr.map(_=>NaN); const mn=Math.min(...vals), mx=Math.max(...vals); if(Math.abs(mx-mn)<EPS) return arr.map(_=>0.5); return arr.map(x=>Number.isFinite(x)?(invert?1-(x-mn)/(mx-mn):(x-mn)/(mx-mn)):NaN); }

function gammaln(z){
  const cof=[76.18009172947146,-86.50532032941677,24.01409824083091,-1.231739572450155,0.001208650973866179,-0.000005395239384953];
  let x=z, y=z, tmp=x+5.5; tmp-=(x+0.5)*Math.log(tmp); let ser=1.000000000190015;
  for(let j=0;j<6;j++) ser+=cof[j]/++y;
  return -tmp+Math.log(2.5066282746310005*ser/x);
}
function betacf(a,b,x){
  const MAXIT=120, EPSB=3e-7, FPMIN=1e-30;
  let qab=a+b, qap=a+1, qam=a-1, c=1, d=1-qab*x/qap;
  if(Math.abs(d)<FPMIN) d=FPMIN; d=1/d; let h=d;
  for(let m=1;m<=MAXIT;m++){
    const m2=2*m;
    let aa=m*(b-m)*x/((qam+m2)*(a+m2));
    d=1+aa*d; if(Math.abs(d)<FPMIN) d=FPMIN; c=1+aa/c; if(Math.abs(c)<FPMIN) c=FPMIN; d=1/d; h*=d*c;
    aa=-(a+m)*(qab+m)*x/((a+m2)*(qap+m2));
    d=1+aa*d; if(Math.abs(d)<FPMIN) d=FPMIN; c=1+aa/c; if(Math.abs(c)<FPMIN) c=FPMIN; d=1/d; const del=d*c; h*=del;
    if(Math.abs(del-1)<EPSB) break;
  }
  return h;
}
function ibeta(x,a,b){
  if(!Number.isFinite(x) || x<0 || x>1) return NaN;
  if(x===0 || x===1) return x;
  const bt=Math.exp(gammaln(a+b)-gammaln(a)-gammaln(b)+a*Math.log(x)+b*Math.log(1-x));
  if(x<(a+1)/(a+b+2)) return bt*betacf(a,b,x)/a;
  return 1-bt*betacf(b,a,1-x)/b;
}
function fPValue(F, df1, df2){
  if(!Number.isFinite(F) || F<0 || df1<=0 || df2<=0) return NaN;
  const x=(df1*F)/(df1*F+df2);
  const cdf=ibeta(x, df1/2, df2/2);
  return Number.isFinite(cdf) ? Math.max(0, Math.min(1, 1-cdf)) : NaN;
}
function bhFdr(rows, pKey='p_value'){
  const valid=rows.map((r,i)=>({r,i,p:r[pKey]})).filter(x=>Number.isFinite(x.p)).sort((a,b)=>a.p-b.p);
  const m=valid.length; let prev=1;
  for(let k=m-1;k>=0;k--){ const adj=Math.min(prev, valid[k].p*m/(k+1)); valid[k].r.FDR=adj; prev=adj; }
  rows.forEach(r=>{ if(!Number.isFinite(r.FDR)) r.FDR=NaN; });
  return rows;
}
function anovaDetails(values, groups){
  const cls=unique(groups); const finite=values.map((v,i)=>({v,g:groups[i]})).filter(x=>Number.isFinite(x.v));
  const overall=mean(finite.map(x=>x.v)); let ssb=0, ssw=0;
  for(const c of cls){ const v=finite.filter(x=>x.g===c).map(x=>x.v); const m=mean(v); ssb+=v.length*(m-overall)**2; ssw+=v.reduce((s,x)=>s+(x-m)**2,0); }
  const n=finite.length, dfb=cls.length-1, dfw=n-cls.length, sst=ssb+ssw;
  const F=(dfb>0&&dfw>0)?(ssb/dfb)/(ssw/dfw||EPS):NaN;
  const p=fPValue(F, dfb, dfw);
  const eta2=sst>EPS?ssb/sst:NaN;
  return {F, p_value:p, eta2, df_between:dfb, df_within:dfw};
}
function calculateVariableTests(X, features, groups){
  const cls=unique(groups);
  const rows=features.map((f,j)=>{
    const col=X.map(r=>r[j]); const det=anovaDetails(col, groups);
    const groupMeans=Object.fromEntries(cls.map(c=>[`media_${c}`, mean(col.map((v,i)=>groups[i]===c?v:NaN))]));
    const vals=cls.map(c=>groupMeans[`media_${c}`]); const ix=argMax(vals.map(v=>Number.isFinite(v)?v:-Infinity));
    const interpretation = det.p_value<0.05 ? (det.eta2>=0.14?'Diferencia clara entre grupos':'Diferencia estadística moderada') : 'Sin diferencia clara';
    return {Variable:f, F:det.F, p_value:det.p_value, FDR:NaN, eta2:det.eta2, df_between:det.df_between, df_within:det.df_within, grupo_media_mas_alta:cls[ix]||'NA', Interpretacion:interpretation, ...groupMeans};
  });
  bhFdr(rows, 'p_value');
  rows.forEach(r=>{ r.Significativo_FDR_0_05 = Number.isFinite(r.FDR) && r.FDR<0.05 ? 'Sí' : 'No'; });
  return rows.sort((a,b)=> (a.FDR-b.FDR) || (b.eta2-a.eta2));
}
function calculateOutliers(pcaRes, Xraw, samples, groups){
  const pc1=pcaRes.scores.map(s=>s[0]||0), pc2=pcaRes.scores.map(s=>s[1]||0);
  const v1=sd(pc1)||1, v2=sd(pc2)||1;
  const distances=samples.map((s,i)=>Math.sqrt((pc1[i]/v1)**2+(pc2[i]/v2)**2));
  const md=mean(distances), sdDist=sd(distances)||1, threshold=md+2*sdDist;
  const rowMissing=Xraw.map(r=>r.filter(v=>!Number.isFinite(v)).length);
  const rowZeros=Xraw.map(r=>r.filter(v=>Number.isFinite(v)&&Math.abs(v)<=EPS).length);
  return samples.map((s,i)=>{
    const flag=distances[i]>threshold || rowMissing[i]/Xraw[i].length>=0.3;
    let reason=[]; if(distances[i]>threshold) reason.push('distancia alta en PCA'); if(rowMissing[i]/Xraw[i].length>=0.3) reason.push('muchos ausentes'); if(rowZeros[i]/Xraw[i].length>=0.7) reason.push('muchos ceros');
    return {Muestra:s, Grupo:groups[i], distancia_PCA:distances[i], umbral_distancia:threshold, n_ausentes:rowMissing[i], ausentes_pct:100*rowMissing[i]/Xraw[i].length, n_ceros:rowZeros[i], ceros_pct:100*rowZeros[i]/Xraw[i].length, Revisar:flag?'Sí':'No', Motivo:reason.join('; ')||'OK'};
  }).sort((a,b)=>b.distancia_PCA-a.distancia_PCA);
}
function qualityAssessment(desc, groups, loo, outliers, ppOpts){
  const cls=unique(groups), minGroup=Math.min(...cls.map(c=>groups.filter(g=>g===c).length));
  let score=0, issues=[];
  if(desc.summary.missingPct>10){ score+=2; issues.push('hay más de 10% de valores ausentes'); } else if(desc.summary.missingPct>2){ score+=1; issues.push('hay algunos valores ausentes'); }
  if(desc.summary.variablesManyZeros>0){ score+=1; issues.push(`${desc.summary.variablesManyZeros} variables tienen ≥70% de ceros`); }
  if(minGroup<3){ score+=2; issues.push('algún grupo tiene menos de 3 muestras'); }
  if(groups.length<10){ score+=1; issues.push('el número total de muestras es bajo'); }
  if(state.features.length>groups.length*5){ score+=1; issues.push('hay muchas más variables que muestras'); }
  if(loo && loo.q2<0){ score+=2; issues.push('Q² LOO es negativo'); } else if(loo && loo.q2<0.2){ score+=1; issues.push('Q² LOO es bajo'); }
  const nOut=outliers.filter(o=>o.Revisar==='Sí').length; if(nOut>0){ score+=1; issues.push(`${nOut} muestra(s) aparecen como potencialmente anómalas`); }
  const level=score>=5?'Rojo':score>=2?'Amarillo':'Verde';
  const message=issues.length ? `Revisar: ${issues.join('; ')}.` : 'Los datos no muestran problemas graves en los controles básicos.';
  return {level, score, minGroup, nOutliers:nOut, issues, message, pp: `${ppOpts.sampleNorm} + ${ppOpts.transform} + ${ppOpts.scaling}`};
}

function resultQualityAssessment(quality, loo, variableTests, vipRows, groups, nFeatures){
  const cls=unique(groups);
  const minGroup=Math.min(...cls.map(c=>groups.filter(g=>g===c).length));
  const fdrSig=(variableTests||[]).filter(v=>Number.isFinite(v.FDR)&&v.FDR<0.05).length;
  const pSig=(variableTests||[]).filter(v=>Number.isFinite(v.p_value)&&v.p_value<0.05).length;
  const vipRelevant=(vipRows||[]).filter(v=>v.VIP>=1).length;
  const vipStrong=(vipRows||[]).filter(v=>v.VIP>=1.5).length;
  let score=100;
  const checks=[];
  const addCheck=(Criterio, Estado, Penalizacion, Lectura)=>{ checks.push({Criterio, Estado, Penalizacion, Lectura}); score-=Penalizacion; };
  if(quality.level==='Rojo') addCheck('Calidad de datos', 'Débil', 22, quality.message);
  else if(quality.level==='Amarillo') addCheck('Calidad de datos', 'Intermedia', 10, quality.message);
  else addCheck('Calidad de datos', 'Adecuada', 0, 'No se detectan problemas graves en la matriz original.');
  if(minGroup<3) addCheck('Tamaño mínimo por grupo', 'Muy bajo', 18, 'Hay grupos con menos de 3 muestras; la validación es inestable.');
  else if(minGroup<5) addCheck('Tamaño mínimo por grupo', 'Bajo', 9, 'Hay grupos pequeños; interpreta los modelos como exploratorios.');
  else addCheck('Tamaño mínimo por grupo', 'Aceptable', 0, 'El tamaño mínimo por grupo permite una lectura más estable.');
  if(loo.q2<0) addCheck('Q² LOO', 'No predictivo', 22, 'Q² negativo: el modelo no predice mejor que una referencia simple.');
  else if(loo.q2<0.2) addCheck('Q² LOO', 'Bajo', 12, 'Q² bajo: separación visual posible, pero capacidad predictiva limitada.');
  else if(loo.q2<0.4) addCheck('Q² LOO', 'Moderado', 5, 'Q² moderado: señal útil, pendiente de validación externa.');
  else addCheck('Q² LOO', 'Bueno', 0, 'Q² indica capacidad predictiva razonable en LOO.');
  if(loo.bacc<0.5) addCheck('Balanced accuracy LOO', 'Baja', 20, 'El modelo clasifica peor o similar al azar balanceado.');
  else if(loo.bacc<0.7) addCheck('Balanced accuracy LOO', 'Moderada', 10, 'La clasificación es parcial; conviene no sobrerreclamar el resultado.');
  else addCheck('Balanced accuracy LOO', 'Adecuada', 0, 'La clasificación LOO es razonable para una lectura exploratoria.');
  if(fdrSig===0 && pSig===0) addCheck('Evidencia por variable', 'Débil', 12, 'No hay variables significativas ni por p-value ni por FDR.');
  else if(fdrSig===0) addCheck('Evidencia por variable', 'Exploratoria', 7, `${pSig} variable(s) tienen p<0.05, pero ninguna supera FDR<0.05.`);
  else addCheck('Evidencia por variable', 'Sólida', 0, `${fdrSig} variable(s) superan FDR<0.05.`);
  if(vipRelevant===0) addCheck('VIP', 'Sin candidatos', 8, 'Ninguna variable supera VIP≥1.');
  else if(vipStrong===0) addCheck('VIP', 'Candidatos moderados', 3, `${vipRelevant} variable(s) superan VIP≥1, pero ninguna VIP≥1.5.`);
  else addCheck('VIP', 'Candidatos claros', 0, `${vipRelevant} variable(s) superan VIP≥1; ${vipStrong} tienen VIP≥1.5.`);
  if(nFeatures>groups.length*10) addCheck('Relación variables/muestras', 'Muy alta', 8, 'Hay muchísimas más variables que muestras; aumenta el riesgo de sobreajuste.');
  else if(nFeatures>groups.length*5) addCheck('Relación variables/muestras', 'Alta', 4, 'Hay muchas más variables que muestras; conviene validar con nuevos datos.');
  else addCheck('Relación variables/muestras', 'Controlada', 0, 'La relación variables/muestras no es excesiva.');
  score=Math.max(0, Math.min(100, Math.round(score)));
  const level=score>=75?'Alta':score>=50?'Media':'Baja';
  const recommendation=level==='Alta'
    ? 'Los resultados son razonablemente defendibles como análisis exploratorio robusto. Aun así, conviene validarlos con más muestras o una cohorte externa.'
    : level==='Media'
      ? 'Los resultados son útiles para orientar hipótesis y seleccionar candidatos, pero no deberían presentarse como evidencia definitiva sin validación adicional.'
      : 'Los resultados deben considerarse preliminares. Prioriza revisar datos, aumentar muestras, reducir variables problemáticas o validar externamente antes de extraer conclusiones fuertes.';
  return {score, level, recommendation, fdrSig, pSig, vipRelevant, vipStrong, checks};
}

function calculateDescriptiveStats(X, features, samples, groups){
  const nSamples=samples.length, nFeatures=features.length;
  const totalCells=nSamples*nFeatures;
  const flat=X.flat();
  const missing=flat.filter(v=>!Number.isFinite(v)).length;
  const zeros=flat.filter(v=>Number.isFinite(v) && Math.abs(v)<=EPS).length;
  const cls=unique(groups);
  const variableRows=features.map((f,j)=>{
    const col=X.map(r=>r[j]);
    const finite=col.filter(Number.isFinite);
    const m=mean(col), sdev=sd(col), med=median(col);
    const mn=finite.length?Math.min(...finite):NaN;
    const mx=finite.length?Math.max(...finite):NaN;
    const zeroCount=col.filter(v=>Number.isFinite(v) && Math.abs(v)<=EPS).length;
    const missCount=col.filter(v=>!Number.isFinite(v)).length;
    const groupMeans=Object.fromEntries(cls.map(c=>[`media_${c}`, mean(col.map((v,i)=>groups[i]===c?v:NaN))]));
    const gvals=cls.map(c=>groupMeans[`media_${c}`]);
    const maxIx=argMax(gvals.map(v=>Number.isFinite(v)?v:-Infinity));
    const minPositive=gvals.filter(v=>Number.isFinite(v) && v>EPS).sort((a,b)=>a-b)[0];
    const maxGroupMean=gvals[maxIx];
    const fold=(Number.isFinite(maxGroupMean) && Number.isFinite(minPositive) && minPositive>EPS) ? maxGroupMean/minPositive : NaN;
    let aviso='OK';
    if(missCount/nSamples>=0.30) aviso='Muchos ausentes';
    else if(zeroCount/nSamples>=0.70) aviso='Muchos ceros';
    else if(!Number.isFinite(sdev) || sdev<EPS) aviso='Sin variación';
    else if(Number.isFinite(m) && Math.abs(m)>EPS && Math.abs(sdev/m)<0.05) aviso='Baja variación';
    return {
      Variable:f,
      n_validos:finite.length,
      n_ausentes:missCount,
      ausentes_pct:100*missCount/nSamples,
      n_ceros:zeroCount,
      ceros_pct:100*zeroCount/nSamples,
      minimo:mn,
      Q1:quantile(col,0.25),
      mediana:med,
      media:m,
      desviacion_tipica:sdev,
      CV_pct:(Number.isFinite(m) && Math.abs(m)>EPS)?100*sdev/Math.abs(m):NaN,
      Q3:quantile(col,0.75),
      maximo:mx,
      rango:Number.isFinite(mx)&&Number.isFinite(mn)?mx-mn:NaN,
      grupo_media_mas_alta:cls[maxIx] || 'NA',
      media_grupo_mas_alta:maxGroupMean,
      fold_max_min_grupos:fold,
      Aviso:aviso,
      ...groupMeans
    };
  }).sort((a,b)=>{
    const av=(Number.isFinite(a.CV_pct)?a.CV_pct:-Infinity), bv=(Number.isFinite(b.CV_pct)?b.CV_pct:-Infinity);
    return bv-av;
  });
  const sampleRows=samples.map((s,i)=>{
    const row=X[i];
    const valid=row.filter(Number.isFinite);
    return {Muestra:s, Grupo:groups[i], n_validos:valid.length, n_ausentes:row.filter(v=>!Number.isFinite(v)).length, n_ceros:row.filter(v=>Number.isFinite(v)&&Math.abs(v)<=EPS).length, suma:sum(row), media:mean(row), mediana:median(row), desviacion_tipica:sd(row), minimo:valid.length?Math.min(...valid):NaN, maximo:valid.length?Math.max(...valid):NaN};
  });
  const groupRows=cls.map(c=>{
    const idx=groups.map((g,i)=>g===c?i:-1).filter(i=>i>=0);
    const vals=idx.flatMap(i=>X[i]).filter(Number.isFinite);
    return {Grupo:c, n_muestras:idx.length, media_global:mean(vals), mediana_global:median(vals), desviacion_tipica_global:sd(vals), suma_media_por_muestra:mean(idx.map(i=>sum(X[i]))), ceros_pct:100*idx.flatMap(i=>X[i]).filter(v=>Number.isFinite(v)&&Math.abs(v)<=EPS).length/Math.max(idx.length*nFeatures,1), ausentes_pct:100*idx.flatMap(i=>X[i]).filter(v=>!Number.isFinite(v)).length/Math.max(idx.length*nFeatures,1)};
  });
  const cvVals=variableRows.map(r=>r.CV_pct).filter(Number.isFinite);
  const summary={
    nSamples,nFeatures,totalCells,missing,zeros,
    missingPct:100*missing/Math.max(totalCells,1),
    zerosPct:100*zeros/Math.max(totalCells,1),
    globalMean:mean(flat), globalMedian:median(flat), globalSd:sd(flat),
    variablesManyMissing:variableRows.filter(r=>r.ausentes_pct>=30).length,
    variablesManyZeros:variableRows.filter(r=>r.ceros_pct>=70).length,
    medianCv:median(cvVals), maxCv:cvVals.length?Math.max(...cvVals):NaN
  };
  return {summary, variableRows, sampleRows, groupRows};
}


function renderTable(containerId, rows, maxRows=80){
  const el=$(containerId); if(!rows || !rows.length){ el.innerHTML='<p class="small">No disponible.</p>'; return; }
  const cols=Object.keys(rows[0]);
  const html=`<div class="table-wrap"><table><thead><tr>${cols.map(c=>`<th>${escapeHtml(c)}</th>`).join('')}</tr></thead><tbody>${rows.slice(0,maxRows).map(r=>`<tr>${cols.map(c=>`<td>${escapeHtml(typeof r[c]==='number'?fmt(r[c],4):r[c])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
  el.innerHTML=html;
}
function renderSummary(){
  const d=state.detection, p=getFinalPreprocessing(d);
  $('summaryCards').innerHTML = [
    ['Muestras', state.samples.length], ['Variables', state.features.length], ['Orientación', state.orientation], ['Tipo detectado', d.dtype], ['Preprocesado', `${p.sampleNorm} + ${p.transform} + ${p.scaling}`], ['Razón', d.reason]
  ].map(([k,v])=>`<div class="metric"><b>${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  const preview=state.Xraw.slice(0,8).map((r,i)=>{ const obj={Muestra:state.samples[i], Grupo:state.groups[i]}; state.features.slice(0,8).forEach((f,j)=>obj[f]=r[j]); return obj; });
  renderTable('preview', preview, 8);
}
function renderGroupsEditor(){
  const rows=state.samples.map((s,i)=>({Muestra:s, Grupo:`<input class="group-input" data-i="${i}" value="${escapeHtml(state.groups[i])}" />`}));
  const cols=['Muestra','Grupo'];
  $('groupsEditor').innerHTML=`<div class="table-wrap"><table><thead><tr>${cols.map(c=>`<th>${c}</th>`).join('')}</tr></thead><tbody>${rows.map(r=>`<tr><td>${escapeHtml(r.Muestra)}</td><td>${r.Grupo}</td></tr>`).join('')}</tbody></table></div>`;
  document.querySelectorAll('.group-input').forEach(inp=>inp.addEventListener('input', e=>{ state.groups[Number(e.target.dataset.i)]=e.target.value.trim()||'Grupo_1'; }));
}

async function handleFile(file){
  try{
    setStatus('Leyendo archivo...', 'warn');
    const data=await file.arrayBuffer();
    const wb=XLSX.read(data,{type:'array'}); state.workbook=wb; state.rawRows=rowsFromSheet(wb);
    const parsed=readChemRows(state.rawRows); Object.assign(state, parsed); state.Xraw=parsed.X; state.orientation=parsed.orientation; state.idCol=parsed.idCol; state.groups=autoGroups(state.samples); state.detection=detectDataType(state.Xraw); state.results=null;
    renderSummary(); renderGroupsEditor(); $('runBtn').disabled=false; $('exportBtn').disabled=true; $('reportBtn').disabled=true;
    setStatus(`Archivo cargado: ${file.name}. Revisa los grupos y pulsa Analizar.`, 'ok');
  }catch(err){ console.error(err); setStatus(err.message, 'err'); }
}

async function runAnalysis(){
  try{
    $('runBtn').disabled=true; $('exportBtn').disabled=true; $('reportBtn').disabled=true;
    setStatus('Analizando...', 'warn');
    resetProgress(); scrollToProgressPanel(); updateProgress(4, 'Iniciando análisis y comprobando grupos.'); await sleep(30);
    const groups=state.groups.map(String); const classes=unique(groups); if(classes.length<2) throw new Error('PLS‑DA necesita al menos 2 grupos. Edita la tabla de grupos.');
    updateProgress(10, 'Aplicando preprocesado seleccionado.'); await sleep(30);
    const ppOpts=getFinalPreprocessing(state.detection); const pre=new Preprocessor(ppOpts); const Xproc=pre.fitTransform(state.Xraw);
    validateFiniteMatrix(Xproc, 'matriz procesada');
    const variances=state.features.map((_,j)=>columnVariance(Xproc,j));
    if(variances.every(v=>!Number.isFinite(v) || v<EPS)) throw new Error('No hay variación útil tras el preprocesado. Cambia el escalado/transformación o revisa los datos.');
    const rowSums=state.Xraw.map(r=>sum(r)); const nMissing=state.Xraw.flat().filter(v=>!Number.isFinite(v)).length;
    const qc=state.samples.map((s,i)=>({Muestra:s, Grupo:groups[i], suma_original:rowSums[i], n_missing:state.Xraw[i].filter(v=>!Number.isFinite(v)).length}));
    updateProgress(22, 'Calculando estadística descriptiva básica.'); await sleep(30);
    const desc=calculateDescriptiveStats(state.Xraw, state.features, state.samples, groups);
    updateProgress(35, 'Calculando PCA y coordenadas de muestras.'); await sleep(30);
    const pcaRes=pca(Xproc, Math.min(5, Xproc.length-1, Xproc[0].length));
    const maxComp=Math.max(1, Number($('maxComponents').value)||5); const allowed=Math.max(1, Math.min(maxComp, Math.max(1,state.Xraw.length-2), state.features.length));
    const cv=[]; for(let a=1;a<=allowed;a++){ updateProgress(42 + Math.round(18*a/allowed), `Validando PLS‑DA con ${a} componente(s).`); await sleep(20); const ev=evaluateLOO(state.Xraw, groups, a, ppOpts); cv.push({n_components:a, LOO_accuracy:ev.acc, LOO_balanced_accuracy:ev.bacc, Q2_LOO:ev.q2}); }
    cv.sort((a,b)=> (b.LOO_balanced_accuracy-a.LOO_balanced_accuracy)||(b.Q2_LOO-a.Q2_LOO)||(b.LOO_accuracy-a.LOO_accuracy)||(a.n_components-b.n_components));
    const best=cv[0].n_components; const loo=evaluateLOO(state.Xraw, groups, best, ppOpts); const cvOrdered=cv.sort((a,b)=>a.n_components-b.n_components);
    const Yfull=oneHot(groups, classes);
    const finalModel=plsRegression(Xproc, Yfull, best);
    // Modelo auxiliar solo para visualizar LV1/LV2. La selección estadística sigue usando best.
    const scoreModel=plsRegression(Xproc, Yfull, Math.min(2, allowed));
    const coef=finalModel.B; const vip=calculateVIP(finalModel, state.features);
    const coefRows=state.features.map((f,j)=>{ let abs=classes.map((c,k)=>Math.abs(coef[j][k]||0)); let ix=argMax(abs); return {Compuesto:f, max_abs_coef:abs[ix], grupo_coef_max:classes[ix], ...Object.fromEntries(classes.map((c,k)=>[`coef_${c}`, coef[j][k]||0]))}; });
    updateProgress(66, 'Calculando tests exploratorios por variable y FDR.'); await sleep(30);
    const variableTests=calculateVariableTests(state.Xraw, state.features, groups);
    const testMap=Object.fromEntries(variableTests.map(r=>[r.Variable,r]));
    const fstats=state.features.map((f,j)=>testMap[f]?.F ?? anovaF(state.Xraw.map(r=>r[j]), groups)); const fscore=minmax(fstats);
    const vipMap=Object.fromEntries(vip.map(r=>[r.Compuesto,r.VIP])); const coefMap=Object.fromEntries(coefRows.map(r=>[r.Compuesto,r.max_abs_coef])); const coefGroup=Object.fromEntries(coefRows.map(r=>[r.Compuesto,r.grupo_coef_max]));
    const vipScores=minmax(state.features.map(f=>vipMap[f])); const coefScores=minmax(state.features.map(f=>coefMap[f]));
    const candidates=state.features.map((f,i)=>({Compuesto:f, candidate_score:mean([vipScores[i],coefScores[i],fscore[i]]), VIP:vipMap[f], ANOVA_F:fstats[i], max_abs_coef:coefMap[f], grupo_coef_max:coefGroup[f]})).sort((a,b)=>b.candidate_score-a.candidate_score);
    const candidateMap=Object.fromEntries(candidates.map(r=>[r.Compuesto,r]));
    updateProgress(76, 'Calculando VIP, coeficientes y ranking de candidatos.'); await sleep(30);
    const vipThreshold=Math.max(0, Number($('vipThreshold').value)||1);
    const vipRows=vip.map((v,rank)=>{
      const j=state.features.indexOf(v.Compuesto);
      const groupMeans=classes.map(c=>mean(state.Xraw.map((row,i)=>groups[i]===c?row[j]:NaN)));
      const ixMean=argMax(groupMeans.map(x=>Number.isFinite(x)?x:-Infinity));
      const cand=candidateMap[v.Compuesto] || {};
      const importance=v.VIP>=1.5?'Muy relevante':(v.VIP>=vipThreshold?'Relevante':'Baja / revisar');
      const rule=v.VIP>=vipThreshold?'Pasa umbral':'No pasa umbral';
      const lectura=v.VIP>=vipThreshold
        ? `Contribuye a la separación del modelo; en los datos originales es más alto, de media, en ${classes[ixMean]}.`
        : 'No priorizar solo por VIP; revisar si tiene interés químico o ecológico.';
      return {
        Rank:rank+1, Compuesto:v.Compuesto, VIP:v.VIP, Importancia:importance, Umbral:rule,
        Grupo_mayor_media_original:classes[ixMean], Media_en_grupo:groupMeans[ixMean],
        Grupo_coeficiente_PLS:cand.grupo_coef_max, max_abs_coef:cand.max_abs_coef, ANOVA_F:cand.ANOVA_F,
        candidate_score:cand.candidate_score, Lectura:lectura
      };
    });
    const equations=classes.map((c,k)=>{ const terms=state.features.map((f,j)=>({f, b:coef[j][k]||0})).sort((a,b)=>Math.abs(b.b)-Math.abs(a.b)).slice(0,12).map(t=>`${t.b>=0?'+':'-'} ${Math.abs(t.b).toPrecision(4)}·z[${t.f}]`).join(' '); return {Grupo:c, Ecuacion:`Score_${c} = ${terms.replace(/^\+ /,'')}`}; });
    const cm=confusion(groups, loo.preds, classes);
    const outliers=calculateOutliers(pcaRes, state.Xraw, state.samples, groups);
    const quality=qualityAssessment(desc, groups, loo, outliers, ppOpts);
    const resultQuality=resultQualityAssessment(quality, loo, variableTests, vipRows, groups, state.features.length);
    updateProgress(84, 'Calculando dendrogramas de muestras y variables.'); await sleep(30);
    const clusters=buildDendrograms(Xproc, state.samples, state.features, groups, vipRows);
    const warnings=[]; if(['relative_percent','relative_proportion','relative_compositional'].includes(ppOpts.dtype)) warnings.push('Datos relativos/composicionales: se aplicó transformación adecuada para proporciones.'); if(state.samples.length<10) warnings.push('Número bajo de muestras: PCA/PLS‑DA deben interpretarse con cautela.'); const minGroup=Math.min(...classes.map(c=>groups.filter(g=>g===c).length)); if(minGroup<3) warnings.push('Algún grupo tiene menos de 3 muestras: la validación LOO es inestable.'); if(state.features.length>state.samples.length*5) warnings.push('Muchas más variables que muestras: riesgo alto de sobreajuste.'); if(loo.q2<0) warnings.push('Q² negativo: el modelo PLS‑DA no predice mejor que la media en validación cruzada.'); warnings.push('Las ecuaciones PLS‑DA están calculadas sobre variables preprocesadas z[var], no sobre valores crudos.');
    const nVipRelevant=vipRows.filter(r=>r.VIP>=vipThreshold).length;
    const report=`Conclusión automática del análisis
=============================================

Tipo de datos: ${ppOpts.dtype}
Preprocesado aplicado: ${ppOpts.sampleNorm} + ${ppOpts.transform} + ${ppOpts.scaling}
Muestras: ${state.samples.length}
Variables: ${state.features.length}
Grupos: ${classes.join(', ')}

Estadística descriptiva inicial
-------------------------------
Valores ausentes: ${desc.summary.missing} (${fmt(desc.summary.missingPct,2)}%)
Ceros: ${desc.summary.zeros} (${fmt(desc.summary.zerosPct,2)}%)
Semáforo de calidad de datos: ${quality.level} (${quality.message})
Confianza de resultados: ${resultQuality.level} (${resultQuality.score}/100). ${resultQuality.recommendation}
Variables con ≥30% ausentes: ${desc.summary.variablesManyMissing}
Variables con ≥70% ceros: ${desc.summary.variablesManyZeros}
CV mediano por variable: ${fmt(desc.summary.medianCv,2)}%

PCA
---
PC1 explica ${fmt(pcaRes.explained[0],2)}% y PC2 explica ${fmt(pcaRes.explained[1],2)}% de la varianza.

Dendrogramas
------------
Método: agrupamiento jerárquico por enlace promedio, distancia euclídea, calculado sobre la misma matriz procesada usada en PCA/PLS-DA.
Muestras ordenadas por similitud: ${clusters.sampleTree ? clusters.sampleTree.labels.join(' → ') : 'no disponible'}
Variables representadas: ${clusters.variableTree ? clusters.variableTree.labels.length : 0}

Tests exploratorios por variable
--------------------------------
Variables FDR<0.05: ${variableTests.filter(v=>Number.isFinite(v.FDR) && v.FDR<0.05).length}
Variable con menor FDR: ${variableTests[0]?.Variable || 'NA'} (FDR=${fmt(variableTests[0]?.FDR,4)}, η²=${fmt(variableTests[0]?.eta2,3)})
Muestras potencialmente anómalas: ${outliers.filter(o=>o.Revisar==='Sí').length}

PLS‑DA
------
Mejor número de componentes: ${best}
Accuracy LOO: ${fmt(loo.acc)}
Balanced Accuracy LOO: ${fmt(loo.bacc)}
Q² LOO: ${fmt(loo.q2)}

VIP interpretado
----------------
Umbral usado: VIP ≥ ${fmt(vipThreshold,2)}
Variables que pasan el umbral: ${nVipRelevant} de ${state.features.length}
Regla práctica: VIP ≥ 1 indica contribución relevante; VIP ≥ 1.5 indica señal fuerte. No debe usarse sin validar el modelo.

Variables candidatas principales
-------------------------------
${vipRows.slice(0,10).map(r=>`- ${r.Compuesto}: VIP=${fmt(r.VIP)}, ${r.Importancia}, más alto en ${r.Grupo_mayor_media_original}`).join('\n')}

Avisos
------
${warnings.map(w=>`- ${w}`).join('\n')}`;
    state.results={ppOpts, Xproc, qc, desc, pcaRes, clusters, cv:cvOrdered, best, loo, classes, cm, model:finalModel, scoreModel, vip, vipRows, coefRows, candidates, equations, report, warnings, nMissing, vipThreshold, variableTests, outliers, quality, resultQuality};
    updateProgress(90, 'Preparando gráficos, tablas e informe automático.'); await sleep(30);
    renderResults(); $('exportBtn').disabled=false; $('reportBtn').disabled=false; finishProgress('Análisis completado. Ya puedes revisar la calidad de datos y de resultados.'); setStatus('Análisis completado.', 'ok'); $('runBtn').disabled=false;
  }catch(err){ console.error(err); const rawMsg=err && err.message ? err.message : String(err); const friendly=rawMsg.includes('A[0].map') || rawMsg.includes('undefined is not an object') ? 'La matriz de análisis quedó vacía o mal formada para alguna etapa. Revisa que la hoja tenga al menos 2 muestras, 2 variables numéricas y grupos válidos. Esta versión también evita que ese caso rompa la app y lo convierte en aviso.' : rawMsg; setStatus(friendly, 'err'); updateProgress(100, 'Análisis detenido por un error. Revisa el mensaje superior.'); $('runBtn').disabled=false; }
}
function groupColors(groups){ const cls=unique(groups); return groups.map(g=>cls.indexOf(g)); }


function renderDescriptiveStats(){
  const r=state.results; if(!r || !r.desc) return;
  const d=r.desc, s=d.summary;
  $('descSummary').innerHTML=[
    ['Muestras', s.nSamples],
    ['Variables', s.nFeatures],
    ['Ausentes', `${s.missing} (${fmt(s.missingPct,1)}%)`],
    ['Ceros', `${s.zeros} (${fmt(s.zerosPct,1)}%)`],
    ['CV mediano', `${fmt(s.medianCv,1)}%`],
    ['Variables a revisar', s.variablesManyMissing + s.variablesManyZeros]
  ].map(([k,v])=>`<div class="metric"><b>${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  const top=d.variableRows.filter(x=>Number.isFinite(x.CV_pct)).slice(0,25).reverse();
  if(top.length){
    Plotly.newPlot('descPlot',[{x:top.map(x=>x.CV_pct),y:top.map(x=>x.Variable),type:'bar',orientation:'h',hovertemplate:'%{y}<br>CV=%{x:.2f}%<extra></extra>'}],{
      title:'Top variables con mayor variabilidad relativa (CV%)',
      xaxis:{title:'CV (%)'}, margin:{l:230,t:50,r:20,b:60}
    }, {responsive:true});
  } else $('descPlot').innerHTML='<p class="small">No hay suficientes valores para calcular CV.</p>';
  renderTable('descTable', d.variableRows.slice(0,150), 150);
  renderTable('groupDescTable', d.groupRows, 50);
}

function renderProcessedHeatmap(){
  const r=state.results; if(!r || !r.Xproc) return;
  const maxVars=50;
  let order;
  if(r.candidates && r.candidates.length){
    const idxMap=Object.fromEntries(state.features.map((f,i)=>[f,i]));
    order=r.candidates.map(x=>idxMap[x.Compuesto]).filter(i=>Number.isInteger(i)).slice(0,maxVars);
  } else {
    order=state.features.map((_,j)=>j).sort((a,b)=>columnVariance(r.Xproc,b)-columnVariance(r.Xproc,a)).slice(0,maxVars);
  }
  if(!order.length){ $('dataHeatmap').innerHTML='<p class="small">No hay variables suficientes para representar el heatmap.</p>'; return; }
  const z=state.samples.map((_,i)=>order.map(j=>r.Xproc[i][j]));
  Plotly.newPlot('dataHeatmap',[{z:z,x:order.map(j=>state.features[j]),y:state.samples,type:'heatmap',colorscale:'RdBu',reversescale:true,colorbar:{title:'valor procesado'}}],{
    title:`Heatmap de matriz procesada · top ${order.length} variables`,
    xaxis:{tickangle:-45,automargin:true}, yaxis:{automargin:true}, margin:{t:55,l:120,r:20,b:150}
  }, {responsive:true});
}

function vipBadge(level){
  const cls=level==='Muy relevante'?'badge-high':(level==='Relevante'?'badge-mid':'badge-low');
  return `<span class="badge ${cls}">${escapeHtml(level)}</span>`;
}
function renderVipTable(rows, maxRows=80){
  const el=$('vipTable');
  if(!rows || !rows.length){ el.innerHTML='<p class="small">No disponible.</p>'; return; }
  const shown=rows.slice(0,maxRows);
  el.innerHTML=`<div class="mini-legend"><span><b>VIP ≥ 1.5</b>: señal fuerte</span><span><b>VIP ≥ umbral</b>: variable relevante</span><span><b>&lt; umbral</b>: revisar/no priorizar</span></div>
  <div class="table-wrap"><table class="vip-table"><thead><tr>
    <th>#</th><th>Compuesto</th><th>VIP</th><th>Importancia</th><th>Más alto en</th><th>Coef. PLS</th><th>ANOVA F</th><th>Score</th><th>Lectura</th>
  </tr></thead><tbody>${shown.map(r=>`<tr>
    <td>${r.Rank}</td>
    <td class="compound">${escapeHtml(r.Compuesto)}</td>
    <td>${fmt(r.VIP,3)}</td>
    <td>${vipBadge(r.Importancia)}</td>
    <td class="group">${escapeHtml(r.Grupo_mayor_media_original)}</td>
    <td>${fmt(r.max_abs_coef,4)}</td>
    <td>${fmt(r.ANOVA_F,3)}</td>
    <td>${fmt(r.candidate_score,3)}</td>
    <td class="note-cell">${escapeHtml(r.Lectura)}</td>
  </tr>`).join('')}</tbody></table></div>`;
}
function renderVipIntuition(){
  const r=state.results;
  const rows=r.vipRows || [];
  const thr=r.vipThreshold || 1;
  const strong=rows.filter(x=>x.VIP>=1.5).length;
  const relevant=rows.filter(x=>x.VIP>=thr).length;
  const top=rows[0];
  const byGroup={};
  for(const row of rows.filter(x=>x.VIP>=thr)) byGroup[row.Grupo_mayor_media_original]=(byGroup[row.Grupo_mayor_media_original]||0)+1;
  const groupText=Object.entries(byGroup).sort((a,b)=>b[1]-a[1]).map(([g,n])=>`${g}: ${n}`).join(' · ') || 'sin variables por encima del umbral';
  $('vipSummary').innerHTML=[
    ['VIP ≥ umbral', `${relevant}/${rows.length}`], ['VIP ≥ 1.5', strong], ['Mejor candidato', top?top.Compuesto:'NA'], ['Grupo dominante', groupText]
  ].map(([k,v])=>`<div class="metric"><b>${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  $('vipNarrative').innerHTML = top ? `<strong>Lectura rápida:</strong> el compuesto con mayor VIP es <strong>${escapeHtml(top.Compuesto)}</strong> (VIP=${fmt(top.VIP,3)}), clasificado como <strong>${escapeHtml(top.Importancia)}</strong>. En la matriz original aparece con mayor media en <strong>${escapeHtml(top.Grupo_mayor_media_original)}</strong>. Hay <strong>${relevant}</strong> variables por encima del umbral VIP ≥ ${fmt(thr,2)}. Si Q² o la balanced accuracy son bajos, interpreta estos VIP como exploratorios, no como biomarcadores definitivos.` : '';
  const topVip=rows.slice(0,30).reverse();
  const colors=topVip.map(v=>v.VIP>=1.5?'#16a34a':(v.VIP>=thr?'#f59e0b':'#94a3b8'));
  Plotly.newPlot('vipPlot',[{x:topVip.map(v=>v.VIP),y:topVip.map(v=>v.Compuesto),type:'bar',orientation:'h',marker:{color:colors},hovertemplate:'%{y}<br>VIP=%{x:.3f}<extra></extra>'}],{
    title:'VIP top 30 con umbral de interpretación',
    xaxis:{title:'VIP'}, margin:{l:240,t:55,r:30,b:55},
    shapes:[{type:'line',x0:thr,x1:thr,y0:-0.5,y1:topVip.length-0.5,line:{dash:'dash',width:2}}],
    annotations:[{x:thr,y:topVip.length-0.2,text:`umbral ${fmt(thr,2)}`,showarrow:false,xanchor:'left'}]
  }, {responsive:true});
  const groups=r.classes;
  const counts=groups.map(g=>rows.filter(x=>x.VIP>=thr && x.Grupo_mayor_media_original===g).length);
  Plotly.newPlot('vipByGroupPlot',[{x:groups,y:counts,type:'bar',hovertemplate:'%{x}<br>Variables VIP≥umbral: %{y}<extra></extra>'}],{
    title:'Variables relevantes por grupo donde son más abundantes', yaxis:{title:`Nº variables con VIP ≥ ${fmt(thr,2)}`}, margin:{t:50,l:70,r:20,b:80}
  }, {responsive:true});
  renderVipTable(rows, 100);
}


function renderQualityAndOutliers(){
  const r=state.results; if(!r || !r.quality) return;
  const q=r.quality;
  const emoji=q.level==='Verde'?'🟢':(q.level==='Amarillo'?'🟡':'🔴');
  $('qualitySummary').innerHTML=[
    ['Semáforo', `${emoji} ${q.level}`],
    ['Grupo mínimo', q.minGroup],
    ['Outliers', q.nOutliers],
    ['Preprocesado', q.pp]
  ].map(([k,v])=>`<div class="metric"><b class="traffic">${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  const cls=q.level==='Verde'?'quality-ok':(q.level==='Amarillo'?'quality-warn':'quality-bad');
  $('qualityNarrative').className=`quality-box ${cls}`;
  $('qualityNarrative').innerHTML=`<strong>Lectura de calidad:</strong> ${escapeHtml(q.message)} ${q.level==='Rojo'?'Conviene revisar los datos antes de usar el PLS‑DA como evidencia fuerte.':q.level==='Amarillo'?'Los resultados son útiles como exploración, pero requieren prudencia.':'Puedes interpretar los resultados con normalidad, manteniendo la cautela propia del tamaño muestral.'}`;
  const outs=(r.outliers||[]).slice().reverse();
  Plotly.newPlot('outlierPlot',[{x:outs.map(o=>o.distancia_PCA),y:outs.map(o=>o.Muestra),type:'bar',orientation:'h',marker:{color:outs.map(o=>o.Revisar==='Sí'?'#dc2626':'#94a3b8')},hovertemplate:'%{y}<br>distancia PCA=%{x:.3f}<extra></extra>'}],{
    title:'Distancia de cada muestra en el espacio PCA', xaxis:{title:'Distancia PCA estandarizada'}, margin:{l:150,t:50,r:20,b:55}
  }, {responsive:true});
  renderTable('outlierTable', r.outliers, 80);
}
function sigBadge(row){
  const cls=(Number.isFinite(row.FDR)&&row.FDR<0.05)?'sig-high':(Number.isFinite(row.p_value)&&row.p_value<0.05?'sig-mid':'sig-low');
  const txt=(Number.isFinite(row.FDR)&&row.FDR<0.05)?'FDR < 0.05':(Number.isFinite(row.p_value)&&row.p_value<0.05?'p < 0.05':'no significativo');
  return `<span class="test-pill ${cls}">${txt}</span>`;
}

function renderDendrograms(){
  const r=state.results; if(!r || !r.clusters) return;
  const c=r.clusters;
  const nVar=c.variableTree ? c.variableTree.labels.length : 0;
  $('dendroSummary').innerHTML=[
    ['Método', 'Enlace promedio'],
    ['Distancia', 'Euclídea'],
    ['Muestras agrupadas', c.sampleTree ? c.sampleTree.labels.length : 0],
    ['Variables mostradas', nVar]
  ].map(([k,v])=>`<div class="metric"><b>${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  plotDendrogram('sampleDendrogram', c.sampleTree, 'Dendrograma de muestras', state.groups);
  plotDendrogram('variableDendrogram', c.variableTree, 'Dendrograma de variables principales');
  const rows=[];
  if(c.sampleTree) c.sampleTree.merges.forEach(m=>rows.push({Tipo:'Muestras', ...m}));
  if(c.variableTree) c.variableTree.merges.forEach(m=>rows.push({Tipo:'Variables', ...m}));
  renderTable('dendroTable', rows, 120);
}

function renderVariableTests(){
  const r=state.results; if(!r || !r.variableTests) return;
  const rows=r.variableTests;
  const fdrSig=rows.filter(x=>Number.isFinite(x.FDR)&&x.FDR<0.05).length;
  const pSig=rows.filter(x=>Number.isFinite(x.p_value)&&x.p_value<0.05).length;
  const top=rows[0];
  $('testSummary').innerHTML=[
    ['FDR < 0.05', `${fdrSig}/${rows.length}`],
    ['p < 0.05', `${pSig}/${rows.length}`],
    ['Mejor variable', top?top.Variable:'NA'],
    ['η² mejor', top?fmt(top.eta2,3):'NA']
  ].map(([k,v])=>`<div class="metric"><b>${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  const topRows=rows.slice(0,30).reverse();
  Plotly.newPlot('testPlot',[{x:topRows.map(x=>Number.isFinite(x.FDR)?-Math.log10(Math.max(x.FDR,1e-300)):0),y:topRows.map(x=>x.Variable),type:'bar',orientation:'h',hovertemplate:'%{y}<br>-log10(FDR)=%{x:.2f}<extra></extra>'}],{
    title:'Variables con mayor evidencia estadística entre grupos', xaxis:{title:'-log10(FDR)'}, margin:{l:230,t:50,r:20,b:60}
  }, {responsive:true});
  const shown=rows.slice(0,150);
  const cols=['Variable','F','p_value','FDR','eta2','grupo_media_mas_alta','Significativo_FDR_0_05','Interpretacion'];
  $('testTable').innerHTML=`<div class="table-wrap"><table><thead><tr>${cols.map(c=>`<th>${escapeHtml(c)}</th>`).join('')}</tr></thead><tbody>${shown.map(row=>`<tr>${cols.map(c=>c==='Significativo_FDR_0_05'?`<td>${sigBadge(row)}</td>`:`<td>${escapeHtml(typeof row[c]==='number'?fmt(row[c],4):row[c])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
}

function renderResultQuality(){
  const r=state.results; if(!r || !r.resultQuality) return;
  const q=r.resultQuality;
  const cls=q.level==='Alta'?'quality-ok':(q.level==='Media'?'quality-warn':'quality-bad');
  const emoji=q.level==='Alta'?'🟢':(q.level==='Media'?'🟡':'🔴');
  $('resultQualitySummary').innerHTML=[
    ['Confianza', `${emoji} ${q.level}`],
    ['Puntuación', `${q.score}/100`],
    ['FDR < 0.05', q.fdrSig],
    ['VIP ≥ 1', q.vipRelevant]
  ].map(([k,v])=>`<div class="metric"><b class="quality-score">${escapeHtml(v)}</b><span>${escapeHtml(k)}</span></div>`).join('');
  $('resultQualityNarrative').className=`quality-box ${cls}`;
  $('resultQualityNarrative').innerHTML=`<strong>Lectura de resultados:</strong> ${escapeHtml(q.recommendation)}<br><br><strong>Uso recomendado:</strong> ${q.level==='Alta'?'puedes usar el análisis para priorizar variables y preparar figuras/informe, indicando que es validación cruzada interna.':q.level==='Media'?'usa los resultados para orientar hipótesis, seleccionar candidatos y decidir qué validar con más muestras.':'no uses el modelo como evidencia fuerte; revisa datos, grupos, outliers y tamaño muestral antes de concluir.'}`;
  const rows=(q.checks||[]).map(x=>({Criterio:x.Criterio, Estado:x.Estado, Penalizacion:x.Penalizacion, Lectura:x.Lectura}));
  const el=$('resultQualityTable');
  if(!rows.length){ el.innerHTML='<p class="small">No disponible.</p>'; return; }
  const cols=['Criterio','Estado','Penalizacion','Lectura'];
  el.innerHTML=`<div class="table-wrap"><table class="quality-detail-table"><thead><tr>${cols.map(c=>`<th>${escapeHtml(c)}</th>`).join('')}</tr></thead><tbody>${rows.map(row=>`<tr>${cols.map(c=>`<td>${escapeHtml(typeof row[c]==='number'?fmt(row[c],0):row[c])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
}

function renderResults(){
  const r=state.results, groups=state.groups;
  renderDescriptiveStats();
  renderQualityAndOutliers();
  renderResultQuality();
  renderTable('qcTable', r.qc);
  Plotly.newPlot('qcPlot',[{x:state.samples,y:r.qc.map(x=>x.suma_original),type:'bar'}],{title:'Suma original por muestra',margin:{t:45,l:60,r:20,b:90},xaxis:{tickangle:-45},yaxis:{title:'Suma original'}} ,{responsive:true});
  const pc1=r.pcaRes.scores.map(s=>s[0]), pc2=r.pcaRes.scores.map(s=>s[1]||0);
  const pcaTraces=r.classes.map(c=>{ const idx=groups.map((g,i)=>g===c?i:-1).filter(i=>i>=0); return {x:idx.map(i=>pc1[i]),y:idx.map(i=>pc2[i]),mode:'markers+text',name:c,text:idx.map(i=>state.samples[i]),textposition:'top center',marker:{size:11},type:'scatter'}; });
  Plotly.newPlot('pcaPlot',pcaTraces,{title:`PCA: PC1 ${fmt(r.pcaRes.explained[0],1)}% · PC2 ${fmt(r.pcaRes.explained[1],1)}%`,xaxis:{title:'PC1',zeroline:true},yaxis:{title:'PC2',zeroline:true},margin:{t:55}}, {responsive:true});
  Plotly.newPlot('screePlot',[{x:r.pcaRes.explained.map((_,i)=>`PC${i+1}`),y:r.pcaRes.explained,type:'bar'}],{title:'Varianza explicada',yaxis:{title:'%'}}, {responsive:true});
  renderTable('pcaTable', state.samples.map((s,i)=>({Muestra:s,Grupo:groups[i],PC1:pc1[i],PC2:pc2[i]})));
  renderProcessedHeatmap();
  renderDendrograms();
  const scoreModel=r.scoreModel || r.model;
  const lvVars=(scoreModel.tVariance||[]).map(v=>Number(v)||0);
  const lvTotal=sum(lvVars)||EPS;
  const lv1Pct=lvVars[0]!=null ? 100*lvVars[0]/lvTotal : NaN;
  const lv2Pct=lvVars[1]!=null ? 100*lvVars[1]/lvTotal : NaN;
  $('plsMetrics').innerHTML=[
    ['Comp. óptimas LOO',r.best],['Comp. dibujadas',scoreModel.nComp||0],['Accuracy LOO',fmt(r.loo.acc)],['Balanced Acc.',fmt(r.loo.bacc)],['Q² LOO',fmt(r.loo.q2)],['LV1 score var.',Number.isFinite(lv1Pct)?fmt(lv1Pct,1)+'%':'n/d'],['LV2 score var.',Number.isFinite(lv2Pct)?fmt(lv2Pct,1)+'%':'n/d']
  ].map(([k,v])=>`<div class="metric"><b>${v}</b><span>${k}</span></div>`).join('');
  renderTable('cvTable', r.cv);
  const lv1=(scoreModel.T||[]).map(s=>s[0]||0), lv2=(scoreModel.T||[]).map(s=>s[1]||0);
  const plsNotes=[];
  if((scoreModel.nComp||0)<2) plsNotes.push('El modelo solo tiene una componente PLS estable. El gráfico se muestra sobre LV1 y LV2 queda en 0; no debe interpretarse separación vertical.');
  else if(Number.isFinite(lv2Pct) && lv2Pct<5) plsNotes.push('LV2 aporta muy poca variación de los scores (<5%). Interpreta la separación vertical con mucha cautela.');
  if(r.best===1 && (scoreModel.nComp||0)>=2) plsNotes.push('La validación LOO seleccionó 1 componente como óptima; LV2 se muestra solo como apoyo visual, no como modelo final recomendado.');
  $('plsWarning').innerHTML=plsNotes.length ? `<div class="quality-box amarillo"><strong>Nota sobre PLS‑DA:</strong> ${plsNotes.map(escapeHtml).join(' ')}</div>` : `<div class="quality-box verde"><strong>Nota sobre PLS‑DA:</strong> se han calculado dos componentes de scores para visualización y no se detecta degeneración clara de LV2.</div>`;
  const plsTraces=r.classes.map(c=>{ const idx=groups.map((g,i)=>g===c?i:-1).filter(i=>i>=0); return {x:idx.map(i=>lv1[i]),y:idx.map(i=>lv2[i]),mode:'markers+text',name:c,text:idx.map(i=>state.samples[i]),textposition:'top center',textfont:{size:10},marker:{size:11,opacity:0.85},type:'scatter'}; });
  Plotly.newPlot('plsScorePlot',plsTraces,{title:`PLS‑DA scores: LV1${Number.isFinite(lv1Pct)?' '+fmt(lv1Pct,1)+'%':''} · LV2${Number.isFinite(lv2Pct)?' '+fmt(lv2Pct,1)+'%':''}`,xaxis:{title:'LV1',zeroline:true},yaxis:{title:'LV2',zeroline:true},margin:{t:55}}, {responsive:true});
  Plotly.newPlot('confusionPlot',[{z:r.cm,x:r.classes,y:r.classes,type:'heatmap',colorscale:'Blues',text:r.cm.map(row=>row.map(String)),texttemplate:'%{text}',showscale:true}],{title:'Matriz de confusión LOO',xaxis:{title:'Predicho'},yaxis:{title:'Real'}}, {responsive:true});
  renderVariableTests();
  renderVipIntuition();
  renderTable('candidateTable', r.candidates.slice(0,100)); renderTable('equations', r.equations, 20); $('autoReport').textContent=r.report;
}
function exportExcel(){
  const r=state.results; if(!r) return; const wb=XLSX.utils.book_new();
  const add=(name, rows)=>XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), name.slice(0,31));
  add('Summary',[{Item:'Tipo datos',Value:r.ppOpts.dtype},{Item:'Normalizacion',Value:r.ppOpts.sampleNorm},{Item:'Transformacion',Value:r.ppOpts.transform},{Item:'Escalado',Value:r.ppOpts.scaling},{Item:'Muestras',Value:state.samples.length},{Item:'Variables',Value:state.features.length},{Item:'Best PLS components',Value:r.best},{Item:'LOO accuracy',Value:r.loo.acc},{Item:'LOO balanced accuracy',Value:r.loo.bacc},{Item:'Q2 LOO',Value:r.loo.q2},{Item:'Missing imputed',Value:r.nMissing}]);
  add('Groups', state.samples.map((s,i)=>({Muestra:s,Grupo:state.groups[i]}))); add('Descriptiva_variables', r.desc?.variableRows || []); add('Descriptiva_muestras', r.desc?.sampleRows || []); add('Descriptiva_grupos', r.desc?.groupRows || []); add('QC', r.qc); add('Outliers', r.outliers || []); add('Variable_tests', r.variableTests || []);
  add('PCA_scores', state.samples.map((s,i)=>({Muestra:s,Grupo:state.groups[i],PC1:r.pcaRes.scores[i][0],PC2:r.pcaRes.scores[i][1]||0,PC3:r.pcaRes.scores[i][2]||0})));
  add('Quality_assessment', [r.quality || {}]); add('Dendrogram_muestras', r.clusters?.sampleTree?.merges || []); add('Dendrogram_variables', r.clusters?.variableTree?.merges || []); add('Dendrogram_orden_muestras', r.clusters?.sampleTree ? r.clusters.sampleTree.labels.map((x,i)=>({Orden:i+1,Muestra:x})) : []); add('Dendrogram_orden_variables', r.clusters?.variableTree ? r.clusters.variableTree.labels.map((x,i)=>({Orden:i+1,Variable:x})) : []); add('Result_confidence', [r.resultQuality || {}]); add('Result_checks', r.resultQuality?.checks || []); add('PLSDA_LOO_components', r.cv); add('VIP_raw', r.vip); add('VIP_interpretado', r.vipRows || []); add('Coefficients', r.coefRows); add('Candidate_ranking', r.candidates); add('Equations', r.equations);
  XLSX.writeFile(wb, 'ChemInsight_web_results.xlsx');
}
async function captureReportFigures(){
  const figures=[
    ['descPlot','Variabilidad de las variables'],
    ['qcPlot','Control por muestra: suma original'],
    ['outlierPlot','Muestras potencialmente anómalas'],
    ['pcaPlot','PCA: separación de muestras'],
    ['screePlot','PCA: varianza explicada'],
    ['dataHeatmap','Heatmap de la matriz procesada'],
    ['sampleDendrogram','Dendrograma de muestras'],
    ['variableDendrogram','Dendrograma de variables principales'],
    ['plsScorePlot','PLS-DA: scores'],
    ['confusionPlot','Matriz de confusión LOO'],
    ['testPlot','Evidencia estadística por variable'],
    ['vipPlot','VIP: variables más relevantes'],
    ['vipByGroupPlot','Variables VIP por grupo dominante']
  ];
  const captured=[];
  for(const [id,title] of figures){
    const el=$(id);
    if(!el || !el.data || !el.data.length) continue;
    try{
      await Plotly.Plots.resize(el);
      const img=await Plotly.toImage(el,{format:'png',width:1200,height:760,scale:2});
      captured.push({id,title,img});
    }catch(err){
      captured.push({id,title,error:err.message || String(err)});
    }
  }
  return captured;
}
function figuresHtml(figures){
  if(!figures || !figures.length) return '<p>No se pudieron capturar gráficos. Revisa que los gráficos se hayan generado antes de descargar el informe.</p>';
  return figures.map(f=>{
    if(f.img) return `<div class="figure"><h3>${escapeHtml(f.title)}</h3><img src="${f.img}" alt="${escapeHtml(f.title)}" /></div>`;
    return `<div class="figure warning"><h3>${escapeHtml(f.title)}</h3><p>No se pudo exportar este gráfico: ${escapeHtml(f.error||'error desconocido')}</p></div>`;
  }).join('');
}
async function downloadReport(){
  const r=state.results; if(!r) return;
  const btn=$('reportBtn'); const oldText=btn.textContent; btn.disabled=true; btn.textContent='Preparando informe con gráficos…';
  let figures=[];
  try{ figures=await captureReportFigures(); }
  catch(err){ console.warn('No se pudieron capturar todos los gráficos', err); }
  finally{ btn.disabled=false; btn.textContent=oldText; }
  const html=`<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><title>ChemInsight Studio Report</title><style>body{font-family:Arial,sans-serif;margin:38px;color:#17202a;line-height:1.45}h1,h2{color:#25736a}.card{border:1px solid #dfe7ec;border-radius:14px;padding:18px;margin:18px 0;page-break-inside:avoid}pre{white-space:pre-wrap;background:#f8fafb;padding:14px;border-radius:10px}table{border-collapse:collapse;width:100%;font-size:12px;margin-top:10px}td,th{border-bottom:1px solid #e5e7eb;padding:6px;text-align:left;vertical-align:top}.figure{margin:18px 0;padding:12px;border:1px solid #eef2f4;border-radius:12px;background:#fbfdfd}.figure h3{margin:0 0 8px 0;color:#334155}.figure img{width:100%;max-width:1100px;height:auto;display:block;border-radius:10px;border:1px solid #e5e7eb;background:white}.warning{background:#fff7ed;color:#9a3412}.logo{max-width:260px;height:auto;margin-bottom:12px}.muted{color:#64748b;font-size:12px}@media print{body{margin:18mm}.card{break-inside:avoid}.figure{break-inside:avoid}}</style></head><body><img class="logo" src="https://www.irnas.csic.es/wp-content/uploads/2024/02/logo-banner-irnas-e1707479757808.png" alt="IRNAS-CSIC"><h1>ChemInsight Studio Report</h1><p class="muted">Informe generado con gráficos incrustados en formato PNG dentro del propio HTML.</p><div class="card"><h2>Conclusión automática</h2><pre>${escapeHtml(r.report)}</pre></div><div class="card"><h2>Gráficos del análisis</h2>${figuresHtml(figures)}</div><div class="card"><h2>Estadística descriptiva por variable top 50</h2>${tableHtml((r.desc?.variableRows||[]).slice(0,50))}</div><div class="card"><h2>Control de calidad de datos</h2>${tableHtml([r.quality||{}])}${tableHtml((r.outliers||[]).filter(o=>o.Revisar==='Sí'))}</div><div class="card"><h2>Calidad de resultados</h2>${tableHtml([r.resultQuality||{}])}${tableHtml(r.resultQuality?.checks||[])}</div><div class="card"><h2>Dendrogramas</h2>${tableHtml(r.clusters?.sampleTree ? r.clusters.sampleTree.labels.map((x,i)=>({Orden:i+1,Muestra:x})) : [])}${tableHtml(r.clusters?.variableTree ? r.clusters.variableTree.labels.map((x,i)=>({Orden:i+1,Variable:x})) : [])}</div><div class="card"><h2>Tests por variable top 50</h2>${tableHtml((r.variableTests||[]).slice(0,50))}</div><div class="card"><h2>VIP interpretado top 30</h2>${tableHtml((r.vipRows||[]).slice(0,30))}</div><div class="card"><h2>Ranking combinado top 30</h2>${tableHtml(r.candidates.slice(0,30))}</div><div class="card"><h2>Ecuaciones</h2>${tableHtml(r.equations)}</div></body></html>`;
  const blob=new Blob([html],{type:'text/html'}); const url=URL.createObjectURL(blob); const a=document.createElement('a'); a.href=url; a.download='ChemInsight_web_report_con_graficos.html'; a.click(); URL.revokeObjectURL(url);
}
function tableHtml(rows){ if(!rows.length) return '<p>No disponible</p>'; const cols=Object.keys(rows[0]); return `<table><thead><tr>${cols.map(c=>`<th>${escapeHtml(c)}</th>`).join('')}</tr></thead><tbody>${rows.map(r=>`<tr>${cols.map(c=>`<td>${escapeHtml(typeof r[c]==='number'?fmt(r[c],4):r[c])}</td>`).join('')}</tr>`).join('')}</tbody></table>`; }

$('fileInput').addEventListener('change', e=>{ const f=e.target.files[0]; if(f) handleFile(f); });
$('runBtn').addEventListener('click', runAnalysis); $('exportBtn').addEventListener('click', exportExcel); $('reportBtn').addEventListener('click', ()=>downloadReport());
['orientation','dataMode','normalization','transform','scaling'].forEach(id=>$(id).addEventListener('change',()=>{ if(state.rawRows){ try{ const parsed=readChemRows(state.rawRows); Object.assign(state, parsed); state.Xraw=parsed.X; state.samples=parsed.samples; state.features=parsed.features; state.orientation=parsed.orientation; state.idCol=parsed.idCol; state.groups=autoGroups(state.samples); state.detection=detectDataType(state.Xraw); renderSummary(); renderGroupsEditor(); setStatus('Configuración actualizada. Revisa grupos y vuelve a analizar.', 'warn'); }catch(e){ setStatus(e.message,'err'); } }}));
