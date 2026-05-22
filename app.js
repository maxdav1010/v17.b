// Cubons V16.1 Durcissement — état centralisé, moteur de cubage isolé, export sécurisé.
const APP_VERSION = '17.1-schaeffer-resineux-template';
const SESSION_SCHEMA_VERSION = 4;
const ESSENCE_GROUPS = Object.freeze({ FEUILLU:'feuillu', RESINEUX:'resineux' });
const CUBAGE_METHODS = Object.freeze({
  ADRIAN_II:'adrianII',
  ADRIAN_I:'adrianI',
  SCHAEFFER_RAPIDE:'schaefferRapide'
});
// Tarifs Schaeffer rapides : détermination par V45, session par session.
// V45 est le volume moyen d'un arbre de 45 cm, estimé à partir de la hauteur moyenne de découpe :
// V45 = 0,4 × 0,45² × H = 0,081 × H.
const SCHAEFFER_V45_TABLE = Object.freeze(Array.from({length:20},(_,i)=>({tariffNumber:i+1, v45:Number((0.9+i*0.1).toFixed(1))})));
const DEFAULT_RESINEUX_HEIGHT45 = Object.freeze({});
function emptyResineuxSettings(){return Object.fromEntries(RESINEUX.map(e=>[e,{height45:null, v45:null, tariffNumber:null}]));}
const FEUILLUS = Object.freeze(["Chêne","Hêtre","Frêne","Châtaignier","Tilleul","Peuplier","Érable sycomore","Érable champêtre","Tremble","Merisier","Érable plane","Bouleau","Charme"]);
const RESINEUX = Object.freeze(["Douglas","Épicéa commun","Épicéa de Sitka","Sapin pectiné","Sapin de Vancouver","Pin sylvestre","Pin Laricio","Pin maritime"]);
const ALL_ESSENCES = Object.freeze([...FEUILLUS, ...RESINEUX]);
const ESSENCE_CONFIG = Object.freeze(Object.fromEntries([
  ...FEUILLUS.map(label=>[label,{label, group:ESSENCE_GROUPS.FEUILLU, cubageType:'doubleEntry'}]),
  ...RESINEUX.map(label=>[label,{label, group:ESSENCE_GROUPS.RESINEUX, cubageType:'singleEntry', cubageMethod:CUBAGE_METHODS.SCHAEFFER_RAPIDE}])
]));
const DEFAULT_PROJECT_ESSENCES = ["Chêne","Châtaignier","Frêne"];
const DEFAULT_QUALITES = ["déclassé","sec","chauffage","câblage","chablis volis","bordure","Gélif"];
const DEFAULT_VISIBLE_QUALITES = ["déclassé","sec","chauffage"];
const DIAMETRES = [15,20,25,30,35,40,45,50,55,60,65,70,75,80,85,90,95,100,105,110,115,120,125];
const HAUTEURS = [2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,18,20,22,24,26,28];
const SUP_HAUTEURS = [2,3,4,5,6,7,8,9,10,12];
const TEMPLATE_FILE = 'modele-cubage-feuillus.xlsx';
const RESINEUX_TEMPLATE_FILE = 'modele-cubage-resineux.xlsx';
const XLSX_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const SESSIONS_KEY='cubonsSessionsV16';
const ACTIVE_SESSION_KEY='cubonsActiveSessionV16';
const GLOVE_MODE_KEY='cubonsRainMode';
const BIG_FINGERS_MODE_KEY='cubonsBigFingersMode';
function uid(){return 's_'+Date.now().toString(36)+'_'+Math.random().toString(36).slice(2,7);}
function blankSession(name='Nouvelle session'){
  const now=new Date().toISOString();
  return {id:uid(), schemaVersion:SESSION_SCHEMA_VERSION, appVersion:APP_VERSION, name, chantier:name, martelage:'', observations:'', libre:'', parcelles:[], trees:[], locked:false, exportHistory:[], projectEssences:[...DEFAULT_PROJECT_ESSENCES], customQualites:[], resineuxSettings:emptyResineuxSettings(), createdAt:now, updatedAt:now};
}
function normalizeSession(st){
  st ||= blankSession();
  st.schemaVersion = SESSION_SCHEMA_VERSION;
  st.appVersion = APP_VERSION;
  st.trees ||= [];
  st.projectEssences ||= [...DEFAULT_PROJECT_ESSENCES];
  st.customQualites ||= [];
  st.parcelles ||= [];
  st.resineuxSettings = normalizeResineuxSettings(st.resineuxSettings);
  st.locked = !!st.locked;
  st.exportHistory ||= [];
  st.martelage ||= '';
  st.observations ||= '';
  st.libre ||= '';
  st.chantier ||= st.name || '';
  st.name ||= st.chantier || 'Session sans nom';
  st.trees.forEach((t,i)=>{ if(!t.numero) t.numero=i+1; });
  return st;
}
function loadSessions(){
  let list=[];
  try{list=JSON.parse(localStorage.getItem(SESSIONS_KEY)||localStorage.getItem('cubonsSessionsV5')||'[]')||[];}catch(e){list=[];}
  if(!list.length){
    let old=null;
    try{old=JSON.parse(localStorage.getItem('cubageV12') || localStorage.getItem('cubageV11') || localStorage.getItem('cubageV10') || localStorage.getItem('cubageV9') || '{}');}catch(e){old=null;}
    if(old && (old.trees?.length || old.chantier)){old.id=uid(); old.name=old.chantier||'Ancienne session'; old.createdAt=old.createdAt||new Date().toISOString(); old.updatedAt=new Date().toISOString(); list=[normalizeSession(old)];}
    else list=[blankSession('Nouvelle session')];
  }
  return list.map(normalizeSession);
}
function makeEmptySelection(){return {parcelle:null, essence:null, diametre:null, hauteur:null, qualite:[], hasSup:false, supHauteur:null};}
function normalizeSelection(sel={}){return {...makeEmptySelection(), ...sel, qualite:normalizeQualites(sel.qualite)};}
const appState={selection:makeEmptySelection(), editingTreeIndex:null};
function setSelection(next){appState.selection=normalizeSelection(next); current=appState.selection; return current;}
function patchSelection(patch){return setSelection({...appState.selection, ...patch});}
function setEditIndex(index){appState.editingTreeIndex=index; editIndex=index;}
function resetSelection(){setSelection(makeEmptySelection()); setEditIndex(null);}
function getEssenceMeta(essence){return ESSENCE_CONFIG[essence] || {label:essence||'', group:ESSENCE_GROUPS.FEUILLU, cubageType:'doubleEntry'};}
function isFeuilluEssence(essence){return getEssenceMeta(essence).group===ESSENCE_GROUPS.FEUILLU;}
function isResineuxEssence(essence){return getEssenceMeta(essence).group===ESSENCE_GROUPS.RESINEUX;}
function normalizeResineuxSettings(settings={}){
  const out=emptyResineuxSettings();
  RESINEUX.forEach(e=>{
    const src=settings?.[e] || {};
    const h=src.height45 ?? src.hauteur45 ?? null;
    const normalized=computeSchaefferFromHeight45(h);
    out[e]={height45:normalized.height45, v45:normalized.v45, tariffNumber:normalized.tariffNumber};
  });
  return out;
}
function computeSchaefferFromHeight45(height45){
  const h=Number(String(height45 ?? '').replace(',','.'));
  if(!Number.isFinite(h) || h<=0) return {height45:null, v45:null, tariffNumber:null};
  const v45=0.4*Math.pow(0.45,2)*h;
  const nearest=SCHAEFFER_V45_TABLE.reduce((best,row)=>Math.abs(row.v45-v45)<Math.abs(best.v45-v45)?row:best,SCHAEFFER_V45_TABLE[0]);
  return {height45:h, v45:Number(v45.toFixed(3)), tariffNumber:nearest.tariffNumber};
}
function resineuxTariffForEssence(essence){
  if(!isResineuxEssence(essence)) return null;
  state.resineuxSettings = normalizeResineuxSettings(state.resineuxSettings);
  const setting=state.resineuxSettings[essence];
  if(!setting || !isSchaefferTariffNumber(setting.tariffNumber)) return null;
  return {method:CUBAGE_METHODS.SCHAEFFER_RAPIDE, tariffNumber:setting.tariffNumber, height45:setting.height45, v45:setting.v45, label:`Schaeffer rapide n°${setting.tariffNumber} — V45 ${m3(setting.v45)} m³ — H45 ${setting.height45} m`};
}
function setResineuxHeight45(essence, value){
  if(guardLocked('modifier les tarifs résineux')) return;
  state.resineuxSettings = normalizeResineuxSettings(state.resineuxSettings);
  state.resineuxSettings[essence]=computeSchaefferFromHeight45(value);
  save();
  render();
}
function isSchaefferTariffNumber(n){return Number.isInteger(Number(n)) && Number(n)>=1 && Number(n)<=20;}
function feuillusTrees(){return (state.trees||[]).filter(t=>!isResineuxEssence(t.essence));}
function resineuxTrees(){return (state.trees||[]).filter(t=>isResineuxEssence(t.essence));}
let sessions=loadSessions();
let activeSessionId=localStorage.getItem(ACTIVE_SESSION_KEY) || sessions[0].id;
let state=sessions.find(s=>s.id===activeSessionId) || sessions[0];
activeSessionId=state.id;
let current = appState.selection;
let editIndex = appState.editingTreeIndex;
function save(){state.schemaVersion=SESSION_SCHEMA_VERSION; state.appVersion=APP_VERSION; state.updatedAt=new Date().toISOString(); state.name=state.chantier||state.name||'Session sans nom'; sessions=sessions.map(s=>s.id===state.id?state:s); localStorage.setItem(SESSIONS_KEY,JSON.stringify(sessions)); localStorage.setItem(ACTIVE_SESSION_KEY,state.id);}
function isLocked(){return !!state.locked;}
function guardLocked(action='modifier cette session'){if(isLocked()){alert('Session verrouillée : déverrouillez-la pour '+action+'.'); return true;} return false;}
function setInputsDisabled(){const locked=isLocked(); document.querySelectorAll('#parametrages input,#parametrages textarea,#saisie button,#saisie input,#saisie select').forEach(el=>{ if(el.id==='exportModele'||el.id==='exportCsv'||el.id==='printPdf'||el.id==='gloveToggle'||el.id==='bigFingerToggle') return; el.disabled=locked; }); const badge=document.getElementById('lockStatus'); if(badge){badge.textContent=sessionStatusText(state); badge.className=locked?'status locked':'status open';} const btn=document.getElementById('toggleLock'); if(btn) btn.textContent=locked?'Déverrouiller la session':'Verrouiller la session';}
function toggleGloveMode(){document.body.classList.toggle('glove-mode'); localStorage.setItem(GLOVE_MODE_KEY, document.body.classList.contains('glove-mode')?'1':'0'); const b=document.getElementById('gloveToggle'); if(b)b.textContent=document.body.classList.contains('glove-mode')?'🌧️ Pluie activée':'🌧️ Pluie';}
function toggleBigFingersMode(){document.body.classList.toggle('big-fingers-mode'); localStorage.setItem(BIG_FINGERS_MODE_KEY, document.body.classList.contains('big-fingers-mode')?'1':'0'); const b=document.getElementById('bigFingerToggle'); if(b)b.textContent=document.body.classList.contains('big-fingers-mode')?'🖐️ Gros doigts activé':'🖐️ Gros doigts';}
function showFeedback(message){const el=document.getElementById('feedbackToast'); if(!el)return; el.textContent=message; el.classList.remove('hidden'); clearTimeout(window.__cubonsFeedbackTimer); window.__cubonsFeedbackTimer=setTimeout(()=>el.classList.add('hidden'),1400);}
function renderSessionBadge(){const el=document.getElementById('sessionBadge'); if(!el)return; const nb=(state?.trees||[]).length; el.textContent=`${sessionStatusText(state)} — ${state?.name||state?.chantier||'Session'} — ${nb} arbre${nb>1?'s':''}`;}
// --- MOTEUR DE CUBAGE ISOLÉ ---
function adrianII(d,h){const a=97,b=1,k=0; return Math.pow((a-b*h-k*d)/100,2)*Math.PI*d*d/40000*h;}
function adrianI(d,h){return Math.PI*d*d/40000*h;}
function cubageFeuillu(selection){
  if(!selection.essence||!selection.diametre||!selection.hauteur)return null;
  const total = adrianII(selection.diametre,selection.hauteur);
  let sup=0, sciage=total;
  if(selection.essence==='Chêne'&&selection.hasSup&&selection.supHauteur){
    // La qualité supérieure ne doit pas modifier le volume total de l'arbre.
    // Elle sert uniquement à isoler une bille de plus-value ; le total BO reste le cubage Adrian II de la hauteur complète.
    sup=adrianI(selection.diametre,selection.supHauteur);
    sciage=Math.max(0,total-sup);
  }
  return {sup,sciage,totalBO:total,cubageGroup:ESSENCE_GROUPS.FEUILLU,cubageType:'doubleEntry'};
}
function schaefferRapideVolume(diametre, v45){
  const d=Number(diametre);
  const m=Number(v45);
  if(!Number.isFinite(d) || d<10 || !Number.isFinite(m) || m<=0) return null;
  // Schaeffer rapide exact : V = V45 × (D-5) × (D-10) / 1400, avec D en cm.
  return m * (d-5) * (d-10) / 1400;
}
function cubageResineux(selection){
  if(!selection.essence||!selection.diametre)return null;
  const tariff=resineuxTariffForEssence(selection.essence);
  if(!tariff || tariff.method!==CUBAGE_METHODS.SCHAEFFER_RAPIDE || !isSchaefferTariffNumber(tariff.tariffNumber)) return null;
  const sciage=schaefferRapideVolume(selection.diametre, tariff.v45);
  if(sciage===null)return null;
  return {sup:0,sciage,totalBO:sciage,cubageGroup:ESSENCE_GROUPS.RESINEUX,cubageType:'singleEntry',cubageMethod:tariff.method,tariffNumber:tariff.tariffNumber,tariffLabel:tariff.label,height45:tariff.height45,v45:tariff.v45};
}
function calculateTreeVolume(selection){
  return isResineuxEssence(selection.essence) ? cubageResineux(selection) : cubageFeuillu(selection);
}
function euro(n){return (n||0).toLocaleString('fr-FR',{maximumFractionDigits:0});}
function m3(n){return (n||0).toLocaleString('fr-FR',{minimumFractionDigits:2,maximumFractionDigits:2});}
function scrollToParcelle(){const el=document.getElementById('parcelleCard'); if(el) el.scrollIntoView({behavior:'smooth',block:'start'});}
function scrollToEssence(){const el=document.getElementById('essenceCard'); if(el) el.scrollIntoView({behavior:'smooth',block:'start'});}
function xmlEscape(s){return String(s ?? '').replace(/[<>&"']/g,m=>({'<':'&lt;','>':'&gt;','&':'&amp;','"':'&quot;',"'":'&apos;'}[m]));}
function normalizeQualites(q){
  if(Array.isArray(q)) return q.filter(Boolean);
  if(!q) return [];
  return String(q).split(' + ').map(x=>x.trim()).filter(Boolean);
}
function qualiteLabel(q){return normalizeQualites(q).join(' + ');}
function currentQualites(){current.qualite=normalizeQualites(current.qualite); return current.qualite;}
function hasQualite(q){return currentQualites().some(x=>x.toLowerCase()===String(q).toLowerCase());}
function toggleQualite(q){
  const arr=currentQualites();
  const found=arr.find(x=>x.toLowerCase()===String(q).toLowerCase());
  current.qualite = found ? arr.filter(x=>x!==found) : [...arr, q];
}
function validateSupHeight(show=true){
  if(current.essence==='Chêne' && current.supHauteur && current.hauteur && Number(current.supHauteur)>Number(current.hauteur)){
    if(show) alert('⚠️ La hauteur supérieure ne peut pas dépasser la hauteur totale');
    return false;
  }
  return true;
}
function sessionStatusText(s=state){
  if(s?.locked) return '🔒 Verrouillée';
  if((s?.exportHistory||[]).length) return '📤 Exportée';
  return '🟢 En cours';
}

function renderButtons(id, arr, key){const el=document.getElementById(id);el.innerHTML='';arr.forEach(v=>{const b=document.createElement('button');b.textContent=v;b.className=current[key]===v?'selected':'';b.onclick=()=>{const wasSelected=current[key]===v; if(key==='supHauteur' && !wasSelected && current.hauteur && Number(v)>Number(current.hauteur)){alert('⚠️ La hauteur supérieure ne peut pas dépasser la hauteur totale'); return;} current[key]=wasSelected?null:v; if(key==='essence'&&v!=='Chêne'){current.hasSup=false;current.supHauteur=null;} if(key==='supHauteur'){current.hasSup=!!current.supHauteur;} render();};el.appendChild(b);});}
function renderEssences(){const el=document.getElementById('essences'); el.innerHTML=''; state.projectEssences.forEach(e=>{const b=document.createElement('button');b.textContent=e;b.className=current.essence===e?'selected':'';b.onclick=()=>{current.essence=current.essence===e?null:e;if(e!=='Chêne'){current.hasSup=false;current.supHauteur=null;}render();};el.appendChild(b);}); const blank=document.createElement('button'); blank.textContent='+'; blank.title='Ajouter une essence'; blank.className='blank'; blank.onclick=()=>toggleEssencePicker(true); el.appendChild(blank); fillEssenceSelect();}
function fillEssenceSelect(){const s=document.getElementById('essenceSelect'); if(!s)return; const available=ALL_ESSENCES.filter(e=>!state.projectEssences.includes(e)); s.innerHTML=available.map(e=>`<option value="${xmlEscape(e)}">${xmlEscape(e)}</option>`).join('') || '<option value="">Toutes les essences sont déjà affichées</option>';}
function toggleEssencePicker(show){document.getElementById('essencePicker').className=show?'picker':'picker hidden';}
function confirmEssence(){if(guardLocked('ajouter une essence'))return; const e=document.getElementById('essenceSelect').value; if(!e)return; if(!state.projectEssences.includes(e)) state.projectEssences.push(e); current.essence=e; toggleEssencePicker(false); save(); render();}
function allQualites(){return [...DEFAULT_QUALITES, ...(state.customQualites||[]).filter(q=>!DEFAULT_QUALITES.includes(q))];}
function visibleQualites(){const extras=(state.customQualites||[]).filter(q=>!DEFAULT_VISIBLE_QUALITES.includes(q)); return [...DEFAULT_VISIBLE_QUALITES, ...extras];}
function renderQualites(){const el=document.getElementById('qualites');el.innerHTML='';visibleQualites().forEach(q=>{const b=document.createElement('button');b.textContent=q;b.className=hasQualite(q)?'selected':'';b.onclick=()=>{toggleQualite(q);render();};el.appendChild(b);}); const add=document.createElement('button'); add.textContent='+'; add.title='Ajouter un état / une qualité'; add.className='blank'; add.onclick=()=>toggleQualitePicker(true); el.appendChild(add); fillQualiteSelect(); const label=document.getElementById('qualiteResume'); if(label) label.textContent=qualiteLabel(current.qualite)||'sain';}
function fillQualiteSelect(){const s=document.getElementById('qualiteSelect'); if(!s)return; const available=allQualites().filter(q=>!visibleQualites().some(v=>v.toLowerCase()===q.toLowerCase())); s.innerHTML='<option value="">Choisir dans la liste…</option>'+available.map(q=>`<option value="${xmlEscape(q)}">${xmlEscape(q)}</option>`).join('');}
function toggleQualitePicker(show){const p=document.getElementById('qualitePicker'); if(p)p.className=show?'picker':'picker hidden';}
function confirmQualite(){if(guardLocked('ajouter une qualité'))return; const sel=(document.getElementById('qualiteSelect')?.value||'').trim(); const typed=(document.getElementById('qualiteInput')?.value||'').trim(); const q=typed||sel; if(!q)return; state.customQualites ||= []; const exists=visibleQualites().some(x=>x.toLowerCase()===q.toLowerCase()); if(!exists && !DEFAULT_VISIBLE_QUALITES.some(x=>x.toLowerCase()===q.toLowerCase())) state.customQualites.push(q); if(!hasQualite(q)) current.qualite=[...currentQualites(), q]; if(document.getElementById('qualiteInput'))document.getElementById('qualiteInput').value=''; toggleQualitePicker(false); save(); render();}
function validateTreeInput(selection){
  const errors=[];
  if(!selection.essence) errors.push('Choisissez une essence.');
  if(!selection.diametre) errors.push('Choisissez un diamètre.');
  const isResineux=selection.essence && isResineuxEssence(selection.essence);
  if(!isResineux && !selection.hauteur) errors.push('Choisissez une hauteur.');
  if(selection.diametre && !DIAMETRES.includes(Number(selection.diametre))) errors.push(`Diamètre hors grille : ${selection.diametre} cm.`);
  if(!isResineux && selection.hauteur && !HAUTEURS.includes(Number(selection.hauteur))) errors.push(`Hauteur hors grille : ${selection.hauteur} m.`);
  if(isResineux && selection.essence && !resineuxTariffForEssence(selection.essence)) errors.push(`Indiquez la hauteur moyenne de découpe des Ø45 pour ${selection.essence} dans les Paramétrages.`);
  if(selection.essence==='Chêne' && selection.hasSup){
    if(!selection.supHauteur) errors.push('Indiquez la hauteur de qualité supérieure du chêne.');
    if(selection.supHauteur && !SUP_HAUTEURS.includes(Number(selection.supHauteur))) errors.push(`Hauteur supérieure hors grille : ${selection.supHauteur} m.`);
    if(selection.supHauteur && selection.hauteur && Number(selection.supHauteur)>Number(selection.hauteur)) errors.push('La hauteur supérieure ne peut pas dépasser la hauteur totale.');
  }
  return errors;
}
function calcCurrent(showAlert=false){
  const errors=validateTreeInput(current);
  if(errors.length){ if(showAlert) alert(errors.join('\n')); return null; }
  if(!validateSupHeight(showAlert)) return null;
  return calculateTreeVolume(current);
}
function renderPreview(){const p=document.getElementById('preview'); const c=calcCurrent(); if(!c){p.textContent=isResineuxEssence(current.essence)?'Sélectionnez une essence résineuse et un diamètre.':'Sélectionnez une essence, un diamètre et une hauteur.';return;} const isRes=isResineuxEssence(current.essence); const tariff=isRes?resineuxTariffForEssence(current.essence):null; p.innerHTML=`<div>Qualité supérieure : <strong>${m3(c.sup)} m³</strong></div><div>Sciage courant : <strong>${m3(c.sciage)} m³</strong></div><div>Total bois d’œuvre : <strong>${m3(c.totalBO)} m³</strong></div><p class="muted">Type : ${isRes?`résineux / entrée simple — ${xmlEscape(tariff?.label||'tarif non défini')}`:'feuillu / double entrée'}. ${isRes?'Export séparé dans un tableur résineux.':'Export vers le modèle feuillus par diamètre et hauteur.'}</p>`;}
function nextTreeNumber(){return state.trees.reduce((max,t)=>Math.max(max, Number(t.numero)||0),0)+1;}
function resetAfterSave(){patchSelection({diametre:null, hauteur:null, hasSup:false, supHauteur:null, qualite:[]}); setEditIndex(null);}
function addTree(){if(guardLocked('ajouter un arbre'))return; const c=calcCurrent(true); if(!c)return; readParamFields(); const previousNumero=editIndex!==null ? state.trees[editIndex]?.numero : null; const tree={...current, qualite:qualiteLabel(current.qualite)||null, ...c,numero:previousNumero||nextTreeNumber(),date:new Date().toISOString()}; const wasEdit=editIndex!==null; if(editIndex!==null){state.trees[editIndex]=tree;}else{state.trees.push(tree);} save(); resetAfterSave(); render(); showFeedback(wasEdit?`✅ Arbre #${tree.numero} modifié`:`✅ Arbre #${tree.numero} ajouté`); scrollToParcelle();}
function editTree(i){if(guardLocked('modifier un arbre'))return; const t=state.trees[i]; if(!t)return; if(t.parcelle && !state.parcelles.includes(t.parcelle)) state.parcelles.push(t.parcelle); if(!state.projectEssences.includes(t.essence))state.projectEssences.push(t.essence); setSelection({parcelle:t.parcelle||null, essence:t.essence, diametre:t.diametre, hauteur:t.hauteur, qualite:normalizeQualites(t.qualite), hasSup:!!t.hasSup, supHauteur:t.supHauteur||null}); setEditIndex(i); render(); scrollToParcelle();}
function deleteTree(i){if(guardLocked('supprimer un arbre'))return; if(confirm('Confirmer la suppression de cet arbre ?')){state.trees.splice(i,1); if(editIndex===i)setEditIndex(null); save(); render();}}
function undoLastTree(){if(guardLocked('annuler le dernier arbre'))return; if(!state.trees.length){showFeedback('Aucun arbre à annuler'); return;} const t=state.trees.pop(); setEditIndex(null); save(); render(); showFeedback(`↩️ Arbre #${t.numero||''} annulé`); scrollToParcelle();}

function cancelEdit(){resetAfterSave(); render();}
function renderLast(){const el=document.getElementById('lastTrees'); const last=state.trees.map((t,i)=>({...t,i})).slice(-10).reverse(); el.innerHTML=last.map(t=>{const res=isResineuxEssence(t.essence); const dims=res?`${t.diametre} cm — ${xmlEscape(t.tariffLabel||'Schaeffer rapide')}`:`${t.diametre} cm × ${t.hauteur} m`; return `<div class="tree"><span><strong>#${t.numero||t.i+1} — ${t.parcelle?xmlEscape(t.parcelle)+' — ':''}${t.essence}</strong> ${dims} ${qualiteLabel(t.qualite)?'— '+xmlEscape(qualiteLabel(t.qualite)):''}<br><span class="muted">BO ${m3(t.totalBO)} m³${t.sup?` — Sup. ${m3(t.sup)} m³`:''}</span></span><span class="tree-actions"><button class="mini" onclick="editTree(${t.i})">Modifier</button><button class="mini danger" onclick="deleteTree(${t.i})">×</button></span></div>`}).join('')||'<p class="muted">Aucun arbre saisi.</p>';}
function displayEssence(t){return t.parcelle ? `${t.essence} ${t.parcelle}` : t.essence;}
function groupedEssence(){const g={}; state.trees.forEach(t=>{const label=displayEssence(t); g[label] ||= {nb:0,sup:0,sciage:0,totalBO:0}; g[label].nb++; g[label].sup+=t.sup; g[label].sciage+=t.sciage; g[label].totalBO+=t.totalBO;}); return g;}
function exportGroups(){const byEssence={}; feuillusTrees().forEach(t=>{const q=qualiteLabel(t.qualite)||'sain'; const h=saisieHeightForTree(t); if(!h || h<=0) return; const label=displayEssence(t); const vol=t.totalBO; byEssence[label] ||= {total:0, qualities:{}}; byEssence[label].total+=vol; byEssence[label].qualities[q] ||= {essence:label, qualite:q, nb:0, sup:0, sciage:0, totalBO:0, trees:[]}; const g=byEssence[label].qualities[q]; g.nb++; g.sciage+=vol; g.totalBO+=vol; g.trees.push(t);}); return Object.values(byEssence).sort((a,b)=>b.total-a.total).flatMap(e=>Object.values(e.qualities).sort((a,b)=>b.totalBO-a.totalBO));}
function groupLabel(g){return g.qualite==='sain'?g.essence:`${g.essence} - ${g.qualite}`;}
function exportSheetName(index){return index===0?'Saisie ligne 1':String(index+1);}

function isCheneSupTree(t){return t.essence==='Chêne' && !!t.hasSup && !!t.supHauteur;}
function saisieHeightForTree(t){return t.hauteur;}
function countsForTreesWithHeight(trees, heightFn){const counts={}; trees.forEach(t=>{const h=heightFn(t); if(!h || h<=0) return; const key=`${t.diametre}|${h}`; counts[key]=(counts[key]||0)+1;}); return counts;}
function getSheetByName(entries, name){return entries.find(e=>(e.name||'')===name) || null;}
function plusValueTrees(){return state.trees.filter(isCheneSupTree);}
function renderSummary(){
  const g=groupedEssence();
  const rows=Object.entries(g)
    .sort((a,b)=>b[1].totalBO-a[1].totalBO)
    .map(([e,v])=>`<tr><td>${e}</td><td>${v.nb}</td><td>${m3(v.sup)}</td><td>${m3(v.sciage)}</td><td>${m3(v.totalBO)}</td></tr>`)
    .join('');
  document.getElementById('summary').innerHTML=`<p><strong>Nom du fichier :</strong> ${state.chantier||''}</p><table><thead><tr><th>Essence</th><th>Nb</th><th>Sup.</th><th>Sciage</th><th>Total BO</th></tr></thead><tbody>${rows}</tbody></table>`;
}
function renderExportPlan(){const el=document.getElementById('exportPlan'); const groups=exportGroups(); const pv=plusValueTrees(); const resin=resineuxTrees(); const rows=groups.map((g,i)=>`<div class="export-sheet"><strong>${exportSheetName(i)} — ${xmlEscape(groupLabel(g))}</strong><br><span class="muted">${g.nb} arbre(s) — ${m3(g.totalBO)} m³ BO courant — tableur feuillus</span></div>`); if(pv.length){rows.push(`<div class="export-sheet"><strong>Plus-value qualité 1 — Chêne - Qualité supérieure</strong><br><span class="muted">${pv.length} bille(s) de qualité supérieure — tableur feuillus</span></div>`);} if(resin.length){const vol=resin.reduce((s,t)=>s+(Number(t.totalBO)||0),0); rows.push(`<div class="export-sheet"><strong>Résineux — tableur séparé Schaeffer rapide</strong><br><span class="muted">${resin.length} arbre(s) — ${m3(vol)} m³ — export distinct</span></div>`);} el.innerHTML=rows.join('')||'<p class="muted">Aucune donnée à exporter.</p>';}

function resetProject(){if(guardLocked('réinitialiser la session'))return; state.trees=[]; state.parcelles=[]; state.projectEssences=[...DEFAULT_PROJECT_ESSENCES]; resetSelection(); save(); render(); scrollToParcelle();}
function confirmReset(){if(confirm('⚠️ Réinitialiser le projet ? Tous les arbres saisis seront supprimés.')) resetProject();}
function recordExport(type, fileName){state.exportHistory ||= []; state.exportHistory.unshift({type, fileName, trees:(state.trees||[]).length, date:new Date().toISOString()}); save();}
function afterExport(type='Export', fileName=''){recordExport(type,fileName); render(); setTimeout(()=>{ if(confirm('Export lancé et enregistré dans l’historique. Voulez-vous verrouiller cette session ?')){state.locked=true; save(); render(); alert('Session verrouillée. Vous pourrez la déverrouiller depuis l’onglet Synthèse.');} else {alert('La session reste modifiable et conservée par sécurité.');}},300);}
function toggleLock(){state.locked=!state.locked; save(); render(); alert(state.locked?'Session verrouillée.':'Session déverrouillée.');}
function colToNum(col){return col.split('').reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);}
function colFromNum(n){let s=''; while(n>0){let m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=Math.floor((n-1)/26);} return s;}
function cellRef(col,row){return `${col}${row}`;}
function cellRow(ref){return parseInt(ref.match(/\d+/)?.[0] || '0',10);}
function cellColNum(ref){return colToNum(ref.match(/[A-Z]+/)?.[0] || 'A');}
function getChildrenByTag(parent, tag){return Array.from(parent.getElementsByTagName(tag));}
function findSheetEntries(zip, workbookXml, relsXml){
  const parser=new DOMParser();
  const wb=parser.parseFromString(workbookXml,'application/xml');
  const rels=parser.parseFromString(relsXml,'application/xml');
  const relMap={};
  Array.from(rels.getElementsByTagName('Relationship')).forEach(r=>{relMap[r.getAttribute('Id')]=r.getAttribute('Target');});
  return Array.from(wb.getElementsByTagName('sheet')).map(s=>{const rid=s.getAttribute('r:id') || s.getAttribute('id'); let target=relMap[rid] || ''; if(target && !target.startsWith('xl/')) target='xl/'+target.replace(/^\.\.\//,''); return {name:s.getAttribute('name'), path:target};});
}
function getSaisieSheets(entries){const wanted=['Saisie ligne 1',...Array.from({length:11},(_,i)=>String(i+2))]; return wanted.map((name,idx)=>{const found=entries.find(e=>(e.name||'')===name); return found?{...found,num:idx+1}:null;}).filter(Boolean);}
function ensureRow(doc, sheetData, rowNum){let row=Array.from(sheetData.getElementsByTagName('row')).find(r=>parseInt(r.getAttribute('r'),10)===rowNum); if(row) return row; row=doc.createElementNS(XLSX_NS,'row'); row.setAttribute('r',String(rowNum)); const rows=Array.from(sheetData.getElementsByTagName('row')); const next=rows.find(r=>parseInt(r.getAttribute('r'),10)>rowNum); sheetData.insertBefore(row,next||null); return row;}
function removeCell(row, addr){Array.from(row.getElementsByTagName('c')).forEach(c=>{if(c.getAttribute('r')===addr) row.removeChild(c);});}
function setCellNumber(doc, sheetData, addr, value){const rowNum=cellRow(addr); const row=ensureRow(doc,sheetData,rowNum); removeCell(row,addr); const c=doc.createElementNS(XLSX_NS,'c'); c.setAttribute('r',addr); const v=doc.createElementNS(XLSX_NS,'v'); v.textContent=String(value); c.appendChild(v); const cells=Array.from(row.getElementsByTagName('c')); const n=cellColNum(addr); const next=cells.find(x=>cellColNum(x.getAttribute('r'))>n); row.insertBefore(c,next||null);}
function setCellText(doc, sheetData, addr, text){const rowNum=cellRow(addr); const row=ensureRow(doc,sheetData,rowNum); removeCell(row,addr); const c=doc.createElementNS(XLSX_NS,'c'); c.setAttribute('r',addr); c.setAttribute('t','inlineStr'); const is=doc.createElementNS(XLSX_NS,'is'); const t=doc.createElementNS(XLSX_NS,'t'); t.textContent=text; is.appendChild(t); c.appendChild(is); const cells=Array.from(row.getElementsByTagName('c')); const n=cellColNum(addr); const next=cells.find(x=>cellColNum(x.getAttribute('r'))>n); row.insertBefore(c,next||null);}
function clearRange(doc, sheetData, startCol, endCol, startRow, endRow){for(let r=startRow;r<=endRow;r++){const row=Array.from(sheetData.getElementsByTagName('row')).find(x=>parseInt(x.getAttribute('r'),10)===r); if(!row) continue; Array.from(row.getElementsByTagName('c')).forEach(c=>{const ref=c.getAttribute('r'); const cn=cellColNum(ref); if(cn>=colToNum(startCol)&&cn<=colToNum(endCol)) row.removeChild(c);});}}
function countsForGroup(g){return countsForTreesWithHeight(g.trees, saisieHeightForTree);}
function excelAddressFor(diametre, hauteur){const row = 5 + ((diametre - 15) / 5); const hIndex = HAUTEURS.indexOf(hauteur); if(!Number.isInteger(row) || row<5 || row>27 || hIndex<0) return null; const col = colFromNum(colToNum('D') + hIndex); return `${col}${row}`;}
async function forceWorkbookRecalculation(zip){
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  const workbookXml=await zip.file('xl/workbook.xml').async('string');
  const doc=parser.parseFromString(workbookXml,'application/xml');
  const wb=doc.documentElement;
  let calcPr=doc.getElementsByTagName('calcPr')[0];
  if(!calcPr){calcPr=doc.createElementNS(XLSX_NS,'calcPr'); wb.appendChild(calcPr);}
  calcPr.setAttribute('calcMode','auto');
  calcPr.setAttribute('fullCalcOnLoad','1');
  calcPr.setAttribute('forceFullCalc','1');
  calcPr.setAttribute('calcOnSave','1');
  calcPr.setAttribute('iterate','0');
  zip.file('xl/workbook.xml', serializer.serializeToString(doc));
}

// --- CONTRÔLES DE NON-RÉGRESSION EXPORT ---
function validateTreeForExport(t){
  const errors=[];
  if(isResineuxEssence(t.essence)) return errors;
  if(!t.essence) errors.push('essence manquante');
  if(!t.diametre) errors.push('diamètre manquant');
  const h=saisieHeightForTree(t);
  if(!h || h<=0) errors.push('hauteur export nulle ou manquante');
  if(t.diametre && h && !excelAddressFor(Number(t.diametre), Number(h))) errors.push(`hors grille Excel (${t.diametre} cm × ${h} m)`);
  if(isCheneSupTree(t) && !excelAddressFor(Number(t.diametre), Number(t.supHauteur))) errors.push(`plus-value hors grille Excel (${t.diametre} cm × ${t.supHauteur} m)`);
  return errors;
}
function validateWorkbookTemplate(zip, entries){
  const errors=[];
  const saisie=getSaisieSheets(entries);
  if(saisie.length<12) errors.push(`modèle incomplet : ${saisie.length}/12 feuilles de saisie trouvées`);
  if(!getSheetByName(entries,'Plus-value qualité 1')) errors.push('feuille "Plus-value qualité 1" introuvable');
  for(const sh of saisie){ if(!sh.path || !zip.file(sh.path)) errors.push(`feuille introuvable dans le fichier : ${sh.name}`); }
  const pv=getSheetByName(entries,'Plus-value qualité 1');
  if(pv && (!pv.path || !zip.file(pv.path))) errors.push('fichier XML de la feuille "Plus-value qualité 1" introuvable');
  return {ok:errors.length===0, errors, saisieSheets:saisie, pvSheet:pv};
}
function validateExportBeforeWriting(groups, pvTrees, sheets){
  const errors=[];
  if(groups.length>sheets.length) errors.push(`${groups.length} groupes essence/qualité pour ${sheets.length} feuilles disponibles.`);
  feuillusTrees().forEach((t,i)=>{
    const treeErrors=validateTreeForExport(t);
    if(treeErrors.length) errors.push(`Arbre #${t.numero||i+1} : ${treeErrors.join(', ')}`);
  });
  return errors;
}

function escXml(s){return String(s ?? '').replace(/[<>&"']/g,m=>({'<':'&lt;','>':'&gt;','&':'&amp;','"':'&quot;',"'":'&apos;'}[m]));}
function simpleCellXml(addr, value){
  if(typeof value==='number' && Number.isFinite(value)) return `<c r="${addr}"><v>${value}</v></c>`;
  return `<c r="${addr}" t="inlineStr"><is><t>${escXml(value)}</t></is></c>`;
}
function simpleRowXml(r, values){
  return `<row r="${r}">${values.map((v,i)=>simpleCellXml(`${colFromNum(i+1)}${r}`,v)).join('')}</row>`;
}
async function buildSimpleXlsxBlob(sheetName, rows){
  const zip=new JSZip();
  zip.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  zip.folder('_rels').file('.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.folder('xl').file('workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${escXml(sheetName).slice(0,31)}" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.folder('xl').folder('_rels').file('workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
  const sheetRows=rows.map((row,i)=>simpleRowXml(i+1,row)).join('');
  zip.folder('xl').folder('worksheets').file('sheet1.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${sheetRows}</sheetData></worksheet>`);
  return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

function resineuxExportSheetName(index){return index===0?'Saisie ligne 1':String(index+1);}
function resineuxExportGroups(){
  const groups={};
  resineuxTrees().forEach(t=>{
    const q=qualiteLabel(t.qualite)||'sain';
    const key=[t.essence,q].join('|');
    groups[key] ||= {essence:t.essence, qualite:q, nb:0, totalBO:0, trees:[], tariffNumber:t.tariffNumber, v45:t.v45, height45:t.height45, tariffLabel:t.tariffLabel};
    const g=groups[key];
    g.nb++;
    g.totalBO += Number(t.totalBO)||0;
    g.trees.push(t);
  });
  return Object.values(groups).sort((a,b)=>String(a.essence).localeCompare(String(b.essence),'fr') || String(a.qualite).localeCompare(String(b.qualite),'fr'));
}
function resineuxExcelAddressFor(diametre, tariffNumber){
  const d=Number(diametre), t=Number(tariffNumber);
  const row = 5 + ((d - 20) / 5);
  if(!Number.isInteger(row) || row<5 || row>21) return null;
  if(!isSchaefferTariffNumber(t)) return null;
  return `${colFromNum(3 + t)}${row}`; // D=tarif 1, W=tarif 20.
}
function countsForResineuxGroup(g){
  const out={};
  g.trees.forEach(t=>{
    const tariff=Number(t.tariffNumber);
    const key=`${Number(t.diametre)}|${tariff}`;
    out[key]=(out[key]||0)+1;
  });
  return out;
}
function validateResineuxBeforeWriting(groups, sheets){
  const errors=[];
  if(groups.length>sheets.length) errors.push(`${groups.length} groupes essence/qualité résineux pour ${sheets.length} feuilles disponibles.`);
  groups.forEach((g,gi)=>{
    g.trees.forEach(t=>{
      if(!resineuxExcelAddressFor(t.diametre,t.tariffNumber)) errors.push(`${groupLabel(g)} : diamètre ${t.diametre} cm ou tarif ${t.tariffNumber} hors grille résineux.`);
      if(!Number.isFinite(Number(t.v45)) || Number(t.v45)<=0) errors.push(`${groupLabel(g)} : V45 manquant.`);
    });
  });
  return errors;
}
async function exportResineuxWorkbook(){
  const groups=resineuxExportGroups();
  if(!groups.length) return null;
  const res=await fetch(RESINEUX_TEMPLATE_FILE);
  if(!res.ok)return alert('Modèle Excel résineux introuvable dans l’application.');
  const buffer=await res.arrayBuffer();
  const zip=await JSZip.loadAsync(buffer);
  const workbookXml=await zip.file('xl/workbook.xml').async('string');
  const relsXml=await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const entries=findSheetEntries(zip,workbookXml,relsXml);
  const saisieSheets=entries.filter(e=>/^Saisie ligne 1$|^(2|3|4|5|6|7|8|9|10|11|12)$/.test(e.name)).sort((a,b)=>resineuxSheetOrder(a.name)-resineuxSheetOrder(b.name));
  if(saisieSheets.length<12){alert('Export résineux impossible : le modèle ne contient pas toutes les feuilles Saisie ligne 1 à 12.'); return null;}
  const errors=validateResineuxBeforeWriting(groups, saisieSheets);
  if(errors.length){alert('Export résineux impossible :\n' + errors.slice(0,10).join('\n') + (errors.length>10?'\n…':'')); return null;}
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  for(let i=0;i<saisieSheets.length;i++){
    const sheet=saisieSheets[i];
    const xml=await zip.file(sheet.path).async('string');
    const doc=parser.parseFromString(xml,'application/xml');
    const sheetData=doc.getElementsByTagName('sheetData')[0];
    clearRange(doc,sheetData,'D','W',5,21);
    if(i<groups.length){
      const g=groups[i];
      setCellText(doc,sheetData,'B2',groupLabel(g));
      setCellText(doc,sheetData,'B3','Schaeffer-rapide');
      setCellNumber(doc,sheetData,'N3',Number(g.tariffNumber)||Number(g.trees[0]?.tariffNumber)||0);
      const counts=countsForResineuxGroup(g);
      Object.entries(counts).forEach(([key,count])=>{
        const [d,t]=key.split('|').map(Number);
        const addr=resineuxExcelAddressFor(d,t);
        if(addr) setCellNumber(doc,sheetData,addr,count);
      });
    } else {
      setCellText(doc,sheetData,'B2','');
      setCellText(doc,sheetData,'B3','Schaeffer-rapide');
    }
    zip.file(sheet.path,serializer.serializeToString(doc));
  }
  if(zip.file('xl/calcChain.xml')) zip.remove('xl/calcChain.xml');
  await forceWorkbookRecalculation(zip);
  const blob=await zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const a=document.createElement('a'); a.href=URL.createObjectURL(blob); const safe=(state.chantier||'cubage').replace(/[^a-z0-9àâçéèêëîïôûùüÿñæœ -]/gi,'').replace(/\s+/g,'_'); a.download=`Cubons_${safe}_resineux.xlsx`; a.click();
  recordExport('Excel résineux',a.download);
  return a.download;
}
function resineuxSheetOrder(name){return name==='Saisie ligne 1'?1:Number(name);}


// --- SERVICE D’EXPORT ISOLÉ ---
async function exportToTemplate(){
  if(!state.trees.length)return alert('Aucune donnée à exporter.');
  if(typeof JSZip==='undefined')return alert('Le module Excel n’est pas chargé. Rechargez la page.');
  const groups=exportGroups();
  const resin=resineuxTrees();
  if(!groups.length && resin.length){await exportResineuxWorkbook(); render(); alert('Export résineux généré dans un tableur séparé.'); return;}
  const pvTrees=plusValueTrees();
  const res=await fetch(TEMPLATE_FILE);
  if(!res.ok)return alert('Modèle Excel introuvable dans l’application.');
  const buffer=await res.arrayBuffer();
  const zip=await JSZip.loadAsync(buffer);
  const workbookXml=await zip.file('xl/workbook.xml').async('string');
  const relsXml=await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const entries=findSheetEntries(zip,workbookXml,relsXml);
  const templateCheck=validateWorkbookTemplate(zip, entries);
  if(!templateCheck.ok){alert('Export impossible : modèle Excel non conforme.\n' + templateCheck.errors.join('\n')); return;}
  const sheets=templateCheck.saisieSheets;
  const pvSheet=templateCheck.pvSheet;
  const exportErrors=validateExportBeforeWriting(groups, pvTrees, sheets);
  if(exportErrors.length){alert('Export impossible : données hors grille ou incomplètes.\n' + exportErrors.slice(0,8).join('\n') + (exportErrors.length>8?'\n…':'')); return;}
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  for(let i=0;i<sheets.length;i++){
    const sheet=sheets[i]; const xml=await zip.file(sheet.path).async('string'); const doc=parser.parseFromString(xml,'application/xml'); const sheetData=doc.getElementsByTagName('sheetData')[0];
    clearRange(doc,sheetData,'D','X',5,27);
    if(i<groups.length){
      const g=groups[i]; setCellText(doc,sheetData,'B2',groupLabel(g));
      const counts=countsForGroup(g);
      for(const [key, count] of Object.entries(counts)){const [d,h]=key.split('|').map(Number); const addr=excelAddressFor(d,h); if(!addr){alert(`Arbre non exporté : diamètre ${d} cm, hauteur ${h} m hors grille Excel.`); continue;} setCellNumber(doc,sheetData,addr,count);}
    } else {
      setCellText(doc,sheetData,'B2','');
    }
    zip.file(sheet.path,serializer.serializeToString(doc));
  }
  if(pvSheet){
    const xml=await zip.file(pvSheet.path).async('string'); const doc=parser.parseFromString(xml,'application/xml'); const sheetData=doc.getElementsByTagName('sheetData')[0];
    clearRange(doc,sheetData,'D','X',5,27);
    if(pvTrees.length){
      setCellText(doc,sheetData,'B2','Chêne - Qualité supérieure');
      const counts=countsForTreesWithHeight(pvTrees, t=>t.supHauteur);
      for(const [key, count] of Object.entries(counts)){const [d,h]=key.split('|').map(Number); const addr=excelAddressFor(d,h); if(!addr){alert(`Qualité supérieure non exportée : diamètre ${d} cm, hauteur ${h} m hors grille Excel.`); continue;} setCellNumber(doc,sheetData,addr,count);}
    } else {
      setCellText(doc,sheetData,'B2','');
    }
    zip.file(pvSheet.path,serializer.serializeToString(doc));
  }
  if(zip.file('xl/calcChain.xml')) zip.remove('xl/calcChain.xml');
  await writeParametragesSheet(zip);
  await forceWorkbookRecalculation(zip);
  const blob=await zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const a=document.createElement('a'); a.href=URL.createObjectURL(blob); const safe=(state.chantier||'cubage').replace(/[^a-z0-9àâçéèêëîïôûùüÿñæœ -]/gi,'').replace(/\s+/g,'_'); a.download=`Cubons_${safe}_feuillus.xlsx`; a.click(); recordExport('Excel feuillus',a.download);
  if(resin.length) await exportResineuxWorkbook();
  render(); setTimeout(()=>{ if(confirm('Export lancé et enregistré dans l’historique. Voulez-vous verrouiller cette session ?')){state.locked=true; save(); render(); alert('Session verrouillée. Vous pourrez la déverrouiller depuis l’onglet Synthèse.');} else {alert('La session reste modifiable et conservée par sécurité.');}},300);
}
function exportCsv(){if(!state.trees.length)return alert('Aucune donnée à exporter.'); const groups=exportGroups(); let lines=[]; groups.forEach((g,i)=>{lines.push(`${exportSheetName(i)};${groupLabel(g)}`); lines.push('Essence;Qualite;Diametre;Hauteur;Nombre'); const counts=countsForGroup(g); Object.entries(counts).sort().forEach(([key,n])=>{const [d,h]=key.split('|'); lines.push(`${g.essence};${g.qualite};${d};${h};${n}`);}); lines.push('');}); const pv=plusValueTrees(); if(pv.length){lines.push('Plus-value qualité 1;Chêne - Qualité supérieure'); lines.push('Essence;Qualite;Diametre;Hauteur;Nombre'); const counts=countsForTreesWithHeight(pv,t=>t.supHauteur); Object.entries(counts).sort().forEach(([key,n])=>{const [d,h]=key.split('|'); lines.push(`Chêne;Qualité supérieure;${d};${h};${n}`);}); lines.push('');} const blob=new Blob([lines.join('\n')],{type:'text/csv;charset=utf-8'}); const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=`Cubons_${(state.chantier||'cubage').replace(/[^a-z0-9àâçéèêëîïôûùüÿñæœ -]/gi,'').replace(/\s+/g,'_')}.csv`; a.click(); afterExport('CSV',a.download);}
function buildPrintArea(){const groups=exportGroups(); const rows=groups.map((g,i)=>`<div class="print-page"><h1>${exportSheetName(i)} — ${xmlEscape(groupLabel(g))}</h1><p><strong>Nom du fichier :</strong> ${xmlEscape(state.chantier||'')}</p><table><thead><tr><th>Diamètre</th><th>Hauteur</th><th>Nombre</th></tr></thead><tbody>${Object.entries(countsForGroup(g)).sort().map(([key,n])=>{const [d,h]=key.split('|'); return `<tr><td>${d}</td><td>${h}</td><td>${n}</td></tr>`}).join('')}</tbody></table><div class="totals">${g.nb} arbre(s) — ${m3(g.totalBO)} m³ BO courant</div></div>`); const pv=plusValueTrees(); if(pv.length){const counts=countsForTreesWithHeight(pv,t=>t.supHauteur); rows.push(`<div class="print-page"><h1>Plus-value qualité 1 — Chêne - Qualité supérieure</h1><p><strong>Nom du fichier :</strong> ${xmlEscape(state.chantier||'')}</p><table><thead><tr><th>Diamètre</th><th>Hauteur</th><th>Nombre</th></tr></thead><tbody>${Object.entries(counts).sort().map(([key,n])=>{const [d,h]=key.split('|'); return `<tr><td>${d}</td><td>${h}</td><td>${n}</td></tr>`}).join('')}</tbody></table></div>`);} document.getElementById('printArea').innerHTML=rows.join('');}
function printPdf(){if(!state.trees.length)return alert('Aucune donnée à exporter.'); buildPrintArea(); window.print(); afterExport('PDF','Impression PDF');}

function fmtDate(iso){try{return new Date(iso).toLocaleString('fr-FR',{day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit'});}catch(e){return ''}}
function setActiveTab(id){document.querySelectorAll('nav button,.tab').forEach(x=>x.classList.remove('active')); const b=document.querySelector(`nav button[data-tab="${id}"]`); if(b)b.classList.add('active'); const t=document.getElementById(id); if(t)t.classList.add('active'); render();}
function renderResineuxTariffs(){
  const el=document.getElementById('resineuxTarifs');
  if(!el) return;
  state.resineuxSettings = normalizeResineuxSettings(state.resineuxSettings);
  const activeResineux=RESINEUX;
  el.innerHTML = activeResineux.map(e=>{
    const st=state.resineuxSettings[e] || {};
    const v=st.v45 ? `${m3(st.v45)} m³` : '—';
    const n=st.tariffNumber ? `n°${st.tariffNumber}` : '—';
    return `<div class="tariff-row"><label>${xmlEscape(e)}</label><input type="number" min="8" max="40" step="0.5" inputmode="decimal" value="${st.height45 ?? ''}" placeholder="Hauteur Ø45 en m" onchange="setResineuxHeight45('${xmlEscape(e)}', this.value)"><div class="tariff-result"><strong>${n}</strong><span>V45 ${v}</span></div></div>`;
  }).join('');
}
function readParamFields(){
  const c=document.getElementById('chantier'); const m=document.getElementById('martelage'); const o=document.getElementById('observations'); const l=document.getElementById('libre');
  if(c) state.chantier=c.value.trim(); if(m) state.martelage=m.value.trim(); if(o) state.observations=o.value; if(l) state.libre=l.value;
  state.name=state.chantier||state.name||'Session sans nom';
}
function renderParamFields(){
  const c=document.getElementById('chantier'); const m=document.getElementById('martelage'); const o=document.getElementById('observations'); const l=document.getElementById('libre');
  if(c && c.value!==state.chantier)c.value=state.chantier||''; if(m && m.value!==state.martelage)m.value=state.martelage||''; if(o && o.value!==state.observations)o.value=state.observations||''; if(l && l.value!==state.libre)l.value=state.libre||'';
}
function createSession(){const name=(prompt('Nom du fichier / session ?','Nom du fichier')||'').trim(); if(!name)return; readParamFields(); save(); const s=normalizeSession(blankSession(name)); sessions.unshift(s); state=s; activeSessionId=s.id; resetSelection(); save(); setActiveTab('parametrages');}
function resumeSession(id){readParamFields(); save(); const s=sessions.find(x=>x.id===id); if(!s)return; state=normalizeSession(s); activeSessionId=state.id; resetSelection(); save(); setActiveTab('saisie');}
function deleteSession(id){if(sessions.length<=1)return alert('Il faut conserver au moins une session.'); const s=sessions.find(x=>x.id===id); if(!confirm(`Supprimer la session “${s?.name||''}” ?`))return; sessions=sessions.filter(x=>x.id!==id); if(state.id===id){state=sessions[0]; activeSessionId=state.id;} save(); render();}
function exportSession(id){resumeSession(id); setActiveTab('synthese');}
function renderSessions(){const el=document.getElementById('sessionsList'); if(!el)return; el.innerHTML=sessions.map(s=>`<div class="tree"><span><strong>${xmlEscape(s.name||s.chantier||'Session sans nom')}</strong>${s.locked?' <span class="status locked">Verrouillée</span>':' <span class="status open">En cours</span>'}${s.id===state.id?' <span class="muted">(active)</span>':''}<br><span class="muted">${(s.trees||[]).length} arbre(s) — ${((s.exportHistory||[]).length)} export(s) — dernière modification : ${fmtDate(s.updatedAt)}</span></span><span class="tree-actions"><button class="mini" onclick="resumeSession('${s.id}')">Reprendre</button><button class="mini" onclick="exportSession('${s.id}')">Exporter</button><button class="mini danger" onclick="deleteSession('${s.id}')">×</button></span></div>`).join('');}
function renderExportHistory(){const el=document.getElementById('exportHistory'); if(!el)return; const hist=state.exportHistory||[]; if(!hist.length){el.innerHTML='<p class="muted">Aucun export enregistré pour cette session.</p>';return;} el.innerHTML=hist.map(x=>`<div class="export-sheet"><strong>${xmlEscape(x.type||'Export')} — ${fmtDate(x.date)}</strong><br><span class="muted">${xmlEscape(x.fileName||'')} — ${x.trees||0} arbre(s)</span></div>`).join('');}
function renderParcelles(){const el=document.getElementById('parcelles'); if(!el)return; el.innerHTML=''; (state.parcelles||[]).forEach((parc,idx)=>{const wrap=document.createElement('div'); wrap.className='parcel-wrap'; const b=document.createElement('button'); b.textContent=parc; b.className=current.parcelle===parc?'selected':''; b.onclick=()=>{current.parcelle=current.parcelle===parc?null:parc; render();}; const edit=document.createElement('button'); edit.textContent='✎'; edit.className='mini'; edit.onclick=()=>{const nv=(prompt('Modifier la parcelle',parc)||'').trim(); if(!nv)return; state.parcelles[idx]=nv; state.trees.forEach(t=>{if(t.parcelle===parc)t.parcelle=nv;}); if(current.parcelle===parc)current.parcelle=nv; save(); render();}; const del=document.createElement('button'); del.textContent='×'; del.className='mini danger'; del.onclick=()=>{if(confirm(`Supprimer la parcelle “${parc}” ? Les arbres déjà saisis conserveront leur libellé.`)){state.parcelles.splice(idx,1); if(current.parcelle===parc)current.parcelle=null; save(); render();}}; wrap.appendChild(b); wrap.appendChild(edit); wrap.appendChild(del); el.appendChild(wrap);}); if(!state.parcelles.length) el.innerHTML='<p class="muted one-line">Aucune parcelle ajoutée. La saisie peut rester sans parcelle.</p>';}
function addParcelle(){if(guardLocked('ajouter une parcelle'))return; const input=document.getElementById('newParcelleName'); let name=(input?.value||'').trim(); if(!name) name=(prompt('Ajouter une parcelle forestière','PF ')||'').trim(); if(!name)return; if(!state.parcelles.includes(name))state.parcelles.push(name); current.parcelle=name; if(input)input.value=''; save(); render();}
function sheetXmlTemplate(){return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${XLSX_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/></worksheet>`;}
async function writeParametragesSheet(zip){
  const parser=new DOMParser(); const serializer=new XMLSerializer();
  let workbookXml=await zip.file('xl/workbook.xml').async('string');
  let relsXml=await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const wb=parser.parseFromString(workbookXml,'application/xml');
  const rels=parser.parseFromString(relsXml,'application/xml');
  const entries=findSheetEntries(zip,workbookXml,relsXml);
  let entry=entries.find(e=>e.name==='Paramétrages');
  if(!entry){
    const relNodes=Array.from(rels.getElementsByTagName('Relationship'));
    const maxRid=Math.max(0,...relNodes.map(r=>parseInt((r.getAttribute('Id')||'').replace('rId',''),10)).filter(Number.isFinite));
    const rid='rId'+(maxRid+1);
    const wsNums=entries.map(e=>parseInt((e.path||'').match(/sheet(\d+)\.xml/)?.[1]||'0',10)).filter(Boolean);
    const sheetNum=Math.max(0,...wsNums)+1;
    const target=`worksheets/sheet${sheetNum}.xml`;
    const path=`xl/${target}`;
    const rel=rels.createElementNS('http://schemas.openxmlformats.org/package/2006/relationships','Relationship');
    rel.setAttribute('Id',rid); rel.setAttribute('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'); rel.setAttribute('Target',target); rels.documentElement.appendChild(rel);
    const sheets=wb.getElementsByTagName('sheets')[0];
    const maxSheetId=Math.max(0,...Array.from(wb.getElementsByTagName('sheet')).map(sh=>parseInt(sh.getAttribute('sheetId'),10)).filter(Number.isFinite));
    const sh=wb.createElementNS(XLSX_NS,'sheet'); sh.setAttribute('name','Paramétrages'); sh.setAttribute('sheetId',String(maxSheetId+1)); sh.setAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','r:id',rid); sheets.insertBefore(sh,sheets.firstChild);
    zip.file('xl/workbook.xml',serializer.serializeToString(wb));
    zip.file('xl/_rels/workbook.xml.rels',serializer.serializeToString(rels));
    const ct=parser.parseFromString(await zip.file('[Content_Types].xml').async('string'),'application/xml');
    const ov=ct.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types','Override'); ov.setAttribute('PartName',`/${path}`); ov.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'); ct.documentElement.appendChild(ov); zip.file('[Content_Types].xml',serializer.serializeToString(ct));
    zip.file(path,sheetXmlTemplate()); entry={name:'Paramétrages',path};
  }
  const xml=await zip.file(entry.path).async('string'); const doc=parser.parseFromString(xml,'application/xml'); const sheetData=doc.getElementsByTagName('sheetData')[0];
  ['A1','A3','B3','A5','B5','A7','B7','A9','B9','T25','A82','A83','A84'].forEach(addr=>{const row=Array.from(sheetData.getElementsByTagName('row')).find(r=>parseInt(r.getAttribute('r'),10)===cellRow(addr)); if(row) removeCell(row,addr);});
  setCellText(doc,sheetData,'A1','Paramétrages');
  setCellText(doc,sheetData,'A3','Nom du fichier'); setCellText(doc,sheetData,'B3',state.chantier||'');
  setCellText(doc,sheetData,'A5','Martelage / estimation'); setCellText(doc,sheetData,'B5',state.martelage||'');
  setCellText(doc,sheetData,'A7','Observations / points importants'); setCellText(doc,sheetData,'B7',state.observations||'');
  setCellText(doc,sheetData,'A9','Entrée libre'); setCellText(doc,sheetData,'B9',state.libre||'');
  setCellText(doc,sheetData,'T25',state.martelage||'');
  setCellText(doc,sheetData,'A82',state.martelage||'');
  setCellText(doc,sheetData,'A83',state.observations||'');
  setCellText(doc,sheetData,'A84',state.libre||'');
  zip.file(entry.path,serializer.serializeToString(doc));
}

function duplicateLastTree(){
  if(guardLocked('dupliquer un arbre'))return;
  const t=(state.trees||[])[state.trees.length-1];
  if(!t){showFeedback('Aucun arbre à dupliquer'); return;}
  if(t.parcelle && !state.parcelles.includes(t.parcelle)) state.parcelles.push(t.parcelle);
  if(!state.projectEssences.includes(t.essence)) state.projectEssences.push(t.essence);
  setSelection({parcelle:t.parcelle||null, essence:t.essence, diametre:t.diametre, hauteur:t.hauteur, qualite:normalizeQualites(t.qualite), hasSup:!!t.hasSup, supHauteur:t.supHauteur||null});
  setEditIndex(null);
  render();
  showFeedback('🔁 Dernier arbre repris');
  scrollToParcelle();
}
function runSelfTests(){
  const results=[];
  const test=(name, ok)=>results.push({test:name, ok:!!ok});
  try{
    test('clé gros doigts définie', typeof BIG_FINGERS_MODE_KEY==='string' && BIG_FINGERS_MODE_KEY.length>0);
    test('aucune configuration prix active', typeof DEFAULT_PRICES==='undefined');
    test('Chêne classé feuillu', isFeuilluEssence('Chêne'));
    test('Douglas classé résineux', isResineuxEssence('Douglas'));
    const feuillu=calculateTreeVolume({essence:'Châtaignier',diametre:40,hauteur:10});
    test('cubage feuillu renvoie un volume', feuillu && feuillu.totalBO>0 && feuillu.cubageType==='doubleEntry');
    const cheneSup=calculateTreeVolume({essence:'Chêne',diametre:50,hauteur:12,hasSup:true,supHauteur:4});
    test('chêne supérieur sépare sup et sciage sans modifier le total', cheneSup && cheneSup.sup>0 && cheneSup.sciage>0 && Math.abs(cheneSup.totalBO-adrianII(50,12))<0.000001);
    const resin=calculateTreeVolume({essence:'Douglas',diametre:40});
    test('résineux routé vers Schaeffer rapide entrée simple', resin && resin.cubageGroup===ESSENCE_GROUPS.RESINEUX && resin.cubageType==='singleEntry' && resin.cubageMethod===CUBAGE_METHODS.SCHAEFFER_RAPIDE && resin.tariffNumber===15 && Math.abs(resin.v45-2.268)<0.01);
    test('Schaeffer rapide exact à 45 cm', Math.abs(schaefferRapideVolume(45,2.2)-2.2)<0.000001);
    test('adresse Excel feuillus stable', excelAddressFor(15,2)==='D5' && excelAddressFor(40,10)==='L10');
    test('validation saisie bloque hauteur sup incohérente', validateTreeInput({essence:'Chêne',diametre:40,hauteur:4,hasSup:true,supHauteur:6}).length>0);
    test('validation export détecte hors grille', validateTreeForExport({essence:'Chêne',diametre:130,hauteur:10}).length>0);
    test('version session définie', APP_VERSION==='17.1-schaeffer-resineux-template' && SESSION_SCHEMA_VERSION===4);
  }catch(e){results.push({test:'exception self-test', ok:false, error:e.message});}
  const failed=results.filter(r=>!r.ok);
  if(failed.length){console.warn('Cubons V16.1b — tests échoués', failed);}
  else{console.info('Cubons V16.1b — tests OK', results);}
  return {ok:failed.length===0, results};
}
window.CUBONS_SELF_TESTS = runSelfTests;

function render(){readParamFields(); renderSessionBadge(); renderParamFields(); renderResineuxTariffs(); renderSessions(); renderParcelles(); renderEssences(); renderButtons('diametres',DIAMETRES,'diametre'); renderButtons('hauteurs',HAUTEURS,'hauteur'); renderButtons('supHauteurs',SUP_HAUTEURS,'supHauteur'); renderQualites(); document.getElementById('diametreValue').textContent=current.diametre||'—'; document.getElementById('hauteurValue').textContent=isResineuxEssence(current.essence)?'non requis':(current.hauteur||'—'); document.getElementById('supHauteurValue').textContent=current.supHauteur||'—'; document.getElementById('cheneSupCard').style.display=current.essence==='Chêne'?'block':'none'; document.getElementById('supOptions').className=''; renderPreview(); renderLast(); renderSummary(); renderExportPlan(); renderExportHistory(); setInputsDisabled(); document.getElementById('addTree').textContent=editIndex!==null?'Enregistrer la modification':'Ajouter l’arbre'; document.getElementById('cancelEdit').className=editIndex!==null?'secondary':'secondary hidden'; save();}
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>setActiveTab(b.dataset.tab));
document.getElementById('newSession').onclick=createSession;
const startGuideSessionButton = document.getElementById('startGuideSession');
if (startGuideSessionButton) {
  startGuideSessionButton.onclick = function(){
    createSession();
    setActiveTab('parametrages');
  };
}
document.getElementById('confirmEssence').onclick=confirmEssence; document.getElementById('confirmQualite').onclick=confirmQualite;
document.getElementById('addParcelle').onclick=addParcelle;
['chantier','martelage','observations','libre'].forEach(id=>{const el=document.getElementById(id); if(el) el.oninput=()=>{readParamFields(); save(); renderSessions(); renderSummary(); renderExportPlan();};});
document.getElementById('addTree').onclick=addTree; const undoBtn=document.getElementById('undoLastTree'); if(undoBtn) undoBtn.onclick=undoLastTree; document.getElementById('cancelEdit').onclick=cancelEdit; document.getElementById('exportModele').onclick=exportToTemplate; document.getElementById('exportCsv').onclick=exportCsv; document.getElementById('printPdf').onclick=printPdf; document.getElementById('clearAll').onclick=confirmReset; document.getElementById('toggleLock').onclick=toggleLock; document.getElementById('gloveToggle').onclick=toggleGloveMode; const bigBtn=document.getElementById('bigFingerToggle'); if(bigBtn)bigBtn.onclick=toggleBigFingersMode; const dupBtn=document.getElementById('duplicateTree'); if(dupBtn)dupBtn.onclick=duplicateLastTree;
if(localStorage.getItem(GLOVE_MODE_KEY)==='1'){document.body.classList.add('glove-mode');} if(localStorage.getItem(BIG_FINGERS_MODE_KEY)==='1'){document.body.classList.add('big-fingers-mode');}  const __rainBtn=document.getElementById('gloveToggle'); if(__rainBtn)__rainBtn.textContent=document.body.classList.contains('glove-mode')?'🌧️ Pluie activée':'🌧️ Pluie'; const __bigBtn=document.getElementById('bigFingerToggle'); if(__bigBtn)__bigBtn.textContent=document.body.classList.contains('big-fingers-mode')?'🖐️ Gros doigts activé':'🖐️ Gros doigts';
if('serviceWorker' in navigator){navigator.serviceWorker.register('service-worker.js');}
runSelfTests();
render();
