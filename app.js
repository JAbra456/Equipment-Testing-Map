let DATA=null, map=null, markersLayer=null, markerById=new Map(), selectedId=null;
const $=id=>document.getElementById(id);
const geocodeCache=new Map();
const CACHE_KEY='equipmentTestingMap.geocodeCache.v2';
let autoPlotRunning=false, plotGeneration=0;
const escapeHtml=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
function initMap(){
  map=L.map('map').setView([40.72,-73.9],8);
  L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:19,attribution:'&copy; OpenStreetMap contributors'}).addTo(map);
  markersLayer=L.layerGroup().addTo(map);
}
let loading=false;
async function fetchWorkbook(path){
  const r=await fetch(path+'?v='+Date.now(),{cache:'no-store'});
  if(!r.ok)throw new Error('Could not load '+path+' (HTTP '+r.status+'). Check the filename and folder.');
  return new File([await r.arrayBuffer()],path.split('/').pop());
}
async function loadBundled(){
  if(loading)return;
  loading=true; $('resetData').disabled=true; $('equipmentFile').disabled=true;
  try{
    const [locations,equipment]=await Promise.all([fetchWorkbook('data/Locations.xlsx'),fetchWorkbook('data/Testing_Lists.xlsx')]);
    const wb=XLSX.read(await locations.arrayBuffer(),{type:'array'});
    const sheet=wb.Sheets.Sheet2||wb.Sheets[wb.SheetNames[0]];
    const rows=XLSX.utils.sheet_to_json(sheet,{defval:'',raw:false});
    const fields=['Facility Code','Facility Name','Address 1','Address 2','City','State','ZIP'];
    const headers=Object.keys(rows[0]||{});
    const cols=Object.fromEntries(fields.map(h=>[h,findColumn(headers,h)]));
    if(fields.some(h=>!cols[h]))throw new Error('Missing facility address columns: '+fields.filter(h=>!cols[h]).join(', '));
    const sites=rows.map((r,i)=>{
      const get=h=>cellText(r[cols[h]]);
      const code=get('Facility Code');
      const site={id:'site-'+(i+1),facilityCode:code,matchCode:code.split(' - ').pop().trim().toUpperCase(),facilityName:get('Facility Name'),address1:get('Address 1'),address2:get('Address 2'),city:get('City'),state:get('State'),zip:get('ZIP'),equipment:[],equipmentCount:0};
      site.fullAddress=[site.address1,site.address2,site.city,site.state,site.zip].filter(Boolean).join(', ');
      return site;
    });
    await importEquipmentWorkbook(equipment,false,{sites});
    $('dataLoadedAt').textContent='Shared workbooks loaded: '+new Date().toLocaleString();
  }finally{loading=false; $('resetData').disabled=false; $('equipmentFile').disabled=false;}
}
function buildFilters(){
  const states=[...new Set(DATA.sites.map(s=>s.state).filter(Boolean))].sort();
  $('stateFilter').innerHTML='<option value="">All states</option>'+states.map(s=>`<option>${escapeHtml(s)}</option>`).join('');
  const mods=[...new Set(DATA.sites.flatMap(s=>s.equipment.map(e=>e.modality)).filter(Boolean))].sort();
  $('modalityFilter').innerHTML='<option value="">All modalities</option>'+mods.map(m=>`<option>${escapeHtml(m)}</option>`).join('');
}
function filteredSites(){
  if(!DATA)return [];
  const q=$('search').value.trim().toLowerCase(), state=$('stateFilter').value, due=$('dueOnly').checked, mod=$('modalityFilter').value;
  return DATA.sites.filter(s=>{
    const equipment=s.equipment||[];
    const hasMod=!mod||equipment.some(e=>e.modality===mod);
    const hay=[s.facilityCode,s.facilityName,s.fullAddress,s.city,s.state,s.zip,...equipment.flatMap(e=>[e.unit,e.department,e.modality,e.type])].join(' ').toLowerCase();
    return (!q||hay.includes(q))&&(!state||s.state===state)&&(!due||equipment.length>0)&&hasMod;
  });
}
function renderAll(){
  buildFilters();
  $('siteTotal').textContent=DATA.sites.length.toLocaleString();
  $('siteWithEquipment').textContent=DATA.sites.filter(s=>s.equipmentCount>0).length.toLocaleString();
  $('equipmentTotal').textContent=DATA.matchedEquipmentRecords.toLocaleString();
  renderList();
  syncVisibleMarkers();
  autoPlotEquipmentSites();
  $('unmatchedPanel').innerHTML=DATA.unmatchedEquipment.length
    ? `<strong>${DATA.unmatchedEquipment.length} equipment records need facility-code matching.</strong> <button id="showUnmatched">View unmatched</button>`
    : 'All equipment records matched.';
  const b=$('showUnmatched'); if(b)b.onclick=showUnmatched;
}
function renderList(){
  const items=filteredSites(); $('resultCount').textContent=`${items.length.toLocaleString()} shown`;
  $('facilityList').innerHTML=items.length?items.map(s=>`
    <button class="facility-row ${selectedId===s.id?'active':''}" data-id="${escapeHtml(s.id)}">
      <span class="dot ${s.equipmentCount?'due':''}"></span>
      <span><strong>${escapeHtml(s.facilityName||s.facilityCode||'Unnamed facility')}</strong><small>${escapeHtml(s.facilityCode)} · ${escapeHtml([s.city,s.state,s.zip].filter(Boolean).join(', '))}</small></span>
      ${s.equipmentCount?`<span class="count">${s.equipmentCount} due</span>`:''}
    </button>`).join(''):'<div class="empty">No facilities match these filters.</div>';
  document.querySelectorAll('.facility-row').forEach(b=>b.addEventListener('click',()=>selectSite(b.dataset.id,true)));
  syncVisibleMarkers();
}
function syncVisibleMarkers(){
  if(!markersLayer)return;
  const visible=new Set(filteredSites().map(s=>s.id));
  for(const s of DATA.sites){
    const marker=markerById.get(s.id); if(!marker)continue;
    if(visible.has(s.id)){if(!markersLayer.hasLayer(marker))marker.addTo(markersLayer);}
    else if(markersLayer.hasLayer(marker))markersLayer.removeLayer(marker);
  }
}
function showUnmatched(){
  const lines=DATA.unmatchedEquipment.map(e=>`<div class="equipment-card"><strong>${escapeHtml(e.unit||'Unnamed equipment')}</strong><p>FACILITY: ${escapeHtml(e.facility)} · ${escapeHtml(e.department)}</p><p>${escapeHtml(e.modality)} / ${escapeHtml(e.type)} · Due month: ${escapeHtml(e.monthDue)}</p></div>`).join('');
  $('detailContent').innerHTML=`<h2>Unmatched equipment</h2><p class="sub">These records were not assigned to a facility because no unique code match was found.</p>${lines}`;
  $('detailPanel').classList.remove('hidden');
}
function selectSite(id,zoom){
  const s=DATA.sites.find(x=>x.id===id);if(!s)return;selectedId=id;renderList();showDetails(s);
  const marker=markerById.get(id);if(marker&&zoom){map.setView(marker.getLatLng(),Math.max(map.getZoom(),13));marker.openPopup();}
  else if(zoom){geocodeSite(s).then(pos=>{if(pos){map.setView(pos,13);markerById.get(id)?.openPopup();}});}
}
function showDetails(s){
  const equipment=s.equipment||[];
  const cards=equipment.length?equipment.map(e=>`<div class="equipment-card"><strong>${escapeHtml(e.unit||'Unnamed equipment')}</strong><p>${escapeHtml(e.department)}</p><div class="tags">${[e.modality,e.type,e.frequency,e.monthDue?`Due month: ${e.monthDue}`:''].filter(Boolean).map(t=>`<span class="tag">${escapeHtml(t)}</span>`).join('')}</div></div>`).join(''):'<p class="sub">No equipment currently appears on the testing list for this facility.</p>';
  $('detailContent').innerHTML=`<h2>${escapeHtml(s.facilityName||s.facilityCode||'Unnamed facility')}</h2><p class="sub">${escapeHtml(s.facilityCode)}</p>
    <div class="detail-meta"><div class="meta"><span>Address</span><strong>${escapeHtml([s.address1,s.address2].filter(Boolean).join(', ')||'Not provided')}</strong></div><div class="meta"><span>City / State / ZIP</span><strong>${escapeHtml([s.city,s.state,s.zip].filter(Boolean).join(', ')||'Not provided')}</strong></div></div>
    <div class="equipment-title"><strong>Equipment to be tested</strong><span>${equipment.length} record(s)</span></div>${cards}`;
  $('detailPanel').classList.remove('hidden');
}
async function geocodeSite(s){
  const cacheKey=s.fullAddress||s.id;
  if(geocodeCache.has(cacheKey)){const cached=geocodeCache.get(cacheKey);if(cached)addMarker(s,cached);return cached;}
  const query=s.fullAddress;
  if(!query)return null;
  try{
    // Address lookup is on demand and cached for this browser session.
    const url='https://nominatim.openstreetmap.org/search?format=jsonv2&limit=1&q='+encodeURIComponent(query);
    const r=await fetch(url,{headers:{'Accept':'application/json'}});
    if(!r.ok)throw new Error('Geocoding request failed');
    const rows=await r.json();const pos=rows.length?[Number(rows[0].lat),Number(rows[0].lon)]:null;
    geocodeCache.set(cacheKey,pos);saveGeocodeCache();if(pos&&DATA?.sites.includes(s))addMarker(s,pos);return pos;
  }catch(e){console.warn('Could not locate',s.facilityCode,e);return null;}
}
function addMarker(s,pos){
  if(markerById.has(s.id))return;
  const marker=L.circleMarker(pos,{radius:7,color:s.equipmentCount?'#b42318':'#315b89',weight:2,fillColor:s.equipmentCount?'#ef4444':'#5b9bd5',fillOpacity:.85});
  marker.bindPopup(`<strong>${escapeHtml(s.facilityName||s.facilityCode)}</strong><br>${escapeHtml(s.facilityCode)}<br>${s.equipmentCount} equipment record(s)`);
  marker.on('click',()=>{selectedId=s.id;renderList();showDetails(s);});
  marker.addTo(markersLayer);markerById.set(s.id,marker);
}
function loadGeocodeCache(){
  try{const saved=JSON.parse(localStorage.getItem(CACHE_KEY)||'{}');for(const [k,v] of Object.entries(saved))geocodeCache.set(k,v);}catch(e){console.warn('Geocode cache could not be loaded',e);}
}
function saveGeocodeCache(){
  try{localStorage.setItem(CACHE_KEY,JSON.stringify(Object.fromEntries(geocodeCache)));}catch(e){console.warn('Geocode cache could not be saved',e);}
}
const sleep=ms=>new Promise(resolve=>setTimeout(resolve,ms));
async function autoPlotEquipmentSites(){
  if(autoPlotRunning)return;autoPlotRunning=true;const runId=++plotGeneration;
  const targets=DATA.sites.filter(s=>s.equipmentCount>0&&s.fullAddress);
  const status=$('mapStatus');let located=0,attempted=0;
  // Restore any previously geocoded sites immediately from this browser's persistent cache.
  for(const s of targets){const cached=geocodeCache.get(s.fullAddress);if(cached){addMarker(s,cached);located++;}}
  syncVisibleMarkers();
  const pending=targets.filter(s=>!geocodeCache.has(s.fullAddress));
  if(status)status.textContent=`Showing ${located} of ${targets.length} testing locations; locating ${pending.length} more…`;
  const bounds=[];
  for(const s of targets){const m=markerById.get(s.id);if(m)bounds.push(m.getLatLng());}
  if(bounds.length)map.fitBounds(bounds,{padding:[30,30],maxZoom:10});
  // Public Nominatim is limited to roughly one request per second. Keep requests serial and cache results.
  for(const s of pending){
    if(runId!==plotGeneration)return;
    attempted++;
    const pos=await geocodeSite(s);if(pos)located++;
    if(status)status.textContent=`Locating testing sites: ${located} found · ${attempted} of ${pending.length} new addresses checked`;
    syncVisibleMarkers();
    if(attempted<pending.length)await sleep(1100);
  }
  if(runId!==plotGeneration)return;
  const finalBounds=[];for(const s of targets){const m=markerById.get(s.id);if(m&&filteredSites().some(x=>x.id===s.id))finalBounds.push(m.getLatLng());}
  if(finalBounds.length)map.fitBounds(finalBounds,{padding:[30,30],maxZoom:10});
  if(status)status.textContent=`Map populated: ${located} of ${targets.length} facilities with equipment located. Results are saved in this browser for next time.`;
  autoPlotRunning=false;
}
$('search').addEventListener('input',renderList);
$('stateFilter').addEventListener('change',renderList);
$('dueOnly').addEventListener('change',renderList);
$('modalityFilter').addEventListener('change',renderList);
$('closeDetails').onclick=()=>$('detailPanel').classList.add('hidden');
function normalizeHeader(value){return String(value??'').trim().toLowerCase().replace(/[^a-z0-9]/g,'');}
function cellText(value){
  if(value===null||value===undefined)return '';
  if(value instanceof Date)return value.toLocaleDateString('en-US');
  return String(value).trim();
}
function findColumn(headers,name){
  const wanted=normalizeHeader(name);
  return headers.find(h=>normalizeHeader(h)===wanted);
}
async function importEquipmentWorkbook(file,manual=true,target=DATA){
  if(!target)throw new Error("Load the facility reference first.");
  if(typeof XLSX==='undefined')throw new Error('The Excel reader did not load. Check your internet connection and refresh the page.');
  const bytes=await file.arrayBuffer();
  const workbook=XLSX.read(bytes,{type:'array',cellDates:true});
  const sheetName=workbook.SheetNames.includes('Not Completed')?'Not Completed':workbook.SheetNames[0];
  if(!sheetName)throw new Error('The workbook does not contain a worksheet.');
  const rows=XLSX.utils.sheet_to_json(workbook.Sheets[sheetName],{defval:'',raw:false});
  const headers=(XLSX.utils.sheet_to_json(workbook.Sheets[sheetName],{header:1,defval:"",raw:false})[0]||[]).map(String);
  const required=['FACILITY','UNIT','DEPARTMENT','MODALITY','TYPE','FREQUENCY','Month_Due'];
  const missing=required.filter(h=>!findColumn(headers,h));
  if(missing.length)throw new Error('Missing required column(s): '+missing.join(', '));
  const col=Object.fromEntries(required.map(h=>[h,findColumn(headers,h)]));
  const lookup=new Map();
  for(const site of target.sites){
    const key=String(site.matchCode||'').trim().toUpperCase();
    if(!lookup.has(key))lookup.set(key,[]);
    lookup.get(key).push(site);
  }
  const unmatched=[];let imported=0;
  for(const site of target.sites){site.equipment=[];site.equipmentCount=0;}
  for(const row of rows){
    const facility=cellText(row[col.FACILITY]).toUpperCase();
    const rec={
      parent:cellText(row[findColumn(headers,'PARENT')]),
      facility:cellText(row[col.FACILITY]),
      unit:cellText(row[col.UNIT]),
      department:cellText(row[col.DEPARTMENT]),
      modality:cellText(row[col.MODALITY]),
      type:cellText(row[col.TYPE]),
      frequency:cellText(row[col.FREQUENCY]),
      monthDue:cellText(row[col.Month_Due])
    };
    const matches=lookup.get(facility)||[];
    if(matches.length===1){matches[0].equipment.push(rec);matches[0].equipmentCount++;imported++;}
    else{rec.matchStatus=matches.length?'Ambiguous facility code':'No matching facility code';unmatched.push(rec);}
  }
  // Invalidate any previous background geocoding loop so the new import can refresh the map cleanly.
  plotGeneration++;autoPlotRunning=false;
  markersLayer.clearLayers(); markerById.clear(); selectedId=null; $('detailPanel').classList.add('hidden');
  target.generatedFrom=['Bundled facility address reference',file.name];
  target.equipmentRecordCount=rows.length;
  target.matchedEquipmentRecords=imported;
  target.unmatchedEquipmentRecords=unmatched.length;
  target.unmatchedEquipment=unmatched;
  DATA=target;
  renderAll();
  const status=$('mapStatus');
  if(status)status.textContent=`Imported ${rows.length} equipment records: ${imported} matched to ${new Set(target.sites.filter(s=>s.equipmentCount).map(s=>s.id)).size} facilities; ${unmatched.length} unmatched.`;
  if(manual) $('dataLoadedAt').textContent='Local override loaded: '+new Date().toLocaleString();
  if(manual) alert(`Equipment list updated.\n\n${rows.length} records read\n${imported} matched\n${unmatched.length} unmatched\n\nFacility addresses were retained from the bundled address reference.`);
}
$('equipmentFile').addEventListener('change',async ev=>{
  const file=ev.target.files[0];if(!file)return;
  try{await importEquipmentWorkbook(file);}
  catch(e){console.error(e);alert('Could not import the Excel workbook: '+e.message);}
  finally{ev.target.value='';}
});
$('resetData').onclick=()=>loadBundled().catch(e=>alert(e.message));
$('resetData').textContent='Refresh shared data';
const loadedLabel=document.createElement('span');loadedLabel.id='dataLoadedAt';loadedLabel.style.fontSize='12px';$('resetData').after(loadedLabel);
loadGeocodeCache();initMap();loadBundled().catch(e=>{ $('mapStatus').textContent=e.message; alert(e.message); });
