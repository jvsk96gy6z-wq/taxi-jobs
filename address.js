// Address suggestions: past addresses first (works offline), then free online lookups.
const boxes=[];
function clearSuggestions(){boxes.forEach(c=>c())}
function label(p){
  const street=[p.housenumber,p.street].filter(Boolean).join(' ');
  return [...new Set([p.name,street,p.district,p.city,p.postcode].filter(Boolean))].join(', ');
}
async function lookup(q,signal){
  const get=async u=>{const r=await fetch(u,{signal});if(!r.ok)throw Error(r.status);return r.json()};
  if(/^[a-z]{1,2}\d[a-z\d]?\s*\d[a-z]{0,2}$/i.test(q)){
    const d=await get('https://api.postcodes.io/postcodes/'+encodeURIComponent(q)+'/autocomplete');
    if(d.result)return d.result;
  }
  // lat/lon favour Essex; bbox limits results to around the UK
  const d=await get('https://photon.komoot.io/api/?limit=6&lang=en&lat=51.75&lon=0.55&zoom=9&location_bias_scale=0.3&bbox=-8.7,49.8,1.8,60.9&q='+encodeURIComponent(q));
  return d.features.filter(f=>!f.properties.countrycode||f.properties.countrycode==='GB').map(f=>label(f.properties));
}
function suggest(input,box,getJobs){
  let timer,ctrl;
  const clear=()=>{clearTimeout(timer);if(ctrl)ctrl.abort();box.replaceChildren()};
  boxes.push(clear);
  const show=list=>box.replaceChildren(...[...new Set(list)].slice(0,6).map(text=>{
    const b=document.createElement('button');b.type='button';b.textContent=text;
    b.onclick=()=>{input.value=text;clear()};return b;
  }));
  input.addEventListener('focus',()=>boxes.forEach(c=>c!==clear&&c()));
  input.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();clear();input.blur()}});
  input.addEventListener('input',()=>{
    clear();
    const q=input.value.trim(), low=q.toLowerCase();
    if(q.length<2)return;
    const past=[...new Set(getJobs().flatMap(j=>[j.from,j.to]).filter(a=>a&&a.toLowerCase().includes(low)))].slice(0,3);
    show(past);
    if(q.length<3)return;
    timer=setTimeout(async()=>{
      ctrl=new AbortController();const mine=ctrl;
      try{const found=await lookup(q,mine.signal);if(!mine.signal.aborted)show([...past,...found])}catch(e){}
    },400);
  });
}
