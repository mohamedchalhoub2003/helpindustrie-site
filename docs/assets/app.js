/* HELP INDUSTRIE — scripts communs */
(function(){
const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];
const ROOT=document.body.dataset.root||'';
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const norm=s=>String(s||'').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'');

/* ---------- Menu overlay ---------- */
const ov=$('#overlay');
const openMenu=()=>{ov.classList.add('open');document.body.classList.add('lock');setTimeout(()=>{const i=ov.querySelector('input');if(i&&innerWidth>1024)i.focus()},300)};
const closeMenu=()=>{ov.classList.remove('open');document.body.classList.remove('lock')};
$('#menuBtn')?.addEventListener('click',openMenu);
$('#menuClose')?.addEventListener('click',closeMenu);
addEventListener('keydown',e=>{if(e.key==='Escape')closeMenu()});
ov?.addEventListener('click',e=>{if(e.target.closest('a'))closeMenu()});
const nav=$('#nav');
const shrink=()=>{if(!nav)return;const s=Math.min(1,Math.max(0,scrollY/220));nav.style.setProperty('--s',s.toFixed(3));nav.classList.toggle('scrolled',scrollY>20)};
addEventListener('scroll',()=>requestAnimationFrame(shrink),{passive:true});shrink();

/* ---------- Devis (panier partagé entre les pages) ---------- */
let quote=[];try{quote=JSON.parse(localStorage.getItem('hi_quote')||'[]')}catch(e){}
const save=()=>{try{localStorage.setItem('hi_quote',JSON.stringify(quote))}catch(e){}};
function toast(html){const t=$('#toast');if(!t)return;t.innerHTML=html;t.classList.add('show');clearTimeout(t._t);t._t=setTimeout(()=>t.classList.remove('show'),2800)}
window.HI_toast=toast;
function paintQuote(){
  const c=$('#qCount');if(c){c.textContent=quote.length;c.classList.add('bump');setTimeout(()=>c.classList.remove('bump'),300)}
  $$('.add-quote').forEach(b=>{const on=quote.includes(b.dataset.item);b.classList.toggle('added',on);
    b.innerHTML=on?'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3"><path d="M20 6L9 17l-5-5"/></svg><span class="lbl">Ajouté au devis</span>'
                  :'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6"><path d="M12 5v14M5 12h14"/></svg><span class="lbl">Ajouter au devis</span>';
    b.title=on?'Retirer du devis':'Ajouter au devis'});
  const ul=$('#qList');
  if(ul) ul.innerHTML=quote.length?quote.map((q,i)=>`<li>${esc(q)}<button type="button" aria-label="Retirer" data-rm="${i}">×</button></li>`).join(''):'<span class="none">Aucun article : parcourez le catalogue ou décrivez votre besoin ci-dessous.</span>';
}
window.HI_paintQuote=paintQuote;
document.addEventListener('click',e=>{
  const b=e.target.closest('.add-quote');
  if(b){e.preventDefault();const it=b.dataset.item,i=quote.indexOf(it);
    if(i>-1){quote.splice(i,1);toast('Article retiré du devis')}else{quote.push(it);toast(`Ajouté au devis · <a href="${ROOT}contact.html">Voir ma demande (${quote.length})</a>`)}
    save();paintQuote();return}
  const r=e.target.closest('[data-rm]');if(r){quote.splice(+r.dataset.rm,1);save();paintQuote()}
});
paintQuote();

/* ---------- Formulaire de devis ---------- */
const form=$('#quoteForm');
if(form){
  const p=new URLSearchParams(location.search);
  if(p.get('domaine')){const s=$('#fs');[...s.options].forEach(o=>{if(norm(o.text).startsWith(norm(p.get('domaine')).slice(0,6)))s.value=o.text})}
  if(p.get('objet')) $('#fm').value=p.get('objet');
  form.addEventListener('submit',e=>{
    e.preventDefault();
    const n=$('#fn'),em=$('#fe'),m=$('#fm');let ok=true;
    [n,em,m].forEach(f=>{const bad=!f.value.trim()||(f.type==='email'&&!/^\S+@\S+\.\S+$/.test(f.value));f.style.borderColor=bad?'#E5484D':'';if(bad)ok=false});
    if(!ok){toast('Merci de compléter les champs obligatoires (*)');return}
    const body=[`Nom : ${n.value}`,`Entreprise : ${$('#fc').value||'-'}`,`E-mail : ${em.value}`,`Téléphone : ${$('#ft').value||'-'}`,`Domaine : ${$('#fs').value}`,'',
      quote.length?'Articles :\n- '+quote.join('\n- '):'','','Besoin :',m.value].join('\n');
    location.href=`mailto:ventes@helpindustrie.com?subject=${encodeURIComponent('Demande de devis - '+($('#fc').value||n.value))}&body=${encodeURIComponent(body)}`;
    $('#formOk').style.display='block';
  });
}

/* ---------- Onglets services (avec ancre #pneumatique…) ---------- */
const tabs=$('#svcTabs');
if(tabs){
  const show=i=>{$$('.svc-tab').forEach(t=>t.classList.toggle('active',t.dataset.i==i));$$('.svc-panel').forEach(p=>p.classList.toggle('active',p.dataset.i==i))};
  tabs.addEventListener('click',e=>{const t=e.target.closest('.svc-tab');if(t){show(t.dataset.i);history.replaceState(null,'','#'+t.dataset.slug)}});
  const fromHash=()=>{const t=$(`.svc-tab[data-slug="${location.hash.slice(1)}"]`);if(t){show(t.dataset.i);$('#services')?.scrollIntoView()}};
  addEventListener('hashchange',fromHash);fromHash();
}

/* ---------- Calculateur de fuites ---------- */
if($('#r1')){
  const fr=n=>Math.round(n).toLocaleString('fr-FR');
  const calc=()=>{const n=+$('#r1').value,d=+$('#r2').value,h=+$('#r3').value,p=+$('#r4').value;
    $('#o1').textContent=n;$('#o2').textContent=d.toLocaleString('fr-FR')+' mm';$('#o3').textContent=fr(h)+' h';$('#o4').textContent=p;
    const kwh=0.7*d*d*n*3.6*h*0.12;$('#resKwh').textContent=fr(kwh);$('#resCost').textContent=fr(kwh*p)};
  ['#r1','#r2','#r3','#r4'].forEach(id=>$(id).addEventListener('input',calc));calc();
}

/* ---------- Titre rotatif ---------- */
const rot=$('#rot');
if(rot){const w=["pneumatique","étanchéité","électrique","air comprimé"];let i=0;setInterval(()=>{i=(i+1)%w.length;rot.innerHTML=`<span>${w[i]}</span>`},2400)}

/* ---------- Apparition + compteurs ---------- */
const yrs=$('[data-years]');if(yrs)yrs.textContent=yrs.dataset.count=new Date().getFullYear()-1999;
$$('#yr').forEach(e=>e.textContent=new Date().getFullYear());
const io=new IntersectionObserver(es=>es.forEach(en=>{if(!en.isIntersecting)return;en.target.classList.add('in');
  en.target.querySelectorAll('[data-count]').forEach(el=>{const to=+el.dataset.count;let s=null;
    const st=t=>{if(!s)s=t;const k=Math.min((t-s)/1400,1);el.textContent=Math.round(to*(1-Math.pow(1-k,3)));if(k<1)requestAnimationFrame(st)};requestAnimationFrame(st)});
  io.unobserve(en.target)}),{threshold:.12});
$$('.reveal').forEach(el=>io.observe(el));

/* ---------- Onglets fiche produit ---------- */
const pt=$('.ptabs');
if(pt) pt.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;$$('.ptabs button').forEach(x=>x.classList.toggle('on',x===b));$$('.ppanel').forEach(p=>p.classList.toggle('on',p.id===b.dataset.p))});

/* ---------- Configurateur de vérin (multi-séries) ---------- */
const cfg=$('.config');
if(cfg&&cfg.dataset.series){
  const S=JSON.parse(cfg.dataset.series);
  const piston=cfg.querySelector('.cfg-vis svg [fill=currentColor]');
  const fill=(sel,arr,def)=>{sel.innerHTML=arr.map(([v,l])=>`<option value="${esc(v)}">${esc(l)}</option>`).join('');if(def&&arr.some(a=>a[0]==def))sel.value=def};
  const loadSeries=()=>{const s=S[$('#cser').value];
    const I=s.init||{};
    fill($('#cd'),s.d.map(d=>[d,'Ø '+d+' mm']),I.d||(s.d.includes('50')?'50':s.d.includes('32')?'32':s.d[0]));
    fill($('#ca'),s.am.map(([k,v])=>[k,k+' — '+v]),I.am);
    $('#co-wrap').style.display=s.op.length?'':'none';fill($('#co'),s.op.map(([k,v])=>[k,v]),I.op);
    if(I.s){const cs=$('#cs');if([...cs.options].some(o=>o.value==I.s))cs.value=I.s}};
  const upd=()=>{const s=S[$('#cser').value];
    const d=$('#cd').value, sv=$('#cs').value; $('#csx-wrap').style.display=sv==='autre'?'':'none';
    const c=sv==='autre'?Math.max(1,parseInt($('#csx').value)||1):+sv;
    const ref=s.model.replace('{d}',d).replace('{s}',c).replace('{amort}',$('#ca').value).replace('{opt}',s.op.length&&$('#co').value!=='-'?$('#co').value:'').replace(/--+/g,'-');
    const p=+$('#cp').value; $('#cpo').textContent=p.toLocaleString('fr-FR')+' bar';
    const F=Math.round(p*0.1*Math.PI*d*d/4);
    $('#cref').textContent=ref; $('#cforce').textContent=F.toLocaleString('fr-FR')+' N'; $('#ckg').textContent='≈ '+Math.round(F/9.81).toLocaleString('fr-FR')+' kg';
    $('#cadd').dataset.item=`${s.nom} Ø${d} course ${c} mm — réf. ${ref} (configurée)`; paintQuote();
    if(piston)piston.style.transform=`translateX(${Math.min(40,c/12)}px)`;
    const R=s.refs||{},hit=R[ref],im=$('#cimg'),fl=$('#cfiche');
    let src=hit&&hit.img||'';
    if(!src){ // photo d'illustration la plus proche : même série, diamètre le plus proche
      const best=Object.entries(R).filter(([r,v])=>v.img).map(([r,v])=>({r,v,dd:Math.abs((+(r.match(/-(\d+)-/)||[0,0])[1])-d)})).sort((a,b)=>a.dd-b.dd)[0];
      if(best){src=best.v.img}}
    if(fl){fl.hidden=!hit;if(hit)fl.href=hit.url}
    if(im){if(src){if(im.getAttribute('src')!==src)im.src=src;im.alt=s.label+' Ø'+d;im.hidden=false;cfg.querySelector('.cfg-svg').hidden=true}else{im.hidden=true;cfg.querySelector('.cfg-svg').hidden=false}}};
  $('#cser').addEventListener('change',()=>{loadSeries();upd()});
  cfg.addEventListener('input',upd);cfg.addEventListener('change',upd);loadSeries();upd();
}

/* ---------- Filtre raccords ---------- */
if($('#fth')){
  const f=()=>{const th=$('#fth').value,tu=$('#ftu').value,mq=$('#fmq')?$('#fmq').value:'';let n=0;
    $$('.rgroup').forEach(g=>{let k=0;g.querySelectorAll('tbody tr').forEach(r=>{
      const ok=(!mq||r.dataset.mq===mq)&&(!th||r.dataset.th===th)&&(!tu||r.dataset.tubes.split(' ').includes(tu));r.classList.toggle('hide',!ok);if(ok)k++});
      g.classList.toggle('empty',k===0);n+=k});
    $('#rcnt').textContent=n+' référence'+(n>1?'s':'')};
  ['#fth','#ftu','#fmq'].forEach(i=>$(i)&&$(i).addEventListener('change',f));f();
}

/* ---------- Filtre types génériques ---------- */
if($('#gser')){
  const f=()=>{const g=$('#gser').value,q=$('#gq').value.trim().toLowerCase().split(/\s+/).filter(Boolean);let n=0;
    $$('.rgroup').forEach(G=>{let k=0;G.querySelectorAll('tbody tr').forEach(r=>{
      const ok=(!g||r.dataset.g===g)&&q.every(w=>r.dataset.q.includes(w));r.classList.toggle('hide',!ok);if(ok)k++});
      G.classList.toggle('empty',k===0);n+=k});
    $('#rcnt').textContent=n+' référence'+(n>1?'s':'')};
  $('#gser').addEventListener('change',f);$('#gq').addEventListener('input',f);f();
}

/* ---------- Liste des références d'un type ---------- */
if($('#tgrid')){
  const cards=$$('#tgrid .lcard'),sels=$$('.tf'),q=$('#tq');
  const f=()=>{const words=q.value.trim().toLowerCase().split(/\s+/).filter(Boolean);let n=0;
    cards.forEach(c=>{const ok=words.every(w=>c.dataset.q.includes(w))&&sels.every(s=>!s.value||(c.dataset[s.dataset.k]||'').split(' ').includes(s.value));c.hidden=!ok;if(ok)n++});
    $('#tcount').textContent=n+' référence'+(n>1?'s':'');$('#tempty').hidden=n>0;
    $('#treset').style.visibility=(q.value||sels.some(s=>s.value))?'visible':'hidden'};
  q.addEventListener('input',f);sels.forEach(s=>s.addEventListener('change',f));
  $('#treset').addEventListener('click',()=>{q.value='';sels.forEach(s=>s.value='');f()});f();
}

/* ---------- Galerie produit ---------- */
document.addEventListener('click',e=>{const b=e.target.closest('.gth');if(!b)return;const m=$('#gmain');if(!m)return;
  m.src=b.dataset.src;m.classList.toggle('sym',b.classList.contains('sym'));$$('.gth').forEach(x=>x.classList.toggle('on',x===b))});

/* ---------- Catalogue ---------- */
const grid=$('#pgrid');
if(grid&&window.PRODUITS){
  const P=window.PRODUITS.map(p=>({...p,dm:String(p.dm||''),_s:norm([p.r,p.n,p.m,p.sl,p.g,'o'+p.dm,'ø'+p.dm,p.dm,p.d,p.k].join(' '))}));
  const params=new URLSearchParams(location.search);
  const st={q:params.get('q')||'',g:params.get('type')||'',m:params.get('marque')||'',dm:params.get('d')||'',page:1,sort:'pert'};
  const PER=24; $('#cq').value=st.q;
  const KEYS=['g','m','dm'];
  function match(p,skip){
    for(const k of KEYS){if(k!==skip&&st[k]&&String(p[k])!==st[k])return false}
    if(st.q){const w=norm(st.q).split(/\s+/).filter(Boolean);if(!w.every(x=>p._s.includes(x)))return false}
    return true}
  function side(el,k){if(!el)return;const m={};P.filter(p=>match(p,k)).forEach(p=>{if(p[k])m[p[k]]=(m[p[k]]||0)+1});
    const keys=Object.keys(m).sort((a,b)=>(+a&&+b)?a-b:a.localeCompare(b,'fr'));const tot=Object.values(m).reduce((a,b)=>a+b,0);
    el.innerHTML=`<li><button data-k="${k}" data-v="" class="${st[k]?'':'on'}">Tout<small>${tot}</small></button></li>`+keys.map(v=>`<li><button data-k="${k}" data-v="${esc(v)}" class="${st[k]===v?'on':''}">${k==='dm'?'Ø '+esc(v)+' mm':esc(v)}<small>${m[v]}</small></button></li>`).join('')}
  const badge=s=>s?`<span class="badge ${s==='En stock'?'b-stock':s==='Sur commande'?'b-cmd':'b-dem'}">${esc(s)}</span>`:'';
  function render(){
    side($('#fCat'),'g');side($('#fMq'),'m');side($('#fBrand'),'dm');
    let list=P.filter(p=>match(p));
    if(st.sort==='az')list.sort((a,b)=>a.r.localeCompare(b.r,'fr'));
    if(st.sort==='diam')list.sort((a,b)=>(+a.dm)-(+b.dm)||(+a.co)-(+b.co));
    const pages=Math.max(1,Math.ceil(list.length/PER));st.page=Math.min(st.page,pages);
    const slice=list.slice((st.page-1)*PER,st.page*PER);
    $('#rcount').innerHTML=`<b>${list.length}</b> référence${list.length>1?'s':''}${st.g?' · '+esc(st.g):''}${st.m?' · '+esc(st.m):''}${st.dm?' · Ø '+esc(st.dm)+' mm':''}${st.q?' · « '+esc(st.q)+' »':''}`;
    grid.innerHTML=slice.length?slice.map(p=>`<article class="pcard">
      <a class="thumb" href="${esc(p.u)}" aria-label="${esc(p.n)}">${p.i?`<img src="${esc(p.i)}" alt="${esc(p.n)}" loading="lazy">`:p.ph}</a>
      <div class="body"><div class="meta"><span class="prod-brand">${esc(p.sl)}</span>${badge(p.s)}</div>
      <h4><a href="${esc(p.u)}">${esc(p.n)}</a></h4><span class="ref">Réf. ${esc(p.r)} · ${esc(p.g)}</span>
      <div class="acts"><a class="voir" href="${esc(p.u)}">Voir la fiche</a><button class="add-quote" data-item="${esc(p.n+' — réf. '+p.r)}"></button></div></div></article>`).join('')
      :`<div class="empty">Aucun résultat. <a href="contact.html?objet=${encodeURIComponent('Recherche : '+st.q)}" style="color:var(--blue);font-weight:700">Envoyez-nous votre référence →</a></div>`;
    const pg=$('#pager');let h='';
    if(pages>1){h+=`<button data-p="${st.page-1}" ${st.page<2?'disabled':''}>‹</button>`;
      for(let i=1;i<=pages;i++){if(i===1||i===pages||Math.abs(i-st.page)<=2)h+=`<button data-p="${i}" class="${i===st.page?'on':''}">${i}</button>`;else if(Math.abs(i-st.page)===3)h+='<button disabled>…</button>'}
      h+=`<button data-p="${st.page+1}" ${st.page>=pages?'disabled':''}>›</button>`}
    pg.innerHTML=h;
    const u=new URLSearchParams();if(st.q)u.set('q',st.q);if(st.g)u.set('type',st.g);if(st.m)u.set('marque',st.m);if(st.dm)u.set('d',st.dm);
    history.replaceState(null,'',location.pathname+(u.toString()?'?'+u:''));
    paintQuote();
  }
  document.addEventListener('click',e=>{const b=e.target.closest('.side-list button');if(b){st[b.dataset.k]=b.dataset.v;st.page=1;render()}
    const p=e.target.closest('#pager button[data-p]');if(p&&!p.disabled){st.page=+p.dataset.p;render();$('#results').scrollIntoView({behavior:'smooth'})}});
  let t;$('#cq').addEventListener('input',e=>{clearTimeout(t);t=setTimeout(()=>{st.q=e.target.value.trim();st.page=1;render()},120)});
  $('#csort').addEventListener('change',e=>{st.sort=e.target.value;render()});
  $('#ftoggle')?.addEventListener('click',()=>$('.side').classList.toggle('open'));
  render();
}
})();
