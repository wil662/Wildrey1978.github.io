<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover"/>
<meta name="theme-color" content="#4f46e5"/>
<title>WILD´TOO · Inventario</title>
<script src="https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js"></script>
<script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
<style>
*{margin:0;padding:0;box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html,body{height:100%;margin:0;padding:0;overflow:hidden;font-family:'Segoe UI',system-ui,-apple-system,sans-serif}
body{background:linear-gradient(135deg,#0f172a 0%,#1e293b 50%,#312e81 100%);display:flex;align-items:center;justify-content:center}
#app{position:relative;width:100%;max-width:400px;height:100vh;height:100dvh;background:#f8fafc;overflow:hidden;display:flex;flex-direction:column}
@media(min-width:768px){#app{height:840px;max-height:94vh;border-radius:2.75rem;box-shadow:0 0 0 8px #1e293b,0 25px 50px -12px rgba(0,0,0,.5)}}
main{flex:1 1 auto;min-height:0;overflow-y:auto;-webkit-overflow-scrolling:touch;padding-bottom:1rem;scrollbar-width:none}
main::-webkit-scrollbar{display:none}
nav{position:relative;z-index:20;flex:0 0 auto;background:rgba(255,255,255,.97);backdrop-filter:blur(8px);border-top:1px solid rgba(226,232,240,.9);padding:0.4rem 0.25rem calc(env(safe-area-inset-bottom,0px) + 0.6rem)}
nav>div{display:grid;grid-template-columns:repeat(9,1fr);align-items:end}
.navbtn{display:flex;flex-direction:column;align-items:center;gap:3px;padding:0.3rem 0;border-radius:0.9rem;border:none;background:none;cursor:pointer;transition:all .15s}
.navbtn:active{transform:scale(.92)}
.navbtn svg{width:1.25rem;height:1.25rem}
.navbtn span{font-size:0.48rem;font-weight:800;line-height:1}
.navbtn.active{color:#4f46e5}
.navbtn:not(.active){color:#94a3b8}
.hidden{display:none!important}
.scr{animation:scrIn .28s ease}
@keyframes scrIn{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
.flex{display:flex}.flex-col{flex-direction:column}.items-center{align-items:center}.items-end{align-items:flex-end}.items-start{align-items:flex-start}
.inline-flex{display:inline-flex}.flex-wrap{flex-wrap:wrap}.shrink-0{flex-shrink:0}
.justify-between{justify-content:space-between}.justify-center{justify-content:center}.justify-end{justify-content:flex-end}
.gap-1{gap:.25rem}.gap-1\.5{gap:.375rem}.gap-2{gap:.5rem}.gap-3{gap:.75rem}.gap-4{gap:1rem}
.flex-1{flex:1}.flex-none{flex:none}.min-w-0{min-width:0}
.grid{display:grid}.place-items-center{place-items:center}
.grid-cols-2{grid-template-columns:repeat(2,1fr)}.grid-cols-3{grid-template-columns:repeat(3,1fr)}.grid-cols-9{grid-template-columns:repeat(9,1fr)}
.w-full{width:100%}.w-4{width:1rem}.w-5{width:1.25rem}.w-6{width:1.5rem}.w-8{width:2rem}.w-9{width:2.25rem}.w-10{width:2.5rem}.w-11{width:2.75rem}.w-12{width:3rem}.w-14{width:3.5rem}.w-16{width:4rem}.w-20{width:5rem}.w-40{width:10rem}.w-\[104px\]{width:104px}.h-\[110px\]{height:110px}
.h-4{height:1rem}.h-5{height:1.25rem}.h-8{height:2rem}.h-9{height:2.25rem}.h-10{height:2.5rem}.h-11{height:2.75rem}.h-12{height:3rem}.h-14{height:3.5rem}.h-16{height:4rem}.h-20{height:5rem}.h-7{height:1.75rem}.w-7{width:1.75rem}.h-1\.5{height:.375rem}.h-2{height:.5rem}.h-3{height:.75rem}.w-3{width:.75rem}
.min-w-4{min-width:1rem}.min-w-\[52px\]{min-width:52px}
.max-w-\[110px\]{max-width:110px}.max-w-\[140px\]{max-width:140px}.max-w-\[260px\]{max-width:260px}.max-h-\[45vh\]{max-height:45vh}
.mx-auto{margin-left:auto;margin-right:auto}
.mt-0\.5{margin-top:.125rem}.mt-1{margin-top:.25rem}.mt-1\.5{margin-top:.375rem}.mt-2{margin-top:.5rem}.mt-2\.5{margin-top:.625rem}.mt-3{margin-top:.75rem}.mt-4{margin-top:1rem}.mt-5{margin-top:1.25rem}.mt-6{margin-top:1.5rem}
.mb-1{margin-bottom:.25rem}.mb-1\.5{margin-bottom:.375rem}.mb-4{margin-bottom:1rem}
.p-3{padding:.75rem}.p-3\.5{padding:.875rem}.p-4{padding:1rem}.p-6{padding:1.5rem}
.px-1\.5{padding-left:.375rem;padding-right:.375rem}.px-2{padding-left:.5rem;padding-right:.5rem}.px-2\.5{padding-left:.625rem;padding-right:.625rem}.px-3{padding-left:.75rem;padding-right:.75rem}.px-3\.5{padding-left:.875rem;padding-right:.875rem}.px-4{padding-left:1rem;padding-right:1rem}.px-6{padding-left:1.5rem;padding-right:1.5rem}
.py-1{padding-top:.25rem;padding-bottom:.25rem}.py-1\.5{padding-top:.375rem;padding-bottom:.375rem}.py-2{padding-top:.5rem;padding-bottom:.5rem}.py-2\.5{padding-top:.625rem;padding-bottom:.625rem}.py-3{padding-top:.75rem;padding-bottom:.75rem}.py-3\.5{padding-top:.875rem;padding-bottom:.875rem}.py-4{padding-top:1rem;padding-bottom:1rem}
.pt-2{padding-top:.5rem}.pt-3{padding-top:.75rem}.pt-4{padding-top:1rem}.pb-1{padding-bottom:.25rem}.pb-2{padding-bottom:.5rem}.pb-4{padding-bottom:1rem}.pb-8{padding-bottom:2rem}.pb-10{padding-bottom:2.5rem}
.pr-9{padding-right:2.25rem}.pr-10{padding-right:2.5rem}.pl-10{padding-left:2.5rem}.pl-11{padding-left:2.75rem}
.space-y-1>*+*{margin-top:.25rem}.space-y-1\.5>*+*{margin-top:.375rem}.space-y-3>*+*{margin-top:.75rem}.space-y-6>*+*{margin-top:1.5rem}
.text-center{text-align:center}.text-left{text-align:left}.text-right{text-align:right}
.truncate{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.relative{position:relative}.absolute{position:absolute}.sticky{position:sticky}.inset-0{inset:0}.inset-x-0{left:0;right:0}.top-0{top:0}.top-3{top:.75rem}.top-4{top:1rem}.left-3\.5{left:.875rem}.right-3{right:.75rem}
.-top-1\.5{top:-.375rem}.-right-1\.5{right:-.375rem}
.z-20{z-index:20}.z-30{z-index:30}.z-40{z-index:40}.z-\[60\]{z-index:60}.z-\[70\]{z-index:70}
.pointer-events-none{pointer-events:none}.pointer-events-auto{pointer-events:auto}
.overflow-hidden{overflow:hidden}.overflow-x-auto{overflow-x:auto}.overflow-y-auto{overflow-y-auto}
.rounded-lg{border-radius:.5rem}.rounded-xl{border-radius:.75rem}.rounded-2xl{border-radius:1rem}.rounded-3xl{border-radius:1.5rem}.rounded-full{border-radius:9999px}
.border{border-width:1px}.border-2{border-width:2px}.border-t{border-top-width:1px}.border-b{border-bottom-width:1px}.border-dashed{border-style:dashed}
.border-slate-100{border-color:#f1f5f9}.border-slate-200{border-color:#e2e8f0}.border-slate-200\/60{border-color:rgba(226,232,240,.6)}.border-slate-200\/70{border-color:rgba(226,232,240,.7)}.border-slate-200\/80{border-color:rgba(226,232,240,.8)}
.border-indigo-100{border-color:#e0e7ff}.border-indigo-300{border-color:#a5b4fc}.border-indigo-400{border-color:#818cf8}
.border-emerald-100{border-color:#d1fae5}.border-emerald-200{border-color:#a7f3d0}
.border-rose-100{border-color:#ffe4e6}.border-amber-100{border-color:#fef3c7}.border-amber-200{border-color:#fde68a}
.divide-y>*+*{border-top-width:1px;border-top-style:solid}.divide-slate-100>*+*{border-top-color:#f1f5f9}
.shadow-sm{box-shadow:0 1px 2px 0 rgba(0,0,0,.05)}.shadow-lg{box-shadow:0 10px 15px -3px rgba(0,0,0,.12)}.shadow-2xl{box-shadow:0 25px 50px -12px rgba(0,0,0,.3)}.shadow{box-shadow:0 1px 3px rgba(0,0,0,.1)}
.bg-white{background:#fff}.bg-white\/10{background:rgba(255,255,255,.1)}.bg-white\/15{background:rgba(255,255,255,.15)}.bg-white\/25{background:rgba(255,255,255,.25)}
.bg-slate-50{background:#f8fafc}.bg-slate-100{background:#f1f5f9}.bg-slate-100\/95{background:rgba(241,245,249,.95)}.bg-slate-200{background:#e2e8f0}.bg-slate-200\/80{background:rgba(226,232,240,.8)}.bg-slate-300{background:#cbd5e1}.bg-slate-900{background:#0f172a}
.bg-indigo-50{background:#eef2ff}.bg-indigo-50\/50{background:rgba(238,242,255,.5)}.bg-indigo-500{background:#6366f1}.bg-indigo-600{background:#4f46e5}
.bg-emerald-50{background:#ecfdf5}.bg-emerald-100{background:#d1fae5}.bg-emerald-500{background:#10b981}
.bg-rose-50{background:#fff1f2}.bg-rose-500{background:#f43f5e}
.bg-amber-50{background:#fffbeb}.bg-amber-100{background:#fef3c7}.bg-amber-600{background:#d97706}
.bg-sky-50{background:#f0f9ff}
.bg-orange-50{background:#fff7ed}.bg-orange-100{background:#ffedd5}.bg-orange-500{background:#f97316}
.bg-teal-50{background:#f0fdfa}.bg-teal-500{background:#14b8a6}
.bg-violet-50{background:#f5f3ff}
.bg-gradient-to-br{background-image:linear-gradient(to bottom right,var(--gf),var(--gt))}
.from-indigo-600{--gf:#4f46e5}.to-violet-600{--gt:#7c3aed}
.from-emerald-600{--gf:#059669}.to-emerald-500{--gt:#10b981}.to-teal-500{--gt:#14b8a6}
.from-orange-500{--gf:#f97316}.to-red-500{--gt:#ef4444}
.from-amber-500{--gf:#f59e0b}.to-orange-500{--gt:#f97316}
.from-sky-600{--gf:#0284c7}.to-indigo-600{--gt:#4f46e5}
.from-sky-500{--gf:#0ea5e9}
.text-white{color:#fff}.text-white\/50{color:rgba(255,255,255,.5)}.text-white\/60{color:rgba(255,255,255,.6)}.text-white\/70{color:rgba(255,255,255,.7)}
.text-slate-300{color:#cbd5e1}.text-slate-400{color:#94a3b8}.text-slate-500{color:#64748b}.text-slate-600{color:#475569}.text-slate-700{color:#334155}.text-slate-800{color:#1e293b}.text-slate-900{color:#0f172a}
.text-indigo-500{color:#6366f1}.text-indigo-600{color:#4f46e5}
.text-emerald-300{color:#6ee7b7}.text-emerald-500{color:#10b981}.text-emerald-600{color:#059669}.text-emerald-700{color:#047857}
.text-rose-300{color:#fda4af}.text-rose-400{color:#fb7185}.text-rose-500{color:#f43f5e}.text-rose-600{color:#e11d48}
.text-amber-500{color:#f59e0b}.text-amber-600{color:#d97706}.text-amber-700{color:#b45309}
.text-sky-600{color:#0284c7}.text-sky-700{color:#0369a1}
.text-orange-600{color:#ea580c}.text-orange-700{color:#c2410c}
.text-teal-500{color:#14b8a6}.text-violet-600{color:#7c3aed}
.text-\[8px\]{font-size:.5rem}.text-\[8\.5px\]{font-size:.53rem}.text-\[9px\]{font-size:.56rem}.text-\[9\.5px\]{font-size:.59rem}.text-\[10px\]{font-size:.625rem}.text-\[10\.5px\]{font-size:.65rem}.text-\[11px\]{font-size:.6875rem}.text-\[11\.5px\]{font-size:.72rem}.text-\[12px\]{font-size:.75rem}.text-\[12\.5px\]{font-size:.78rem}.text-\[13px\]{font-size:.8125rem}.text-\[13\.5px\]{font-size:.84rem}.text-\[14px\]{font-size:.875rem}.text-\[15px\]{font-size:.9375rem}.text-sm{font-size:.875rem}.text-base{font-size:1rem}.text-lg{font-size:1.125rem}.text-xl{font-size:1.25rem}.text-2xl{font-size:1.5rem}.text-3xl{font-size:1.875rem}
.font-semibold{font-weight:600}.font-bold{font-weight:700}.font-extrabold{font-weight:800}
.uppercase{text-transform:uppercase}.capitalize{text-transform:capitalize}
.tracking-widest{letter-spacing:.1em}.tracking-wider{letter-spacing:.05em}
.leading-none{line-height:1}.leading-tight{line-height:1.25}.leading-snug{line-height:1.375}.leading-relaxed{line-height:1.625}
.tabular-nums{font-variant-numeric:tabular-nums}
.object-contain{object-fit:contain}.object-cover{object-fit:cover}.object-left{object-position:left}
.cursor-pointer{cursor:pointer}.cursor-not-allowed{cursor:not-allowed}
.transition{transition:all .15s ease}
.opacity-50{opacity:.5}
.backdrop-blur{backdrop-filter:blur(4px)}
.no-scrollbar::-webkit-scrollbar{display:none}.no-scrollbar{scrollbar-width:none;-ms-overflow-style:none}
.active\:scale-90:active{transform:scale(.9)}.active\:scale-95:active{transform:scale(.95)}.active\:scale-\[\.97\]:active{transform:scale(.97)}.active\:scale-\[\.98\]:active{transform:scale(.98)}
.active\:bg-slate-50:active{background:#f8fafc}.active\:opacity-70:active{opacity:.7}.active\:text-rose-500:active{color:#f43f5e}
.placeholder\:text-slate-400::placeholder{color:#94a3b8}
.focus\:border-indigo-400:focus{border-color:#818cf8}.focus\:border-emerald-400:focus{border-color:#34d399}
.focus\:ring-2:focus{box-shadow:0 0 0 2px var(--rc,#e0e7ff)}.focus\:ring-4:focus{box-shadow:0 0 0 4px var(--rc,#e0e7ff)}
.focus\:ring-indigo-100:focus{--rc:#e0e7ff}.focus\:ring-emerald-100:focus{--rc:#d1fae5}
select{appearance:none;-webkit-appearance:none}
input,select,textarea{font-family:inherit}
input:focus,select:focus,textarea:focus{outline:none}
input[type=number]::-webkit-inner-spin-button,input[type=number]::-webkit-outer-spin-button{-webkit-appearance:none;margin:0}
input[type=number]{-moz-appearance:textfield}
input:disabled,select:disabled,textarea:disabled{opacity:1}
button{cursor:pointer;border:none;background:none;font-family:inherit}
@keyframes toastIn{from{opacity:0;transform:translateY(-14px) scale(.94)}to{opacity:1;transform:none}}
.toast{animation:toastIn .3s cubic-bezier(.34,1.56,.64,1)}
@keyframes flashRow{0%{box-shadow:0 0 0 3px rgba(16,185,129,.55)}100%{box-shadow:0 0 0 0 rgba(16,185,129,0)}}
.flash-row{animation:flashRow 1.2s ease}
#backdrop{position:absolute;inset:0;z-index:30;background:rgba(15,23,42,.5);backdrop-filter:blur(2px);opacity:0;pointer-events:none;transition:opacity .3s ease}
#backdrop.show{opacity:1;pointer-events:auto}
#sheet{position:absolute;left:0;right:0;bottom:0;z-index:40;max-height:90%;overflow-y:auto;scrollbar-width:none;border-radius:2rem 2rem 0 0;background:#fff;box-shadow:0 25px 50px -12px rgba(0,0,0,.3);transform:translateY(105%);transition:transform .42s cubic-bezier(.32,.72,0,1)}
#sheet::-webkit-scrollbar{display:none}
#sheet.open{transform:translateY(0)}
#confirmBox{position:absolute;inset:0;z-index:60;display:grid;place-items:center;padding:2rem;background:rgba(15,23,42,.5);backdrop-filter:blur(2px);opacity:0;pointer-events:none;transform:scale(.92);transition:all .22s ease}
#confirmBox.show{opacity:1;pointer-events:auto;transform:scale(1)}
#scannerModal{position:absolute;inset:0;z-index:55;background:#000;display:none;flex-direction:column}
#scannerModal.show{display:flex}
#scannerHead{display:flex;justify-content:space-between;align-items:center;padding:1rem;background:#000;color:#fff}
#scannerHead h3{font-size:1rem;font-weight:800}
#scannerClose{width:2.5rem;height:2.5rem;border-radius:.75rem;background:rgba(255,255,255,.2);color:#fff;border:none;display:grid;place-items:center}
#reader{flex:1;background:#000;overflow:hidden}
#reader video{width:100%!important;height:100%!important;object-fit:cover!important}
#reader__dashboard_section_csr button{background:#4f46e5!important;color:#fff!important;border:none!important;padding:.75rem 1.5rem!important;border-radius:.75rem!important;font-weight:700!important}
#reader__header_message{color:#fff!important;font-size:12px!important;padding:.5rem!important}
</style>
</head>
<body>
<div id="app">
  <main id="scr-home" class="scr"></main>
  <main id="scr-caja" class="scr hidden"></main>
  <main id="scr-inv" class="scr hidden"></main>
  <main id="scr-mer" class="scr hidden"></main>
  <main id="scr-exp" class="scr hidden"></main>
  <main id="scr-rep" class="scr hidden"></main>
  <main id="scr-mov" class="scr hidden"></main>
  <main id="scr-emp" class="scr hidden"></main>
  <main id="scr-alerts" class="scr hidden"></main>
  <nav><div>
    <button data-tab="home" class="navbtn active"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 10.5 12 3l9 7.5"/><path d="M5 9.5V21h5v-6h4v6h5V9.5"/></svg><span>Inicio</span></button>
    <button data-tab="caja" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/></svg><span>Efectivo</span></button>
    <button data-tab="inv" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 8 12 3 3 8v8l9 5 9-5V8Z"/><path d="M3 8l9 5 9-5"/><path d="M12 13v8"/></svg><span>Inventario</span></button>
    <button data-tab="mer" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h16"/><path d="M9 7V4h6v3"/><path d="M6 7l1 14h10l1-14"/></svg><span>Mermas</span></button>
    <button data-tab="exp" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="9" r="6"/><path d="M15.5 5.5a6 6 0 1 1-7 9.7"/></svg><span>Gastos</span></button>
    <button data-tab="rep" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M5 20v-6"/><path d="M12 20V6"/><path d="M19 20v-9"/></svg><span>Informes</span></button>
    <button data-tab="mov" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 3"/></svg><span>Ventas</span></button>
    <button data-tab="emp" class="navbtn"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c.8-3.2 3.4-5 6.5-5s5.7 1.8 6.5 5"/></svg><span>Empleados</span></button>
    <button data-tab="alerts" class="navbtn"><span class="relative"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3 2.5 19.5h19L12 3Z"/></svg><span id="navBadge" class="absolute -top-1.5 -right-1.5 h-4 min-w-4 px-0.5 rounded-full bg-rose-500 text-white text-[8px] font-extrabold grid place-items-center hidden">0</span></span><span>Alertas</span></button>
  </div></nav>
  <div id="backdrop" data-act="closeSheet"></div>
  <div id="sheet"><div id="sheetContent" class="relative"></div></div>
  <div id="confirmBox"><div class="relative w-full rounded-3xl bg-white p-6 shadow-2xl">
    <button data-act="confirmNo" class="absolute right-3 top-3 h-10 w-10 rounded-xl bg-slate-100 text-slate-500 grid place-items-center active:scale-90"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" class="h-5 w-5"><path d="m6 6 12 12"/><path d="M18 6 6 18"/></svg></button>
    <div id="confirmIcon" class="mx-auto mb-4 h-12 w-12 rounded-2xl bg-rose-50 text-rose-500 grid place-items-center" data-ic="alert"></div>
    <h3 id="confirmTitle" class="text-center text-base font-extrabold text-slate-900">¿Eliminar?</h3>
    <p id="confirmMsg" class="mt-2 text-center text-[13px] font-semibold text-slate-500"></p>
    <div class="mt-5 grid grid-cols-2 gap-3">
      <button data-act="confirmNo" class="rounded-xl bg-slate-100 py-3.5 text-sm font-extrabold text-slate-600 active:scale-95">Cancelar</button>
      <button data-act="confirmYes" class="rounded-xl bg-indigo-600 py-3.5 text-sm font-extrabold text-white active:scale-95">Confirmar</button>
    </div>
  </div></div>
  <div id="scannerModal">
    <div id="scannerHead">
      <h3>📷 Escanear código de barras</h3>
      <button id="scannerClose" data-act="closeScanner"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" class="h-5 w-5"><path d="m6 6 12 12"/><path d="M18 6 6 18"/></svg></button>
    </div>
    <div id="reader"></div>
  </div>
  <div id="toasts" class="absolute top-4 inset-x-0 z-[70] flex flex-col items-center gap-2 px-6 pointer-events-none"></div>
  <input type="file" id="fileInput" accept=".json,application/json" class="hidden"/>
  <input type="file" id="csvInput" accept=".xlsx,.xls,.csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" class="hidden"/>
  <input type="file" id="imgGalleryInput" accept="image/*" class="hidden"/>
  <input type="file" id="imgCameraInput" accept="image/*" capture="environment" class="hidden"/>
  <input type="file" id="docCaptureInput" accept="image/*" capture="environment" class="hidden"/>
</div>
<script>
window.addEventListener('error',function(ev){
  var t=document.getElementById('toasts');
  if(t){
    var el=document.createElement('div');
    el.className='toast pointer-events-auto max-w-full rounded-2xl px-4 py-3 text-white text-[12px] font-extrabold shadow-xl bg-rose-500';
    el.textContent='Error: '+(ev.message||'desconocido');
    t.appendChild(el);
    setTimeout(function(){if(el.parentNode)el.parentNode.removeChild(el);},5000);
  }
});
var $=function(s){return document.querySelector(s);};
var $$=function(s){return Array.prototype.slice.call(document.querySelectorAll(s));};
function uid(){return 'p'+Math.random().toString(36).slice(2,8)+Date.now().toString(36).slice(-3);}
function money(n){return new Intl.NumberFormat('es-MX',{style:'currency',currency:'MXN',minimumFractionDigits:2,maximumFractionDigits:2}).format(n||0);}
function isoDate(ts){var d=new Date(ts);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');}
function dateEs(ts){return new Date(ts).toLocaleDateString('es-ES');}
function slug(s){return String(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,'_').replace(/^_|_$/g,'');}
function escAttr(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');}
function escHtml(s){return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
function initials(n){return String(n||'?').trim().split(/\s+/).slice(0,2).map(function(w){return w[0];}).join('').toUpperCase();}
function fmtCarnet(v){var d=String(v||'').replace(/\D/g,'').slice(0,11);var o='';for(var i=0;i<d.length;i++){o+=d[i];if((i===1||i===3||i===5)&&i!==d.length-1)o+='_';}return o;}
var ICONS={
box:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 8 12 3 3 8v8l9 5 9-5V8Z"/><path d="M3 8l9 5 9-5"/><path d="M12 13v8"/></svg>',
users:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c.8-3.2 3.4-5 6.5-5s5.7 1.8 6.5 5"/><circle cx="17.5" cy="9" r="2.5"/><path d="M17 15.5c2.4.4 3.9 1.9 4.5 4.5"/></svg>',
camera:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8a2 2 0 0 1 2-2h2l2-2h6l2 2h2a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8Z"/><circle cx="12" cy="13" r="3.5"/></svg>',
image:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/><circle cx="9" cy="10" r="1.5"/><path d="m5 19 5-5 3 3 4-4 2 2"/></svg>',
clock:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 3"/></svg>',
alert:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3 2.5 19.5h19L12 3Z"/><path d="M12 10v4"/><path d="M12 17.5v.5"/></svg>',
bell:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 9a6 6 0 1 1 12 0c0 5 2 6 2 6H4s2-1 2-6"/><path d="M10 19a2 2 0 0 0 4 0"/></svg>',
search:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>',
plus:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M12 5v14"/><path d="M5 12h14"/></svg>',
minus:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M5 12h14"/></svg>',
x:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="m6 6 12 12"/><path d="M18 6 6 18"/></svg>',
arrDown:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 4v11"/><path d="m7 10 5 5 5-5"/><path d="M4 20h16"/></svg>',
arrUp:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20V9"/><path d="m7 14 5-5 5 5"/><path d="M4 4h16"/></svg>',
down:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v12"/><path d="m7 10 5 5 5-5"/><path d="M4 21h16"/></svg>',
upload:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20V8"/><path d="m7 13 5-5 5 5"/><path d="M4 4h16"/></svg>',
chart:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M5 20v-6"/><path d="M12 20V6"/><path d="M19 20v-9"/><path d="M3 20h18"/></svg>',
doc:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M7 2h7l5 5v15H7V2Z"/><path d="M14 2v5h5"/><path d="M10 13h4"/><path d="M10 17h4"/></svg>',
sheet:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18"/><path d="M3 15h18"/><path d="M9 3v18"/></svg>',
pencil:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20h4L20 8l-4-4L4 16v4Z"/><path d="m13 7 4 4"/></svg>',
trash:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h16"/><path d="M9 7V4h6v3"/><path d="M6 7l1 14h10l1-14"/><path d="M10 11v6"/><path d="M14 11v6"/></svg>',
pin:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 21s7-6.1 7-11a7 7 0 1 0-14 0c0 4.9 7 11 7 11Z"/><circle cx="12" cy="10" r="2.5"/></svg>',
tag:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m3 12 9-9h9v9l-9 9-9-9Z"/><circle cx="16.5" cy="7.5" r="1"/></svg>',
check:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="m4 12.5 5 5L20 6.5"/></svg>',
spark:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v4"/><path d="M12 17v4"/><path d="M3 12h4"/><path d="M17 12h4"/><path d="m5.6 5.6 2.8 2.8"/><path d="m15.6 15.6 2.8 2.8"/><path d="m18.4 5.6-2.8 2.8"/><path d="m8.4 15.6-2.8 2.8"/></svg>',
coins:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="9" r="6"/><path d="M15.5 5.5a6 6 0 1 1-7 9.7"/><path d="M9 6.5v5"/><path d="M6.8 9h4.4"/></svg>',
wallet:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/></svg>',
chevR:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="m9 5 7 7-7 7"/></svg>',
chevD:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>',
zap:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M13 2 3 14h9l-1 8 10-12h-9l1-8z"/></svg>',
scan:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7V5a2 2 0 0 1 2-2h2"/><path d="M17 4h2a2 2 0 0 1 2 2v2"/><path d="M21 17v2a2 2 0 0 1-2 2h-2"/><path d="M7 20H5a2 2 0 0 1-2-2v-2"/><line x1="7" x2="17" y1="12" y2="12"/></svg>'};
function ic(n,c){return ICONS[n].replace('<svg','<svg class="'+c+'"');}
function injectIcons(r){(r||document).querySelectorAll('[data-ic]').forEach(function(el){el.innerHTML=ICONS[el.dataset.ic]||'';var s=el.querySelector('svg');if(s)s.setAttribute('class','h-full w-full');});}
var LOGO_SVG="<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 306 183'><rect width='306' height='183' fill='#ffffff'/><ellipse cx='153' cy='91' rx='146' ry='82' fill='#ffffff' stroke='#33608c' stroke-width='6'/><ellipse cx='153' cy='91' rx='131' ry='67' fill='none' stroke='#33608c' stroke-width='3'/><text x='153' y='99' text-anchor='middle' font-family='Arial' font-size='44' font-weight='800' fill='#111111'>WILD&#180;TOO</text><text x='153' y='130' text-anchor='middle' font-family='Arial' font-size='15' font-weight='700' fill='#1a1a1a'>DONDE TOO ESTA RICOO</text></svg>";
var LOGO_IMG='data:image/svg+xml;utf8,'+encodeURIComponent(LOGO_SVG);
var PLACEHOLDER_IMG='data:image/svg+xml;utf8,'+encodeURIComponent("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 96 96'><rect width='96' height='96' rx='16' fill='#f1f5f9'/><path d='M48 24 26 36v24l22 12 22-12V36L48 24Z' fill='#cbd5e1'/></svg>");
var DOC_PLACEHOLDER=LOGO_IMG;
var PAY_METHODS=['Factura','Transferencia','Cheque','Préstamo','Efectivo'];
var BUY_TYPES=['Compra MN','Compra USD','Donación','Préstamo'];
function payOptions(s){return PAY_METHODS.map(function(m){return '<option value="'+m+'" '+(s===m?'selected':'')+'>'+m+'</option>';}).join('');}
function payOptionsAll(s){var o='<option value="Todos" '+(s==='Todos'?'selected':'')+'>Todos los pagos</option>';PAY_METHODS.forEach(function(m){o+='<option value="'+escAttr(m)+'" '+(s===m?'selected':'')+'>'+escHtml(m)+'</option>';});return o;}
function allLocations(){var l=LOCATIONS_BASE.slice();(db.locations||[]).forEach(function(x){if(l.indexOf(x)<0)l.push(x);});return l;}
function locationOptions(s){var o='<option value="Todos" '+(s==='Todos'?'selected':'')+'>Todas las ubicaciones</option>';allLocations().forEach(function(l){o+='<option value="'+escAttr(l)+'" '+(s===l?'selected':'')+'>'+escHtml(l)+'</option>';});return o;}
var CATS_BASE=['Cárnicos','Granos','Galletas Dulces','Helados','Jugos','Refrescos','Batidos','Dulces Elaborados','Dulces Empaquetados','Bebidas','Vinos','Bocaditos','Pizzas'];
var UNITS=['ud','pieza','caja','kg','L','m','par','rollo','kit','paquete','charola'];
var CAT_LIMIT=20;
var LOCATIONS_BASE=['Almacén general','Almacén 1','San José','Frank País'];
var EXPENSE_CATS_BASE=['Electricidad','Compra de materia prima','Gasto teléfono','Contratación de personal ajeno','Servicios','Servicios transportación','Otros gastos'];
var MERMA_REASONS_BASE=['Lento Movimiento','Rotura','Regalía','Chen','Uso en actividades','Uso como materia prima','Hechado a perder'];
var LS_KEY='wildtoo_v23';
function seed(){
  var now=Date.now(),M=60000;
  function P(id,name,barcode,cat,unit,stock,min,loc,price,sale){return {id:id,name:name,sku:'',barcode:barcode,cat:cat,unit:unit,stock:stock,min:min,loc:loc,price:price,sale:sale,pay:'Efectivo',img:PLACEHOLDER_IMG,created:now};}
  var products=[
    P('p1','Lomo de res premium','8400000000011','Cárnicos','kg',25,8,'Almacén 1',98,139),
    P('p2','Pechuga de pollo','8400000000028','Cárnicos','kg',30,10,'Almacén 1',62,89),
    P('p3','Frijol negro 1 kg','8400000000035','Granos','pieza',40,12,'Almacén general',22,34),
    P('p6','Helado de vainilla 1 L','8400000000066','Helados','pieza',3,5,'San José',48,75),
    P('p8','Refresco de cola 600 ml','8400000000080','Refrescos','pieza',60,24,'Frank País',12,20),
    P('p13','Vino tinto 750 ml','8400000000134','Vinos','pieza',9,4,'Almacén 1',120,189)];
  var employees=[
    {id:'e1',name:'María López',carnet:'85_04_22_10254',role:'Cajera',phone:'555-123-4567',address:'Calle 23 #45, Centro',salary:450,pay:'Efectivo',payDoc:null,created:now},
    {id:'e2',name:'Carlos Ruiz',carnet:'90_11_08_33412',role:'Almacenista',phone:'555-987-6543',address:'Av. Reforma 120, Norte',salary:400,pay:'Transferencia',payDoc:null,created:now},
    {id:'e3',name:'Luis Mendoza',carnet:'78_07_14_18347',role:'Mesero',phone:'555-222-3344',address:'Calle 5 #12, Sur',salary:380,pay:'Efectivo',payDoc:null,created:now}];
  var movements=[
    {id:uid(),pid:'p1',pname:'Lomo de res premium',type:'in',qty:10,pprice:98,note:'Compra MN',user:'Carlos Ruiz',pay:'Transferencia',payDoc:null,ts:now-35*M,loc:'Almacén 1'},
    {id:uid(),pid:'p8',pname:'Refresco de cola 600 ml',type:'out',qty:6,pprice:20,note:'Pedido #1042',user:'Carlos Ruiz',pay:'Efectivo',payDoc:null,ts:now-120*M,loc:'Frank País'},
    {id:uid(),pid:'p13',pname:'Vino tinto 750 ml',type:'out',qty:1,pprice:189,note:'Mesa 4',user:'Luis Mendoza',pay:'Cheque',payDoc:null,ts:now-300*M,loc:'Almacén 1'}];
  var expenses=[
    {id:uid(),category:'Electricidad',amount:150,description:'Pago factura mensual de luz',pay:'Transferencia',location:'Almacén general',ts:now-10*1440*M},
    {id:uid(),category:'Servicios transportación',amount:80,description:'Transporte de mercancía',pay:'Efectivo',location:'San José',ts:now-5*1440*M}];
  var mermas=[{id:uid(),pid:'p2',pname:'Pechuga de pollo',qty:2,reason:'Rotura',location:'Almacén 1',pprice:62,note:'Dañado en transporte',ts:now-7*1440*M}];
  var cashIns=[
    {id:uid(),amount:500,pay:'Efectivo',description:'Entrada de caja mostrador',ts:now-1*1440*M},
    {id:uid(),amount:1200,pay:'Transferencia',description:'Transferencia cliente mayorista',ts:now-3*1440*M}];
  return {products:products,movements:movements,categories:CATS_BASE.slice(),employees:employees,locations:LOCATIONS_BASE.slice(),expenseCategories:EXPENSE_CATS_BASE.slice(),mermaReasons:MERMA_REASONS_BASE.slice(),expenses:expenses,mermas:mermas,cashIns:cashIns,updatedAt:now};
}
function genSku(list){
  var arr=list||(typeof db!=='undefined'&&db?db.products:[]);
  var max=0;
  arr.forEach(function(p){var m=/^WT-(\d+)$/.exec(p.sku||'');if(m){var n=parseInt(m[1],10);if(n>max)max=n;}});
  var cand;
  do{max++;cand='WT-'+String(max).padStart(6,'0');}while(arr.some(function(p){return p.sku===cand;}));
  return cand;
}
function normalizeDb(d){
  d.products.forEach(function(p){if(!p.unit)p.unit='ud';if(p.barcode===undefined)p.barcode='';if(p.sale==null)p.sale=p.price||0;if(!p.pay)p.pay='Efectivo';if(!p.img)p.img=PLACEHOLDER_IMG;if(!p.loc)p.loc='Almacén general';if(!p.created)p.created=Date.now();if(p.sku===undefined)p.sku='';});
  var used={};
  d.products.forEach(function(p){
    if(!p.sku||used[p.sku]){p.sku=genSku(d.products);}
    used[p.sku]=1;
  });
  d.movements.forEach(function(m){if(m.user===undefined)m.user='';if(m.pay===undefined)m.pay='';if(m.payDoc===undefined)m.payDoc=null;if(!m.loc)m.loc='Almacén general';});
  if(!Array.isArray(d.categories))d.categories=CATS_BASE.slice();
  if(!Array.isArray(d.employees))d.employees=[];
  d.employees.forEach(function(e){if(e.salary==null)e.salary=0;if(!e.carnet)e.carnet='';if(!e.address)e.address='';if(!e.pay)e.pay='Efectivo';if(e.payDoc===undefined)e.payDoc=null;});
  if(!Array.isArray(d.locations))d.locations=LOCATIONS_BASE.slice();
  if(!Array.isArray(d.expenseCategories))d.expenseCategories=EXPENSE_CATS_BASE.slice();
  if(!Array.isArray(d.mermaReasons))d.mermaReasons=MERMA_REASONS_BASE.slice();
  if(!Array.isArray(d.expenses))d.expenses=[];
  d.expenses.forEach(function(e){if(!e.pay)e.pay='Efectivo';if(e.description===undefined)e.description='';if(!e.location)e.location='Almacén general';});
  if(!Array.isArray(d.mermas))d.mermas=[];
  d.mermas.forEach(function(m){if(!m.reason)m.reason='Rotura';if(!m.location)m.location='Almacén general';});
  if(!Array.isArray(d.cashIns))d.cashIns=[];
  d.cashIns.forEach(function(x){if(!x.pay)x.pay='Efectivo';if(x.description===undefined)x.description='';if(x.amount==null)x.amount=0;});
  if(d.updatedAt===undefined)d.updatedAt=0;
  return d;
}
function load(){
  var d=null;
  var keys=['wildtoo_v23','wildtoo_v22','wildtoo_v21','wildtoo_v18'];
  for(var i=0;i<keys.length;i++){
    try{d=JSON.parse(localStorage.getItem(keys[i]));}catch(e){d=null;}
    if(d&&d.products)break;
    d=null;
  }
  if(d&&d.products)return normalizeDb(d);
  return normalizeDb(seed());
}
var db=load();
function save(){try{localStorage.setItem(LS_KEY,JSON.stringify(db));}catch(e){toast('Cambios aplicados, pero el navegador bloqueó el guardado','err');}}
var state={tab:'home',invQ:'',invCat:'Todos',invPay:'Todos',invLoc:'Todos',invFrom:'',invTo:'',merFrom:'',merTo:'',merReason:'Todos',merLocation:'Todos',expFrom:'',expTo:'',expCategory:'Todos',expLocation:'Todos',expPay:'Todos',cashFrom:'',cashTo:'',cashPay:'Todos',repCat:'Todos',repPay:'Todos',repView:'inventario',repDate:isoDate(Date.now()),repDateFrom:'',repDateTo:'',repWorker:'Todos',movFrom:'',movTo:'',adj:null,adjDoc:null,emov:null,empDoc:null,docTarget:'adj',formImg:PLACEHOLDER_IMG,confirmCb:null,pickerMode:'in',importPlan:null,importMode:'buy',dupChoice:null,flashPid:null,scannerCallback:null};
var html5Qr=null;
function lowList(){return db.products.filter(function(p){return p.stock<=p.min;}).sort(function(a,b){return a.stock-b.stock;});}
function statusOf(p){
  if(p.stock<=0)return{label:'Agotado',badge:'bg-rose-50 text-rose-600 border border-rose-100',bar:'bg-rose-500',txt:'text-rose-600'};
  if(p.stock<=p.min)return{label:'Bajo',badge:'bg-amber-50 text-amber-600 border border-amber-100',bar:'bg-amber-400',txt:'text-amber-600'};
  return{label:'OK',badge:'bg-emerald-50 text-emerald-600 border border-emerald-100',bar:'bg-emerald-500',txt:'text-emerald-600'};
}
function stockPct(p){return p.min<=0?(p.stock>0?100:0):Math.min(100,Math.round(p.stock/(p.min*3)*100));}
function salePriceOf(p){return (p.sale!=null&&p.sale>0)?p.sale:(p.price||0);}
function findProd(id){return db.products.find(function(x){return x.id===id;});}
function movPrice(m){if(m.pprice!=null)return m.pprice;var p=findProd(m.pid);return p?salePriceOf(p):0;}
function movUnit(m){var p=findProd(m.pid);return p?p.unit:'ud';}
function movCost(m){var p=findProd(m.pid);return p?(p.price||0):0;}
function movCat(m){var p=findProd(m.pid);return p?p.cat:'';}
function isInType(m){return m.type==='in'||m.type==='new';}
function isOutType(m){return m.type==='out'||m.type==='del';}
function movProfit(m){if(!isOutType(m))return null;var p=findProd(m.pid);if(!p)return null;return m.qty*(movPrice(m)-(p.price||0));}
function timeAgo(ts){var d=Math.floor((Date.now()-ts)/60000);if(d<1)return 'ahora';if(d<60)return 'hace '+d+' min';if(d<1440)return 'hace '+Math.floor(d/60)+' h';return 'hace '+Math.floor(d/1440)+' d';}
function dayLabel(ts){var d=new Date(ts),t=new Date(),y=new Date(Date.now()-864e5);if(d.toDateString()===t.toDateString())return 'Hoy';if(d.toDateString()===y.toDateString())return 'Ayer';return d.toLocaleDateString('es-ES',{weekday:'long',day:'numeric',month:'short'});}
function ean13Check(d12){var s=0;for(var i=0;i<12;i++)s+=(i%2===0?1:3)*parseInt(d12[i],10);return (10-(s%10))%10;}
function genBarcode(){var d='';for(var i=0;i<12;i++)d+=Math.floor(Math.random()*10);return d+ean13Check(d);}
function greet(){var h=new Date().getHours();return h<12?'Buenos días':h<19?'Buenas tardes':'Buenas noches';}
function brandBar(){return '<div class="flex items-start gap-2 min-w-0"><img src="'+LOGO_IMG+'" alt="WILD TOO" class="h-[110px] w-[104px] flex-none object-contain object-left shrink-0"/><div class="min-w-0 flex-1 overflow-hidden"><h1 class="text-base font-extrabold text-slate-900 leading-tight truncate">'+greet()+' 👋</h1></div></div>';}
function allCatsList(){var l=db.categories.slice();db.products.forEach(function(p){if(l.indexOf(p.cat)<0)l.push(p.cat);});return l;}
function catOptionsHtml(a){var o='<option value="Todos" '+(a==='Todos'?'selected':'')+'>Todas las categorías</option>';allCatsList().forEach(function(c){o+='<option value="'+escAttr(c)+'" '+(a===c?'selected':'')+'>'+escHtml(c)+'</option>';});return o;}
function catSelectBox(id,a,act){return '<div class="flex items-center gap-2"><div class="relative flex-1 min-w-0"><select id="'+id+'" class="w-full rounded-2xl bg-white border border-slate-200/70 shadow-sm pl-10 pr-9 py-3 text-[13px] font-extrabold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+catOptionsHtml(a)+'</select><span class="pointer-events-none absolute left-3.5 h-4 w-4 text-indigo-500" style="top:50%;transform:translateY(-50%)">'+ic('tag','h-4 w-4')+'</span><span class="pointer-events-none absolute right-3 h-4 w-4 text-slate-400" style="top:50%;transform:translateY(-50%)">'+ic('chevD','h-4 w-4')+'</span></div><button data-act="'+act+'" class="flex-none h-11 w-11 rounded-2xl bg-indigo-50 text-indigo-600 border border-indigo-100 grid place-items-center active:scale-95 transition">'+ic('pencil','h-5 w-5')+'</button></div>';}
function paySelectBox(id,a){return '<div class="relative"><select id="'+id+'" class="w-full rounded-2xl bg-white border border-slate-200/70 shadow-sm pl-10 pr-9 py-3 text-[13px] font-extrabold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptionsAll(a)+'</select><span class="pointer-events-none absolute left-3.5 h-4 w-4 text-indigo-500" style="top:50%;transform:translateY(-50%)">'+ic('coins','h-4 w-4')+'</span><span class="pointer-events-none absolute right-3 h-4 w-4 text-slate-400" style="top:50%;transform:translateY(-50%)">'+ic('chevD','h-4 w-4')+'</span></div>';}
function locationSelectBox(id,a){return '<div class="relative"><select id="'+id+'" class="w-full rounded-2xl bg-white border border-slate-200/70 shadow-sm pl-10 pr-9 py-3 text-[13px] font-extrabold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+locationOptions(a)+'</select><span class="pointer-events-none absolute left-3.5 h-4 w-4 text-indigo-500" style="top:50%;transform:translateY(-50%)">'+ic('pin','h-4 w-4')+'</span><span class="pointer-events-none absolute right-3 h-4 w-4 text-slate-400" style="top:50%;transform:translateY(-50%)">'+ic('chevD','h-4 w-4')+'</span></div>';}
function workerOptions(s,req){var o=req?'<option value="">-- Seleccionar --</option>':'<option value="" '+(s?'':'selected')+'>Sin asignar</option>';db.employees.forEach(function(em){o+='<option value="'+escAttr(em.name)+'" '+(s===em.name?'selected':'')+'>'+escHtml(em.name)+(em.role?' · '+escHtml(em.role):'')+'</option>';});if(s&&!db.employees.some(function(em){return em.name===s;}))o+='<option value="'+escAttr(s)+'" selected>'+escHtml(s)+'</option>';return o;}
function workerNames(){var n={};db.employees.forEach(function(em){n[em.name]=1;});db.movements.forEach(function(m){if(m.user)n[m.user]=1;});return Object.keys(n).sort();}
function workerSelectRep(){var o='<option value="Todos" '+(state.repWorker==='Todos'?'selected':'')+'>Todos los trabajadores</option>';workerNames().forEach(function(n){o+='<option value="'+escAttr(n)+'" '+(state.repWorker===n?'selected':'')+'>'+escHtml(n)+'</option>';});o+='<option value="Sin asignar" '+(state.repWorker==='Sin asignar'?'selected':'')+'>Sin asignar</option>';return o;}
function skuBadge(sku){return '<span class="inline-block px-1.5 py-0.5 rounded bg-amber-100 text-amber-700 border border-amber-200 text-[9px] font-extrabold">🔑 '+escHtml(sku||'—')+'</span>';}
function docBoxHtml(prefix,target){return '<div id="'+prefix+'PayBox" class="hidden mt-3 rounded-2xl border border-dashed border-indigo-300 bg-indigo-50/50 p-3.5"><p class="text-[10px] font-extrabold uppercase tracking-widest text-indigo-500">Documento del pago</p><p id="'+prefix+'DocStatus" class="mt-1 text-[11px] font-bold text-slate-500">Requiere foto del documento (factura, transferencia, cheque o préstamo)</p><div class="mt-2 flex items-center gap-3"><img id="'+prefix+'DocPrev" src="'+DOC_PLACEHOLDER+'" class="h-14 w-14 rounded-xl object-cover bg-slate-200 border border-slate-200 hidden"/><button data-act="takeDocPhoto" data-t="'+target+'" class="flex items-center gap-1.5 rounded-xl bg-indigo-600 px-3.5 py-2.5 text-white text-[11px] font-extrabold active:scale-95 transition">'+ic('camera','h-4 w-4')+'Tomar foto</button></div><p class="mt-2 text-[9.5px] font-bold text-slate-400">La foto se guarda dentro de la app (funciona sin internet).</p></div>';}
function updateDocUI(prefix,doc,paySel){var box=$('#'+prefix+'PayBox');if(!box)return;var payEl=$(paySel);var pay=payEl?payEl.value:'Efectivo';box.classList.toggle('hidden',pay==='Efectivo');var st=$('#'+prefix+'DocStatus'),pv=$('#'+prefix+'DocPrev');if(doc&&st){st.innerHTML='✓ Guardado · '+escHtml(doc.name);if(pv){if(doc.data){pv.src=doc.data;pv.classList.remove('hidden');}else{pv.classList.add('hidden');}}}else if(st){st.textContent='Requiere foto del documento (factura, transferencia, cheque o préstamo)';if(pv)pv.classList.add('hidden');}}
function processImageFile(file,done){
  if(!file||!/^image\//i.test(file.type)){toast('Selecciona una imagen válida','err');return;}
  var r=new FileReader();
  r.onload=function(ev){var img=new Image();img.onload=function(){try{var MAX=512,s=Math.min(1,MAX/Math.max(img.width,img.height)),w=Math.max(1,Math.round(img.width*s)),h=Math.max(1,Math.round(img.height*s)),cv=document.createElement('canvas');cv.width=w;cv.height=h;cv.getContext('2d').drawImage(img,0,0,w,h);done(cv.toDataURL('image/jpeg',0.82));}catch(err){done(ev.target.result);}};img.onerror=function(){done(ev.target.result);};img.src=ev.target.result;};
  r.onerror=function(){toast('No se pudo leer la imagen','err');};
  r.readAsDataURL(file);
}
/* ═══════ EXPORTACIÓN UNIVERSAL: EXCEL / PDF (sin CSV visible) ═══════ */
function triggerDownload(blob,filename){
  var url=URL.createObjectURL(blob);
  var a=document.createElement('a');a.href=url;a.download=filename;
  document.body.appendChild(a);a.click();a.remove();
  setTimeout(function(){URL.revokeObjectURL(url);},1000);
}
function exportTable(head,rowsData,filename,title,fmt){
  if(!rowsData.length){toast('No hay datos para exportar','err');return;}
  if(fmt==='xlsx'){
    if(typeof XLSX==='undefined'){toast('Excel requiere internet · intenta PDF','err');return;}
    try{
      var ws=XLSX.utils.aoa_to_sheet([head].concat(rowsData));
      var wb=XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb,ws,'Datos');
      var out=XLSX.write(wb,{bookType:'xlsx',type:'array'});
      triggerDownload(new Blob([out],{type:'application/octet-stream'}),filename+'.xlsx');
      toast('Excel exportado · '+rowsData.length+' filas');
    }catch(err){toast('Error generando Excel: '+err.message,'err');}
    return;
  }
  if(fmt==='pdf'){
    var html='<html><head><meta charset="utf-8"><title>'+escHtml(title||filename)+'</title><style>body{font-family:Arial,sans-serif;margin:16px}h2{font-size:15px}p{font-size:10px;color:#666}table{border-collapse:collapse;width:100%}th,td{border:1px solid #999;padding:3px 5px;font-size:9px;text-align:left}th{background:#eef2ff}</style></head><body><h2>'+escHtml(title||filename)+'</h2><p>Generado: '+new Date().toLocaleString('es-ES')+' · '+rowsData.length+' filas</p><table><thead><tr>'+head.map(function(h){return '<th>'+escHtml(h)+'</th>';}).join('')+'</tr></thead><tbody>'+rowsData.map(function(r){return '<tr>'+r.map(function(c){return '<td>'+escHtml(c)+'</td>';}).join('')+'</tr>';}).join('')+'</tbody></table></body></html>';
    var w=null;
    try{w=window.open('','_blank');}catch(e){w=null;}
    if(!w){toast('El navegador bloqueó la ventana emergente. Permite pop-ups para exportar PDF.','err');return;}
    w.document.open();w.document.write(html);w.document.close();
    setTimeout(function(){try{w.focus();w.print();}catch(e){}},450);
    return;
  }
  var esc=function(v){return '"'+String(v==null?'':v).replace(/"/g,'""')+'"';};
  var csv='\uFEFF'+[head].concat(rowsData).map(function(r){return r.map(esc).join(';');}).join('\r\n');
  triggerDownload(new Blob([csv],{type:'text/csv;charset=utf-8;'}),filename+'.csv');
  toast('Exportado · '+rowsData.length+' filas');
}
var PROD_HEAD=['Fecha alta','Nombre','SKU','Código','Categoría','Unidad','Ubicación','Pago','Stock','Mínimo','Costo','Venta','Valor venta','Valor costo','Ganancia potencial','Estado'];
function productRows(list){
  return list.slice().sort(function(a,b){return (a.created||0)-(b.created||0);}).map(function(p){
    return [dateEs(p.created||Date.now()),p.name,p.sku,p.barcode||'',p.cat,p.unit,p.loc,p.pay||'Efectivo',p.stock,p.min,(p.price||0).toFixed(2),salePriceOf(p).toFixed(2),(p.stock*salePriceOf(p)).toFixed(2),(p.stock*(p.price||0)).toFixed(2),(p.stock*(salePriceOf(p)-(p.price||0))).toFixed(2),statusOf(p).label];
  });
}
function exportProducts(fmt,list){
  var l=list||db.products;
  if(!l.length){toast('No hay productos para exportar','err');return;}
  exportTable(PROD_HEAD,productRows(l),'inventario_productos_'+isoDate(Date.now()),'Inventario de productos (stock actual)',fmt);
}
function exportLow(fmt){
  var l=lowList();
  if(!l.length){toast('No hay productos con stock bajo','err');return;}
  exportTable(PROD_HEAD,productRows(l),'stock_bajo_'+isoDate(Date.now()),'Alertas · Stock bajo',fmt);
}
var INV_HEAD=['Fecha','Hora','SKU','Código','Tipo','Producto','Categoría','Unidad','Forma de pago','Stock','Mínimo','Costo','Venta','Valor venta','Valor costo','Trabajador','Ganancia potencial','Nota','Ubicación','Estado'];
var SALE_HEAD=['Fecha','Hora','SKU','Código','Tipo','Producto','Categoría','Unidad','Forma de pago','Cantidad','Precio','Importe','Ganancia','Trabajador','Nota','Ubicación'];
function invUnifiedRows(){
  var pm={};db.products.forEach(function(p){pm[p.id]=p;});
  var movs=db.movements.filter(function(m){return m.type==='in'||m.type==='new';});
  return movs.slice().sort(function(a,b){return a.ts-b.ts;}).map(function(m){
    var p=pm[m.pid];var d=new Date(m.ts);
    var nt=m.note||'';
    var tipo='Compra MN';
    if(nt.indexOf('Compra USD')===0)tipo='Compra USD';
    else if(nt.indexOf('Donación')===0)tipo='Donación';
    else if(nt.indexOf('Préstamo')===0)tipo='Préstamo';
    return [d.toLocaleDateString('es-ES'),d.toLocaleTimeString('es-ES',{hour:'2-digit',minute:'2-digit'}),p?p.sku:'',p?(p.barcode||''):'',tipo,m.pname,p?p.cat:'',p?p.unit:'',m.pay||'',m.qty,p?p.min:'',movCost(m).toFixed(2),(p?salePriceOf(p):0).toFixed(2),(p?(p.stock*salePriceOf(p)):0).toFixed(2),(p?(p.stock*(p.price||0)):0).toFixed(2),m.user||'',(p?(p.stock*(salePriceOf(p)-(p.price||0))):0).toFixed(2),nt,m.loc||(p?p.loc:''),p?statusOf(p).label:''];
  });
}
function salesRows(movs){
  var pm={};db.products.forEach(function(p){pm[p.id]=p;});
  return movs.slice().sort(function(a,b){return a.ts-b.ts;}).map(function(m){
    var p=pm[m.pid];var d=new Date(m.ts);var pr=movPrice(m);var pf=movProfit(m);
    return [d.toLocaleDateString('es-ES'),d.toLocaleTimeString('es-ES',{hour:'2-digit',minute:'2-digit'}),p?p.sku:'',p?(p.barcode||''):'','Venta',m.pname,p?p.cat:'',movUnit(m),m.pay||'',m.qty,pr.toFixed(2),(m.qty*pr).toFixed(2),(pf!=null?pf.toFixed(2):''),m.user||'',m.note||'',m.loc||''];
  });
}
function rangeSuffix(){return (state.movFrom||state.movTo)?'_'+(state.movFrom||'inicio')+'_'+(state.movTo||isoDate(Date.now())):'_'+isoDate(Date.now());}
function dateFilter(mv){var r=mv.slice();if(state.movFrom)r=r.filter(function(m){return m.ts>=new Date(state.movFrom+'T00:00:00').getTime();});if(state.movTo)r=r.filter(function(m){return m.ts<=new Date(state.movTo+'T23:59:59').getTime();});return r;}
function exportInvUnified(fmt){exportTable(INV_HEAD,invUnifiedRows(),'inventario_compras_'+isoDate(Date.now()),'Inventario · Compras',fmt);}
function exportSalesRange(fmt){exportTable(SALE_HEAD,salesRows(dateFilter(db.movements).filter(function(m){return m.type==='out';})),'ventas'+rangeSuffix(),'Ventas',fmt);}
function exportDayXlsx(day){
  var movs=db.movements.filter(function(m){return m.type==='out'&&isoDate(m.ts)===day;});
  exportTable(SALE_HEAD,salesRows(movs),'ventas_'+day,'Ventas del día '+day,'xlsx');
}
function exportCash(fmt){
  var c=getCashFiltered();
  if(!c.length){toast('No hay entradas de efectivo','err');return;}
  exportTable(['Fecha','Importe','Forma de pago','Descripción'],c.map(function(x){return [new Date(x.ts).toLocaleDateString('es-ES'),(x.amount||0).toFixed(2),x.pay,x.description||''];}),'entrada_efectivo_'+isoDate(Date.now()),'Entradas de efectivo',fmt);
}
function getMermasFiltered(){var m=(db.mermas||[]).slice();if(state.merFrom)m=m.filter(function(x){return x.ts>=new Date(state.merFrom+'T00:00:00').getTime();});if(state.merTo)m=m.filter(function(x){return x.ts<=new Date(state.merTo+'T23:59:59').getTime();});if(state.merReason!=='Todos')m=m.filter(function(x){return x.reason===state.merReason;});if(state.merLocation!=='Todos')m=m.filter(function(x){return x.location===state.merLocation;});return m.sort(function(a,b){return b.ts-a.ts;});}
function exportMermas(fmt){
  var m=getMermasFiltered();
  if(!m.length){toast('No hay mermas','err');return;}
  exportTable(['Fecha','Producto','SKU','Cantidad','Motivo','Ubicación','Costo unitario','Importe','Nota'],m.map(function(x){var p=findProd(x.pid);return [new Date(x.ts).toLocaleDateString('es-ES'),x.pname,p?p.sku:'',x.qty,x.reason,x.location,(x.pprice||0).toFixed(2),(x.qty*(x.pprice||0)).toFixed(2),x.note||''];}),'mermas_'+isoDate(Date.now()),'Mermas',fmt);
}
function getExpensesFiltered(){var e=(db.expenses||[]).slice();if(state.expFrom)e=e.filter(function(x){return x.ts>=new Date(state.expFrom+'T00:00:00').getTime();});if(state.expTo)e=e.filter(function(x){return x.ts<=new Date(state.expTo+'T23:59:59').getTime();});if(state.expCategory!=='Todos')e=e.filter(function(x){return x.category===state.expCategory;});if(state.expLocation!=='Todos')e=e.filter(function(x){return x.location===state.expLocation;});if(state.expPay!=='Todos')e=e.filter(function(x){return x.pay===state.expPay;});return e.sort(function(a,b){return b.ts-a.ts;});}
function exportExpenses(fmt){
  var e=getExpensesFiltered();
  if(!e.length){toast('No hay gastos','err');return;}
  exportTable(['Fecha','Categoría','Ubicación','Importe','Pago','Descripción'],e.map(function(x){return [new Date(x.ts).toLocaleDateString('es-ES'),x.category,x.location,(x.amount||0).toFixed(2),x.pay,x.description||''];}),'gastos_'+isoDate(Date.now()),'Gastos',fmt);
}
function getCashFiltered(){var c=(db.cashIns||[]).slice();if(state.cashFrom)c=c.filter(function(x){return x.ts>=new Date(state.cashFrom+'T00:00:00').getTime();});if(state.cashTo)c=c.filter(function(x){return x.ts<=new Date(state.cashTo+'T23:59:59').getTime();});if(state.cashPay!=='Todos')c=c.filter(function(x){return x.pay===state.cashPay;});return c.sort(function(a,b){return b.ts-a.ts;});}
function exportEmps(fmt){
  var e=db.employees;
  if(!e.length){toast('No hay empleados','err');return;}
  exportTable(['Nombre','Carnet','Puesto','Teléfono','Dirección','Salario diario','Pago'],e.slice().sort(function(a,b){return a.name.localeCompare(b.name);}).map(function(x){return [x.name,x.carnet||'',x.role||'',x.phone||'',x.address||'',(x.salary||0).toFixed(2),x.pay||'Efectivo'];}),'empleados_'+isoDate(Date.now()),'Empleados',fmt);
}
function exportBackup(){triggerDownload(new Blob([JSON.stringify(db,null,2)],{type:'application/json'}),'wildtoo_respaldo_'+isoDate(Date.now())+'.json');toast('Respaldo exportado (JSON)');}
/* ═══════ REPORTES ═══════ */
function workerTarget(){return state.repWorker==='Sin asignar'?'':state.repWorker;}
function workerFilterActive(){return state.repWorker!=='Todos';}
function reportList(){
  var l=db.products.filter(function(p){return (state.repCat==='Todos'||p.cat===state.repCat)&&(state.repPay==='Todos'||(p.pay||'Efectivo')===state.repPay);});
  if(workerFilterActive()){var t=workerTarget();var pids={};db.movements.forEach(function(m){if((m.type==='in'||m.type==='new')&&(m.user||'')===t)pids[m.pid]=1;});l=l.filter(function(p){return pids[p.id];});}
  return l;
}
function repInventarioData(){var l=reportList();var i=0,c=0;l.forEach(function(p){i+=p.stock*salePriceOf(p);c+=p.stock*(p.price||0);});return {importe:i,costo:c,ganancia:i-c,list:l};}
function ventasTotalesData(){
  var v=db.movements.filter(function(m){return m.type==='out';});
  if(workerFilterActive()){var t=workerTarget();v=v.filter(function(m){return (m.user||'')===t;});}
  if(state.repCat!=='Todos')v=v.filter(function(m){return movCat(m)===state.repCat;});
  if(state.repPay!=='Todos')v=v.filter(function(m){return (m.pay||'Efectivo')===state.repPay;});
  var i=0,c=0;v.forEach(function(m){i+=m.qty*movPrice(m);c+=m.qty*movCost(m);});
  var bp={};v.forEach(function(m){if(!bp[m.pid])bp[m.pid]={name:m.pname,cat:movCat(m),qty:0,val:0,cost:0};bp[m.pid].qty+=m.qty;bp[m.pid].val+=m.qty*movPrice(m);bp[m.pid].cost+=m.qty*movCost(m);});
  return {importe:i,costo:c,ganancia:i-c,prods:Object.keys(bp).map(function(k){return bp[k];}).sort(function(a,b){return b.val-a.val;}),ventas:v};
}
function repVentasData(){
  var t0=new Date(state.repDate+'T00:00:00').getTime(),t1=t0+864e5;
  var v=db.movements.filter(function(m){return m.type==='out'&&m.ts>=t0&&m.ts<t1;});
  if(workerFilterActive()){var t=workerTarget();v=v.filter(function(m){return (m.user||'')===t;});}
  if(state.repCat!=='Todos')v=v.filter(function(m){return movCat(m)===state.repCat;});
  if(state.repPay!=='Todos')v=v.filter(function(m){return (m.pay||'Efectivo')===state.repPay;});
  var i=0,c=0;v.forEach(function(m){i+=m.qty*movPrice(m);c+=m.qty*movCost(m);});
  return {importe:i,costo:c,ganancia:i-c,ventas:v};
}
function repTrabajadorData(){
  var t0=state.repDateFrom?new Date(state.repDateFrom+'T00:00:00').getTime():0;
  var t1=state.repDateTo?new Date(state.repDateTo+'T23:59:59').getTime():Date.now();
  var mv=db.movements.filter(function(m){return m.ts>=t0&&m.ts<=t1&&(m.type==='in'||m.type==='out');});
  if(state.repCat!=='Todos')mv=mv.filter(function(m){return movCat(m)===state.repCat;});
  if(state.repPay!=='Todos')mv=mv.filter(function(m){return (m.pay||'Efectivo')===state.repPay;});
  if(state.repWorker!=='Todos')mv=mv.filter(function(m){return (m.user||'Sin asignar')===state.repWorker;});
  var bu={};
  mv.forEach(function(m){var u=m.user||'Sin asignar';if(!bu[u])bu[u]={name:u,ventas:0,ventasQty:0,ventasVal:0,ventasCost:0,compras:0,comprasQty:0,comprasVal:0,diasSet:{}};var g=bu[u],pr=movPrice(m);if(m.type==='out'){g.ventas++;g.ventasQty+=m.qty;g.ventasVal+=m.qty*pr;g.ventasCost+=m.qty*movCost(m);}else{g.compras++;g.comprasQty+=m.qty;g.comprasVal+=m.qty*pr;}g.diasSet[isoDate(m.ts)]=1;});
  var users=Object.keys(bu).map(function(k){var u=bu[k];var em=db.employees.find(function(x){return x.name===u.name;});var sd=em?(em.salary||0):0;var dias=Object.keys(u.diasSet).length;u.dias=dias;u.salarioDiario=sd;u.gastoSalario=dias*sd;return u;}).sort(function(a,b){return a.name.localeCompare(b.name);});
  var vt=mv.filter(isOutType);var i=0,c=0;vt.forEach(function(m){i+=m.qty*movPrice(m);c+=m.qty*movCost(m);});
  var tg=0;users.forEach(function(u){tg+=u.gastoSalario;});
  return {importe:i,costo:c,ganancia:i-c,users:users,totalGastoSalario:tg};
}
/* Utilidades según tabla.docx: GB = Ventas − Costo · Utilidad = GB − Mermas − Gastos − Salario.
   El salario solo se paga los días que el trabajador realiza una venta o compra. */
function repUtilidadesData(){
  var from=state.repDateFrom?new Date(state.repDateFrom+'T00:00:00').getTime():null;
  var to=state.repDateTo?new Date(state.repDateTo+'T23:59:59').getTime():null;
  function inRange(ts){return (!from||ts>=from)&&(!to||ts<=to);}
  var daySet={};
  db.movements.forEach(function(m){if((m.type==='out'||m.type==='in')&&inRange(m.ts))daySet[isoDate(m.ts)]=1;});
  (db.expenses||[]).forEach(function(x){if(inRange(x.ts))daySet[isoDate(x.ts)]=1;});
  (db.mermas||[]).forEach(function(m){if(inRange(m.ts))daySet[isoDate(m.ts)]=1;});
  var days=Object.keys(daySet).sort();
  var rows=[];
  days.forEach(function(day){
    var t0=new Date(day+'T00:00:00').getTime(),t1=t0+864e5;
    var ventas=db.movements.filter(function(m){return m.type==='out'&&m.ts>=t0&&m.ts<t1;});
    var compras=db.movements.filter(function(m){return m.type==='in'&&m.ts>=t0&&m.ts<t1;});
    var gastos=(db.expenses||[]).filter(function(x){return x.ts>=t0&&x.ts<t1;});
    var mermasDay=(db.mermas||[]).filter(function(m){return m.ts>=t0&&m.ts<t1;});
    var mermasTotal=0;mermasDay.forEach(function(m){mermasTotal+=m.qty*(m.pprice||0);});
    var workedUsers={};
    ventas.concat(compras).forEach(function(m){workedUsers[m.user||'Sin asignar']=1;});
    var salByPay={};
    db.employees.forEach(function(em){if(workedUsers[em.name]){var pay=em.pay||'Efectivo';salByPay[pay]=(salByPay[pay]||0)+(em.salary||0);}});
    var paySet={};
    ventas.forEach(function(m){paySet[m.pay||'Efectivo']=1;});
    gastos.forEach(function(x){paySet[x.pay||'Efectivo']=1;});
    Object.keys(salByPay).forEach(function(p){paySet[p]=1;});
    var pays=Object.keys(paySet).sort();
    if(pays.length===0&&mermasTotal>0)pays=['Efectivo'];
    if(state.repPay!=='Todos')pays=pays.filter(function(p){return p===state.repPay;});
    pays.forEach(function(pay,idx){
      var v=ventas.filter(function(m){return (m.pay||'Efectivo')===pay;});
      var ventasTotal=0,costo=0;
      v.forEach(function(m){ventasTotal+=m.qty*movPrice(m);costo+=m.qty*movCost(m);});
      var gastosPay=0;gastos.forEach(function(x){if((x.pay||'Efectivo')===pay)gastosPay+=(x.amount||0);});
      var sal=salByPay[pay]||0;
      var mer=(idx===0)?mermasTotal:0;
      var gb=ventasTotal-costo;
      var util=gb-mer-gastosPay-sal;
      rows.push({day:day,pay:pay,ventas:ventasTotal,costo:costo,mermas:mer,gastos:gastosPay,salario:sal,gb:gb,util:util});
    });
  });
  var T={ventas:0,costo:0,mermas:0,gastos:0,salario:0,gb:0,util:0};
  rows.forEach(function(r){T.ventas+=r.ventas;T.costo+=r.costo;T.mermas+=r.mermas;T.gastos+=r.gastos;T.salario+=r.salario;T.gb+=r.gb;T.util+=r.util;});
  return {rows:rows,totals:T};
}
function utilidadesRowsData(){
  var d=repUtilidadesData();
  var rows=d.rows.map(function(r){return [r.day,r.ventas.toFixed(2),r.costo.toFixed(2),(r.mermas?r.mermas.toFixed(2):''),(r.gastos?r.gastos.toFixed(2):''),r.salario.toFixed(2),r.gb.toFixed(2),r.util.toFixed(2),r.pay];});
  if(rows.length)rows.push(['TOTAL',d.totals.ventas.toFixed(2),d.totals.costo.toFixed(2),d.totals.mermas.toFixed(2),d.totals.gastos.toFixed(2),d.totals.salario.toFixed(2),d.totals.gb.toFixed(2),d.totals.util.toFixed(2),'']);
  return {head:['Fecha del día','Ventas total del día','Costo del día','Mermas ese día','Gastos del día','Salario del día','Ganancia Bruta','Utilidad','Tipo de Pago'],rows:rows,count:d.rows.length};
}
function exportUtilidades(fmt){var d=utilidadesRowsData();if(!d.count){toast('No hay datos en el período','err');return;}exportTable(d.head,d.rows,'utilidades_'+isoDate(Date.now()),'Utilidades',fmt);}
function ventasDayRowsData(){
  var d=repVentasData();
  var rows=d.ventas.slice().sort(function(a,b){return a.ts-b.ts;}).map(function(m){var dt=new Date(m.ts),p=findProd(m.pid),pr=movPrice(m),co=movCost(m);return [dt.toLocaleDateString('es-ES'),dt.toLocaleTimeString('es-ES',{hour:'2-digit',minute:'2-digit'}),m.pname,p?p.sku:'',movCat(m),m.user||'',m.pay||'',m.qty,co.toFixed(2),pr.toFixed(2),(m.qty*pr).toFixed(2),(m.qty*(pr-co)).toFixed(2),m.loc||''];});
  if(rows.length)rows.push(['TOTAL','','','','','','','',d.ventas.reduce(function(a,m){return a+m.qty;},0),d.costo.toFixed(2),'',d.importe.toFixed(2),d.ganancia.toFixed(2),'']);
  return {head:['Fecha','Hora','Producto','SKU','Categoría','Trabajador','Pago','Cantidad','Costo','Precio','Importe','Ganancia','Ubicación'],rows:rows,count:d.ventas.length};
}
function exportVentasDay(fmt){var d=ventasDayRowsData();if(!d.count){toast('No hay ventas en esa fecha','err');return;}exportTable(d.head,d.rows,'ventas_'+state.repDate,'Ventas del día',fmt);}
function trabajadorRowsData(){
  var d=repTrabajadorData();
  var rows=d.users.map(function(u){return [u.name,u.ventas,u.ventasQty,u.ventasVal.toFixed(2),u.ventasCost.toFixed(2),(u.ventasVal-u.ventasCost).toFixed(2),u.compras,u.comprasQty,u.comprasVal.toFixed(2),u.dias,u.salarioDiario.toFixed(2),u.gastoSalario.toFixed(2)];});
  return {head:['Trabajador','Ventas','Uds vendidas','Importe ventas','Costo ventas','Ganancia','Compras','Uds compradas','Importe compras','Días','Salario diario','Gasto salario'],rows:rows,count:d.users.length};
}
function exportTrabajador(fmt){var d=trabajadorRowsData();if(!d.count){toast('No hay movimientos en ese rango','err');return;}exportTable(d.head,d.rows,'trabajadores'+rangeSuffix(),'Resumen por trabajador',fmt);}
function ventasTotalesRowsData(){
  var d=ventasTotalesData();
  var rows=d.prods.map(function(x){return [x.name,x.cat,x.qty,x.val.toFixed(2),x.cost.toFixed(2),(x.val-x.cost).toFixed(2)];});
  if(rows.length)rows.push(['TOTAL','',d.prods.reduce(function(a,x){return a+x.qty;},0),d.importe.toFixed(2),d.costo.toFixed(2),d.ganancia.toFixed(2)]);
  return {head:['Producto','Categoría','Uds','Importe','Costo','Ganancia'],rows:rows,count:d.prods.length};
}
function exportVentasTotales(fmt){var d=ventasTotalesRowsData();if(!d.count){toast('No hay ventas','err');return;}exportTable(d.head,d.rows,'ventas_totales_'+isoDate(Date.now()),'Ventas totales',fmt);}
function flujoRowsData(){
  var d=repFlujoCajaData();
  var T=d.totals;
  var rows=d.rows.map(function(r){return [r.day,r.c2.toFixed(2),r.c3.toFixed(2),r.c4.toFixed(2),r.c5.toFixed(2),r.c6.toFixed(2),r.c7.toFixed(2),r.c8.toFixed(2),r.c9.toFixed(2),r.c10.toFixed(2),r.c11.toFixed(2),r.c12.toFixed(2),r.c13.toFixed(2),r.c14.toFixed(2),r.c15.toFixed(2),r.c16.toFixed(2)];});
  if(rows.length)rows.push(['TOTAL',T.c2.toFixed(2),T.c3.toFixed(2),T.c4.toFixed(2),T.c5.toFixed(2),T.c6.toFixed(2),T.c7.toFixed(2),T.c8.toFixed(2),T.c9.toFixed(2),T.c10.toFixed(2),T.c11.toFixed(2),T.c12.toFixed(2),T.c13.toFixed(2),d.lastC14.toFixed(2),d.lastC15.toFixed(2),T.c16.toFixed(2)]);
  return {head:['Fecha','Entrada Total Efectivo','Entrada Total Transferencia','Entrada Efectivo Ventas','Entrada Transferencia Ventas','Salida Efectivo','Salida Transferencia','Gastos Efectivo','Gastos Transferencia','Total Efectivo (2+4-6-8)','Total Transferencia (3+5-7-9)','Sub Total Capital (10+11)','Mermas','Inventario (costo)','Total Capital (12-13+14)','Utilidades'],rows:rows,count:d.rows.length};
}
function exportFlujoCaja(fmt){var d=flujoRowsData();if(!d.count){toast('No hay datos en el período','err');return;}exportTable(d.head,d.rows,'flujo_caja_general_'+isoDate(Date.now()),'Flujo de Caja General',fmt);}
function exportReport(fmt){
  if(state.repView==='ventas')return exportVentasDay(fmt);
  if(state.repView==='trabajador')return exportTrabajador(fmt);
  if(state.repView==='ventasTotales')return exportVentasTotales(fmt);
  if(state.repView==='utilidades')return exportUtilidades(fmt);
  if(state.repView==='flujo')return exportFlujoCaja(fmt);
  return exportProducts(fmt,reportList());
}
function repFlujoCajaData(){
  var from=state.repDateFrom?new Date(state.repDateFrom+'T00:00:00').getTime():null;
  var to=state.repDateTo?new Date(state.repDateTo+'T23:59:59').getTime():null;
  function inRange(ts){return (!from||ts>=from)&&(!to||ts<=to);}
  var daySet={};
  db.movements.forEach(function(m){if((m.type==='out'||m.type==='in')&&inRange(m.ts))daySet[isoDate(m.ts)]=1;});
  (db.cashIns||[]).forEach(function(x){if(inRange(x.ts))daySet[isoDate(x.ts)]=1;});
  (db.expenses||[]).forEach(function(x){if(inRange(x.ts))daySet[isoDate(x.ts)]=1;});
  (db.mermas||[]).forEach(function(m){if(inRange(m.ts))daySet[isoDate(m.ts)]=1;});
  var days=Object.keys(daySet).sort();
  var stockMap={};
  db.products.forEach(function(p){stockMap[p.id]=p.stock;});
  db.movements.forEach(function(m){
    if(stockMap[m.pid]===undefined)return;
    if(m.type==='in'||m.type==='new')stockMap[m.pid]-=m.qty;
    else if(m.type==='out')stockMap[m.pid]+=m.qty;
  });
  (db.mermas||[]).forEach(function(mm){if(stockMap[mm.pid]!==undefined)stockMap[mm.pid]+=mm.qty;});
  var movByDay={},merByDay={};
  db.movements.forEach(function(m){var k=isoDate(m.ts);if(!movByDay[k])movByDay[k]=[];movByDay[k].push(m);});
  (db.mermas||[]).forEach(function(m){var k=isoDate(m.ts);if(!merByDay[k])merByDay[k]=[];merByDay[k].push(m);});
  var combined={};
  Object.keys(movByDay).forEach(function(k){combined[k]=1;});
  Object.keys(merByDay).forEach(function(k){combined[k]=1;});
  days.forEach(function(k){combined[k]=1;});
  var seq=Object.keys(combined).sort();
  function applyDay(k){
    (movByDay[k]||[]).forEach(function(m){
      if(stockMap[m.pid]===undefined)return;
      if(m.type==='in'||m.type==='new')stockMap[m.pid]+=m.qty;
      else if(m.type==='out')stockMap[m.pid]-=m.qty;
    });
    (merByDay[k]||[]).forEach(function(m){
      if(stockMap[m.pid]!==undefined)stockMap[m.pid]-=m.qty;
    });
  }
  function invValueCost(){
    var v=0;
    db.products.forEach(function(p){var s=stockMap[p.id]||0;if(s>0)v+=s*(p.price||0);});
    return v;
  }
  var rows=[];
  seq.forEach(function(k){
    applyDay(k);
    if(!daySet[k])return;
    var t0=new Date(k+'T00:00:00').getTime(),t1=t0+864e5;
    var c2=0,c3=0;
    (db.cashIns||[]).forEach(function(x){if(x.ts>=t0&&x.ts<t1){if(x.pay==='Transferencia')c3+=(x.amount||0);else if(x.pay==='Efectivo')c2+=(x.amount||0);}});
    var c4=0,c5=0,c6=0,c7=0,ganVenta=0;
    db.movements.forEach(function(m){
      if(m.ts<t0||m.ts>=t1)return;
      var imp=m.qty*movPrice(m);
      if(m.type==='out'){
        if(m.pay==='Transferencia')c5+=imp;else if(m.pay==='Efectivo')c4+=imp;
        var pf=movProfit(m);if(pf!=null)ganVenta+=pf;
      }else if(m.type==='in'){
        if(m.pay==='Transferencia')c7+=imp;else if(m.pay==='Efectivo')c6+=imp;
      }
    });
    var c8=0,c9=0;
    (db.expenses||[]).forEach(function(x){if(x.ts>=t0&&x.ts<t1){if(x.pay==='Transferencia')c9+=(x.amount||0);else if(x.pay==='Efectivo')c8+=(x.amount||0);}});
    var c10=c2+c4-c6-c8;
    var c11=c3+c5-c7-c9;
    var c12=c10+c11;
    var c13=0;(merByDay[k]||[]).forEach(function(m){c13+=m.qty*(m.pprice||0);});
    var c14=invValueCost();
    var c15=c12-c13+c14;
    var worked={};
    db.movements.forEach(function(m){if(m.ts>=t0&&m.ts<t1&&(m.type==='in'||m.type==='out'))worked[m.user||'Sin asignar']=1;});
    var salario=0;
    db.employees.forEach(function(em){if(worked[em.name])salario+=(em.salary||0);});
    var c16=ganVenta-c13-(c8+c9)-salario;
    rows.push({day:k,c2:c2,c3:c3,c4:c4,c5:c5,c6:c6,c7:c7,c8:c8,c9:c9,c10:c10,c11:c11,c12:c12,c13:c13,c14:c14,c15:c15,c16:c16});
  });
  var T={c2:0,c3:0,c4:0,c5:0,c6:0,c7:0,c8:0,c9:0,c10:0,c11:0,c12:0,c13:0,c16:0};
  rows.forEach(function(r){T.c2+=r.c2;T.c3+=r.c3;T.c4+=r.c4;T.c5+=r.c5;T.c6+=r.c6;T.c7+=r.c7;T.c8+=r.c8;T.c9+=r.c9;T.c10+=r.c10;T.c11+=r.c11;T.c12+=r.c12;T.c13+=r.c13;T.c16+=r.c16;});
  var lastC14=rows.length?rows[rows.length-1].c14:0;
  var lastC15=rows.length?rows[rows.length-1].c15:0;
  return {rows:rows,totals:T,lastC14:lastC14,lastC15:lastC15};
}
/* ═══════ IMPORTACIÓN (EXCEL / CSV) ═══════ */
function parseCSV(text){
  text=String(text||'').replace(/^\uFEFF/,'');
  var fl=text.split('\n')[0]||'';
  var del=((fl.match(/;/g)||[]).length>=(fl.match(/,/g)||[]).length)?';':',';
  var rows=[];var row=[],cur='',inQ=false;
  for(var i=0;i<text.length;i++){
    var ch=text[i];
    if(inQ){if(ch==='"'){if(text[i+1]==='"'){cur+='"';i++;}else{inQ=false;}}else{cur+=ch;}}
    else{if(ch==='"'){inQ=true;}else if(ch===del){row.push(cur);cur='';}else if(ch==='\n'){row.push(cur);rows.push(row);row=[];cur='';}else if(ch!=='\r'){cur+=ch;}}
  }
  if(cur!==''||row.length){row.push(cur);rows.push(row);}
  return rows.filter(function(r){return r.some(function(c){return String(c).trim()!=='';});});
}
function readFileRows(file,cb){
  var name=(file.name||'').toLowerCase();
  if(name.indexOf('.xlsx')>=0||name.indexOf('.xls')>=0){
    if(typeof XLSX==='undefined'){toast('Para leer Excel necesitas internet (librería XLSX).','err');return;}
    var fr=new FileReader();
    fr.onload=function(ev){
      try{
        var wb=XLSX.read(new Uint8Array(ev.target.result),{type:'array'});
        var ws=wb.Sheets[wb.SheetNames[0]];
        var aoa=XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:''});
        cb(aoa.filter(function(r){return r.some(function(c){return String(c).trim()!=='';})}).map(function(r){return r.map(function(c){return String(c==null?'':c);});}));
      }catch(err){toast('No se pudo leer el Excel: '+err.message,'err');}
    };
    fr.readAsArrayBuffer(file);
    return;
  }
  var r=new FileReader();
  r.onload=function(ev){cb(parseCSV(ev.target.result));};
  r.readAsText(file,'UTF-8');
}
function parseFechaHora(f,h){
  f=String(f||'').trim();h=String(h||'').trim();
  var d=null;
  var m1=f.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if(m1){d=new Date(+m1[3],+m1[2]-1,+m1[1]);}
  else{var m2=f.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);if(m2)d=new Date(+m2[1],+m2[2]-1,+m2[3]);}
  if(!d||isNaN(d.getTime()))return null;
  var hm=h.match(/(\d{1,2}):(\d{2})/);
  if(hm)d.setHours(+hm[1],+hm[2],0,0);else d.setHours(12,0,0,0);
  return d.getTime();
}
function numV(v){if(v==null||v==='')return NaN;var n=parseFloat(String(v).replace(/[^0-9.,\-]/g,'').replace(',','.'));return isNaN(n)?NaN:n;}
function ensureCategory(name){
  if(!name)return 'Otros';
  var ex=db.categories.find(function(c){return c.toLowerCase()===name.toLowerCase();});
  if(ex)return ex;
  if(db.categories.length<CAT_LIMIT){db.categories.push(name);return name;}
  return 'Otros';
}
function processBuyRows(rows){
  if(rows.length<2)return {adds:[],news:[],errors:[{line:0,msg:'El archivo no tiene filas de datos'}]};
  var head=rows[0].map(function(h){return slug(String(h||''));});
  function idx(){var names=Array.prototype.slice.call(arguments);for(var i=0;i<names.length;i++){var k=head.indexOf(names[i]);if(k>=0)return k;}return -1;}
  var iF=idx('fecha'),iH=idx('hora'),iSKU=idx('sku'),iBC=idx('codigo','codigo_de_barras'),iT=idx('tipo'),iP=idx('producto'),iC=idx('categoria'),iU=idx('unidad'),iPay=idx('forma_de_pago','pago'),iS=idx('stock'),iM=idx('minimo'),iPr=idx('costo'),iSa=idx('venta','precio_venta','precio'),iW=idx('trabajador','usuario'),iN=idx('nota'),iL=idx('ubicacion');
  if(iP===-1&&iSKU===-1)return {adds:[],news:[],errors:[{line:1,msg:'Faltan columnas Producto/SKU'}]};
  var adds=[],news=[],errors=[];
  rows.slice(1).forEach(function(r,n){
    var line=n+2;
    var g=function(i){return i>-1?String(r[i]||'').trim():'';};
    var name=g(iP),sku=g(iSKU),bc=g(iBC);
    var tipo=g(iT);if(BUY_TYPES.indexOf(tipo)<0)tipo='Compra MN';
    var cat=g(iC),uni=g(iU)||'ud',pay=g(iPay)||'Efectivo',loc=g(iL),worker=g(iW),note=g(iN);
    var min=numV(g(iM));if(isNaN(min))min=5;
    var stock=numV(g(iS));if(isNaN(stock))stock=0;
    var price=numV(g(iPr));if(isNaN(price))price=0;
    var sale=numV(g(iSa));if(isNaN(sale))sale=price;
    var ts=parseFechaHora(g(iF),g(iH))||Date.now();
    if(!name&&!sku){errors.push({line:line,msg:'Fila vacía o sin producto'});return;}
    if(stock<0){errors.push({line:line,msg:'Stock negativo'});return;}
    var p=null;
    if(sku)p=db.products.find(function(x){return x.sku===sku;});
    if(!p&&bc)p=db.products.find(function(x){return x.barcode===bc;});
    if(!p&&name)p=db.products.find(function(x){return x.name.toLowerCase()===name.toLowerCase();});
    if(p){
      var same=(!bc||p.barcode===bc)&&(!name||p.name.toLowerCase()===name.toLowerCase())&&(!cat||p.cat.toLowerCase()===cat.toLowerCase())&&p.unit===uni&&(p.pay||'Efectivo')===pay&&Math.abs((p.price||0)-price)<0.01&&Math.abs(salePriceOf(p)-sale)<0.01;
      if(same){
        adds.push({pid:p.id,pname:p.name,qty:stock,ts:ts,user:worker,pay:pay,note:(note?note+' · ':'')+tipo,loc:loc||p.loc||'Almacén general',line:line});
      }else{
        news.push({name:name||p.name,barcode:bc||'',cat:cat||p.cat,unit:uni,pay:pay,loc:loc||p.loc||'Almacén general',min:Math.max(0,Math.round(min)),price:price,sale:sale,stock:stock,ts:ts,user:worker,note:(note?note+' · ':'')+tipo,line:line,reason:'datos distintos al existente'});
      }
    }else{
      news.push({name:name||('Producto '+sku),barcode:bc,cat:cat||'Otros',unit:uni,pay:pay,loc:loc||'Almacén general',min:Math.max(0,Math.round(min)),price:price,sale:sale,stock:stock,ts:ts,user:worker,note:(note?note+' · ':'')+tipo,line:line,reason:'nuevo'});
    }
  });
  return {adds:adds,news:news,errors:errors};
}
function applyBuyPlan(plan){
  var created=0;
  plan.adds.slice().sort(function(a,b){return a.ts-b.ts;}).forEach(function(it){
    var p=findProd(it.pid);
    if(!p)return;
    p.stock+=it.qty;
    db.movements.push({id:uid(),pid:p.id,pname:p.name,type:'in',qty:it.qty,pprice:p.price||0,note:it.note,user:it.user||'',pay:it.pay||'',payDoc:null,ts:it.ts,loc:it.loc||p.loc||'Almacén general'});
  });
  plan.news.forEach(function(it){
    var np={id:uid(),name:it.name,sku:genSku(),barcode:it.barcode||'',cat:ensureCategory(it.cat),unit:it.unit||'ud',stock:Math.max(0,it.stock||0),min:it.min||5,loc:it.loc||'Almacén general',price:Math.max(0,it.price||0),sale:Math.max(0,it.sale||0),pay:it.pay||'Efectivo',img:PLACEHOLDER_IMG,created:it.ts};
    db.products.unshift(np);created++;
    if(np.stock>0){
      db.movements.push({id:uid(),pid:np.id,pname:np.name,type:'in',qty:np.stock,pprice:np.price,note:it.note||'Alta por importación',user:it.user||'',pay:np.pay,payDoc:null,ts:it.ts,loc:np.loc});
    }
  });
  db.movements.sort(function(a,b){return b.ts-a.ts;});
  state.importPlan=null;
  save();renderAll();closeSheet();
  toast('Importado: '+plan.adds.length+' compras · '+created+' productos nuevos');
}
function processSaleRows(rows){
  if(rows.length<2)return {valid:[],errors:[{line:0,msg:'El archivo no tiene filas de datos'}]};
  var head=rows[0].map(function(h){return slug(String(h||''));});
  function idx(){var names=Array.prototype.slice.call(arguments);for(var i=0;i<names.length;i++){var k=head.indexOf(names[i]);if(k>=0)return k;}return -1;}
  var iF=idx('fecha'),iH=idx('hora'),iSKU=idx('sku'),iBC=idx('codigo','codigo_de_barras'),iT=idx('tipo'),iP=idx('producto'),iPay=idx('forma_de_pago','pago'),iQ=idx('cantidad','stock'),iPr=idx('precio'),iW=idx('trabajador','usuario'),iN=idx('nota'),iL=idx('ubicacion');
  if(iP===-1&&iSKU===-1&&iBC===-1)return {valid:[],errors:[{line:1,msg:'Faltan columnas Producto/SKU/Código'}]};
  var valid=[],errors=[];
  rows.slice(1).forEach(function(r,n){
    var line=n+2;
    var g=function(i){return i>-1?String(r[i]||'').trim():'';};
    var tipo=g(iT).toLowerCase();
    if(tipo&&tipo!=='venta'&&tipo!=='out'&&tipo!=='salida'){errors.push({line:line,msg:'Solo se aceptan VENTAS ('+g(iT)+')'});return;}
    var qty=numV(g(iQ));
    if(isNaN(qty)){errors.push({line:line,msg:'Cantidad no válida'});return;}
    qty=Math.abs(Math.round(qty));
    if(qty<=0){errors.push({line:line,msg:'Cantidad debe ser > 0'});return;}
    var sku=g(iSKU),bc=g(iBC),name=g(iP);
    var prod=null;
    if(sku)prod=db.products.find(function(p){return p.sku===sku;});
    if(!prod&&bc)prod=db.products.find(function(p){return p.barcode===bc;});
    if(!prod&&name)prod=db.products.find(function(p){return p.name.toLowerCase()===name.toLowerCase();});
    if(!prod){errors.push({line:line,msg:'Producto no encontrado: '+(name||sku||bc)});return;}
    var prRaw=numV(g(iPr));
    var price=isNaN(prRaw)?salePriceOf(prod):prRaw;
    var ts=parseFechaHora(g(iF),g(iH))||Date.now();
    var dup=db.movements.some(function(m){return m.pid===prod.id&&m.type==='out'&&isoDate(m.ts)===isoDate(ts);});
    valid.push({pid:prod.id,pname:prod.name,qty:qty,pprice:price,pay:g(iPay)||'',user:g(iW),note:g(iN),loc:g(iL)||prod.loc,ts:ts,dup:dup,line:line});
  });
  return {valid:valid,errors:errors};
}
function applySalePlan(rows){
  if(!rows.length){toast('No hay ventas para importar','err');return;}
  var warn=0;
  rows.slice().sort(function(a,b){return a.ts-b.ts;}).forEach(function(it){
    var p=findProd(it.pid);
    if(p){p.stock-=it.qty;if(p.stock<0){p.stock=0;warn++;}}
    db.movements.push({id:uid(),pid:it.pid,pname:it.pname,type:'out',qty:it.qty,pprice:it.pprice,note:it.note||'',user:it.user||'',pay:it.pay||'',payDoc:null,ts:it.ts,loc:it.loc||'Almacén general'});
  });
  db.movements.sort(function(a,b){return b.ts-a.ts;});
  state.importPlan=null;state.dupChoice=null;
  save();renderAll();closeSheet();
  toast('Importadas '+rows.length+' ventas'+(warn?' · '+warn+' con stock ajustado':''));
}
function openImportSheet(mode){
  state.importMode=(mode==='sale')?'sale':'buy';
  var isBuy=state.importMode==='buy';
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-2 pr-10"><img src="'+LOGO_IMG+'" class="h-16 w-[104px] flex-none object-contain"/><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Importar '+(isBuy?'compras de inventario':'ventas')+'</h2><p class="text-[11px] font-bold text-slate-400">Excel (.xlsx) o CSV · misma tabla que se exporta</p></div></div>'
  +(isBuy
    ?'<div class="mt-4 rounded-2xl bg-emerald-50 border border-emerald-100 p-4"><p class="text-[10px] font-extrabold uppercase tracking-widest text-emerald-600">Reglas de importación</p><div class="mt-2 space-y-1.5 text-[12px] font-semibold text-slate-600 leading-relaxed"><p>· Se comprueban: <b>SKU, Código, Producto, Categoría, Unidad, Forma de pago, Stock, Costo, Venta</b>.</p><p>· Si todo coincide → se <b>suma el Stock</b> al producto existente (compra).</p><p>· Si no coincide o no existe → se <b>crea un producto nuevo</b> con SKU (llave maestra) generado automáticamente.</p><p>· Tipo: Compra MN · Compra USD · Donación · Préstamo (se guarda en la Nota).</p></div></div>'
    :'<div class="mt-4 rounded-2xl bg-rose-50 border border-rose-100 p-4"><p class="text-[10px] font-extrabold uppercase tracking-widest text-rose-600">Reglas de importación</p><div class="mt-2 space-y-1.5 text-[12px] font-semibold text-slate-600 leading-relaxed"><p>· Solo filas con Tipo = <b>Venta</b>.</p><p>· El producto se localiza por <b>SKU, Código o Producto</b>.</p><p>· Descuenta stock y registra la venta con fecha, trabajador y pago.</p></div></div>')
  +'<button data-act="pickCsv" class="mt-4 w-full flex items-center justify-center gap-2 rounded-2xl bg-indigo-600 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">'+ic('upload','h-5 w-5')+'Seleccionar archivo Excel / CSV</button>'
  +'<button data-act="csvTemplate" class="mt-2.5 w-full flex items-center justify-center gap-2 rounded-2xl bg-slate-900 py-3.5 text-white text-[13px] font-extrabold active:scale-[.98] transition">'+ic('sheet','h-4 w-4')+'Descargar plantilla '+(isBuy?'de compras':'de ventas')+' (Excel)</button></div>');
}
function downloadTemplate(){
  var isBuy=state.importMode!=='sale';
  var a=db.products[0]||{name:'Producto ejemplo',sku:'WT-000001',barcode:'8400000000011',price:10,sale:15,cat:'Granos',unit:'ud'};
  var w1=db.employees[0]?db.employees[0].name:'María López';
  var fmt=(typeof XLSX!=='undefined')?'xlsx':'csv';
  if(isBuy){
    exportTable(INV_HEAD,[
      [dateEs(Date.now()),'09:30',a.sku,a.barcode||'','Compra MN',a.name,a.cat,a.unit,'Transferencia',10,5,(a.price||0).toFixed(2),salePriceOf(a).toFixed(2),'','','',w1,'','Compra proveedor','Almacén 1','OK'],
      [dateEs(Date.now()),'11:00','','','','Ejemplo Donación','Otros','ud','Efectivo',3,5,'0.00','0.00','','',w1,'','Donación','Almacén general','OK']
    ],'plantilla_compras_inventario','Plantilla Compras de Inventario',fmt);
  }else{
    exportTable(SALE_HEAD,[
      [dateEs(Date.now()),'12:15',a.sku,a.barcode||'','Venta',a.name,a.cat,a.unit,'Efectivo',2,salePriceOf(a).toFixed(2),(2*salePriceOf(a)).toFixed(2),'',w1,'Pedido #1050','Almacén 1']
    ],'plantilla_ventas','Plantilla Ventas',fmt);
  }
}
function openBuyPreview(plan){
  state.importPlan={mode:'buy',plan:plan};
  var totQty=0;plan.adds.forEach(function(a){totQty+=a.qty;});
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-emerald-50 text-emerald-600 grid place-items-center">'+ic('check','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Vista previa · Compras</h2><p class="text-[11px] font-bold text-slate-400">'+plan.adds.length+' a existentes · '+plan.news.length+' nuevos · '+plan.errors.length+' descartadas</p></div></div>'
  +'<div class="mt-4 grid grid-cols-2 gap-2"><div class="rounded-xl bg-emerald-50 border border-emerald-100 px-3 py-2.5"><p class="text-[9.5px] font-extrabold text-emerald-600">SUMAR STOCK</p><p class="text-[15px] font-extrabold text-emerald-600 mt-0.5">+'+totQty+' uds</p><p class="text-[9px] font-bold text-emerald-500">'+plan.adds.length+' registros</p></div><div class="rounded-xl bg-indigo-50 border border-indigo-100 px-3 py-2.5"><p class="text-[9.5px] font-extrabold text-indigo-600">PRODUCTOS NUEVOS</p><p class="text-[15px] font-extrabold text-indigo-600 mt-0.5">'+plan.news.length+'</p><p class="text-[9px] font-bold text-indigo-500">SKU automático</p></div></div>'
  +(plan.news.length?'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm px-4 divide-y divide-slate-100">'+plan.news.slice(0,5).map(function(x){return '<div class="py-2.5"><p class="text-[12.5px] font-extrabold text-slate-800 truncate">'+escHtml(x.name)+' <span class="text-[9px] font-bold text-indigo-500">NUEVO · '+escHtml(x.reason)+'</span></p><p class="text-[10px] font-bold text-slate-400">'+escHtml(x.cat)+' · stock '+x.stock+' · costo '+money(x.price)+' · venta '+money(x.sale)+'</p></div>';}).join('')+'</div>':'')
  +(plan.adds.length?'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm px-4 divide-y divide-slate-100">'+plan.adds.slice(0,5).map(function(x){return '<div class="flex items-center justify-between py-2.5"><p class="text-[12.5px] font-extrabold text-slate-800 truncate flex-1">'+escHtml(x.pname)+'</p><span class="text-[12px] font-extrabold text-emerald-600 flex-none">+'+x.qty+'</span></div>';}).join('')+'</div>':'')
  +(plan.errors.length?'<div class="mt-3 rounded-2xl bg-amber-50 border border-amber-100 p-3.5"><p class="text-[11px] font-extrabold text-amber-600">⚠ '+plan.errors.length+' filas no se importarán</p><div class="mt-1.5 space-y-1">'+plan.errors.slice(0,4).map(function(er){return '<p class="text-[10.5px] font-bold text-amber-500">'+(er.line?'Línea '+er.line+': ':'')+escHtml(er.msg)+'</p>';}).join('')+'</div></div>':'')
  +'<button data-act="confirmImport" class="mt-4 w-full flex items-center justify-center gap-2 rounded-2xl py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition '+((plan.adds.length+plan.news.length)?'bg-emerald-500':'bg-slate-300 pointer-events-none')+'">'+ic('check','h-5 w-5')+'Importar compras</button>'
  +'<div class="mt-2.5 grid grid-cols-2 gap-2"><button data-act="pickCsv" class="rounded-2xl bg-indigo-600 py-3.5 text-[12.5px] font-extrabold text-white active:scale-95 transition">Otro archivo</button><button data-act="closeSheet" class="rounded-2xl bg-slate-100 py-3.5 text-[12.5px] font-extrabold text-slate-600 active:scale-95 transition">Cancelar</button></div></div>');
}
function openSalePreview(res){
  var totQ=0;res.valid.forEach(function(m){totQ+=m.qty;});
  var dups=res.valid.filter(function(m){return m.dup;});
  state.importPlan={mode:'sale',res:res};
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl '+(res.valid.length?'bg-rose-50 text-rose-600':'bg-amber-50 text-amber-600')+' grid place-items-center">'+ic(res.valid.length?'check':'alert','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Vista previa · Ventas</h2><p class="text-[11px] font-bold text-slate-400">'+res.valid.length+' listos'+(dups.length?' · '+dups.length+' repetidos':'')+' · '+res.errors.length+' descartadas</p></div></div>'
  +(res.valid.length?'<div class="mt-4 rounded-xl bg-rose-50 border border-rose-100 px-3 py-2.5"><div class="flex items-center justify-between"><span class="text-[9.5px] font-extrabold text-rose-600">VENTAS</span><span class="text-[13px] font-extrabold text-rose-600">−'+totQ+' uds · '+res.valid.length+' reg.</span></div></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm px-4 divide-y divide-slate-100">'+res.valid.slice(0,6).map(function(m){var d=new Date(m.ts);return '<div class="flex items-center gap-3 py-2.5"><div class="flex-none h-9 w-9 rounded-xl grid place-items-center bg-rose-50 text-rose-600">'+ic('arrUp','h-4 w-4')+'</div><div class="flex-1 min-w-0"><p class="text-[12.5px] font-extrabold text-slate-800 truncate">'+escHtml(m.pname)+(m.dup?' <span class="text-amber-500">· repetido</span>':'')+'</p><p class="text-[10px] font-bold text-slate-400 truncate">'+d.toLocaleDateString('es-ES')+(m.user?' · '+escHtml(m.user):'')+'</p></div><p class="flex-none text-[12px] font-extrabold text-rose-600">−'+m.qty+'</p></div>';}).join('')+'</div>':'')
  +(res.errors.length?'<div class="mt-3 rounded-2xl bg-amber-50 border border-amber-100 p-3.5"><p class="text-[11px] font-extrabold text-amber-600">⚠ '+res.errors.length+' filas no se importarán</p><div class="mt-1.5 space-y-1">'+res.errors.slice(0,4).map(function(er){return '<p class="text-[10.5px] font-bold text-amber-500">'+(er.line?'Línea '+er.line+': ':'')+escHtml(er.msg)+'</p>';}).join('')+'</div></div>':'')
  +'<button data-act="confirmImport" class="mt-4 w-full flex items-center justify-center gap-2 rounded-2xl py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition '+(res.valid.length?'bg-rose-500':'bg-slate-300 pointer-events-none')+'">'+ic('check','h-5 w-5')+'Importar '+res.valid.length+' ventas</button>'
  +'<div class="mt-2.5 grid grid-cols-2 gap-2"><button data-act="pickCsv" class="rounded-2xl bg-indigo-600 py-3.5 text-[12.5px] font-extrabold text-white active:scale-95 transition">Otro archivo</button><button data-act="closeSheet" class="rounded-2xl bg-slate-100 py-3.5 text-[12.5px] font-extrabold text-slate-600 active:scale-95 transition">Cancelar</button></div></div>');
}
function applyImport(){
  var ip=state.importPlan;
  if(!ip)return;
  if(ip.mode==='buy'){
    if(!ip.plan.adds.length&&!ip.plan.news.length){toast('No hay compras para importar','err');return;}
    applyBuyPlan(ip.plan);
  }else{
    var res=ip.res;
    if(!res||!res.valid.length){toast('No hay ventas para importar','err');return;}
    var d=res.valid.filter(function(m){return m.dup;});
    if(d.length){openDupChoice(res.valid.filter(function(m){return !m.dup;}),d);}
    else{applySalePlan(res.valid);}
  }
}
function openDupChoice(fresh,dups){
  state.dupChoice={fresh:fresh,dups:dups};
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mx-auto mt-3 h-14 w-14 rounded-2xl bg-amber-50 text-amber-500 grid place-items-center">'+ic('alert','h-7 w-7')+'</div><h2 class="mt-3 text-base font-extrabold text-slate-900 text-center">Ventas repetidas</h2><p class="mt-2 text-[12px] font-semibold text-slate-500 text-center">'+dups.length+' ventas coinciden con la misma fecha de una ya guardada.</p><button data-act="dupAddAll" class="mt-4 w-full rounded-2xl bg-indigo-600 py-4 text-white text-[13.5px] font-extrabold active:scale-[.98] transition">Sí, agregar también las repetidas ('+dups.length+')</button><button data-act="dupSkip" class="mt-2.5 w-full rounded-2xl bg-rose-500 py-4 text-white text-[13.5px] font-extrabold active:scale-[.98] transition">No, importar solo las nuevas ('+fresh.length+')</button><button data-act="dupBack" class="mt-2.5 w-full rounded-2xl bg-slate-100 py-3.5 text-[13px] font-extrabold text-slate-600 active:scale-95 transition">Volver</button></div>');
}
/* ═══════ SHEETS: barra superior fija con X grande siempre visible y clickeable ═══════ */
function openSheet(html){if(!$('#sheet').classList.contains('open'))pushOverlay();$('#sheetContent').innerHTML=html;injectIcons($('#sheetContent'));$('#backdrop').classList.add('show');$('#sheet').classList.add('open');$('#sheet').scrollTop=0;}
function closeSheet(){var w=$('#sheet').classList.contains('open');$('#backdrop').classList.remove('show');$('#sheet').classList.remove('open');if(w){try{renderAll();}catch(e){}consumeOverlay();}}
function sheetX(){
  return '<div class="sticky top-0 z-40 bg-white px-4 pt-3 pb-2 flex justify-end" style="border-radius:2rem 2rem 0 0;box-shadow:0 4px 10px rgba(15,23,42,.06)">'
    +'<button data-act="closeSheet" type="button" aria-label="Cerrar" class="h-11 w-11 rounded-xl bg-slate-100 text-slate-600 grid place-items-center active:scale-90 transition">'+ic('x','h-5 w-5')+'</button></div>';
}
function openCatsSheet(focusAdd){
  var cats=db.categories;var at=cats.length>=CAT_LIMIT;
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-2 pr-10"><img src="'+LOGO_IMG+'" class="h-16 w-[104px] flex-none object-contain"/><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Categorías</h2><p class="text-[11px] font-bold text-slate-400">'+cats.length+' de '+CAT_LIMIT+' en uso</p></div></div><div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm px-3 divide-y divide-slate-100">'+cats.map(function(c,i){var n=db.products.filter(function(p){return p.cat===c;}).length;return '<div class="flex items-center gap-2 py-2.5"><span class="flex-none w-6 text-center text-[9px] font-extrabold text-slate-300">'+(i+1)+'</span><input id="catInp_'+i+'" data-catname="'+escAttr(c)+'" value="'+escAttr(c)+'" maxlength="24" class="flex-1 min-w-0 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-[12.5px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-2 focus:ring-indigo-100 transition"/><button data-act="saveCatRow" data-i="'+i+'" class="flex-none h-9 w-9 rounded-lg bg-emerald-50 text-emerald-600 grid place-items-center active:scale-90 transition">'+ic('check','h-4 w-4')+'</button><span class="flex-none px-1.5 py-0.5 rounded-md bg-slate-100 text-slate-500 text-[9px] font-extrabold">'+n+'</span><button data-act="delCat" data-cat="'+escAttr(c)+'" class="flex-none h-9 w-9 rounded-lg '+(n?'bg-slate-50 text-slate-300':'bg-rose-50 text-rose-500')+' grid place-items-center active:scale-90 transition">'+ic('trash','h-4 w-4')+'</button></div>';}).join('')+'</div>'+(at?'':'<div class="mt-3 flex gap-2"><input id="newCat" placeholder="Nueva categoría…" maxlength="24" class="flex-1 min-w-0 rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/><button data-act="addCat" class="flex-none flex items-center gap-1.5 rounded-xl bg-indigo-600 px-4 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Añadir</button></div>')+'<button data-act="closeSheet" class="mt-4 w-full rounded-2xl bg-slate-100 py-3.5 text-[13px] font-extrabold text-slate-600 active:scale-95 transition">Listo</button></div>');
  var nc=$('#newCat');if(nc)nc.addEventListener('keydown',function(e){if(e.key==='Enter'){e.preventDefault();tryAddCategory();}});
  if(focusAdd&&nc)nc.focus();
}
function tryAddCategory(){var i=$('#newCat');var v=i?i.value.trim():'';if(!v){toast('Escribe un nombre','err');return;}if(db.categories.length>=CAT_LIMIT){toast('Máximo de categorías alcanzado','err');return;}if(db.categories.some(function(c){return c.toLowerCase()===v.toLowerCase();})){toast('Esa categoría ya existe','err');return;}db.categories.push(v);save();renderAll();openCatsSheet(false);toast('Categoría añadida');}
function renameCategory(old,nw){if(!nw||nw===old)return;if(db.categories.some(function(c){return c.toLowerCase()===nw.toLowerCase()&&c!==old;})){toast('Ya existe una categoría con ese nombre','err');openCatsSheet(false);return;}var i=db.categories.indexOf(old);if(i===-1)return;db.categories[i]=nw;var u=0;db.products.forEach(function(p){if(p.cat===old){p.cat=nw;u++;}});if(state.invCat===old)state.invCat=nw;if(state.repCat===old)state.repCat=nw;save();renderAll();openCatsSheet(false);toast('Categoría renombrada'+(u?' · '+u+' productos':''));}
function openEmpForm(id){
  var e=id?db.employees.find(function(x){return x.id===id;}):null;
  state.empDoc=(e&&e.payDoc)?e.payDoc:null;
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-sky-600 to-indigo-600 text-white grid place-items-center">'+ic('users','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">'+(e?'Editar empleado':'Nuevo empleado')+'</h2><p class="text-[11px] font-bold text-slate-400">Datos del trabajador</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Nombre completo *</label><input id="eName" value="'+(e?escAttr(e.name):'')+'" placeholder="Ej. Ana Torres" class="w-full rounded-xl border border-slate-200 bg-white px-4 py-3 text-[13.5px] font-semibold text-slate-800 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Carnet de identidad *</label><input id="eCarnet" value="'+(e?escAttr(e.carnet||''):'')+'" placeholder="78_07_14_18347" inputmode="numeric" maxlength="14" class="w-full rounded-xl border border-slate-200 bg-white px-4 py-3 text-[13px] font-extrabold tracking-wider text-slate-800 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<div class="mt-3 grid grid-cols-2 gap-2"><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Puesto</label><input id="eRole" value="'+(e?escAttr(e.role||''):'')+'" placeholder="Ej. Cajera" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Teléfono</label><input id="ePhone" value="'+(e?escAttr(e.phone||''):'')+'" placeholder="555-000-0000" inputmode="tel" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div></div>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Dirección</label><input id="eAddress" value="'+(e?escAttr(e.address||''):'')+'" placeholder="Calle, número, municipio…" class="w-full rounded-xl border border-slate-200 bg-white px-4 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<div class="mt-3 grid grid-cols-2 gap-2"><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-500 mb-1.5">Salario diario ($)</label><input id="eSalary" type="number" min="0" step="0.01" value="'+(e?(e.salary||0):'')+'" placeholder="0.00" class="w-full rounded-xl border border-emerald-200 bg-emerald-50/40 px-3 py-3 text-[13px] font-bold focus:border-emerald-400 focus:ring-4 focus:ring-emerald-100 transition"/></div><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago</label><select id="empPay" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions(e?(e.pay||'Efectivo'):'Efectivo')+'</select></div></div>'
  +docBoxHtml('emp','emp')
  +'<button data-act="saveEmp" data-id="'+(e?e.id:'')+'" class="mt-5 w-full rounded-2xl bg-indigo-600 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">'+(e?'Guardar cambios':'Añadir empleado')+'</button></div>');
  var c=$('#eCarnet');if(c)c.addEventListener('input',function(ev){ev.target.value=fmtCarnet(ev.target.value);});
  var ps=$('#empPay');if(ps)ps.addEventListener('change',function(){updateDocUI('emp',state.empDoc,'#empPay');});
  updateDocUI('emp',state.empDoc,'#empPay');
}
function movRow(m){
  var conf={in:['arrDown','bg-emerald-50 text-emerald-600','+','text-emerald-600'],out:['arrUp','bg-rose-50 text-rose-600','−','text-rose-600'],new:['spark','bg-indigo-50 text-indigo-600','+','text-indigo-600'],del:['trash','bg-slate-100 text-slate-500','','text-slate-500'],merma:['trash','bg-orange-50 text-orange-600','−','text-orange-600']}[m.type]||['box','bg-slate-100 text-slate-500','','text-slate-500'];
  var def={in:'Compra',out:'Venta',new:'Alta de producto',del:'Producto eliminado',merma:'Merma'}[m.type]||'Movimiento';
  var pr=movPrice(m),imp=m.qty*pr,un=movUnit(m),prof=movProfit(m),ed=(m.type==='in'||m.type==='out');
  var wT=m.user?'<b class="text-indigo-500">'+escHtml(m.user)+'</b> · ':'';
  var pT=m.pay?escHtml(m.pay)+' · ':'';
  var lT=m.loc?'<span class="text-indigo-500">📍 '+escHtml(m.loc)+'</span> · ':'';
  var right=(m.type==='del'||m.type==='merma')?'':'<div class="text-right flex-none"><p class="text-[12.5px] font-extrabold leading-none '+conf[3]+'">'+conf[2]+m.qty+' '+un+'</p><p class="mt-1 text-[8.5px] font-bold text-slate-400 leading-none">'+money(pr)+' c/u · <b class="text-slate-600">'+money(imp)+'</b></p>'+(m.type==='out'&&prof!=null?'<p class="mt-0.5 text-[8.5px] font-extrabold '+(prof>=0?'text-emerald-600':'text-rose-500')+' leading-none">Ganancia '+money(prof)+'</p>':'')+'</div>';
  return '<div data-act="'+(ed?'editMov':'')+'" data-id="'+m.id+'" class="flex items-center gap-3 py-3 '+(ed?'cursor-pointer active:bg-slate-50 rounded-xl':'')+'"><div class="flex-none h-10 w-10 rounded-xl grid place-items-center '+conf[1]+'">'+ic(conf[0],'h-5 w-5')+'</div><div class="flex-1 min-w-0"><p class="text-[13px] font-extrabold text-slate-800 truncate">'+escHtml(m.pname)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+lT+wT+pT+(m.note?escHtml(m.note):def)+' · '+timeAgo(m.ts)+'</p></div>'+right+(ed?'<span class="flex-none text-slate-300 h-4 w-4">'+ic('pencil','h-4 w-4')+'</span>':'')+'</div>';
}
function renderHome(){
  var units=0,value=0;
  db.products.forEach(function(p){units+=p.stock;value+=p.stock*(p.price||0);});
  var low=lowList();
  var fecha=new Date().toLocaleDateString('es-ES',{weekday:'long',day:'numeric',month:'long'});
  $('#scr-home').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-3 flex items-center justify-between"><p class="text-[11px] font-bold capitalize text-slate-400">'+fecha+'</p><div class="flex items-center gap-2"><button data-act="goAlerts" class="relative h-12 w-12 rounded-2xl bg-white border border-slate-200/80 shadow-sm grid place-items-center text-slate-500 active:scale-95 transition">'+ic('bell','h-5 w-5')+(low.length?'<span class="absolute -top-1.5 -right-1.5 h-4 min-w-4 px-0.5 rounded-full bg-rose-500 text-white text-[8px] font-extrabold grid place-items-center">'+low.length+'</span>':'')+'</button></div></div></header>'
  +'<section class="px-4 mt-4 grid grid-cols-2 gap-3">'
  +'<button data-act="exportBackup" class="flex items-center gap-3 rounded-2xl bg-slate-900 p-3.5 text-left shadow-lg active:scale-[.98] transition"><span class="h-10 w-10 flex-none rounded-xl bg-white/15 text-white grid place-items-center">'+ic('down','h-5 w-5')+'</span><span class="min-w-0"><span class="block text-[12.5px] font-extrabold text-white">Salvar Datos</span><span class="block text-[9.5px] font-bold text-white/70">Respaldo .json</span></span></button>'
  +'<button data-act="importBackup" class="flex items-center gap-3 rounded-2xl bg-indigo-600 p-3.5 text-left shadow-lg active:scale-[.98] transition"><span class="h-10 w-10 flex-none rounded-xl bg-white/15 text-white grid place-items-center">'+ic('upload','h-5 w-5')+'</span><span class="min-w-0"><span class="block text-[12.5px] font-extrabold text-white">Cargar Datos</span><span class="block text-[9.5px] font-bold text-white/70">Restaurar respaldo</span></span></button>'
  +'</section>'
  +'<section class="px-4 mt-3 grid grid-cols-2 gap-3">'
  +'<button data-tab="inv" class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-4 text-left active:scale-[.97] transition"><div class="flex items-start justify-between"><div class="h-9 w-9 rounded-xl bg-indigo-50 text-indigo-600 grid place-items-center">'+ic('box','h-5 w-5')+'</div><span class="text-slate-300 h-4 w-4">'+ic('chevR','h-4 w-4')+'</span></div><p class="mt-2.5 text-xl font-extrabold text-slate-900">'+db.products.length+'</p><p class="text-[11px] font-bold text-slate-400 truncate">Productos · '+units+' uds</p></button>'
  +'<button data-tab="inv" class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-4 text-left active:scale-[.97] transition"><div class="flex items-start justify-between"><div class="h-9 w-9 rounded-xl bg-violet-50 text-violet-600 grid place-items-center">'+ic('coins','h-5 w-5')+'</div><span class="text-slate-300 h-4 w-4">'+ic('chevR','h-4 w-4')+'</span></div><p class="mt-2.5 text-lg font-extrabold text-slate-900 leading-tight">'+money(value)+'</p><p class="text-[11px] font-bold text-slate-400">Valor de inventario (costo)</p></button>'
  +'<button data-tab="alerts" class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-4 text-left active:scale-[.97] transition"><div class="flex items-start justify-between"><div class="h-9 w-9 rounded-xl bg-amber-50 text-amber-600 grid place-items-center">'+ic('alert','h-5 w-5')+'</div><span class="text-slate-300 h-4 w-4">'+ic('chevR','h-4 w-4')+'</span></div><p class="mt-2.5 text-xl font-extrabold '+(low.length?'text-amber-600':'text-slate-900')+'">'+low.length+'</p><p class="text-[11px] font-bold text-slate-400">Stock bajo</p></button>'
  +'<button data-tab="emp" class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-4 text-left active:scale-[.97] transition"><div class="flex items-start justify-between"><div class="h-9 w-9 rounded-xl bg-sky-50 text-sky-600 grid place-items-center">'+ic('users','h-5 w-5')+'</div><span class="text-slate-300 h-4 w-4">'+ic('chevR','h-4 w-4')+'</span></div><p class="mt-2.5 text-xl font-extrabold text-slate-900">'+db.employees.length+'</p><p class="text-[11px] font-bold text-slate-400">Empleados</p></button>'
  +'</section>'
  +'<section class="px-4 mt-3 grid grid-cols-3 gap-3">'
  +'<button data-tab="inv" class="flex flex-col items-center gap-1.5 rounded-2xl bg-emerald-500 py-3.5 text-white shadow-lg active:scale-95 transition">'+ic('arrDown','h-5 w-5')+'<span class="text-[11px] font-extrabold">Compras</span></button>'
  +'<button data-act="qaOut" class="flex flex-col items-center gap-1.5 rounded-2xl bg-rose-500 py-3.5 text-white shadow-lg active:scale-95 transition">'+ic('arrUp','h-5 w-5')+'<span class="text-[11px] font-extrabold">Ventas</span></button>'
  +'<button data-act="qaNew" class="flex flex-col items-center gap-1.5 rounded-2xl bg-indigo-600 py-3.5 text-white shadow-lg active:scale-95 transition">'+ic('plus','h-5 w-5')+'<span class="text-[11px] font-extrabold">Nuevo</span></button>'
  +'</section>'
  +'<section class="px-4 mt-3 grid grid-cols-3 gap-3">'
  +'<button data-tab="caja" class="flex flex-col items-center gap-1.5 rounded-2xl bg-teal-500 py-3.5 text-white shadow-lg active:scale-95 transition">'+ic('wallet','h-5 w-5')+'<span class="text-[11px] font-extrabold">Efectivo</span></button>'
  +'<button data-tab="mer" class="flex flex-col items-center gap-1.5 rounded-2xl bg-orange-500 py-3.5 text-white shadow-lg active:scale-95 transition">'+ic('trash','h-5 w-5')+'<span class="text-[11px] font-extrabold">Mermas</span></button>'
  +'<button data-tab="exp" class="flex flex-col items-center gap-1.5 rounded-2xl bg-amber-600 py-3.5 text-white shadow-lg active:scale-95 transition">'+ic('zap','h-5 w-5')+'<span class="text-[11px] font-extrabold">Gastos</span></button>'
  +'</section>'
  +'<section class="px-4 mt-3 grid grid-cols-2 gap-3">'
  +'<button data-tab="rep" class="flex items-center gap-3 rounded-2xl bg-white border border-slate-200/70 p-3.5 text-left shadow-sm active:scale-[.98] transition"><span class="h-9 w-9 flex-none rounded-xl bg-indigo-50 text-indigo-600 grid place-items-center">'+ic('chart','h-5 w-5')+'</span><span class="min-w-0"><span class="block text-[12px] font-extrabold text-slate-800">Informes</span><span class="block text-[9.5px] font-bold text-slate-400">Reportes y análisis</span></span></button>'
  +'<div class="rounded-2xl bg-white border border-slate-200/70 p-3 shadow-sm"><p class="text-[9px] font-extrabold uppercase tracking-widest text-slate-400">Exportar productos</p><div class="mt-2 grid grid-cols-2 gap-2"><button data-act="expProdXls" class="rounded-xl bg-slate-900 py-2.5 text-white text-[11px] font-extrabold active:scale-95 transition">Excel</button><button data-act="expProdPdf" class="rounded-xl bg-slate-900 py-2.5 text-white text-[11px] font-extrabold active:scale-95 transition">PDF</button></div></div>'
  +'</section>'
  +(low.length?'<section class="mt-6 pb-4"><div class="px-4 flex items-center justify-between"><h2 class="text-sm font-extrabold text-slate-900">⚠️ Requieren reposición</h2><button data-act="goAlerts" class="text-[11px] font-extrabold text-indigo-600">Ver todo</button></div><div class="mt-3 flex gap-3 overflow-x-auto no-scrollbar px-4 pb-1">'+low.slice(0,6).map(function(p){var st=statusOf(p);return '<button data-act="openDetail" data-id="'+p.id+'" class="flex-none w-40 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3 text-left active:scale-95 transition"><img src="'+escAttr(p.img||PLACEHOLDER_IMG)+'" class="h-16 w-full rounded-xl object-cover bg-slate-100"/><p class="mt-2 text-[12px] font-extrabold text-slate-800 truncate">'+escHtml(p.name)+'</p><div class="mt-1 flex items-center justify-between"><span class="text-[11px] font-bold text-slate-400">'+p.stock+'/'+p.min+' mín</span><span class="px-1.5 py-0.5 rounded-md text-[9px] font-extrabold '+st.badge+'">'+st.label.toUpperCase()+'</span></div></button>';}).join('')+'</div></section>':'');
  injectIcons($('#scr-home'));
}
function renderCash(){
  var list=getCashFiltered();
  var total=0;list.forEach(function(x){total+=(x.amount||0);});
  var empty='<div class="mt-12 text-center"><div class="mx-auto h-16 w-16 rounded-3xl bg-teal-50 text-teal-500 grid place-items-center">'+ic('wallet','h-7 w-7')+'</div><p class="mt-3 text-sm font-extrabold text-slate-600">Sin entradas de efectivo</p><p class="text-[12px] font-semibold text-slate-400">Pulsa "Nueva" para registrar un ingreso</p></div>';
  var rows=list.map(function(x){
    var d=new Date(x.ts);
    return '<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5 cursor-pointer active:bg-slate-50 transition" data-act="editCash" data-id="'+x.id+'"><div class="flex items-center gap-3">'
    +'<div class="flex-none text-center min-w-[52px]"><p class="text-[13px] font-extrabold text-slate-800 leading-none">'+d.getDate()+'</p><p class="text-[10px] font-bold text-slate-500 capitalize leading-tight">'+d.toLocaleDateString('es-ES',{month:'short'})+'</p><p class="text-[9px] font-bold text-slate-400 leading-tight">'+d.getFullYear()+'</p></div>'
    +'<div class="flex-1 min-w-0"><span class="inline-block px-2 py-0.5 rounded-md bg-teal-50 text-teal-500 border border-emerald-100 text-[9.5px] font-extrabold">'+escHtml(x.pay)+'</span><p class="mt-1 text-[10.5px] font-semibold text-slate-500 truncate">'+escHtml(x.description||'Entrada de efectivo')+'</p><p class="text-[9px] font-bold text-slate-400">Toca para editar</p></div>'
    +'<div class="text-right flex-none"><p class="text-[15px] font-extrabold text-emerald-600 leading-none">+'+money(x.amount||0)+'</p><button data-act="delCash" data-id="'+x.id+'" class="mt-1 text-[10px] font-extrabold text-rose-500" onclick="event.stopPropagation()">Eliminar</button></div></div></div>';
  }).join('');
  $('#scr-caja').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-4 flex items-end justify-between gap-2"><div><h2 class="text-xl font-extrabold text-slate-900">Entrada de Efectivo</h2><p class="text-[11px] font-bold text-slate-400">Toca un registro para editar</p></div><button data-act="addCash" class="flex items-center gap-1.5 rounded-xl bg-teal-500 px-4 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Nueva</button></div>'
  +'<div class="mt-2 grid grid-cols-2 gap-2"><button data-act="expCashXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel</button><button data-act="expCashPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('doc','h-4 w-4')+'PDF</button></div>'
  +'<div class="mt-3 rounded-2xl bg-gradient-to-br from-emerald-600 to-teal-500 p-4 text-white shadow-lg"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/60 leading-snug">Total Entrada de Efectivo</p><p class="mt-1.5 text-2xl font-extrabold leading-tight">'+money(total)+'</p><p class="mt-0.5 text-[11px] font-bold text-white/70">'+list.length+' registros</p></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5"><div class="grid grid-cols-2 gap-2"><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Desde</label><input type="date" id="cashFrom" value="'+state.cashFrom+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Hasta</label><input type="date" id="cashTo" value="'+state.cashTo+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div></div>'
  +'<div class="mt-2"><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Forma de pago</label><select id="cashPay" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptionsAll(state.cashPay)+'</select></div>'
  +'<button data-act="clearCashDates" class="mt-2.5 w-full rounded-xl bg-slate-100 py-3 text-[12px] font-extrabold text-slate-500 active:scale-95 transition '+((state.cashFrom||state.cashTo||state.cashPay!=='Todos')?'':'opacity-50')+'">Quitar filtros</button></div></header>'
  +'<div class="px-4 mt-4 space-y-3">'+(list.length?rows:empty)+'</div>';
  $('#cashFrom').addEventListener('change',function(e){state.cashFrom=e.target.value;renderCash();});
  $('#cashTo').addEventListener('change',function(e){state.cashTo=e.target.value;renderCash();});
  $('#cashPay').addEventListener('change',function(e){state.cashPay=e.target.value;renderCash();});
  injectIcons($('#scr-caja'));
}
function openAddCash(){
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-emerald-600 to-teal-500 text-white grid place-items-center">'+ic('wallet','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Entrada de efectivo</h2><p class="text-[11px] font-bold text-slate-400">Registrar ingreso de dinero</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="cashDate" type="date" value="'+isoDate(Date.now())+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Importe ($) *</label><input id="cashAmount" type="number" min="0" step="0.01" placeholder="0.00" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago *</label><select id="cashPaySel" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions('Efectivo')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Descripción (opcional)</label><textarea id="cashDesc" rows="3" placeholder="Concepto de la entrada de efectivo…" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"></textarea>'
  +'<button data-act="saveCash" class="mt-4 w-full rounded-2xl bg-teal-500 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">Registrar entrada</button></div>');
}
function openEditCash(id){
  var x=(db.cashIns||[]).find(function(v){return v.id===id;});
  if(!x)return;
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-emerald-600 to-teal-500 text-white grid place-items-center">'+ic('wallet','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Editar entrada de efectivo</h2><p class="text-[11px] font-bold text-slate-400">Modifica los datos del registro</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="ecDate" type="date" value="'+isoDate(x.ts)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Importe ($) *</label><input id="ecAmount" type="number" min="0" step="0.01" value="'+(x.amount||0)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago *</label><select id="ecPay" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions(x.pay||'Efectivo')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Descripción (opcional)</label><textarea id="ecDesc" rows="3" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+escHtml(x.description||'')+'</textarea>'
  +'<button data-act="saveEditCash" data-id="'+x.id+'" class="mt-4 w-full rounded-2xl bg-teal-500 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">Guardar cambios</button>'
  +'<button data-act="delCash" data-id="'+x.id+'" class="mt-2.5 w-full flex items-center justify-center gap-2 rounded-2xl bg-rose-50 py-3.5 text-rose-500 text-[13px] font-extrabold active:scale-95 transition">'+ic('trash','h-4 w-4')+'Eliminar registro</button></div>');
}
function filteredProducts(){
  var q=state.invQ.toLowerCase();
  return db.products.filter(function(p){
    if(state.invCat!=='Todos'&&p.cat!==state.invCat)return false;
    if(state.invPay!=='Todos'&&(p.pay||'Efectivo')!==state.invPay)return false;
    if(state.invLoc!=='Todos'&&(p.loc||'Almacén general')!==state.invLoc)return false;
    if(state.invFrom&&(p.created||0)<new Date(state.invFrom+'T00:00:00').getTime())return false;
    if(state.invTo&&(p.created||0)>new Date(state.invTo+'T23:59:59').getTime())return false;
    if(q&&!(p.name.toLowerCase().indexOf(q)>=0||p.sku.toLowerCase().indexOf(q)>=0||(p.barcode||'').indexOf(q)>=0))return false;
    return true;
  });
}
function invListHtml(){
  var l=filteredProducts();
  if(!l.length)return '<div class="mt-10 text-center"><div class="mx-auto h-16 w-16 rounded-3xl bg-slate-100 text-slate-400 grid place-items-center">'+ic('search','h-7 w-7')+'</div><p class="mt-3 text-sm font-extrabold text-slate-600">Sin resultados</p></div>';
  return l.slice().sort(function(a,b){return (b.created||0)-(a.created||0);}).map(function(p){
    var st=statusOf(p);
    var fl=state.flashPid===p.id?' flash-row':'';
    var dd=new Date(p.created||Date.now());
    return '<button data-act="openDetail" data-id="'+p.id+'" class="w-full flex items-center gap-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3 text-left active:scale-[.98] transition'+fl+'">'
    +'<div class="flex-none text-center min-w-[52px]"><p class="text-[13px] font-extrabold text-slate-800 leading-none">'+dd.getDate()+'</p><p class="text-[10px] font-bold text-slate-500 capitalize leading-tight">'+dd.toLocaleDateString('es-ES',{month:'short'})+'</p><p class="text-[9px] font-bold text-slate-400 leading-tight">'+dd.getFullYear()+'</p></div>'
    +'<img src="'+escAttr(p.img||PLACEHOLDER_IMG)+'" class="h-14 w-14 rounded-xl object-cover bg-slate-100"/>'
    +'<div class="flex-1 min-w-0"><p class="text-[13.5px] font-extrabold text-slate-800 truncate">'+escHtml(p.name)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+skuBadge(p.sku)+' · '+escHtml(p.loc||'Almacén general')+'</p><div class="mt-1.5 h-1.5 rounded-full bg-slate-100 overflow-hidden"><div class="h-full rounded-full '+st.bar+'" style="width:'+stockPct(p)+'%"></div></div></div>'
    +'<div class="text-right flex-none"><p class="text-lg font-extrabold leading-none '+st.txt+'">'+p.stock+' <span class="text-[9px] font-bold text-slate-400">'+p.unit+'</span></p><span class="inline-block mt-1 px-1.5 py-0.5 rounded-md text-[9px] font-extrabold '+st.badge+'">'+st.label.toUpperCase()+'</span></div></button>';
  }).join('');
}
function renderInv(){
  var cats=allCatsList();
  if(state.invCat!=='Todos'&&cats.indexOf(state.invCat)<0)state.invCat='Todos';
  var fp=filteredProducts();
  var invVal=0,invCost=0;
  fp.forEach(function(p){invVal+=p.stock*salePriceOf(p);invCost+=p.stock*(p.price||0);});
  var fActive=(state.invFrom||state.invTo||state.invCat!=='Todos'||state.invPay!=='Todos'||state.invLoc!=='Todos');
  var comprasCount=db.movements.filter(function(m){return m.type==='in'||m.type==='new';}).length;
  $('#scr-inv').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-4 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3"><p class="text-[9px] font-extrabold uppercase tracking-widest text-slate-400">Compras de inventario ('+comprasCount+' registros)</p><div class="mt-2 grid grid-cols-3 gap-2"><button data-act="openImportBuy" class="flex flex-col items-center gap-1 rounded-xl bg-indigo-600 py-3 text-white text-[11px] font-extrabold active:scale-95 transition">'+ic('upload','h-4 w-4')+'Importar</button><button data-act="expBuyXls" class="flex flex-col items-center gap-1 rounded-xl bg-slate-900 py-3 text-white text-[11px] font-extrabold active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel</button><button data-act="expBuyPdf" class="flex flex-col items-center gap-1 rounded-xl bg-slate-900 py-3 text-white text-[11px] font-extrabold active:scale-95 transition">'+ic('doc','h-4 w-4')+'PDF</button></div></div>'
  +'<div class="mt-4 flex items-end justify-between"><div><h2 class="text-xl font-extrabold text-slate-900">Inventario</h2><p class="text-[11px] font-bold text-slate-400">'+db.products.length+' productos · SKU = llave maestra</p></div><div class="flex gap-1.5"><button data-act="scanBarcode" data-mode="inventory" class="h-12 w-12 rounded-2xl bg-indigo-50 text-indigo-600 shadow-sm grid place-items-center active:scale-95 transition">'+ic('scan','h-5 w-5')+'</button><button data-act="qaNew" class="h-12 w-12 rounded-2xl bg-indigo-600 text-white shadow-lg grid place-items-center active:scale-90 transition">'+ic('plus','h-5 w-5')+'</button></div></div>'
  +'<div class="mt-3 rounded-2xl bg-gradient-to-br from-indigo-600 to-violet-600 p-4 text-white shadow-lg"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/60 leading-snug">Importe Total del Inventario</p><p class="mt-1.5 text-2xl font-extrabold leading-tight">'+money(invVal)+'</p><div class="mt-2.5 grid grid-cols-2 gap-2"><div class="rounded-xl bg-white/10 p-2.5"><p class="text-[9px] font-extrabold uppercase text-white/60">Costo</p><p class="mt-0.5 text-[13px] font-extrabold">'+money(invCost)+'</p></div><div class="rounded-xl bg-white/10 p-2.5"><p class="text-[9px] font-extrabold uppercase text-white/60">Ganancias</p><p class="mt-0.5 text-[13px] font-extrabold text-emerald-300">'+money(invVal-invCost)+'</p></div></div></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5">'
  +'<div class="grid grid-cols-2 gap-2"><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Desde (fecha alta)</label><input type="date" id="invFrom" value="'+state.invFrom+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Hasta (fecha alta)</label><input type="date" id="invTo" value="'+state.invTo+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div></div>'
  +'<button data-act="clearInvDates" class="mt-2.5 w-full rounded-xl bg-slate-100 py-3 text-[12px] font-extrabold text-slate-500 active:scale-95 transition '+(fActive?'':'opacity-50')+'">Quitar filtros</button></div>'
  +'<div class="mt-3 relative"><span class="pointer-events-none absolute left-3.5 h-5 w-5 text-slate-400" style="top:50%;transform:translateY(-50%)">'+ic('search','h-5 w-5')+'</span><input id="invSearch" value="'+escAttr(state.invQ)+'" placeholder="Nombre, SKU o código…" class="w-full rounded-2xl bg-white border border-slate-200/70 shadow-sm pl-11 pr-4 py-3.5 text-[14px] font-semibold text-slate-800 placeholder:text-slate-400 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div>'
  +'<div class="mt-3">'+catSelectBox('invCatSel',state.invCat,'openCats')+'</div>'
  +'<div class="mt-2">'+paySelectBox('invPaySel',state.invPay)+'</div>'
  +'<div class="mt-2">'+locationSelectBox('invLocSel',state.invLoc)+'</div>'
  +'<div class="mt-2 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3"><p class="text-[9px] font-extrabold uppercase tracking-widest text-slate-400">Exportar TODO el inventario (productos)</p><div class="mt-2 grid grid-cols-2 gap-2"><button data-act="expProdXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 py-3.5 text-white text-[12.5px] font-extrabold active:scale-95 transition">'+ic('sheet','h-5 w-5')+'Excel</button><button data-act="expProdPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 py-3.5 text-white text-[12.5px] font-extrabold active:scale-95 transition">'+ic('doc','h-5 w-5')+'PDF</button></div></div>'
  +'</header>'
  +'<div id="invList" class="px-4 mt-4 space-y-3">'+invListHtml()+'</div>';
  $('#invSearch').addEventListener('input',function(e){state.invQ=e.target.value;$('#invList').innerHTML=invListHtml();});
  $('#invFrom').addEventListener('change',function(e){state.invFrom=e.target.value;renderInv();});
  $('#invTo').addEventListener('change',function(e){state.invTo=e.target.value;renderInv();});
  $('#invCatSel').addEventListener('change',function(e){state.invCat=e.target.value;renderInv();});
  $('#invPaySel').addEventListener('change',function(e){state.invPay=e.target.value;renderInv();});
  $('#invLocSel').addEventListener('change',function(e){state.invLoc=e.target.value;renderInv();});
  injectIcons($('#scr-inv'));
  if(state.flashPid){var pid=state.flashPid;setTimeout(function(){if(state.flashPid===pid)state.flashPid=null;},1300);}
}
function renderMermas(){
  var mermas=getMermasFiltered();
  var total=0;mermas.forEach(function(m){total+=m.qty*(m.pprice||0);});
  var reasons=MERMA_REASONS_BASE.slice();
  (db.mermaReasons||[]).forEach(function(r){if(reasons.indexOf(r)<0)reasons.push(r);});
  $('#scr-mer').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-4 flex items-end justify-between gap-2"><div><h2 class="text-xl font-extrabold text-slate-900">Mermas</h2><p class="text-[11px] font-bold text-slate-400">Toca un registro para editarlo</p></div><button data-act="addMerma" class="flex items-center gap-1.5 rounded-xl bg-orange-500 px-4 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Nueva</button></div>'
  +'<div class="mt-2 grid grid-cols-2 gap-2"><button data-act="expMerXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel</button><button data-act="expMerPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('doc','h-4 w-4')+'PDF</button></div>'
  +'<div class="mt-3 rounded-2xl bg-gradient-to-br from-orange-500 to-red-500 p-4 text-white shadow-lg"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/60 leading-snug">Gasto Total por Mermas</p><p class="mt-1.5 text-2xl font-extrabold leading-tight">'+money(total)+'</p><p class="mt-0.5 text-[11px] font-bold text-white/70">'+mermas.length+' registros</p></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5"><div class="grid grid-cols-2 gap-2"><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Desde</label><input type="date" id="merFrom" value="'+state.merFrom+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Hasta</label><input type="date" id="merTo" value="'+state.merTo+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div></div>'
  +'<div class="mt-2"><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Motivo</label><select id="merReasonSel" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"><option value="Todos" '+(state.merReason==='Todos'?'selected':'')+'>Todos</option>'+reasons.map(function(r){return '<option value="'+escAttr(r)+'" '+(state.merReason===r?'selected':'')+'>'+escHtml(r)+'</option>';}).join('')+'</select></div>'
  +'<div class="mt-2"><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Ubicación</label><select id="merLocationSel" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+locationOptions(state.merLocation)+'</select></div>'
  +'<button data-act="clearMerDates" class="mt-2.5 w-full rounded-xl bg-slate-100 py-3 text-[12px] font-extrabold text-slate-500 active:scale-95 transition '+((state.merFrom||state.merTo||state.merReason!=='Todos'||state.merLocation!=='Todos')?'':'opacity-50')+'">Quitar filtros</button></div></header>'
  +'<div class="px-4 mt-4 space-y-3">'+(mermas.length?mermas.map(function(m){var d=new Date(m.ts);return '<div data-act="editMerma" data-id="'+m.id+'" class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5 cursor-pointer active:bg-slate-50 transition"><div class="flex items-center gap-3"><div class="flex-none text-center min-w-[52px]"><p class="text-[13px] font-extrabold text-slate-800 leading-none">'+d.getDate()+'</p><p class="text-[10px] font-bold text-slate-500 capitalize leading-tight">'+d.toLocaleDateString('es-ES',{month:'short'})+'</p><p class="text-[9px] font-bold text-slate-400 leading-tight">'+d.getFullYear()+'</p></div><div class="h-11 w-11 flex-none rounded-xl bg-orange-100 text-orange-600 grid place-items-center">'+ic('trash','h-5 w-5')+'</div><div class="flex-1 min-w-0"><p class="text-[13px] font-extrabold text-slate-800 truncate">'+escHtml(m.pname)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+escHtml(m.reason)+' · '+escHtml(m.location)+' · '+timeAgo(m.ts)+'</p><p class="text-[9px] font-bold text-slate-400">Toca para editar</p>'+(m.note?'<p class="text-[10px] font-semibold text-slate-500 truncate">'+escHtml(m.note)+'</p>':'')+'</div><div class="text-right flex-none"><p class="text-[13px] font-extrabold text-orange-600">−'+m.qty+'</p><p class="text-[11px] font-extrabold text-orange-700">'+money(m.qty*(m.pprice||0))+'</p></div></div></div>';}).join(''):'<div class="mt-12 text-center"><p class="text-sm font-extrabold text-slate-500">Sin registros de merma</p></div>')+'</div>';
  $('#merFrom').addEventListener('change',function(e){state.merFrom=e.target.value;renderMermas();});
  $('#merTo').addEventListener('change',function(e){state.merTo=e.target.value;renderMermas();});
  $('#merReasonSel').addEventListener('change',function(e){state.merReason=e.target.value;renderMermas();});
  $('#merLocationSel').addEventListener('change',function(e){state.merLocation=e.target.value;renderMermas();});
  injectIcons($('#scr-mer'));
}
function openAddMerma(){
  var reasons=MERMA_REASONS_BASE.slice();
  (db.mermaReasons||[]).forEach(function(r){if(reasons.indexOf(r)<0)reasons.push(r);});
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-orange-500 to-red-500 text-white grid place-items-center">'+ic('trash','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Registrar merma</h2><p class="text-[11px] font-bold text-slate-400">Se descuenta del inventario (gasto)</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="merDate" type="date" value="'+isoDate(Date.now())+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Producto *</label><select id="merProd" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+db.products.map(function(p){return '<option value="'+p.id+'" data-loc="'+escAttr(p.loc||'Almacén general')+'">'+escHtml(p.name)+' (Stock: '+p.stock+' '+p.unit+')</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Cantidad *</label><input id="merQty" type="number" min="1" value="1" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Motivo *</label><select id="merReason" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"><option value="">-- Seleccionar --</option>'+reasons.map(function(r){return '<option value="'+escAttr(r)+'">'+escHtml(r)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Ubicación *</label><select id="merLocation" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"><option value="">-- Seleccionar --</option>'+allLocations().map(function(l){return '<option value="'+escAttr(l)+'">'+escHtml(l)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Descripción (opcional)</label><textarea id="merNote" rows="3" placeholder="Detalles…" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"></textarea>'
  +'<button data-act="saveMerma" class="mt-4 w-full rounded-2xl bg-orange-500 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">Registrar merma</button></div>');
  var ps=$('#merProd'),ls=$('#merLocation');
  if(ps&&ls){
    var sync=function(){var o=ps.options[ps.selectedIndex];if(o&&o.getAttribute('data-loc'))ls.value=o.getAttribute('data-loc');};
    ps.addEventListener('change',sync);
    sync();
  }
}
function openEditMerma(id){
  var m=(db.mermas||[]).find(function(v){return v.id===id;});
  if(!m)return;
  var reasons=MERMA_REASONS_BASE.slice();
  (db.mermaReasons||[]).forEach(function(r){if(reasons.indexOf(r)<0)reasons.push(r);});
  if(m.reason&&reasons.indexOf(m.reason)<0)reasons.push(m.reason);
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-orange-500 to-red-500 text-white grid place-items-center">'+ic('trash','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Editar merma</h2><p class="text-[11px] font-bold text-slate-400">Ajusta cantidad, motivo, ubicación o fecha</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="emMDate" type="date" value="'+isoDate(m.ts)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Producto *</label><select id="emMProd" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+db.products.map(function(p){return '<option value="'+p.id+'" data-loc="'+escAttr(p.loc||'Almacén general')+'" '+(p.id===m.pid?'selected':'')+'>'+escHtml(p.name)+' (Stock: '+p.stock+' '+p.unit+')</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Cantidad *</label><input id="emMQty" type="number" min="1" value="'+m.qty+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Motivo *</label><select id="emMReason" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+reasons.map(function(r){return '<option value="'+escAttr(r)+'" '+(r===m.reason?'selected':'')+'>'+escHtml(r)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Ubicación *</label><select id="emMLoc" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+allLocations().map(function(l){return '<option value="'+escAttr(l)+'" '+(l===m.location?'selected':'')+'>'+escHtml(l)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Descripción (opcional)</label><textarea id="emMNote" rows="3" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+escHtml(m.note||'')+'</textarea>'
  +'<button data-act="saveEditMerma" data-id="'+m.id+'" class="mt-4 w-full rounded-2xl bg-orange-500 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">Guardar cambios</button></div>');
  var ps=$('#emMProd'),ls=$('#emMLoc');
  if(ps&&ls){
    ps.addEventListener('change',function(){var o=ps.options[ps.selectedIndex];if(o&&o.getAttribute('data-loc'))ls.value=o.getAttribute('data-loc');});
  }
}
function renderExpenses(){
  var exps=getExpensesFiltered();
  var total=0;exps.forEach(function(e){total+=(e.amount||0);});
  var cats=EXPENSE_CATS_BASE.slice();
  (db.expenseCategories||[]).forEach(function(c){if(cats.indexOf(c)<0)cats.push(c);});
  $('#scr-exp').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-4 flex items-end justify-between gap-2"><div><h2 class="text-xl font-extrabold text-slate-900">Gastos</h2><p class="text-[11px] font-bold text-slate-400">Toca un registro para editarlo</p></div><button data-act="addExpense" class="flex items-center gap-1.5 rounded-xl bg-amber-600 px-4 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Nuevo</button></div>'
  +'<div class="mt-2 grid grid-cols-2 gap-2"><button data-act="expExpXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel</button><button data-act="expExpPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('doc','h-4 w-4')+'PDF</button></div>'
  +'<div class="mt-3 rounded-2xl bg-gradient-to-br from-amber-500 to-orange-500 p-4 text-white shadow-lg"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/60 leading-snug">Gasto Total Operativo</p><p class="mt-1.5 text-2xl font-extrabold leading-tight">'+money(total)+'</p><p class="mt-0.5 text-[11px] font-bold text-white/70">'+exps.length+' registros</p></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5"><div class="grid grid-cols-2 gap-2"><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Desde</label><input type="date" id="expFrom" value="'+state.expFrom+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Hasta</label><input type="date" id="expTo" value="'+state.expTo+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div></div>'
  +'<div class="mt-2"><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Categoría</label><select id="expCategory" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"><option value="Todos" '+(state.expCategory==='Todos'?'selected':'')+'>Todas</option>'+cats.map(function(c){return '<option value="'+escAttr(c)+'" '+(state.expCategory===c?'selected':'')+'>'+escHtml(c)+'</option>';}).join('')+'</select></div>'
  +'<div class="mt-2"><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Ubicación</label><select id="expLocation" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+locationOptions(state.expLocation)+'</select></div>'
  +'<div class="mt-2"><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Forma de pago</label><select id="expPay" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptionsAll(state.expPay)+'</select></div>'
  +'<button data-act="clearExpDates" class="mt-2.5 w-full rounded-xl bg-slate-100 py-3 text-[12px] font-extrabold text-slate-500 active:scale-95 transition '+((state.expFrom||state.expTo||state.expCategory!=='Todos'||state.expLocation!=='Todos'||state.expPay!=='Todos')?'':'opacity-50')+'">Quitar filtros</button></div></header>'
  +'<div class="px-4 mt-4 space-y-3">'+(exps.length?exps.map(function(e){var d=new Date(e.ts);return '<div data-act="editExpense" data-id="'+e.id+'" class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5 cursor-pointer active:bg-slate-50 transition"><div class="flex items-center gap-3"><div class="flex-none text-center min-w-[52px]"><p class="text-[13px] font-extrabold text-slate-800 leading-none">'+d.getDate()+'</p><p class="text-[10px] font-bold text-slate-500 capitalize leading-tight">'+d.toLocaleDateString('es-ES',{month:'short'})+'</p><p class="text-[9px] font-bold text-slate-400 leading-tight">'+d.getFullYear()+'</p></div><div class="h-11 w-11 flex-none rounded-xl bg-amber-100 text-amber-600 grid place-items-center">'+ic('zap','h-5 w-5')+'</div><div class="flex-1 min-w-0"><p class="text-[13px] font-extrabold text-slate-800 truncate">'+escHtml(e.category)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+escHtml(e.description||'')+' · '+escHtml(e.location)+' · '+escHtml(e.pay)+'</p><p class="text-[9px] font-bold text-slate-400">'+timeAgo(e.ts)+' · Toca para editar</p></div><div class="text-right flex-none"><p class="text-[13px] font-extrabold text-amber-700">'+money(e.amount||0)+'</p></div></div></div>';}).join(''):'<div class="mt-12 text-center"><p class="text-sm font-extrabold text-slate-500">Sin registros de gastos</p></div>')+'</div>';
  $('#expFrom').addEventListener('change',function(e){state.expFrom=e.target.value;renderExpenses();});
  $('#expTo').addEventListener('change',function(e){state.expTo=e.target.value;renderExpenses();});
  $('#expCategory').addEventListener('change',function(e){state.expCategory=e.target.value;renderExpenses();});
  $('#expLocation').addEventListener('change',function(e){state.expLocation=e.target.value;renderExpenses();});
  $('#expPay').addEventListener('change',function(e){state.expPay=e.target.value;renderExpenses();});
  injectIcons($('#scr-exp'));
}
function openAddExpense(){
  var cats=EXPENSE_CATS_BASE.slice();
  (db.expenseCategories||[]).forEach(function(c){if(cats.indexOf(c)<0)cats.push(c);});
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-amber-500 to-orange-500 text-white grid place-items-center">'+ic('zap','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Registrar gasto</h2><p class="text-[11px] font-bold text-slate-400">Gasto operativo</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="expDate" type="date" value="'+isoDate(Date.now())+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Categoría *</label><select id="expCat" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"><option value="">-- Seleccionar --</option>'+cats.map(function(c){return '<option value="'+escAttr(c)+'">'+escHtml(c)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Ubicación *</label><select id="expLocSel" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"><option value="">-- Seleccionar --</option>'+allLocations().map(function(l){return '<option value="'+escAttr(l)+'">'+escHtml(l)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Importe ($) *</label><input id="expAmount" type="number" min="0" step="0.01" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago *</label><select id="expPaySel" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Descripción *</label><textarea id="expDesc" rows="3" placeholder="Motivo del gasto…" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"></textarea>'
  +'<button data-act="saveExpense" class="mt-4 w-full rounded-2xl bg-amber-600 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">Registrar gasto</button></div>');
}
function openEditExpense(id){
  var x=(db.expenses||[]).find(function(v){return v.id===id;});
  if(!x)return;
  var cats=EXPENSE_CATS_BASE.slice();
  (db.expenseCategories||[]).forEach(function(c){if(cats.indexOf(c)<0)cats.push(c);});
  if(x.category&&cats.indexOf(x.category)<0)cats.push(x.category);
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl bg-gradient-to-br from-amber-500 to-orange-500 text-white grid place-items-center">'+ic('zap','h-5 w-5')+'</div><div><h2 class="text-base font-extrabold text-slate-900 leading-tight">Editar gasto</h2><p class="text-[11px] font-bold text-slate-400">Ajusta categoría, importe, pago o fecha</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="eeDate" type="date" value="'+isoDate(x.ts)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Categoría *</label><select id="eeCat" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+cats.map(function(c){return '<option value="'+escAttr(c)+'" '+(c===x.category?'selected':'')+'>'+escHtml(c)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Ubicación *</label><select id="eeLoc" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+allLocations().map(function(l){return '<option value="'+escAttr(l)+'" '+(l===x.location?'selected':'')+'>'+escHtml(l)+'</option>';}).join('')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Importe ($) *</label><input id="eeAmount" type="number" min="0" step="0.01" value="'+(x.amount||0)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago *</label><select id="eePay" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions(x.pay||'Efectivo')+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Descripción *</label><textarea id="eeDesc" rows="3" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+escHtml(x.description||'')+'</textarea>'
  +'<button data-act="saveEditExpense" data-id="'+x.id+'" class="mt-4 w-full rounded-2xl bg-amber-600 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">Guardar cambios</button></div>');
}
function repSummaryCard(i,c,g,label){return '<div class="mt-4 rounded-2xl bg-slate-900 p-4"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/50">'+label+'</p><p class="mt-1 text-2xl font-extrabold text-white leading-tight">'+money(i)+'</p><p class="mt-0.5 text-[11px] font-bold text-white/50">Importe total</p><div class="mt-2.5 grid grid-cols-2 gap-2"><div class="rounded-xl bg-white/10 p-2.5"><p class="text-[9px] font-extrabold uppercase text-white/60">Costo</p><p class="mt-0.5 text-[13px] font-extrabold text-white">'+money(c)+'</p></div><div class="rounded-xl bg-white/10 p-2.5"><p class="text-[9px] font-extrabold uppercase text-white/60">Ganancias</p><p class="mt-0.5 text-[13px] font-extrabold text-emerald-300">'+money(g)+'</p></div></div></div>';}
function renderRep(){
  var cats=allCatsList();
  if(state.repCat!=='Todos'&&cats.indexOf(state.repCat)<0)state.repCat='Todos';
  var v=state.repView;
  var views=[{id:'inventario',l:'Inventario',icn:'box'},{id:'ventasTotales',l:'Ventas tot.',icn:'coins'},{id:'ventas',l:'Por día',icn:'clock'},{id:'trabajador',l:'Trabajador',icn:'users'},{id:'utilidades',l:'Utilidades',icn:'wallet'},{id:'flujo',l:'Flujo Caja',icn:'chart'}];
  var vb=views.map(function(x){return '<button data-repview="'+x.id+'" class="flex flex-col items-center gap-1 rounded-xl px-1 py-2.5 text-[9px] font-extrabold transition active:scale-95 '+(v===x.id?'bg-indigo-600 text-white shadow-lg':'bg-white text-slate-500 border border-slate-200/70')+'"><span class="h-5 w-5">'+ICONS[x.icn]+'</span>'+x.l+'</button>';}).join('');
  var catC='<div class="mt-3">'+catSelectBox('repCatSel',state.repCat,'openCats')+'</div>';
  var payC='<div class="mt-2">'+paySelectBox('repPaySel',state.repPay)+'</div>';
  var workC='<div class="mt-2"><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Trabajador (compra/venta)</label><select id="repWorkerSel" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-extrabold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+workerSelectRep()+'</select></div>';
  var dateC='<div class="mt-2"><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha del reporte</label><input type="date" id="repDate" value="'+state.repDate+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div>';
  var rangeC='<div class="mt-2"><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Rango de fechas</label><div class="grid grid-cols-2 gap-2"><input type="date" id="repDateFrom" value="'+state.repDateFrom+'" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[13px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/><input type="date" id="repDateTo" value="'+state.repDateTo+'" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[13px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><button data-act="clearRepDates" class="mt-2 w-full rounded-xl bg-slate-100 py-2 text-[11px] font-extrabold text-slate-500 active:scale-95 transition '+((state.repDateFrom||state.repDateTo)?'':'opacity-50')+'">Quitar fechas</button></div>';
  var controls='',summary='',content='';
  if(v==='inventario'){
    var d=repInventarioData();
    summary=repSummaryCard(d.importe,d.costo,d.ganancia,'Inventario · Importe total (venta)'+(workerFilterActive()?' · '+state.repWorker:''));
    controls=catC+payC+workC;
    content='<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm overflow-hidden divide-y divide-slate-100">'+(d.list.length?d.list.map(function(p){return '<div class="px-3 py-2.5"><div class="flex items-center justify-between gap-2"><p class="text-[11px] font-extrabold text-slate-800 truncate flex-1">'+escHtml(p.name)+'</p><span class="text-[10px] font-extrabold text-slate-900 tabular-nums flex-none">'+money(p.stock*salePriceOf(p))+'</span></div><div class="mt-1 flex items-center justify-between gap-1 text-[8.5px] font-bold text-slate-500"><span class="truncate">'+skuBadge(p.sku)+' · Alta '+dateEs(p.created||Date.now())+'</span><span class="flex-none">Cant '+p.stock+' · Costo '+money(p.price||0)+'</span></div></div>';}).join(''):'<p class="py-8 text-center text-[12px] font-bold text-slate-400">Sin productos con estos filtros</p>')+'</div>';
  } else if(v==='ventasTotales'){
    var d2=ventasTotalesData();
    summary=repSummaryCard(d2.importe,d2.costo,d2.ganancia,'Ventas totales · Importe'+(workerFilterActive()?' · '+state.repWorker:''));
    controls=catC+payC+workC;
    content='<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm overflow-hidden divide-y divide-slate-100">'+(d2.prods.length?d2.prods.map(function(x){return '<div class="px-3 py-2.5"><div class="flex items-center justify-between gap-2"><p class="text-[11px] font-extrabold text-slate-800 truncate flex-1">'+escHtml(x.name)+'</p><span class="text-[10px] font-extrabold text-slate-900 tabular-nums flex-none">'+money(x.val)+'</span></div><div class="mt-1 flex items-center justify-between gap-1 text-[8.5px] font-bold text-slate-500"><span class="truncate">'+escHtml(x.cat)+'</span><span class="flex-none">Uds '+x.qty+' · Gan '+money(x.val-x.cost)+'</span></div></div>';}).join(''):'<p class="py-8 text-center text-[12px] font-bold text-slate-400">Aún no hay ventas</p>')+'</div>';
  } else if(v==='ventas'){
    var d3=repVentasData();
    summary=repSummaryCard(d3.importe,d3.costo,d3.ganancia,'Ventas del día · Importe'+(workerFilterActive()?' · '+state.repWorker:''));
    controls=catC+payC+workC+dateC;
    content='<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm overflow-hidden divide-y divide-slate-100">'+(d3.ventas.length?d3.ventas.slice().sort(function(a,b){return b.ts-a.ts;}).map(function(m){var pr=movPrice(m),co=movCost(m),dt=new Date(m.ts);return '<div class="px-3 py-2.5"><div class="flex items-center justify-between gap-2"><p class="text-[11px] font-extrabold text-slate-800 truncate flex-1">'+escHtml(m.pname)+'</p><span class="text-[10px] font-extrabold text-slate-900 tabular-nums flex-none">'+money(m.qty*pr)+'</span></div><div class="mt-1 flex items-center justify-between gap-1 text-[8.5px] font-bold text-slate-500"><span class="truncate">'+dt.toLocaleTimeString('es-ES',{hour:'2-digit',minute:'2-digit'})+' · '+escHtml(m.user||'Sin asignar')+'</span><span class="flex-none">Cant '+m.qty+' · Gan '+money(m.qty*(pr-co))+'</span></div></div>';}).join(''):'<p class="py-8 text-center text-[12px] font-bold text-slate-400">No hay ventas en esta fecha</p>')+'</div>';
  } else if(v==='utilidades'){
    var du=repUtilidadesData();
    summary='<div class="mt-4 rounded-2xl bg-slate-900 p-4"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/50">Utilidades totales del período</p><p class="mt-1 text-2xl font-extrabold leading-tight '+(du.totals.util>=0?'text-emerald-300':'text-rose-300')+'">'+money(du.totals.util)+'</p><p class="mt-0.5 text-[10.5px] font-bold text-white/50">G.Bruta '+money(du.totals.gb)+' · Mermas '+money(du.totals.mermas)+' · Gastos '+money(du.totals.gastos)+' · Salarios '+money(du.totals.salario)+'</p></div>';
    controls=payC+rangeC;
    content='<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm overflow-hidden"><div class="overflow-x-auto"><table class="w-full text-[9px]"><thead><tr class="bg-slate-50 border-b border-slate-100"><th class="px-1.5 py-2 text-left font-extrabold text-slate-600">Fecha</th><th class="px-1.5 py-2 text-right font-extrabold text-slate-600">Ventas</th><th class="px-1.5 py-2 text-right font-extrabold text-slate-600">Costo</th><th class="px-1.5 py-2 text-right font-extrabold text-orange-600">Mermas</th><th class="px-1.5 py-2 text-right font-extrabold text-amber-600">Gastos</th><th class="px-1.5 py-2 text-right font-extrabold text-sky-600">Salario</th><th class="px-1.5 py-2 text-right font-extrabold text-slate-600">G.Bruta</th><th class="px-1.5 py-2 text-right font-extrabold text-emerald-600">Utilidad</th><th class="px-1.5 py-2 text-left font-extrabold text-slate-600">Pago</th></tr></thead><tbody class="divide-y divide-slate-100">'+(du.rows.length?du.rows.map(function(r){return '<tr><td class="px-1.5 py-2 font-extrabold text-slate-800">'+r.day.slice(8)+'/'+r.day.slice(5,7)+'/'+r.day.slice(2,4)+'</td><td class="px-1.5 py-2 text-right font-bold text-slate-700">'+r.ventas.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-bold text-slate-700">'+r.costo.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-bold text-orange-600">'+(r.mermas?r.mermas.toFixed(2):'')+'</td><td class="px-1.5 py-2 text-right font-bold text-amber-600">'+(r.gastos?r.gastos.toFixed(2):'')+'</td><td class="px-1.5 py-2 text-right font-bold text-sky-600">'+r.salario.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-bold text-slate-800">'+r.gb.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold '+(r.util>=0?'text-emerald-600':'text-rose-600')+'">'+r.util.toFixed(2)+'</td><td class="px-1.5 py-2 font-bold text-slate-600">'+escHtml(r.pay)+'</td></tr>';}).join('')+'<tr class="bg-slate-900 text-white"><td class="px-1.5 py-2 font-extrabold">TOTAL</td><td class="px-1.5 py-2 text-right font-extrabold">'+du.totals.ventas.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold">'+du.totals.costo.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold">'+du.totals.mermas.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold">'+du.totals.gastos.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold">'+du.totals.salario.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold">'+du.totals.gb.toFixed(2)+'</td><td class="px-1.5 py-2 text-right font-extrabold '+(du.totals.util>=0?'text-emerald-300':'text-rose-300')+'">'+du.totals.util.toFixed(2)+'</td><td class="px-1.5 py-2"></td></tr>':'<tr><td colspan="9" class="py-8 text-center text-[12px] font-bold text-slate-400">No hay datos en el período</td></tr>')+'</tbody></table></div></div><p class="mt-2 text-[9.5px] font-semibold text-slate-400">G.Bruta = Ventas − Costo · Utilidad = G.Bruta − Mermas − Gastos − Salarios · El salario solo se paga los días que el trabajador realiza una venta o compra · Organizado por día y tipo de pago</p>';
  } else if(v==='flujo'){
    var df=repFlujoCajaData();
    var T=df.totals;
    summary='<div class="mt-4 rounded-2xl bg-slate-900 p-4"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/50">Flujo de Caja General · Utilidades del período</p><p class="mt-1 text-2xl font-extrabold leading-tight '+(T.c16>=0?'text-emerald-300':'text-rose-300')+'">'+money(T.c16)+'</p><p class="mt-0.5 text-[10.5px] font-bold text-white/50">Efectivo: '+money(T.c10)+' · Transferencia: '+money(T.c11)+' · SubTotal Capital: '+money(T.c12)+(df.rows.length?' · Capital final: '+money(df.lastC15):'')+'</p></div>';
    controls=rangeC;
    content='<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm overflow-hidden"><div class="overflow-x-auto"><table class="text-[8px] whitespace-nowrap"><thead><tr class="bg-slate-50 border-b border-slate-100">'
      +'<th class="px-1.5 py-2 text-left font-extrabold text-slate-600">Fecha</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-emerald-600">Ent. Efect</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-emerald-600">Ent. Transf</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-emerald-600">Vent. Efect</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-emerald-600">Vent. Transf</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-rose-600">Sal. Efect</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-rose-600">Sal. Transf</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-amber-600">Gast. Efect</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-amber-600">Gast. Transf</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-teal-500">Tot. Efect</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-teal-500">Tot. Transf</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-indigo-600">SubCap</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-orange-600">Mermas</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-violet-600">Inventario</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-slate-700">Tot. Capital</th>'
      +'<th class="px-1.5 py-2 text-right font-extrabold text-emerald-600">Utilidades</th>'
      +'</tr></thead><tbody class="divide-y divide-slate-100">'
      +(df.rows.length?df.rows.map(function(r){return '<tr>'
        +'<td class="px-1.5 py-2 font-extrabold text-slate-800">'+r.day.slice(8)+'/'+r.day.slice(5,7)+'/'+r.day.slice(2,4)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-emerald-600">'+r.c2.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-emerald-600">'+r.c3.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-emerald-600">'+r.c4.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-emerald-600">'+r.c5.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-rose-600">'+r.c6.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-rose-600">'+r.c7.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-amber-600">'+r.c8.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-amber-600">'+r.c9.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-teal-500">'+r.c10.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-teal-500">'+r.c11.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-indigo-600">'+r.c12.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-orange-600">'+r.c13.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-bold text-violet-600">'+r.c14.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-slate-800">'+r.c15.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold '+(r.c16>=0?'text-emerald-600':'text-rose-600')+'">'+r.c16.toFixed(0)+'</td>'
        +'</tr>';}).join('')
        +'<tr class="bg-slate-900 text-white"><td class="px-1.5 py-2 font-extrabold">TOTAL</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c2.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c3.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c4.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c5.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c6.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c7.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c8.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+T.c9.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-emerald-300">'+T.c10.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-emerald-300">'+T.c11.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-emerald-300">'+T.c12.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold text-orange-300">'+T.c13.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+df.lastC14.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold">'+df.lastC15.toFixed(0)+'</td>'
        +'<td class="px-1.5 py-2 text-right font-extrabold '+(T.c16>=0?'text-emerald-300':'text-rose-300')+'">'+T.c16.toFixed(0)+'</td>'
        +'</tr>'
        :'<tr><td colspan="16" class="py-8 text-center text-[12px] font-bold text-slate-400">No hay datos en el período</td></tr>')
      +'</tbody></table></div></div>'
      +'<p class="mt-2 text-[9px] font-semibold text-slate-400 leading-relaxed">1 Fecha · 2 Entrada Efectivo · 3 Entrada Transferencia · 4 Ventas Efectivo · 5 Ventas Transferencia · 6 Salida Efectivo · 7 Salida Transferencia · 8 Gastos Efectivo · 9 Gastos Transferencia · <b>10 = 2+4−6−8</b> · <b>11 = 3+5−7−9</b> · <b>12 = 10+11</b> · 13 Mermas · 14 Inventario (costo) · <b>15 = 12−13+14</b> · 16 Utilidades. Desliza la tabla para ver todas las columnas.</p>';
  } else {
    var d4=repTrabajadorData();
    var rl=(state.repDateFrom||state.repDateTo)?'Rango activo':'Sin rango';
    summary=repSummaryCard(d4.importe,d4.costo,d4.ganancia,'Resumen por trabajador · '+rl);
    controls=catC+workC+payC+rangeC;
    var sumVentas=0,sumCompras=0,sumDias=0;
    d4.users.forEach(function(u){sumVentas+=u.ventasVal;sumCompras+=u.comprasVal;sumDias+=u.dias;});
    content=d4.users.length?'<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm overflow-hidden"><div class="overflow-x-auto"><table class="w-full text-[10px]"><thead><tr class="bg-slate-50 border-b border-slate-100"><th class="px-2 py-2 text-left font-extrabold text-slate-600">Trabajador</th><th class="px-2 py-2 text-right font-extrabold text-slate-600">Ventas</th><th class="px-2 py-2 text-right font-extrabold text-slate-600">Compras</th><th class="px-2 py-2 text-right font-extrabold text-slate-600">Días</th><th class="px-2 py-2 text-right font-extrabold text-rose-600">Gasto sal.</th></tr></thead><tbody class="divide-y divide-slate-100">'+d4.users.map(function(u){return '<tr><td class="px-2 py-2 font-extrabold text-slate-800">'+escHtml(u.name)+'</td><td class="px-2 py-2 text-right font-bold text-emerald-600">'+money(u.ventasVal)+'</td><td class="px-2 py-2 text-right font-bold text-sky-600">'+money(u.comprasVal)+'</td><td class="px-2 py-2 text-right font-bold text-slate-700">'+u.dias+'</td><td class="px-2 py-2 text-right font-bold text-rose-600">'+money(u.gastoSalario)+'</td></tr>';}).join('')+'<tr class="bg-slate-900 text-white"><td class="px-2 py-2 font-extrabold">TOTAL</td><td class="px-2 py-2 text-right font-extrabold text-emerald-300">'+money(sumVentas)+'</td><td class="px-2 py-2 text-right font-extrabold text-sky-300">'+money(sumCompras)+'</td><td class="px-2 py-2 text-right font-extrabold">'+sumDias+'</td><td class="px-2 py-2 text-right font-extrabold text-rose-300">'+money(d4.totalGastoSalario)+'</td></tr></tbody></table></div></div>':'<p class="py-8 text-center text-[12px] font-bold text-slate-400">No hay movimientos en este rango</p>';
  }
  $('#scr-rep').innerHTML='<header class="px-4 pt-4">'+brandBar()+'<div class="mt-3"><h2 class="text-xl font-extrabold text-slate-900">Informes</h2><p class="text-[11px] font-bold text-slate-400">Reportes de inventario y ventas</p></div><div class="mt-4 grid grid-cols-3 gap-2">'+vb+'</div>'+controls+summary+'</header><div class="px-4 mt-4 pb-4">'+content+'<div class="mt-3 grid grid-cols-2 gap-2"><button data-act="expRepXls" class="flex items-center justify-center gap-2 rounded-2xl bg-slate-900 py-4 text-white text-[13.5px] font-extrabold active:scale-[.98] transition">'+ic('sheet','h-5 w-5')+'Excel</button><button data-act="expRepPdf" class="flex items-center justify-center gap-2 rounded-2xl bg-slate-900 py-4 text-white text-[13.5px] font-extrabold active:scale-[.98] transition">'+ic('doc','h-5 w-5')+'PDF</button></div><p class="mt-2 text-center text-[10px] font-bold text-slate-400">Exporta el reporte que estás viendo</p></div>';
  var rd=$('#repDate');if(rd)rd.addEventListener('change',function(e){state.repDate=e.target.value;renderRep();});
  var rf=$('#repDateFrom');if(rf)rf.addEventListener('change',function(e){state.repDateFrom=e.target.value;renderRep();});
  var rt=$('#repDateTo');if(rt)rt.addEventListener('change',function(e){state.repDateTo=e.target.value;renderRep();});
  var rc=$('#repCatSel');if(rc)rc.addEventListener('change',function(e){state.repCat=e.target.value;renderRep();});
  var rp=$('#repPaySel');if(rp)rp.addEventListener('change',function(e){state.repPay=e.target.value;renderRep();});
  var rw=$('#repWorkerSel');if(rw)rw.addEventListener('change',function(e){state.repWorker=e.target.value;renderRep();});
  injectIcons($('#scr-rep'));
}
function renderMov(){
  var movs=dateFilter(db.movements).filter(function(m){return m.type==='out';}).sort(function(a,b){return b.ts-a.ts;});
  var groups=[];
  movs.forEach(function(m){
    var k=isoDate(m.ts);
    var g=null;
    for(var i=0;i<groups.length;i++){if(groups[i].key===k){g=groups[i];break;}}
    if(!g){g={key:k,label:dayLabel(m.ts),items:[],outQty:0,outVal:0,outProf:0};groups.push(g);}
    g.items.push(m);
    var pr=movPrice(m);
    g.outQty+=m.qty;g.outVal+=m.qty*pr;
    var pf=movProfit(m);if(pf!=null)g.outProf+=pf;
  });
  var dOn=state.movFrom||state.movTo;
  var vProf=0,vCost=0,vVal=0,vQty=0;
  movs.forEach(function(m){var pf=movProfit(m);if(pf!=null)vProf+=pf;vCost+=m.qty*movCost(m);vVal+=m.qty*movPrice(m);vQty+=m.qty;});
  $('#scr-mov').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-4 flex items-end justify-between gap-2"><div><h2 class="text-xl font-extrabold text-slate-900">Ventas</h2><p class="text-[11px] font-bold text-slate-400">Solo ventas · compras en Inventario</p></div><div class="flex gap-1.5"><button data-act="scanBarcode" data-mode="sale" class="h-12 w-12 rounded-2xl bg-indigo-50 text-indigo-600 shadow-sm grid place-items-center active:scale-95 transition">'+ic('scan','h-5 w-5')+'</button><button data-act="qaOut" class="flex items-center gap-1.5 rounded-xl bg-rose-500 px-4 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Venta</button></div></div>'
  +'<div class="mt-3 rounded-2xl bg-gradient-to-br from-emerald-600 to-emerald-500 p-4 text-white shadow-lg"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/60 leading-snug">Ganancias Netas de Ventas</p><p class="mt-1.5 text-2xl font-extrabold leading-tight">'+money(vProf)+'</p><div class="mt-2 grid grid-cols-2 gap-2 text-[10px] font-bold text-white/70"><p>Importe: '+money(vVal)+'</p><p>Costo: '+money(vCost)+'</p><p>'+movs.length+' ventas · '+vQty+' uds</p><p class="text-right">'+(state.movFrom?dateEs(new Date(state.movFrom+'T00:00:00')):'Sin límite')+' → '+(state.movTo?dateEs(new Date(state.movTo+'T00:00:00')):'Hoy')+'</p></div></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5"><div class="grid grid-cols-2 gap-2"><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Desde</label><input type="date" id="movFrom" value="'+state.movFrom+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[9.5px] font-extrabold uppercase tracking-widest text-slate-400 mb-1">Hasta</label><input type="date" id="movTo" value="'+state.movTo+'" class="w-full rounded-xl border border-slate-200 bg-white px-2.5 py-2.5 text-[12px] font-bold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div></div><button data-act="clearDates" class="mt-2.5 w-full rounded-xl bg-slate-100 py-3 text-[12px] font-extrabold text-slate-500 active:scale-95 transition '+(dOn?'':'opacity-50')+'">Quitar fechas</button></div>'
  +'<div class="mt-3 rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5"><p class="text-[9px] font-extrabold uppercase tracking-widest text-slate-400">Exportar / Importar VENTAS (rango seleccionado)</p><div class="mt-2.5 grid grid-cols-2 gap-2"><button data-act="expSalesXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 py-3.5 text-white text-[12.5px] font-extrabold active:scale-95 transition">'+ic('sheet','h-5 w-5')+'Excel</button><button data-act="expSalesPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 py-3.5 text-white text-[12.5px] font-extrabold active:scale-95 transition">'+ic('doc','h-5 w-5')+'PDF</button></div><button data-act="openImportSell" class="mt-2.5 w-full flex items-center justify-center gap-2 rounded-xl bg-indigo-600 py-3.5 text-white text-[12.5px] font-extrabold active:scale-95 transition">'+ic('upload','h-4 w-4')+'Importar Ventas (Excel)</button></div></header>'
  +'<div class="px-4 mt-4 space-y-6">'+(groups.length?groups.map(function(g){return '<section><div class="flex items-center justify-between"><h3 class="text-[11px] font-extrabold uppercase tracking-widest text-slate-500 capitalize truncate">'+g.label+' · '+g.items.length+' ventas</h3><button data-act="exportDay" data-day="'+g.key+'" class="flex-none flex items-center gap-1 rounded-lg bg-slate-900 px-2.5 py-1.5 text-[10px] font-extrabold text-white active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel día</button></div><div class="mt-2 rounded-xl bg-rose-50 border border-rose-100 px-3 py-2"><div class="flex items-center justify-between"><span class="text-[9.5px] font-extrabold text-rose-600">VENTAS DEL DÍA</span><span class="text-[13px] font-extrabold text-rose-600">−'+g.outQty+' uds · '+money(g.outVal)+'</span></div><p class="text-right text-[9px] font-bold text-emerald-600 mt-0.5">Ganancia '+money(g.outProf)+'</p></div><div class="mt-2 rounded-2xl bg-white border border-slate-200/70 shadow-sm px-4 divide-y divide-slate-100">'+g.items.map(movRow).join('')+'</div></section>';}).join(''):'<div class="mt-12 text-center"><p class="text-sm font-extrabold text-slate-500">Sin ventas en este rango</p></div>')+'</div>';
  $('#movFrom').addEventListener('change',function(e){state.movFrom=e.target.value;renderMov();});
  $('#movTo').addEventListener('change',function(e){state.movTo=e.target.value;renderMov();});
  injectIcons($('#scr-mov'));
}
function renderEmp(){
  var emps=db.employees.slice().sort(function(a,b){return a.name.localeCompare(b.name);});
  var nom=0;emps.forEach(function(e){nom+=(e.salary||0);});
  $('#scr-emp').innerHTML='<header class="px-4 pt-4">'+brandBar()
  +'<div class="mt-4 flex items-end justify-between gap-2"><div><h2 class="text-xl font-extrabold text-slate-900">Empleados</h2><p class="text-[11px] font-bold text-slate-400">'+emps.length+' registrados</p></div><button data-act="addEmp" class="flex items-center gap-1.5 rounded-xl bg-indigo-600 px-4 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Empleado</button></div>'
  +'<div class="mt-2 grid grid-cols-2 gap-2"><button data-act="expEmpXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel</button><button data-act="expEmpPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('doc','h-4 w-4')+'PDF</button></div>'
  +'<div class="mt-3 rounded-2xl bg-gradient-to-br from-sky-600 to-indigo-600 p-4 text-white shadow-lg"><p class="text-[10px] font-extrabold uppercase tracking-widest text-white/60 leading-snug">Nómina Diaria de Empleados</p><p class="mt-1.5 text-2xl font-extrabold leading-tight">'+money(nom)+'</p><p class="text-[11px] font-bold text-white/70">Suma de salarios por día (solo días trabajados)</p></div></header>'
  +'<div class="px-4 mt-4 space-y-3 pb-4">'+(emps.length?emps.map(function(e){return '<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5"><div class="flex items-center gap-3"><div class="h-11 w-11 flex-none rounded-xl bg-gradient-to-br from-sky-500 to-indigo-600 text-white grid place-items-center text-[13px] font-extrabold shadow">'+initials(e.name)+'</div><button data-act="editEmp" data-id="'+e.id+'" class="flex-1 min-w-0 text-left active:opacity-70 transition"><p class="text-[13.5px] font-extrabold text-slate-800 truncate">'+escHtml(e.name)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+escHtml(e.role||'Sin puesto')+(e.phone?' · '+escHtml(e.phone):'')+'</p></button><div class="text-right flex-none"><p class="text-[13.5px] font-extrabold text-slate-800 leading-none">'+money(e.salary||0)+'</p><p class="mt-0.5 text-[9px] font-bold text-slate-400">por día</p></div><button data-act="delEmp" data-id="'+e.id+'" class="flex-none h-10 w-10 rounded-xl bg-rose-50 text-rose-500 grid place-items-center active:scale-90 transition">'+ic('trash','h-4 w-4')+'</button></div><div class="mt-2.5 pt-2.5 border-t border-slate-100"><div class="flex items-center justify-between gap-2"><p class="text-[10.5px] font-extrabold text-slate-600 truncate">🪪 '+escHtml(e.carnet||'Sin carnet')+'</p><span class="flex-none px-1.5 py-0.5 rounded-md bg-indigo-50 text-indigo-600 text-[9px] font-extrabold">'+escHtml(e.pay||'Efectivo')+'</span></div>'+(e.address?'<p class="mt-1 text-[10.5px] font-bold text-slate-400 truncate">📍 '+escHtml(e.address)+'</p>':'')+'</div></div>';}).join(''):'<div class="mt-14 text-center"><div class="mx-auto h-16 w-16 rounded-3xl bg-sky-50 text-sky-500 grid place-items-center">'+ic('users','h-7 w-7')+'</div><p class="mt-3 text-sm font-extrabold text-slate-700">Aún no hay empleados</p><button data-act="addEmp" class="mt-4 inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-4 py-2.5 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('plus','h-4 w-4')+'Añadir empleado</button></div>')+'</div>';
  injectIcons($('#scr-emp'));
}
function renderAlerts(){
  var low=lowList();
  $('#scr-alerts').innerHTML='<header class="px-4 pt-4">'+brandBar()+'<div class="mt-4"><h2 class="text-xl font-extrabold text-slate-900">Alertas de stock</h2><p class="text-[11px] font-bold text-slate-400">'+(low.length?low.length+' productos por reponer':'Todo en orden')+'</p></div>'
  +'<div class="mt-3 grid grid-cols-2 gap-2"><button data-act="expLowXls" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('sheet','h-4 w-4')+'Excel</button><button data-act="expLowPdf" class="flex items-center justify-center gap-2 rounded-xl bg-slate-900 px-3 py-3 text-white text-[12px] font-extrabold active:scale-95 transition">'+ic('doc','h-4 w-4')+'PDF</button></div></header>'
  +'<div class="px-4 mt-4 space-y-3">'+(low.length?low.map(function(p){var st=statusOf(p);return '<div class="rounded-2xl bg-white border border-slate-200/70 shadow-sm p-3.5 flex items-center gap-3"><img src="'+escAttr(p.img||PLACEHOLDER_IMG)+'" class="h-14 w-14 rounded-xl object-cover bg-slate-100"/><button data-act="openDetail" data-id="'+p.id+'" class="flex-1 min-w-0 text-left"><p class="text-[13.5px] font-extrabold text-slate-800 truncate">'+escHtml(p.name)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+skuBadge(p.sku)+' · mín '+p.min+' '+p.unit+'</p><p class="mt-1 text-[11px] font-extrabold '+st.txt+'">'+(p.stock<=0?'Agotado':'Quedan '+p.stock+' '+p.unit)+'</p></button><button data-act="openAdjust" data-id="'+p.id+'" data-type="in" class="flex-none flex items-center gap-1.5 rounded-xl bg-emerald-500 px-3.5 py-2.5 text-white text-[11px] font-extrabold active:scale-95 transition">'+ic('arrDown','h-4 w-4')+'Reponer</button></div>';}).join(''):'<div class="mt-14 text-center"><div class="mx-auto h-16 w-16 rounded-3xl bg-emerald-50 text-emerald-500 grid place-items-center">'+ic('check','h-7 w-7')+'</div><p class="mt-3 text-sm font-extrabold text-slate-700">¡Inventario saludable!</p></div>')+'</div>';
  injectIcons($('#scr-alerts'));
}
function openDetail(pid){
  var p=findProd(pid);if(!p)return;
  var st=statusOf(p),sp=salePriceOf(p);
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-start justify-between pr-10"><img src="'+escAttr(p.img||PLACEHOLDER_IMG)+'" class="h-20 w-20 rounded-2xl object-cover bg-slate-100 border border-slate-200/60"/></div>'
  +'<h2 class="mt-3 text-lg font-extrabold text-slate-900 leading-snug">'+escHtml(p.name)+'</h2>'
  +'<p class="mt-1 text-[11px] font-bold text-slate-500">📅 Fecha de alta: '+dateEs(p.created||Date.now())+'</p>'
  +'<div class="mt-2 flex flex-wrap gap-1.5"><span class="px-2 py-1 rounded-lg bg-amber-100 text-amber-700 border border-amber-200 text-[10px] font-extrabold">🔑 '+escHtml(p.sku)+'</span><span class="px-2 py-1 rounded-lg bg-slate-100 text-slate-500 text-[10px] font-extrabold">'+escHtml(p.barcode||'sin código')+'</span><span class="px-2 py-1 rounded-lg bg-indigo-50 text-indigo-600 text-[10px] font-extrabold inline-flex items-center gap-1">'+ic('tag','h-3 w-3')+escHtml(p.cat)+'</span><span class="px-2 py-1 rounded-lg bg-slate-100 text-slate-500 text-[10px] font-extrabold inline-flex items-center gap-1">'+ic('pin','h-3 w-3')+escHtml(p.loc)+'</span><span class="px-2 py-1 rounded-lg bg-emerald-50 text-emerald-600 text-[10px] font-extrabold inline-flex items-center gap-1">'+ic('coins','h-3 w-3')+escHtml(p.pay||'Efectivo')+'</span></div>'
  +'<div class="mt-5 rounded-2xl bg-slate-50 border border-slate-200/70 p-4"><div class="flex items-end justify-between"><div><p class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400">Stock actual</p><p class="text-3xl font-extrabold '+st.txt+'">'+p.stock+' <span class="text-sm font-bold text-slate-400">'+p.unit+'</span></p></div><span class="px-2.5 py-1 rounded-lg text-[10px] font-extrabold '+st.badge+'">'+st.label.toUpperCase()+'</span></div><div class="mt-3 h-2 rounded-full bg-slate-200/80 overflow-hidden"><div class="h-full rounded-full '+st.bar+'" style="width:'+stockPct(p)+'%"></div></div><div class="mt-3 grid grid-cols-3 gap-2 text-center"><div class="rounded-xl bg-white border border-slate-200/70 py-2"><p class="text-[10px] font-bold text-slate-400">Mínimo</p><p class="text-sm font-extrabold text-slate-700 truncate">'+p.min+' '+p.unit+'</p></div><div class="rounded-xl bg-white border border-slate-200/70 py-2"><p class="text-[10px] font-bold text-slate-400">Costo</p><p class="text-sm font-extrabold text-slate-700 truncate">'+money(p.price||0)+'</p></div><div class="rounded-xl bg-white border border-emerald-100 py-2"><p class="text-[10px] font-bold text-emerald-500">P. venta</p><p class="text-sm font-extrabold text-emerald-600 truncate">'+money(sp)+'</p></div></div><p class="mt-2 text-[10px] font-bold text-slate-400 text-center">Valor stock: <b class="text-slate-600">'+money(p.stock*(p.price||0))+'</b> · Ganancia potencial: <b class="text-emerald-600">'+money(p.stock*(sp-(p.price||0)))+'</b></p></div>'
  +'<div class="mt-4 grid grid-cols-2 gap-3"><button data-act="openAdjust" data-id="'+p.id+'" data-type="in" class="flex items-center justify-center gap-2 rounded-2xl bg-emerald-500 py-3.5 text-white text-[13px] font-extrabold active:scale-95 transition">'+ic('arrDown','h-5 w-5')+'Compra</button><button data-act="openAdjust" data-id="'+p.id+'" data-type="out" class="flex items-center justify-center gap-2 rounded-2xl bg-rose-500 py-3.5 text-white text-[13px] font-extrabold active:scale-95 transition">'+ic('arrUp','h-5 w-5')+'Venta</button></div>'
  +'<div class="mt-3 grid grid-cols-2 gap-3"><button data-act="openForm" data-id="'+p.id+'" class="flex items-center justify-center gap-2 rounded-2xl bg-indigo-600 py-3.5 text-white text-[12.5px] font-extrabold active:scale-95 transition">'+ic('pencil','h-4 w-4')+'Editar</button><button data-act="delProduct" data-id="'+p.id+'" class="flex items-center justify-center gap-2 rounded-2xl bg-rose-50 text-rose-500 py-3.5 text-[12.5px] font-extrabold active:scale-95 transition">'+ic('trash','h-4 w-4')+'Eliminar</button></div></div>');
}
function openAdjust(pid,type){
  var p=findProd(pid);
  if(!p)return;
  var st=statusOf(p);
  state.adj={pid:pid,type:type,qty:1};
  state.adjDoc=null;
  var isIn=type==='in';
  var tipoOpts=BUY_TYPES.map(function(t){return '<option value="'+t+'">'+t+'</option>';}).join('');
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl grid place-items-center text-white '+(isIn?'bg-emerald-500':'bg-rose-500')+'">'+(isIn?ic('arrDown','h-5 w-5'):ic('arrUp','h-5 w-5'))+'</div><div><h2 class="text-base font-extrabold text-slate-900">'+(isIn?'Compra de stock':'Nueva venta')+'</h2><p class="text-[11px] font-bold text-slate-400">Ubicación: '+escHtml(p.loc||'Almacén general')+'</p></div></div>'
  +'<div class="mt-4 flex items-center gap-3 rounded-2xl bg-slate-50 border border-slate-200/70 p-3"><img src="'+escAttr(p.img||PLACEHOLDER_IMG)+'" class="h-12 w-12 rounded-xl object-cover bg-slate-100"/><div class="min-w-0"><p class="text-[13px] font-extrabold text-slate-800 truncate">'+escHtml(p.name)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+skuBadge(p.sku)+' · Stock: <b class="'+st.txt+'">'+p.stock+' '+p.unit+'</b></p></div></div>'
  +'<div class="mt-4 flex items-center justify-center gap-4"><button data-adj="minus" class="h-12 w-12 rounded-2xl bg-slate-100 text-slate-600 grid place-items-center active:scale-90 transition">'+ic('minus','h-5 w-5')+'</button><div class="text-center flex-1 max-w-[140px]"><input id="adjQty" type="number" min="1" value="1" class="w-full text-center text-3xl font-extrabold text-slate-900 bg-white border-2 border-slate-200 rounded-xl py-2 focus:border-indigo-400 focus:ring-2 focus:ring-indigo-100"/><p class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mt-1">'+p.unit+'</p></div><button data-adj="plus" class="h-12 w-12 rounded-2xl bg-slate-900 text-white grid place-items-center active:scale-90 transition">'+ic('plus','h-5 w-5')+'</button></div>'
  +'<div class="mt-3 flex justify-center gap-2 flex-wrap">'+[1,5,10,25,50,100].map(function(n){return '<button data-adjchip="'+n+'" class="px-3 py-1.5 rounded-lg bg-slate-100 text-slate-600 text-[11px] font-extrabold active:scale-95 transition">+'+n+'</button>';}).join('')+'</div>'
  +(isIn?'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Tipo de entrada</label><select id="adjTipo" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+tipoOpts+'</select>':'')
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Trabajador *</label><select id="adjWorker" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+workerOptions('',true)+'</select>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago *</label><select id="adjPay" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions('')+'</select>'
  +docBoxHtml('adj','adj')
  +'<input id="adjNote" placeholder="Nota (opcional)…" class="mt-3 w-full rounded-xl border border-slate-200 bg-white px-4 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<p class="mt-3 text-center text-[11.5px] font-bold text-slate-500">Nuevo stock: <b id="adjNew" class="'+(isIn?'text-emerald-600':'text-rose-600')+'">'+(isIn?p.stock+1:Math.max(0,p.stock-1))+'</b> '+p.unit+'</p>'
  +'<p id="adjInfo" class="mt-1 text-center text-[11.5px] font-bold text-slate-500"></p>'
  +'<button data-act="adjConfirm" class="mt-4 w-full rounded-2xl py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition '+(isIn?'bg-emerald-500':'bg-rose-500')+'">Confirmar '+(isIn?'compra':'venta')+'</button></div>');
  var ps=$('#adjPay');
  if(ps)ps.addEventListener('change',function(){updateDocUI('adj',state.adjDoc,'#adjPay');});
  updateDocUI('adj',state.adjDoc,'#adjPay');
  adjUpdateInfo();
  var qi=$('#adjQty');
  if(qi)qi.addEventListener('input',function(e){var v=parseInt(e.target.value,10);if(!isNaN(v)&&v>=1){state.adj.qty=v;adjUpdateInfo();}});
}
function adjUpdate(delta,set){
  var p=findProd(state.adj.pid);
  if(!p)return;
  if(set!=null){state.adj.qty=set;}else{state.adj.qty=Math.max(1,state.adj.qty+delta);}
  if(state.adj.type==='out')state.adj.qty=Math.min(state.adj.qty,Math.max(p.stock,1));
  var qi=$('#adjQty');
  if(qi)qi.value=state.adj.qty;
  adjUpdateInfo();
}
function adjUpdateInfo(){
  if(!state.adj)return;
  var p=findProd(state.adj.pid);
  if(!p)return;
  var newStock=state.adj.type==='in'?p.stock+state.adj.qty:Math.max(0,p.stock-state.adj.qty);
  var an=$('#adjNew');
  if(an)an.textContent=newStock;
  var isIn=state.adj.type==='in';
  var up=isIn?(p.price||0):salePriceOf(p);
  var info=$('#adjInfo');
  if(info){
    var imp=state.adj.qty*up;
    var h=(isIn?'Costo':'P. venta')+': '+money(up)+' c/u · Importe: <b class="text-slate-700">'+money(imp)+'</b>';
    if(!isIn){
      var pr=state.adj.qty*(up-(p.price||0));
      h+=' · Ganancia: <b class="'+(pr>=0?'text-emerald-600':'text-rose-500')+'">'+money(pr)+'</b>';
    }
    info.innerHTML=h;
  }
}
function openEditMov(mid){
  var m=db.movements.find(function(x){return x.id===mid;});
  if(!m)return;
  if(m.type!=='in'&&m.type!=='out'){toast('Este registro no es editable','err');return;}
  state.emov={id:mid,qty:m.qty};
  state.adjDoc=m.payDoc||null;
  var isIn=m.type==='in';
  var p=findProd(m.pid);
  var d=new Date(m.ts);
  openSheet(sheetX()+'<div class="p-6 pb-10"><div class="mt-2 flex items-center gap-3 pr-10"><div class="h-11 w-11 rounded-2xl grid place-items-center text-white '+(isIn?'bg-emerald-500':'bg-rose-500')+'">'+(isIn?ic('arrDown','h-5 w-5'):ic('arrUp','h-5 w-5'))+'</div><div><h2 class="text-base font-extrabold text-slate-900">'+(isIn?'Editar compra':'Editar venta')+'</h2><p class="text-[11px] font-bold text-slate-400">'+d.toLocaleDateString('es-ES')+' · '+d.toLocaleTimeString('es-ES',{hour:'2-digit',minute:'2-digit'})+'</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha *</label><input id="emDate" type="date" value="'+isoDate(m.ts)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<div class="mt-4 flex items-center gap-3 rounded-2xl bg-slate-50 border border-slate-200/70 p-3"><img src="'+escAttr(p?p.img:PLACEHOLDER_IMG)+'" class="h-12 w-12 rounded-xl object-cover bg-slate-100"/><div class="min-w-0"><p class="text-[13px] font-extrabold text-slate-800 truncate">'+escHtml(m.pname)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+(p?skuBadge(p.sku)+' · stock '+p.stock+' '+p.unit:'Producto eliminado')+'</p></div></div>'
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Cantidad</label>'
  +'<div class="flex items-center justify-center gap-4"><button data-emadj="minus" class="h-12 w-12 rounded-2xl bg-slate-100 text-slate-600 grid place-items-center active:scale-90 transition">'+ic('minus','h-5 w-5')+'</button><div class="text-center flex-1 max-w-[140px]"><input id="emQty" type="number" min="1" value="'+m.qty+'" class="w-full text-center text-3xl font-extrabold text-slate-900 bg-white border-2 border-slate-200 rounded-xl py-2 focus:border-indigo-400 focus:ring-2 focus:ring-indigo-100"/><p class="text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mt-1">'+movUnit(m)+'</p></div><button data-emadj="plus" class="h-12 w-12 rounded-2xl bg-slate-900 text-white grid place-items-center active:scale-90 transition">'+ic('plus','h-5 w-5')+'</button></div>'
  +'<div class="mt-4 grid grid-cols-2 gap-2"><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Precio ($)</label><input id="emPrice" type="number" min="0" step="0.01" value="'+(m.pprice!=null?m.pprice:0)+'" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-bold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Trabajador *</label><select id="emWorker" class="w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+workerOptions(m.user,true)+'</select></div></div>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Forma de pago *</label><select id="emPay" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+payOptions(m.pay||'')+'</select>'
  +docBoxHtml('adj','adj')
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Nota</label><input id="emNote" value="'+escAttr(m.note||'')+'" class="w-full rounded-xl border border-slate-200 bg-white px-4 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/>'
  +'<p id="emInfo" class="mt-3 text-center text-[11.5px] font-bold text-slate-500"></p>'
  +'<button data-act="emSave" class="mt-4 w-full flex items-center justify-center gap-2 rounded-2xl bg-indigo-600 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">'+ic('check','h-5 w-5')+'Guardar cambios</button>'
  +'<button data-act="emDelete" class="mt-2.5 w-full flex items-center justify-center gap-2 rounded-2xl bg-rose-50 py-3.5 text-rose-500 text-[13px] font-extrabold active:scale-95 transition">'+ic('trash','h-4 w-4')+'Eliminar registro</button></div>');
  var prI=$('#emPrice');if(prI)prI.addEventListener('input',emUpdateInfo);
  var ps=$('#emPay');if(ps)ps.addEventListener('change',function(){updateDocUI('adj',state.adjDoc,'#emPay');});
  updateDocUI('adj',state.adjDoc,'#emPay');
  emUpdateInfo();
  var qi=$('#emQty');
  if(qi)qi.addEventListener('input',function(e){var v=parseInt(e.target.value,10);if(!isNaN(v)&&v>=1){state.emov.qty=v;emUpdateInfo();}});
}
function emUpdateQty(d){
  if(!state.emov)return;
  state.emov.qty=Math.max(1,state.emov.qty+d);
  var qi=$('#emQty');
  if(qi)qi.value=state.emov.qty;
  emUpdateInfo();
}
function emUpdateInfo(){
  if(!state.emov)return;
  var m=db.movements.find(function(x){return x.id===state.emov.id;});
  var el=$('#emInfo');
  if(!m||!el)return;
  var pe=$('#emPrice');
  var pr=(pe&&pe.value!=='')?(parseFloat(pe.value)||0):movPrice(m);
  var imp=state.emov.qty*pr;
  var h='Importe: <b class="text-slate-700">'+money(imp)+'</b>';
  if(m.type==='out'){
    var c=movCost(m);
    var pf=state.emov.qty*(pr-c);
    h+=' · Ganancia: <b class="'+(pf>=0?'text-emerald-600':'text-rose-500')+'">'+money(pf)+'</b>';
  }
  el.innerHTML=h;
}
function openPicker(mode){
  state.pickerMode=mode;
  function rows(q){
    return db.products.filter(function(p){return !q||p.name.toLowerCase().indexOf(q)>=0||p.sku.toLowerCase().indexOf(q)>=0||(p.barcode||'').indexOf(q)>=0;}).map(function(p){
      var stt=statusOf(p);
      return '<button data-act="pick" data-id="'+p.id+'" class="w-full flex items-center gap-3 py-3 text-left active:bg-slate-50 rounded-xl px-2 transition"><img src="'+escAttr(p.img||PLACEHOLDER_IMG)+'" class="h-11 w-11 rounded-xl object-cover bg-slate-100"/><div class="flex-1 min-w-0"><p class="text-[13px] font-extrabold text-slate-800 truncate">'+escHtml(p.name)+'</p><p class="text-[10.5px] font-bold text-slate-400 truncate">'+skuBadge(p.sku)+' · '+money(salePriceOf(p))+'/'+p.unit+'</p></div><span class="text-[12px] font-extrabold '+stt.txt+'">'+p.stock+' '+p.unit+'</span><span class="text-slate-300 h-4 w-4">'+ic('chevR','h-4 w-4')+'</span></button>';
    }).join('');
  }
  openSheet(sheetX()+'<div class="p-6 pb-8"><div class="mt-2 flex items-center justify-between gap-2 pr-10"><h2 class="text-[15px] font-extrabold text-slate-900">'+(mode==='out'?'Nueva venta · elige producto':'Nueva compra · elige producto')+'</h2><div class="flex gap-2 flex-none"><button data-act="scanBarcode" data-mode="picker" class="h-10 w-10 rounded-xl bg-indigo-50 text-indigo-600 grid place-items-center active:scale-95 transition">'+ic('scan','h-5 w-5')+'</button><button data-act="qaNew" class="h-10 w-10 rounded-xl bg-slate-900 text-white grid place-items-center active:scale-95 transition">'+ic('plus','h-5 w-5')+'</button></div></div><div class="mt-3 relative"><span class="pointer-events-none absolute left-3.5 h-5 w-5 text-slate-400" style="top:50%;transform:translateY(-50%)">'+ic('search','h-5 w-5')+'</span><input id="pkSearch" placeholder="Nombre, SKU o código…" class="w-full rounded-xl bg-slate-50 border border-slate-200 pl-11 pr-4 py-3 text-[13px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div id="pkList" class="mt-2 divide-y divide-slate-100 max-h-[45vh] overflow-y-auto no-scrollbar">'+rows('')+'</div></div>');
  $('#pkSearch').addEventListener('input',function(e){$('#pkList').innerHTML=rows(e.target.value.toLowerCase());});
}
/* ═══════ FORMULARIO PRODUCTO: edición parcial (Stock, Mín, Costo, Venta, Categoría) ═══════ */
function openForm(pid,barcodePre){
  var p=pid?findProd(pid):null;
  var edit=!!p;
  state.formImg=(p&&p.img)?p.img:PLACEHOLDER_IMG;
  var fc=db.categories.slice();
  if(p&&fc.indexOf(p.cat)<0)fc.push(p.cat);
  var fechaVal=isoDate(p?(p.created||Date.now()):Date.now());
  var OK='w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-800 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition';
  var DIS='w-full rounded-xl border border-slate-200 bg-slate-200 px-3.5 py-3 text-[13px] font-bold text-slate-500 cursor-not-allowed';
  openSheet(sheetX()+'<div class="p-6 pb-10"><h2 class="mt-2 text-base font-extrabold text-slate-900 pr-10">'+(edit?'Editar producto':'Nuevo producto')+'</h2>'
  +(edit?'<p class="mt-1 text-[10.5px] font-bold text-slate-400">Solo puedes modificar: <b class="text-emerald-600">Stock, Mínimo, Costo, Precio de venta y Categoría</b>. Los campos grises no son editables.</p>':'')
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Fecha de alta '+(edit?'(no editable)':'*')+'</label><input id="fDate" type="date" value="'+fechaVal+'" '+(edit?'disabled':'')+' class="'+(edit?DIS:'w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-bold text-slate-800 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition')+'"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-amber-600 mb-1.5">🔑 SKU · llave maestra (automático, no editable)</label>'
  +'<input id="fSku" value="'+(p?escAttr(p.sku):'')+'" readonly placeholder="Se genera automáticamente (WT-…)" class="w-full rounded-xl border border-amber-200 bg-amber-50 px-3.5 py-3 text-[13px] font-extrabold tracking-wider text-amber-700 cursor-not-allowed"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Imagen del producto</label>'
  +'<div class="flex items-center gap-3"><img id="fImgPrev" src="'+escAttr(state.formImg)+'" class="h-20 w-20 flex-none rounded-2xl object-cover bg-slate-100 border border-slate-200/60"/>'
  +(edit?'<p class="flex-1 text-[10.5px] font-bold text-slate-400 bg-slate-100 rounded-xl px-3 py-3">La imagen no se edita aquí</p>'
      :'<div class="flex-1 grid grid-cols-2 gap-2"><button data-act="imgGallery" class="flex flex-col items-center gap-1 rounded-xl bg-indigo-50 border border-indigo-100 py-2.5 text-indigo-600 text-[10.5px] font-extrabold active:scale-95 transition">'+ic('image','h-5 w-5')+'Buscar</button><button data-act="imgCamera" class="flex flex-col items-center gap-1 rounded-xl bg-slate-900 py-2.5 text-white text-[10.5px] font-extrabold active:scale-95 transition">'+ic('camera','h-5 w-5')+'Foto</button></div>')
  +'</div>'
  +(edit?'':'<button data-act="imgRemove" class="mt-1.5 text-[10.5px] font-extrabold text-slate-400 active:text-rose-500 transition">Quitar imagen</button>')
  +'<label class="mt-4 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Nombre '+(edit?'(no editable)':'*')+'</label><input id="fName" value="'+(p?escAttr(p.name):'')+'" '+(edit?'disabled':'')+' placeholder="Ej. Jugo de naranja 1 L" class="'+(edit?DIS:OK)+'"/>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Código de barras '+(edit?'(no editable)':'')+'</label>'
  +(edit
    ?'<input id="fBarcode" value="'+escAttr(p.barcode||'')+'" disabled class="'+DIS+'"/>'
    :'<div class="flex gap-2"><input id="fBarcode" value="'+escAttr(barcodePre||'')+'" placeholder="Escanea o escribe" class="flex-1 min-w-0 rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/><button data-act="scanBarcode" data-mode="form" class="flex-none h-11 w-11 rounded-xl bg-indigo-600 text-white grid place-items-center active:scale-95 transition">'+ic('scan','h-5 w-5')+'</button><button data-act="genBarcode" class="flex-none h-11 w-11 rounded-xl bg-slate-100 text-slate-500 grid place-items-center active:scale-95 transition">'+ic('spark','h-4 w-4')+'</button></div>')
  +'<div class="mt-3 grid grid-cols-2 gap-3"><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-600 mb-1.5">Categoría ✓</label><select id="fCat" class="w-full rounded-xl border border-emerald-200 bg-emerald-50/40 px-3 py-3 text-[12.5px] font-semibold text-slate-700 focus:border-emerald-400 focus:ring-4 focus:ring-emerald-100 transition">'+fc.map(function(c){return '<option '+(p&&p.cat===c?'selected':'')+'>'+escHtml(c)+'</option>';}).join('')+'<option value="__new__">➕ Nueva…</option></select><input id="fCatNew" placeholder="Nueva categoría" maxlength="24" class="hidden mt-2 w-full rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-[12px] font-semibold focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition"/></div><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Unidad '+(edit?'(no editable)':'')+'</label><select id="fUnit" '+(edit?'disabled':'')+' class="'+(edit?'w-full rounded-xl border border-slate-200 bg-slate-200 px-3 py-3 text-[12.5px] font-bold text-slate-500 cursor-not-allowed':'w-full rounded-xl border border-slate-200 bg-white px-3 py-3 text-[12.5px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition')+'">'+UNITS.map(function(u){return '<option '+((p?p.unit:'ud')===u?'selected':'')+'>'+u+'</option>';}).join('')+'</select></div></div>'
  +'<div class="mt-3 grid grid-cols-2 gap-2"><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-600 mb-1.5">Stock ✓</label><input id="fStock" type="number" min="0" value="'+(p?p.stock:0)+'" class="w-full rounded-xl border border-emerald-200 bg-emerald-50/40 px-3 py-3 text-[13px] font-bold focus:border-emerald-400 focus:ring-4 focus:ring-emerald-100 transition"/></div><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-600 mb-1.5">Mínimo ✓</label><input id="fMin" type="number" min="0" value="'+(p?p.min:5)+'" class="w-full rounded-xl border border-emerald-200 bg-emerald-50/40 px-3 py-3 text-[13px] font-bold focus:border-emerald-400 focus:ring-4 focus:ring-emerald-100 transition"/></div></div>'
  +'<div class="mt-3 grid grid-cols-2 gap-2"><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-600 mb-1.5">Costo ($) ✓</label><input id="fPrice" type="number" min="0" step="0.01" value="'+(p?(p.price||0):'')+'" placeholder="0.00" class="w-full rounded-xl border border-emerald-200 bg-emerald-50/40 px-3 py-3 text-[13px] font-bold focus:border-emerald-400 focus:ring-4 focus:ring-emerald-100 transition"/></div><div><label class="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-600 mb-1.5">Precio venta ($) ✓</label><input id="fSale" type="number" min="0" step="0.01" value="'+(p?(p.sale!=null&&p.sale>0?p.sale:''):'')+'" placeholder="0.00" class="w-full rounded-xl border border-emerald-200 bg-emerald-50/40 px-3 py-3 text-[13px] font-bold focus:border-emerald-400 focus:ring-4 focus:ring-emerald-100 transition"/></div></div>'
  +'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Ubicación '+(edit?'(no editable)':'*')+'</label><select id="fLoc" '+(edit?'disabled':'')+' class="'+(edit?'w-full rounded-xl border border-slate-200 bg-slate-200 px-3.5 py-3 text-[13px] font-bold text-slate-500 cursor-not-allowed':'w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition')+'">'+allLocations().map(function(l){return '<option value="'+escAttr(l)+'" '+(p&&p.loc===l?'selected':'')+'>'+escHtml(l)+'</option>';}).join('')+'</select>'
  +(edit?'':'<label class="mt-3 block text-[10px] font-extrabold uppercase tracking-widest text-slate-400 mb-1.5">Trabajador que registra *</label><select id="fWorker" class="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-3 text-[13px] font-semibold text-slate-700 focus:border-indigo-400 focus:ring-4 focus:ring-indigo-100 transition">'+workerOptions('',true)+'</select>')
  +'<button data-act="saveForm" data-id="'+(p?p.id:'')+'" class="mt-5 w-full rounded-2xl bg-indigo-600 py-4 text-white text-[14px] font-extrabold active:scale-[.98] transition">'+(edit?'Guardar cambios':'Añadir al inventario')+'</button></div>');
  var fce=$('#fCat');
  if(fce)fce.addEventListener('change',function(ev){var nc=$('#fCatNew');if(nc)nc.classList.toggle('hidden',ev.target.value!=='__new__');});
}
function toast(msg,type){
  type=type||'ok';
  var c={ok:['bg-emerald-500','✓'],err:['bg-rose-500','!'],info:['bg-slate-800','i']}[type];
  var el=document.createElement('div');
  el.className='toast pointer-events-auto max-w-full flex items-center gap-2.5 rounded-2xl px-4 py-3 text-white text-[12.5px] font-extrabold shadow-xl '+c[0];
  el.innerHTML='<span class="h-5 w-5 flex-none rounded-full bg-white/25 grid place-items-center text-[11px]">'+c[1]+'</span><span class="min-w-0">'+msg+'</span>';
  $('#toasts').appendChild(el);
  setTimeout(function(){el.style.transition='all .3s';el.style.opacity='0';el.style.transform='translateY(-10px)';setTimeout(function(){if(el.parentNode)el.parentNode.removeChild(el);},300);},2600);
}
function openConfirm(title,msg,cb,danger){
  $('#confirmTitle').textContent=title;
  $('#confirmMsg').textContent=msg;
  var icn=$('#confirmIcon');
  icn.classList.toggle('bg-rose-50',!!danger);
  icn.classList.toggle('text-rose-500',!!danger);
  icn.classList.toggle('bg-indigo-50',!danger);
  icn.classList.toggle('text-indigo-500',!danger);
  icn.dataset.ic=danger?'alert':'upload';
  injectIcons(icn);
  var y=$('#confirmBox [data-act="confirmYes"]');
  y.classList.toggle('bg-rose-500',!!danger);
  y.classList.toggle('bg-indigo-600',!danger);
  state.confirmCb=cb;
  if(!$('#confirmBox').classList.contains('show'))pushOverlay();
  $('#confirmBox').classList.add('show');
}
function hideConfirm(){$('#confirmBox').classList.remove('show');}
function safeRender(fn){try{fn();}catch(err){toast('Error en pantalla: '+err.message,'err');}}
function renderAll(){
  safeRender(renderHome);safeRender(renderCash);safeRender(renderInv);safeRender(renderMermas);safeRender(renderExpenses);safeRender(renderRep);safeRender(renderMov);safeRender(renderEmp);safeRender(renderAlerts);
  var n=lowList().length;
  var b=$('#navBadge');
  b.textContent=n;
  b.classList.toggle('hidden',!n);
}
function goTab(t){
  state.tab=t;
  ['home','caja','inv','mer','exp','rep','mov','emp','alerts'].forEach(function(s){$('#scr-'+s).classList.toggle('hidden',s!==t);});
  var scr=$('#scr-'+t);
  scr.classList.remove('scr');
  void scr.offsetWidth;
  scr.classList.add('scr');
  $$('.navbtn').forEach(function(b){b.classList.toggle('active',b.dataset.tab===t);});
  scr.scrollTop=0;
}
var overlayDepth=0,suppressPop=false;
function pushOverlay(){try{history.pushState({ov:true},'');overlayDepth++;}catch(e){}}
function consumeOverlay(){if(overlayDepth>0){overlayDepth--;suppressPop=true;try{history.back();}catch(e){}}}
window.addEventListener('popstate',function(){
  if(suppressPop){suppressPop=false;return;}
  if(overlayDepth>0)overlayDepth--;
  if($('#confirmBox').classList.contains('show')){hideConfirm();state.confirmCb=null;}
  else if($('#sheet').classList.contains('open')){$('#backdrop').classList.remove('show');$('#sheet').classList.remove('open');}
});
document.addEventListener('keydown',function(e){
  if(e.key!=='Escape')return;
  if($('#scannerModal').classList.contains('show')){closeScanner();return;}
  if($('#confirmBox').classList.contains('show')){hideConfirm();state.confirmCb=null;consumeOverlay();return;}
  if($('#sheet').classList.contains('open')){closeSheet();}
});
document.addEventListener('change',function(e){
  var inp=e.target.closest?e.target.closest('input[data-catname]'):null;
  if(!inp)return;
  renameCategory(inp.dataset.catname,inp.value.trim());
});
$('#docCaptureInput').addEventListener('change',function(e){
  var f=e.target.files[0];
  e.target.value='';
  if(!f)return;
  var target=state.docTarget||'adj';
  processImageFile(f,function(url){
    var doc={name:'wildtoo_'+Date.now()+'.jpg',data:url};
    if(target==='emp'){state.empDoc=doc;updateDocUI('emp',state.empDoc,'#empPay');}
    else{state.adjDoc=doc;updateDocUI('adj',state.adjDoc,$('#emPay')?'#emPay':'#adjPay');}
    toast('Documento guardado en la app');
  });
});
['#imgGalleryInput','#imgCameraInput'].forEach(function(sel){
  var inp=$(sel);
  if(!inp)return;
  inp.addEventListener('change',function(e){
    var f=e.target.files[0];
    if(!f)return;
    processImageFile(f,function(url){
      state.formImg=url;
      var pv=$('#fImgPrev');
      if(pv)pv.src=url;
      toast('Imagen cargada');
    });
    e.target.value='';
  });
});
$('#fileInput').addEventListener('change',function(e){
  var f=e.target.files[0];
  if(!f)return;
  var r=new FileReader();
  r.onload=function(ev){
    try{
      var d=JSON.parse(ev.target.result);
      if(!d||!Array.isArray(d.products)||!Array.isArray(d.movements))throw new Error('x');
      normalizeDb(d);
      openConfirm('Restaurar respaldo','Se reemplazarán los datos actuales ('+d.products.length+' productos). ¿Continuar?',function(){db=d;save();renderAll();toast('Respaldo restaurado');});
    }catch(err){toast('Archivo no válido','err');}
  };
  r.readAsText(f);
  e.target.value='';
});
$('#csvInput').addEventListener('change',function(e){
  var f=e.target.files[0];
  if(!f)return;
  var mode=state.importMode||'buy';
  readFileRows(f,function(rows){
    try{
      if(mode==='buy'){
        var plan=processBuyRows(rows);
        if(!plan.adds.length&&!plan.news.length&&!plan.errors.length){toast('Archivo vacío','err');}
        else{openBuyPreview(plan);}
      }else{
        var res=processSaleRows(rows);
        if(!res.valid.length&&!res.errors.length){toast('Archivo vacío','err');}
        else{openSalePreview(res);}
      }
    }catch(err){toast('Error procesando archivo: '+err.message,'err');}
  });
  e.target.value='';
});
function startScanner(callback){
  state.scannerCallback=callback;
  $('#scannerModal').classList.add('show');
  setTimeout(function(){
    try{
      if(typeof Html5Qrcode==='undefined'){toast('Librería de escaneo no cargada (¿sin internet?)','err');closeScanner();return;}
      if(html5Qr){try{html5Qr.clear();}catch(e){}html5Qr=null;}
      html5Qr=new Html5Qrcode('reader');
      html5Qr.start(
        {facingMode:'environment'},
        {fps:10,qrbox:{width:250,height:150}},
        function(decodedText){
          var cb=state.scannerCallback;
          state.scannerCallback=null;
          closeScanner();
          if(cb)cb(decodedText);
        },
        function(){}
      ).catch(function(err){
        toast('No se pudo abrir la cámara. Revisa los permisos.','err');
        closeScanner();
      });
    }catch(err){
      toast('Error del escáner: '+err.message,'err');
      closeScanner();
    }
  },250);
}
function closeScanner(){
  if(html5Qr){
    var sc=html5Qr;
    html5Qr=null;
    try{sc.stop().then(function(){try{sc.clear();}catch(e){}}).catch(function(){try{sc.clear();}catch(e){}});}catch(e){}
  }
  $('#scannerModal').classList.remove('show');
}
function handleScannedCode(code,mode){
  var prod=db.products.find(function(p){return (p.barcode||'')===code||p.sku===code;});
  if(mode==='form'){
    var fb=$('#fBarcode');
    if(fb)fb.value=code;
    toast('Código escaneado: '+code);
    return;
  }
  if(!prod){
    if(mode==='sale'||mode==='picker'){
      toast('Código no encontrado: '+code,'err');
    }else{
      openConfirm('Producto no encontrado','El código '+code+' no existe. ¿Crear producto nuevo con este código?',function(){closeSheet();openForm(null,code);});
    }
    return;
  }
  state.flashPid=prod.id;
  if(mode==='sale'||(mode==='picker'&&state.pickerMode==='out')){
    if(prod.stock<=0){toast('Sin stock: '+prod.name,'err');openDetail(prod.id);return;}
    openAdjust(prod.id,'out');
  }else if(mode==='picker'){
    openAdjust(prod.id,'in');
  }else{
    openDetail(prod.id);
  }
  toast('✓ '+prod.name);
}
document.addEventListener('click',function(e){
  var tb=e.target.closest('[data-tab]');
  if(tb){goTab(tb.dataset.tab);return;}
  var ab=e.target.closest('[data-adj]');
  if(ab){adjUpdate(ab.dataset.adj==='plus'?1:-1,null);return;}
  var ac=e.target.closest('[data-adjchip]');
  if(ac){adjUpdate(0,parseInt(ac.dataset.adjchip,10));return;}
  var eb=e.target.closest('[data-emadj]');
  if(eb){emUpdateQty(eb.dataset.emadj==='plus'?1:-1);return;}
  var rv=e.target.closest('[data-repview]');
  if(rv){state.repView=rv.dataset.repview;renderRep();return;}
  var el=e.target.closest('[data-act]');
  if(!el)return;
  var act=el.dataset.act,id=el.dataset.id,mode=el.dataset.mode;
  switch(act){
    case 'confirmYes':
      hideConfirm();consumeOverlay();
      if(state.confirmCb){var cby=state.confirmCb;state.confirmCb=null;cby();}
      break;
    case 'confirmNo':
      hideConfirm();consumeOverlay();state.confirmCb=null;
      break;
    case 'closeSheet':closeSheet();break;
    case 'closeScanner':closeScanner();break;
    case 'scanBarcode':
      startScanner(function(code){handleScannedCode(code,mode);});
      break;
    case 'goAlerts':goTab('alerts');break;
    case 'qaIn':openPicker('in');break;
    case 'qaOut':openPicker('out');break;
    case 'qaNew':openForm(null);break;
    case 'pick':{
      var pp=findProd(id);
      if(pp){
        state.flashPid=pp.id;
        if(state.pickerMode==='out'&&pp.stock<=0){toast('Sin stock: '+pp.name,'err');}
        openAdjust(pp.id,state.pickerMode==='out'?'out':'in');
      }
      break;
    }
    case 'openDetail':openDetail(id);break;
    case 'openAdjust':openAdjust(id,el.dataset.type);break;
    case 'adjConfirm':{
      if(!state.adj)break;
      var padj=findProd(state.adj.pid);
      if(!padj)break;
      var qtyA=state.adj.qty;
      var userA=$('#adjWorker')?$('#adjWorker').value:'';
      var payA=$('#adjPay')?$('#adjPay').value:'';
      var noteA=$('#adjNote')?$('#adjNote').value.trim():'';
      var tipoA=$('#adjTipo')?$('#adjTipo').value:'';
      if(!userA){toast('Selecciona el trabajador','err');break;}
      if(!payA){toast('Selecciona la forma de pago','err');break;}
      if(payA!=='Efectivo'&&!state.adjDoc){toast('Toma la foto del documento ('+payA+')','err');break;}
      if(state.adj.type==='out'&&qtyA>padj.stock){toast('Stock insuficiente','err');break;}
      var priceA=state.adj.type==='in'?(padj.price||0):salePriceOf(padj);
      if(state.adj.type==='in'){padj.stock+=qtyA;}else{padj.stock=Math.max(0,padj.stock-qtyA);}
      var mvType=state.adj.type;
      var notaFinal=(tipoA?tipoA+(noteA?' · '+noteA:''):noteA);
      db.movements.push({id:uid(),pid:padj.id,pname:padj.name,type:mvType,qty:qtyA,pprice:priceA,note:notaFinal,user:userA,pay:payA,payDoc:(payA==='Efectivo')?null:state.adjDoc,ts:Date.now(),loc:padj.loc||'Almacén general'});
      db.movements.sort(function(a,b){return b.ts-a.ts;});
      state.flashPid=padj.id;
      state.adj=null;state.adjDoc=null;
      save();renderAll();closeSheet();
      toast((mvType==='in'?'Compra: +':'Venta: −')+qtyA+' '+padj.unit+' · '+padj.name);
      break;
    }
    case 'editMov':openEditMov(id);break;
    case 'emSave':{
      var m=state.emov?db.movements.find(function(x){return x.id===state.emov.id;}):null;
      if(!m)break;
      var dv=$('#emDate')?$('#emDate').value:isoDate(m.ts);
      var ts=new Date(dv+'T12:00:00').getTime()||m.ts;
      var nq=Math.max(1,state.emov.qty);
      var np=Math.max(0,parseFloat(($('#emPrice')?$('#emPrice').value:''))||0);
      var user=$('#emWorker')?$('#emWorker').value:'';
      var pay=$('#emPay')?$('#emPay').value:'';
      if(!user){toast('Selecciona el trabajador','err');break;}
      if(!pay){toast('Selecciona la forma de pago','err');break;}
      if(pay!=='Efectivo'&&!state.adjDoc){toast('Toma la foto del documento ('+pay+')','err');break;}
      var p=findProd(m.pid);
      if(p){
        if(m.type==='in'){p.stock-=m.qty;}else{p.stock+=m.qty;}
        if(p.stock<0)p.stock=0;
        if(m.type==='in'){p.stock+=nq;}else{p.stock=Math.max(0,p.stock-nq);}
      }
      m.qty=nq;m.pprice=np;
      m.note=($('#emNote')&&$('#emNote').value.trim())||'';
      m.user=user;m.pay=pay;m.ts=ts;
      m.payDoc=(pay==='Efectivo')?null:(state.adjDoc||null);
      state.emov=null;state.adjDoc=null;
      save();renderAll();closeSheet();
      toast('Registro actualizado');
      break;
    }
    case 'emDelete':{
      var m2=state.emov?db.movements.find(function(x){return x.id===state.emov.id;}):null;
      if(!m2)break;
      openConfirm('¿Eliminar registro?','Se revertirá su efecto en el stock.',function(){
        var p2=findProd(m2.pid);
        if(p2){if(m2.type==='in'){p2.stock=Math.max(0,p2.stock-m2.qty);}else{p2.stock+=m2.qty;}}
        db.movements=db.movements.filter(function(x){return x.id!==m2.id;});
        state.emov=null;state.adjDoc=null;
        save();renderAll();closeSheet();
        toast('Registro eliminado','info');
      },true);
      break;
    }
    case 'genBarcode':{var fb2=$('#fBarcode');if(fb2&&!fb2.disabled){fb2.value=genBarcode();toast('Código EAN-13 generado');}break;}
    case 'imgGallery':$('#imgGalleryInput').click();break;
    case 'imgCamera':$('#imgCameraInput').click();break;
    case 'imgRemove':{
      state.formImg=PLACEHOLDER_IMG;
      var pv2=$('#fImgPrev');
      if(pv2)pv2.src=PLACEHOLDER_IMG;
      break;
    }
    case 'takeDocPhoto':state.docTarget=el.dataset.t||'adj';$('#docCaptureInput').click();break;
    case 'clearDates':state.movFrom='';state.movTo='';renderMov();break;
    case 'clearInvDates':state.invFrom='';state.invTo='';renderInv();break;
    case 'clearMerDates':state.merFrom='';state.merTo='';state.merReason='Todos';state.merLocation='Todos';renderMermas();break;
    case 'clearExpDates':state.expFrom='';state.expTo='';state.expCategory='Todos';state.expLocation='Todos';state.expPay='Todos';renderExpenses();break;
    case 'clearCashDates':state.cashFrom='';state.cashTo='';state.cashPay='Todos';renderCash();break;
    case 'clearRepDates':state.repDateFrom='';state.repDateTo='';renderRep();break;
    /* ═══ EXPORTACIONES EXCEL / PDF (CSV eliminado) ═══ */
    case 'expProdXls':exportProducts('xlsx',filteredProducts().length?filteredProducts():null);break;
    case 'expProdPdf':exportProducts('pdf',filteredProducts().length?filteredProducts():null);break;
    case 'expLowXls':exportLow('xlsx');break;
    case 'expLowPdf':exportLow('pdf');break;
    case 'expCashXls':exportCash('xlsx');break;
    case 'expCashPdf':exportCash('pdf');break;
    case 'expMerXls':exportMermas('xlsx');break;
    case 'expMerPdf':exportMermas('pdf');break;
    case 'expExpXls':exportExpenses('xlsx');break;
    case 'expExpPdf':exportExpenses('pdf');break;
    case 'expEmpXls':exportEmps('xlsx');break;
    case 'expEmpPdf':exportEmps('pdf');break;
    case 'expBuyXls':exportInvUnified('xlsx');break;
    case 'expBuyPdf':exportInvUnified('pdf');break;
    case 'expSalesXls':exportSalesRange('xlsx');break;
    case 'expSalesPdf':exportSalesRange('pdf');break;
    case 'expRepXls':exportReport('xlsx');break;
    case 'expRepPdf':exportReport('pdf');break;
    case 'exportDay':exportDayXlsx(el.dataset.day);break;
    /* ═══ IMPORTACIONES ═══ */
    case 'openImportBuy':openImportSheet('buy');break;
    case 'openImportSell':openImportSheet('sale');break;
    case 'pickCsv':$('#csvInput').click();break;
    case 'csvTemplate':downloadTemplate();break;
    case 'confirmImport':applyImport();break;
    case 'dupAddAll':{var c3=state.dupChoice;if(c3)applySalePlan(c3.fresh.concat(c3.dups));break;}
    case 'dupSkip':{var c4=state.dupChoice;if(c4)applySalePlan(c4.fresh);break;}
    case 'dupBack':if(state.importPlan&&state.importPlan.mode==='sale')openSalePreview(state.importPlan.res);break;
    case 'openCats':openCatsSheet(false);break;
    case 'addCat':tryAddCategory();break;
    case 'saveCatRow':{
      var ci=parseInt(el.dataset.i,10);
      var inp=$('#catInp_'+ci);
      if(inp)renameCategory(inp.dataset.catname,inp.value.trim());
      break;
    }
    case 'delCat':{
      var cc=el.dataset.cat;
      var used=db.products.filter(function(p){return p.cat===cc;}).length;
      if(used){toast('No se puede eliminar: '+used+' productos la usan','err');break;}
      openConfirm('¿Eliminar categoría?','Se eliminará "'+cc+'".',function(){
        db.categories=db.categories.filter(function(x){return x!==cc;});
        if(state.invCat===cc)state.invCat='Todos';
        if(state.repCat===cc)state.repCat='Todos';
        save();renderAll();openCatsSheet(false);
        toast('Categoría eliminada','info');
      },true);
      break;
    }
    case 'delProduct':{
      var p3=findProd(id);
      if(!p3)break;
      openConfirm('¿Eliminar producto?','Se eliminará "'+p3.name+'" del inventario.',function(){
        db.products=db.products.filter(function(x){return x.id!==id;});
        db.movements.push({id:uid(),pid:id,pname:p3.name,type:'del',qty:0,pprice:0,note:'Producto eliminado',user:'',pay:'',payDoc:null,ts:Date.now(),loc:p3.loc||''});
        save();renderAll();closeSheet();
        toast('Producto eliminado','info');
      },true);
      break;
    }
    case 'exportBackup':exportBackup();break;
    case 'importBackup':$('#fileInput').click();break;
    case 'addCash':openAddCash();break;
    case 'saveCash':{
      var amount=parseFloat($('#cashAmount').value);
      var payC=$('#cashPaySel').value;
      var desc=$('#cashDesc').value.trim();
      var dvC=$('#cashDate')?$('#cashDate').value:isoDate(Date.now());
      var tsC=new Date(dvC+'T12:00:00').getTime()||Date.now();
      if(!amount||amount<=0){toast('El importe debe ser mayor que 0','err');break;}
      if(!payC){toast('Selecciona la forma de pago','err');break;}
      if(!db.cashIns)db.cashIns=[];
      db.cashIns.unshift({id:uid(),amount:amount,pay:payC,description:desc,ts:tsC});
      save();renderAll();closeSheet();
      toast('Entrada de efectivo: +'+money(amount)+' · '+payC);
      break;
    }
    case 'editCash':openEditCash(id);break;
    case 'saveEditCash':{
      var xc=(db.cashIns||[]).find(function(v){return v.id===id;});
      if(!xc)break;
      var amount2=parseFloat($('#ecAmount').value);
      var pay2=$('#ecPay').value;
      var desc2=$('#ecDesc').value.trim();
      var dv2=$('#ecDate').value;
      var ts2=new Date(dv2+'T12:00:00').getTime()||xc.ts;
      if(!amount2||amount2<=0){toast('El importe debe ser mayor que 0','err');break;}
      if(!pay2){toast('Selecciona la forma de pago','err');break;}
      xc.amount=amount2;xc.pay=pay2;xc.description=desc2;xc.ts=ts2;
      save();renderAll();closeSheet();
      toast('Entrada de efectivo actualizada');
      break;
    }
    case 'delCash':{
      var x2=(db.cashIns||[]).find(function(v){return v.id===id;});
      if(!x2)break;
      openConfirm('¿Eliminar entrada?','Se eliminará la entrada de '+money(x2.amount||0)+'.',function(){
        db.cashIns=(db.cashIns||[]).filter(function(v){return v.id!==id;});
        save();renderAll();closeSheet();
        toast('Entrada eliminada','info');
      },true);
      break;
    }
    case 'addMerma':openAddMerma();break;
    case 'saveMerma':{
      var pid=$('#merProd').value;
      var qty=parseInt($('#merQty').value,10);
      var reason=$('#merReason').value;
      var loc=$('#merLocation').value;
      var note=$('#merNote').value.trim();
      var dvM=$('#merDate').value;
      var tsM=new Date(dvM+'T12:00:00').getTime()||Date.now();
      if(!pid){toast('Selecciona un producto','err');break;}
      if(!qty||qty<=0){toast('Cantidad debe ser > 0','err');break;}
      if(!reason){toast('Selecciona el motivo','err');break;}
      if(!loc){toast('Selecciona la ubicación','err');break;}
      var prod=findProd(pid);
      if(!prod){toast('Producto no encontrado','err');break;}
      if(qty>prod.stock){toast('Stock insuficiente','err');break;}
      prod.stock-=qty;
      if(!db.mermas)db.mermas=[];
      db.mermas.unshift({id:uid(),pid:prod.id,pname:prod.name,qty:qty,reason:reason,location:loc,pprice:prod.price||0,note:note,ts:tsM});
      save();renderAll();closeSheet();
      toast('Merma: −'+qty+' '+prod.unit+' · Gasto '+money(qty*(prod.price||0)),'info');
      break;
    }
    case 'editMerma':openEditMerma(id);break;
    case 'saveEditMerma':{
      var mm=(db.mermas||[]).find(function(v){return v.id===id;});
      if(!mm)break;
      var pid2=$('#emMProd').value;
      var qty2=parseInt($('#emMQty').value,10);
      var reason2=$('#emMReason').value;
      var loc2=$('#emMLoc').value;
      var note2=$('#emMNote').value.trim();
      var dvM2=$('#emMDate').value;
      var tsM2=new Date(dvM2+'T12:00:00').getTime()||mm.ts;
      if(!pid2){toast('Selecciona un producto','err');break;}
      if(!qty2||qty2<=0){toast('Cantidad debe ser > 0','err');break;}
      if(!reason2){toast('Selecciona el motivo','err');break;}
      if(!loc2){toast('Selecciona la ubicación','err');break;}
      var oldProd=findProd(mm.pid);
      var newProd=findProd(pid2);
      if(!newProd){toast('Producto no encontrado','err');break;}
      if(oldProd)oldProd.stock+=mm.qty;
      if(qty2>newProd.stock){
        if(oldProd)newProd.stock-=mm.qty;
        toast('Stock insuficiente','err');
        break;
      }
      newProd.stock-=qty2;
      mm.pid=pid2;mm.pname=newProd.name;mm.qty=qty2;mm.reason=reason2;mm.location=loc2;mm.pprice=newProd.price||0;mm.note=note2;mm.ts=tsM2;
      save();renderAll();closeSheet();
      toast('Merma actualizada');
      break;
    }
    case 'addExpense':openAddExpense();break;
    case 'saveExpense':{
      var catE=$('#expCat').value;
      var locE=$('#expLocSel').value;
      var amountE=parseFloat($('#expAmount').value);
      var payE=$('#expPaySel').value;
      var descE=$('#expDesc').value.trim();
      var dvE=$('#expDate').value;
      var tsE=new Date(dvE+'T12:00:00').getTime()||Date.now();
      if(!catE){toast('Selecciona categoría','err');break;}
      if(!locE){toast('Selecciona ubicación','err');break;}
      if(!amountE||amountE<=0){toast('Importe debe ser > 0','err');break;}
      if(!descE){toast('Agrega descripción','err');break;}
      if(!payE){toast('Selecciona forma de pago','err');break;}
      if(!db.expenses)db.expenses=[];
      db.expenses.unshift({id:uid(),category:catE,amount:amountE,description:descE,pay:payE,location:locE,ts:tsE});
      save();renderAll();closeSheet();
      toast('Gasto registrado: '+money(amountE),'info');
      break;
    }
    case 'editExpense':openEditExpense(id);break;
    case 'saveEditExpense':{
      var xe=(db.expenses||[]).find(function(v){return v.id===id;});
      if(!xe)break;
      var catE2=$('#eeCat').value;
      var locE2=$('#eeLoc').value;
      var amountE2=parseFloat($('#eeAmount').value);
      var payE2=$('#eePay').value;
      var descE2=$('#eeDesc').value.trim();
      var dvE2=$('#eeDate').value;
      var tsE2=new Date(dvE2+'T12:00:00').getTime()||xe.ts;
      if(!catE2){toast('Selecciona categoría','err');break;}
      if(!locE2){toast('Selecciona ubicación','err');break;}
      if(!amountE2||amountE2<=0){toast('Importe debe ser > 0','err');break;}
      if(!descE2){toast('Agrega descripción','err');break;}
      if(!payE2){toast('Selecciona forma de pago','err');break;}
      xe.category=catE2;xe.location=locE2;xe.amount=amountE2;xe.pay=payE2;xe.description=descE2;xe.ts=tsE2;
      save();renderAll();closeSheet();
      toast('Gasto actualizado');
      break;
    }
    case 'addEmp':openEmpForm(null);break;
    case 'editEmp':openEmpForm(id);break;
    case 'saveEmp':{
      var name=$('#eName').value.trim();
      if(!name){toast('El nombre es obligatorio','err');break;}
      var carnet=$('#eCarnet').value.trim();
      if(carnet.replace(/\D/g,'').length!==11){toast('El carnet debe tener 11 dígitos','err');break;}
      var payE3=$('#empPay').value;
      if(payE3!=='Efectivo'&&!state.empDoc){toast('Toma la foto del documento ('+payE3+')','err');break;}
      var data={name:name,carnet:carnet,role:$('#eRole').value.trim(),phone:$('#ePhone').value.trim(),address:$('#eAddress').value.trim(),salary:Math.max(0,parseFloat($('#eSalary').value)||0),pay:payE3,payDoc:state.empDoc||null};
      if(id){
        var empUpd=db.employees.find(function(x){return x.id===id;});
        if(empUpd)Object.assign(empUpd,data);
        toast('Empleado actualizado');
      }else{
        data.id=uid();data.created=Date.now();
        db.employees.push(data);
        toast('Empleado añadido');
      }
      state.empDoc=null;
      save();renderAll();closeSheet();
      break;
    }
    case 'delEmp':{
      var emp=db.employees.find(function(x){return x.id===id;});
      if(!emp)break;
      openConfirm('¿Eliminar empleado?','Se eliminará a "'+emp.name+'".',function(){
        db.employees=db.employees.filter(function(x){return x.id!==id;});
        save();renderAll();
        toast('Empleado eliminado','info');
      },true);
      break;
    }
    case 'saveForm':{
      var cat2=$('#fCat').value;
      if(cat2==='__new__'){
        var ncEl=$('#fCatNew');
        var nv2=(ncEl&&ncEl.value.trim())||'';
        if(!nv2){toast('Escribe el nombre de la categoría','err');break;}
        var ex2=db.categories.find(function(c){return c.toLowerCase()===nv2.toLowerCase();});
        if(ex2){cat2=ex2;}
        else if(db.categories.length>=CAT_LIMIT){toast('Máximo de categorías','err');break;}
        else{db.categories.push(nv2);cat2=nv2;}
      }
      var saleEl=$('#fSale');
      if(id){
        /* EDICIÓN: solo Stock, Mínimo, Costo, Venta y Categoría */
        var old2=db.products.find(function(x){return x.id===id;});
        if(old2){
          old2.cat=cat2;
          old2.min=Math.max(0,parseInt($('#fMin').value,10)||0);
          old2.price=Math.max(0,parseFloat($('#fPrice').value)||0);
          old2.sale=Math.max(0,parseFloat(saleEl?saleEl.value:'')||0);
          old2.stock=Math.max(0,parseInt($('#fStock').value,10)||0);
          state.flashPid=id;
        }
        save();renderAll();closeSheet();
        toast('Producto actualizado');
      }else{
        /* NUEVO: todos los campos */
        var name2=$('#fName').value.trim();
        if(!name2){toast('El nombre es obligatorio','err');break;}
        var worker2=$('#fWorker')?$('#fWorker').value:'';
        if(!worker2){toast('Selecciona el trabajador','err');break;}
        var bc2=$('#fBarcode')?$('#fBarcode').value.trim():'';
        if(bc2&&db.products.some(function(x){return x.barcode===bc2;})){toast('Ese código de barras ya está en uso','err');break;}
        var fDateEl=$('#fDate');
        var fDateVal=(fDateEl&&fDateEl.value)?fDateEl.value:isoDate(Date.now());
        var createdTs=new Date(fDateVal+'T12:00:00').getTime()||Date.now();
        var stock2=Math.max(0,parseInt($('#fStock').value,10)||0);
        var np3={
          id:uid(),
          sku:genSku(),
          name:name2,
          barcode:bc2||'',
          cat:cat2,
          unit:$('#fUnit').value||'ud',
          stock:stock2,
          min:Math.max(0,parseInt($('#fMin').value,10)||0),
          price:Math.max(0,parseFloat($('#fPrice').value)||0),
          sale:Math.max(0,parseFloat(saleEl?saleEl.value:'')||0),
          loc:$('#fLoc').value||'Almacén general',
          pay:'Efectivo',
          img:state.formImg||PLACEHOLDER_IMG,
          created:createdTs
        };
        db.products.unshift(np3);
        if(stock2>0){
          db.movements.unshift({id:uid(),pid:np3.id,pname:np3.name,type:'new',qty:stock2,pprice:np3.price,note:'Alta · Trabajador: '+worker2,user:worker2,pay:'',payDoc:null,ts:createdTs,loc:np3.loc});
        }
        state.invQ='';
        state.flashPid=np3.id;
        save();renderAll();closeSheet();goTab('inv');
        toast('Producto añadido · SKU '+np3.sku);
      }
      break;
    }
  }
});
injectIcons(document);
renderAll();
goTab('home');
</script>
</body>
</html>
