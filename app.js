/* compatibilidade: se o PowerPoint ainda usar uma player.html antiga em cache, cria o que faltar */
(function ensureUI(){
  if (!document.getElementById("bg")) {
    const row = document.createElement("div"); row.className = "row";
    row.innerHTML = '<label style="font-size:13px">Cor de fundo do slide <input type="color" id="bg" value="#FFFFFF"></label>';
    const msg = document.getElementById("msg"); msg ? msg.parentNode.insertBefore(row, msg) : document.getElementById("setup").appendChild(row);
  }
  if (!document.getElementById("editbox")) {
    const st = document.createElement("style");
    st.textContent = '#editbox{position:absolute;inset:6px;border:3px dashed #C70912;border-radius:10px;pointer-events:none;display:none;z-index:4}' +
      '#editbox span{position:absolute;left:10px;top:-3px;transform:translateY(-50%);background:#fff;color:#C70912;font-size:11px;font-weight:700;padding:0 6px;white-space:nowrap}';
    document.head.appendChild(st);
    const d = document.createElement("div"); d.id = "editbox";
    d.innerHTML = "<span>Para mover: arraste pela borda do quadro · ou Página Inicial › Organizar › Painel de Seleção e use as setas</span>";
    document.body.appendChild(d);
  }
})();
const KEY_HTML = "medcof_html_gz";   // HTML comprimido (gzip, base64) guardado no .pptx
const KEY_URL  = "medcof_url";       // alternativa: animação da biblioteca online
const KEY_FIT  = "medcof_fit";
const $ = id => document.getElementById(id);
let inOffice = false, hasAnim = false;

/* ---------- compressão ---------- */
async function gz(str){
  const cs = new Blob([str]).stream().pipeThrough(new CompressionStream("gzip"));
  const buf = new Uint8Array(await new Response(cs).arrayBuffer());
  let s = ""; for (let i = 0; i < buf.length; i += 0x8000) s += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
  return btoa(s);
}
async function gunz(b64){
  const bin = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
  const ds = new Blob([bin]).stream().pipeThrough(new DecompressionStream("gzip"));
  return await new Response(ds).text();
}

/* ---------- configurações (guardadas no .pptx, por instância do plugin) ---------- */
const S = {
  get(k){ return inOffice ? Office.context.document.settings.get(k) : JSON.parse(localStorage.getItem(k) || "null"); },
  set(k,v){ inOffice ? Office.context.document.settings.set(k,v) : localStorage.setItem(k, JSON.stringify(v)); },
  del(k){ inOffice ? Office.context.document.settings.remove(k) : localStorage.removeItem(k); },
  save(){ return new Promise((res, rej) => { if (!inOffice) return res();
    Office.context.document.settings.saveAsync(r => r.status === Office.AsyncResultStatus.Succeeded ? res() : rej(r.error)); }); }
};

/* ---------- exibição ---------- */
// script injetado na animação para caber no quadro sem barras de rolagem
const NOSCROLL = "<style>html,body{overflow:hidden!important}</style>";
let fitOn = true, PAD = 0;   // PAD: margem visível no modo de edição (para pegar e mover o quadro)

/* Dimensiona o iframe no tamanho natural do conteúdo e escala o iframe inteiro (por fora),
   centralizado. Assim o documento interno nunca tem o que rolar, em qualquer motor (WebKit/Edge). */
function fitFrame(){
  const f = $("frame");
  if (!fitOn){ f.style.transform=""; f.style.width="100%"; f.style.height="100%"; return; }
  let doc; try { doc = f.contentDocument; } catch(e){ doc = null; }
  if (!doc || !doc.documentElement) return;
  const W = innerWidth - 2*PAD, H = innerHeight - 2*PAD;
  f.style.transform = ""; f.style.width = W + "px"; f.style.height = H + "px";
  const de = doc.documentElement, bd = doc.body || de;
  let w = Math.max(de.scrollWidth, bd.scrollWidth, W), h = Math.max(de.scrollHeight, bd.scrollHeight);
  f.style.width = w + "px"; f.style.height = h + "px";                 // re-medir com a nova largura
  w = Math.max(de.scrollWidth, bd.scrollWidth, w); h = Math.max(de.scrollHeight, bd.scrollHeight, h);
  f.style.width = w + "px"; f.style.height = h + "px";
  const s = Math.min(W / w, H / h);
  const ox = PAD + (W - w * s) / 2, oy = PAD + (H - h * s) / 2;
  f.style.transformOrigin = "0 0";
  f.style.transform = `translate(${ox}px,${oy}px) scale(${s})`;
}
addEventListener("resize", fitFrame);

function showAnim(html, url, fit){
  const f = $("frame"); fitOn = fit !== false;
  f.setAttribute("scrolling", "no");
  f.onload = () => {
    try { f.contentDocument.head.insertAdjacentHTML("beforeend", NOSCROLL); } catch(e){}
    fitFrame(); setTimeout(fitFrame, 200); setTimeout(fitFrame, 900);
    try { f.contentDocument.fonts && f.contentDocument.fonts.ready.then(fitFrame); } catch(e){}
    try { f.focus(); } catch(e){}
  };
  if (url){ f.removeAttribute("srcdoc"); f.src = url; }
  else { f.removeAttribute("src"); f.srcdoc = html; }
  f.style.display = "block"; $("setup").style.display = "none"; hasAnim = true;
}
function showSetup(){ $("setup").style.display = "flex"; $("cancel").style.display = hasAnim ? "inline-block" : "none"; }

async function load(){
  applyBg(S.get("medcof_bg") || "#FFFFFF"); $("bg").value = S.get("medcof_bg") || "#FFFFFF";
  const fit = S.get(KEY_FIT) !== false;
  $("fit").checked = fit;
  const url = S.get(KEY_URL), b64 = S.get(KEY_HTML);
  if (b64) showAnim(await gunz(b64), null, fit);
  else if (url) showAnim(null, url, fit);
  else showSetup();
}

/* ---------- escolha de animação ---------- */
$("pick").onclick = () => $("file").click();
$("file").onchange = async e => {
  const file = e.target.files[0]; if (!file) return;
  $("msg").textContent = "Gravando na apresentação…";
  try {
    const html = await file.text(), b64 = await gz(html);
    S.set(KEY_HTML, b64); S.del(KEY_URL); S.set(KEY_FIT, $("fit").checked); S.set("medcof_bg", $("bg").value); applyBg($("bg").value);
    await S.save();
    $("msg").textContent = "";
    showAnim(html, null, $("fit").checked);
  } catch (err) {
    $("msg").textContent = "Não foi possível guardar no arquivo (" + (err && err.message || err) + "). Arquivo grande demais? Use a biblioteca.";
  }
  e.target.value = "";
};
$("useLib").onclick = async () => {
  const url = new URL($("lib").value, location.href).href;
  S.set(KEY_URL, url); S.del(KEY_HTML); S.set(KEY_FIT, $("fit").checked); S.set("medcof_bg", $("bg").value); applyBg($("bg").value);
  await S.save(); showAnim(null, url, $("fit").checked);
};
$("cancel").onclick = () => { $("setup").style.display = "none"; };
$("gear").onclick = showSetup;

// biblioteca opcional: anims/index.json = [{"nome": "...", "arquivo": "anims/x.html"}]
fetch("anims/index.json").then(r => r.ok ? r.json() : []).then(list => {
  if (!list.length) return;
  list.forEach(a => { const o = document.createElement("option"); o.value = a.arquivo; o.textContent = a.nome; $("lib").appendChild(o); });
  $("libRow").style.display = "flex";
}).catch(() => {});

/* ---------- botão "Trocar" só no modo de edição, nunca na apresentação ---------- */
function updateGear(view){
  const edit = view === "edit";
  $("gear").style.display = edit ? "block" : "none";
  $("editbox").style.display = edit ? "block" : "none";     // moldura de edição; some na apresentação
  PAD = edit ? 26 : 0; fitFrame();
}
/* fundo do player = cor do slide (cobre a "foto" estática que o PowerPoint guarda do suplemento) */
function applyBg(c){ document.documentElement.style.background = c; document.body.style.background = c; }

if (window.Office) {
  Office.onReady(info => {
    inOffice = !!info.host;
    if (inOffice) {
      Office.context.document.getActiveViewAsync(r => updateGear(r.value));
      Office.context.document.addHandlerAsync(Office.EventType.ActiveViewChanged, e => updateGear(e.activeView));
    } else { $("gear").style.display = "block"; }
    load();
  });
} else { $("gear").style.display = "block"; load(); }

$("bg").oninput = async e => { applyBg(e.target.value); S.set("medcof_bg", e.target.value); try{ await S.save(); }catch(_){} };
