/* PLANTA 360° — cena 3D isométrica da fábrica (Bruno, 02/12/2026).
   Tudo é montado por código (sem modelos/imagens externas): galpões, máquinas, estoques, corredor e veículos.
   Os mesmos ids de planta360.py ligam cada área ao status e ao módulo que ela abre. */
import * as THREE from "three";
import { OrbitControls } from "three/addons/OrbitControls.js";

const CFG = window.PLANTA360 || {};
const ESTADO = { dados: {}, hover: null, fixo: null, paradoArrasto: false };
const COR_STATUS = { normal: 0x2fa36b, atencao: 0xf0a500, critico: 0xe03b3b, sem_dados: 0x8b97a8 };
const CSS_STATUS = { normal: "#2fa36b", atencao: "#f0a500", critico: "#e03b3b", sem_dados: "#8b97a8" };
const ROT_STATUS = { normal: "Normal", atencao: "Atenção", critico: "Crítico", sem_dados: "Sem dados" };
const stage = document.getElementById("p360Stage");
const reduzMovimento = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
const celular = window.matchMedia && window.matchMedia("(max-width: 768px)").matches;

/* ------------------------------------------------------------------ dados / lista / legenda */
const ORDEM_ST = { sem_dados: -1, normal: 0, atencao: 1, critico: 2 };
function aplicarDados(d) {
  if (!d || !d.areas) return;
  const antes = ESTADO.dados || {};
  ESTADO.dados = {};
  d.areas.forEach(a => { ESTADO.dados[a.id] = a; });
  ESTADO.busca = d.busca || [];
  renderResumo(d.resumo || []);
  avisarPiora(antes);
  const c = d.contagem || {};
  document.getElementById("p360CntNormal").textContent = c.normal || 0;
  document.getElementById("p360CntAtencao").textContent = c.atencao || 0;
  document.getElementById("p360CntCritico").textContent = c.critico || 0;
  const sd = document.getElementById("p360ChipSemDados");
  if (sd) { sd.style.display = c.sem_dados ? "" : "none"; document.getElementById("p360CntSemDados").textContent = c.sem_dados || 0; }
  document.getElementById("p360Atualizado").textContent = "Atualizado às " + (d.atualizado_em || "").split(" ").pop();
  renderLista();
  if (ESTADO.modal) abrirModal(ESTADO.modal);   // dados novos: atualiza a janela aberta
  if (cena.pronta) atualizarCena();
  reaplicarFiltro(); atualizarTip();
}
/* ---- barra de resumo geral (topo do mapa) ---- */
function renderResumo(chips) {
  const el = document.getElementById("p360Resumo"); if (!el) return;
  el.style.display = chips.length ? "" : "none";
  el.innerHTML = chips.map(c => `<div class="p360-rs t-${esc(c.tom || "")}" title="${esc(c.txt || c.rot)}"><b>${esc(c.valor)}</b><span>${esc(c.rot)}</span></div>`).join("");
}
/* ---- aviso quando uma área piora entre uma atualização e outra ---- */
function avisarPiora(antes) {
  const piorou = [];
  Object.values(ESTADO.dados).forEach(a => { const o = antes[a.id]; if (o && (ORDEM_ST[a.status] ?? -1) > (ORDEM_ST[o.status] ?? -1)) piorou.push({ a, de: o.status }); });
  if (!piorou.length) return;
  ESTADO.piscou = ESTADO.piscou || new Set();
  piorou.forEach(({ a }) => { ESTADO.piscou.add(a.id); setTimeout(() => { ESTADO.piscou.delete(a.id); pintarRotulos(); }, 3200); });
  const t = document.getElementById("p360Toast");
  t.innerHTML = piorou.map(({ a, de }) => `⚠ ${esc(a.rotulo)} piorou: ${ROT_STATUS[de]} → ${ROT_STATUS[a.status]}`).join("<br>");
  t.hidden = false; clearTimeout(ESTADO.toastT); ESTADO.toastT = setTimeout(() => { t.hidden = true; }, 8000);
}
function esc(t) { return String(t == null ? "" : t).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
function metricasHtml(a) {
  return (a.metricas || []).map(m => `<li class="${m.alerta ? "alerta" : ""}"><span>${esc(m.rot)}</span><b>${esc(m.valor)}</b></li>`).join("");
}
/* ---- detalhes de uma área: mini gestão de risco + tabelas com TODOS os itens (cada linha colorida pelo risco) ---- */
const larguraTabela = b => b.cols.reduce((t, c) => t + c.w, 0);
const EMO_CLASSE = { atrasado: "🔴", risco: "🟡", sem_data: "⚪", ok: "🟢", liberado: "✅" };
function tabelaHtml(b) {
  const rows = b.rows || [];
  if (!rows.length) return `<div class="p360-vazio">Nenhum item agora</div>`;
  const grupos = {}; (b.grupos || []).forEach(g => { grupos[g.ini] = g; });
  const nc = b.cols.length;
  const cab = g => `<tr class="p360-gh gr-${g.r}" title="${esc(g.m)}"><td colspan="${nc}"><span class="p360-gh-e">${g.emoji}</span><b>PV ${esc(g.pv)}</b>` +
    `<span class="p360-gh-c">${esc(g.cliente)}</span><span class="p360-gh-m">${g.n} ${g.n === 1 ? "item" : "itens"} · ${esc(g.un)} un · entrega ${esc(g.entrega)}</span></td></tr>`;
  return `<div class="p360-scrollx"><table class="p360-t" style="min-width:${larguraTabela(b)}px"><colgroup>${b.cols.map(c => `<col style="width:${c.w}px">`).join("")}</colgroup>` +
    `<thead><tr>${b.cols.map(c => `<th class="${c.n ? "n" : ""}">${esc(c.t)}</th>`).join("")}</tr></thead><tbody>` +
    rows.map((r, k) => (grupos[k] ? cab(grupos[k]) : "") + `<tr class="r-${r.r} ${b.grupos ? "p360-item" : ""}">${r.c.map((v, i) => `<td class="${b.cols[i].n ? "n" : ""}" title="${esc(i === r.c.length - 1 ? r.m : v)}">${esc(v)}</td>`).join("")}</tr>`).join("") + `</tbody></table></div>`;
}
/* Expedição: kanban visual por tempo parado */
function kanbanHtml(b) {
  const card = c => `<div class="p360-kc ${c.dias >= 10 ? "crit" : ""}" title="${esc(c.transp || "")}"><div class="p360-kc-1"><b>PV ${esc(c.pv)}</b><span class="p360-kc-d">${c.dias} d</span></div>` +
    `<div class="p360-kc-2">${esc(c.cliente)}</div><div class="p360-kc-3"><span>${esc(c.frete || "")}</span><span class="${c.sem_nf ? "semnf" : ""}">${c.sem_nf ? "sem NF" : "NF " + esc(c.nf)}</span><span>${esc(c.valor)}</span></div>` +
    (c.coleta ? `<div class="p360-kc-4">coleta prevista ${esc(c.coleta)}</div>` : "") + `</div>`;
  return `<div class="p360-kanban">${b.colunas.map(col => `<div class="p360-kcol kc-${col.cls}"><div class="p360-kcol-h"><span>${col.emoji} ${esc(col.titulo)}</span><b>${col.total}</b></div>` +
    `<div class="p360-kcol-v">${esc(col.valor)}</div><div class="p360-kcol-b">${col.cards.length ? col.cards.map(card).join("") : `<div class="p360-vazio">Nada parado aqui</div>`}</div></div>`).join("")}</div>`;
}
/* Expedição: o que saiu nos últimos 7 dias (hoje, ontem, anteontem...) */
function saidasHtml(b) {
  return `<div class="p360-saidas">${b.dias.map((d, i) => `<details class="p360-dia ${d.n ? "tem" : "zero"}" ${i < 2 && d.n ? "open" : ""}><summary><span class="p360-dia-r">${esc(d.rotulo)}</span><span class="p360-dia-d">${esc(d.data)}</span>` +
    `<b class="p360-dia-n">${d.n}</b><span class="p360-dia-v">${d.n ? esc(d.valor) : "nada saiu"}</span></summary>` +
    (d.n ? `<ul>${d.pedidos.map(p => `<li><b>PV ${esc(p.pv)}</b> ${esc(p.cliente)}<span>${esc(p.frete)}${p.nf ? " · NF " + esc(p.nf) : ""}${p.transp ? " · " + esc(p.transp) : ""} · ${esc(p.valor)}</span></li>`).join("")}</ul>` : "") + `</details>`).join("")}</div>`;
}
function blocoHtml(b) {
  const lin = (b.linhas || []).length ? `<ul class="p360-met">${b.linhas.map(l => `<li class="${l.alerta ? "alerta" : ""}"><span class="p360-rot" title="${esc(l.rot)}">${esc(l.rot)}</span><b>${esc(l.valor)}</b></li>`).join("")}</ul>` : "";
  const tem = b.cols && b.cols.length;
  const corpo = b.tipo === "kanban" ? kanbanHtml(b) : b.tipo === "saidas" ? saidasHtml(b) : (tem ? tabelaHtml(b) : "");
  return `<section class="p360-bloco ${tem || b.tipo ? "" : "p360-bloco-lin"}"><div class="p360-bloco-t">${esc(b.titulo)}</div>` +
    (b.resumo ? `<div class="p360-bloco-r">${esc(b.resumo)}</div>` : "") + corpo + lin + `</section>`;
}
function riscoHtml(a) {
  const r = a.risco; if (!r) return "";
  const c = r.contagem || {}, tot = Math.max(1, r.total);
  const chip = (cls, emo, rot, n) => n ? `<span class="p360-rchip r-${cls}"><b>${emo} ${n}</b> ${rot}</span>` : "";
  const seg = (cls, n) => n ? `<i class="r-${cls}" style="width:${(100 * n / tot).toFixed(2)}%" title="${n}"></i>` : "";
  return `<section class="p360-risco nv-${r.nivel}"><div class="p360-risco-h"><span class="p360-humor" aria-hidden="true">${r.humor}</span>` +
    `<div><div class="p360-risco-t">Mini gestão de risco de prazo · ${esc(r.titulo)}</div><div class="p360-risco-e">${esc(r.escopo || "")}${r.total ? "" : " — nada em aberto"}</div></div></div>` +
    (r.total ? `<div class="p360-rchips">${chip("atrasado", "🔴", "atrasados", c.atrasado)}${chip("risco", "🟡", "em risco", c.risco)}${chip("sem_data", "⚪", "sem data", c.sem_data)}${chip("ok", "🟢", "no prazo", c.ok)}${chip("liberado", "✅", "liberados", c.liberado)}</div>` +
      `<div class="p360-rbar">${seg("atrasado", c.atrasado)}${seg("risco", c.risco)}${seg("sem_data", c.sem_data)}${seg("ok", c.ok)}${seg("liberado", c.liberado)}</div>` : "") +
    `<ul class="p360-alertas-r">${(r.alertas || []).map(al => `<li class="al-${al.nivel}"><span>${al.icone}</span><span>${esc(al.texto)}</span></li>`).join("")}</ul></section>`;
}
function alertasHtml(a) {
  const al = (a.metricas || []).filter(m => m.alerta);
  return al.length ? `<ul class="p360-met p360-alertas">${al.map(m => `<li class="alerta"><span>${esc(m.rot)}</span><b>${esc(m.valor)}</b></li>`).join("")}</ul>` : "";
}
function detalhesHtml(a) {
  if (a.blocos && a.blocos.length) return riscoHtml(a) + `<div class="p360-blocos">${a.blocos.map(blocoHtml).join("")}</div>`;
  return riscoHtml(a) + `<ul class="p360-met">${metricasHtml(a)}</ul>`;
}
function renderLista() {
  const box = document.getElementById("p360Lista");
  if (!box) return;
  box.innerHTML = Object.values(ESTADO.dados).map(a => `
    <div class="p360-card st-${a.status}">
      <div class="p360-card-h"><span class="p360-dot" style="background:${CSS_STATUS[a.status]}"></span><b>${esc(a.rotulo)}</b><span class="p360-badge" style="background:${CSS_STATUS[a.status]}">${esc(a.status_rotulo)}</span></div>
      ${detalhesHtml(a)}
      <a class="btn btn-outline-primary btn-sm" href="${esc(a.url)}">${esc(a.url_texto)} →</a>
    </div>`).join("");
}

/* ------------------------------------------------------------------ layout das áreas (esboço do Bruno) */
/* UM galpão só, com corredor central (foto do Bruno): x = largura, z = comprimento (o fundo é z negativo).
   Coluna esquerda: Projeto Especial → Corte → Espumagem → Qualidade+Expedição. Coluna direita: Metalmecânica+PIG+Borracha → Silicone → PU.
   Abaixo do galpão: PCP e P&D (esquerda) e o Almoxarifado (direita, área ainda a estruturar no sistema); a rua dos caminhões passa na frente de tudo. cx/cz = centro, w = largura (x), d = profundidade (z); dy = ajuste do rótulo em pixels. */
const GALPAO = { x0: -23, x1: 23, z0: -36, z1: 4, corr: 3 };   // corr = meia-largura do corredor central
const TZ = -4;                                               // centro da planta (alvo da câmera)
const LAYOUT = {
  projeto_especial: { cx: -13, cz: -31, w: 20, d: 10, curto: "Projetos Especiais", dx: -16 },
  corte:            { cx: -13, cz: -21, w: 20, d: 10, curto: "Corte de Espuma" },
  espumagem:        { cx: -13, cz: -11, w: 20, d: 10, curto: "Espumagem" },
  expedicao:        { cx: -18, cz: -1, w: 10, d: 10, curto: "Expedição", dy: 14 },
  qualidade:        { cx: -8, cz: -1, w: 10, d: 10, curto: "Qualidade", dy: -14 },
  metalmecanica:    { cx: 6.33, cz: -30, w: 6.67, d: 12, curto: "Metalmecânica", dy: -22, dx: 12 },
  pig_mandril:      { cx: 13, cz: -30, w: 6.67, d: 12, curto: "PIG Mandril" },
  borracha:         { cx: 19.67, cz: -30, w: 6.67, d: 12, curto: "Borracha", dy: 22 },
  silicone:         { cx: 13, cz: -18, w: 20, d: 12, curto: "Silicone" },
  pu:               { cx: 13, cz: -4, w: 20, d: 16, curto: "PU" },
  pcp:              { cx: -18, cz: 13, w: 10, d: 12, curto: "PCP" },
  pd:               { cx: -8, cz: 13, w: 10, d: 12, curto: "P&D" },
  almoxarifado:     { cx: 13, cz: 13, w: 20, d: 12, curto: "Almoxarifado", placeholder: true },
};

/* ------------------------------------------------------------------ cena */
const cena = { pronta: false, areas: {}, moveis: [], hits: [], labels: {}, deco: [] };   // deco = bonequinhos decorativos (saem de cena quando o quadro real de colaboradores aparece)
let renderer, scene, camera, controls, raycaster;
const mats = {};
function mat(cor, o = {}) {
  const k = cor + JSON.stringify(o);
  if (!mats[k]) mats[k] = new THREE.MeshStandardMaterial({ color: cor, roughness: o.rough ?? 0.85, metalness: o.metal ?? 0.05, transparent: o.op != null, opacity: o.op ?? 1, emissive: o.emi ?? 0x000000, emissiveIntensity: o.emi ? 0.6 : 0 });
  return mats[k];
}
function box(g, w, h, d, x, y, z, cor, o = {}) {
  const m = new THREE.Mesh(new THREE.BoxGeometry(w, h, d), mat(cor, o));
  m.position.set(x, y + h / 2, z); m.castShadow = o.sombra !== false; m.receiveShadow = true; g.add(m); return m;
}
function cyl(g, r, h, x, y, z, cor, o = {}) {
  const m = new THREE.Mesh(new THREE.CylinderGeometry(o.rt ?? r, r, h, o.seg ?? 18), mat(cor, o));
  m.position.set(x, y + h / 2, z); m.castShadow = true; m.receiveShadow = true;
  if (o.rx) m.rotation.x = o.rx; if (o.rz) m.rotation.z = o.rz;
  if (o.rx || o.rz) m.position.y = y + r;       // deitado: apoia pelo raio
  g.add(m); return m;
}
function torus(g, r, t, x, y, z, cor) {
  const m = new THREE.Mesh(new THREE.TorusGeometry(r, t, 8, 20), mat(cor)); m.rotation.x = Math.PI / 2;
  m.position.set(x, y, z); m.castShadow = true; g.add(m); return m;
}
function pessoa(g, x, z, cor = 0x1f5fbf, capacete = 0xf2c230) {
  const corpo = new THREE.Mesh(new THREE.CapsuleGeometry(0.2, 0.55, 3, 8), mat(cor)); corpo.position.set(x, 0.65, z); corpo.castShadow = true; g.add(corpo);
  const cab = new THREE.Mesh(new THREE.SphereGeometry(0.17, 10, 8), mat(capacete)); cab.position.set(x, 1.22, z); cab.castShadow = true; g.add(cab);
  cena.deco.push(corpo, cab);
  return corpo;
}
function paleteComCaixas(g, x, z, n = 2, cor = 0xc89b63, escala = 1) {
  box(g, 1.2 * escala, 0.14, 1.2 * escala, x, 0.2, z, 0x9b7a4b);
  for (let i = 0; i < n; i++) box(g, 1.05 * escala, 0.6 * escala, 1.05 * escala, x, 0.34 + i * 0.6 * escala, z, cor);
}
function arvore(x, z, s = 1) {
  const t = new THREE.Group(); t.position.set(x, 0, z);
  cyl(t, 0.18 * s, 1 * s, 0, 0, 0, 0x7a5a3a);
  const c = new THREE.Mesh(new THREE.ConeGeometry(0.9 * s, 2.2 * s, 8), mat(0x4aa56b)); c.position.y = 1.9 * s; c.castShadow = true; t.add(c);
  const c2 = new THREE.Mesh(new THREE.ConeGeometry(0.7 * s, 1.6 * s, 8), mat(0x5bb97b)); c2.position.y = 2.9 * s; c2.castShadow = true; t.add(c2);
  scene.add(t);
}

function parede(x1, z1, x2, z2, h, cor = 0xffffff, esp = 0.3) {
  const w = Math.abs(x2 - x1) || esp, d = Math.abs(z2 - z1) || esp;
  const m = box(scene, w, h, d, (x1 + x2) / 2, 0.2, (z1 + z2) / 2, cor, { rough: 0.9 }); m.castShadow = true; return m;
}

/* ---- veículos ---- */
function caminhao(cor = 0x1f5fbf) {
  const g = new THREE.Group();
  box(g, 5.2, 2.5, 2.4, -1.2, 0.5, 0, 0xf4f6f9);                  // baú
  box(g, 5.2, 0.5, 2.45, -1.2, 0.55, 0, cor, { sombra: false });  // faixa
  box(g, 1.7, 1.9, 2.3, 2.1, 0.5, 0, cor);                          // cabine
  box(g, 0.1, 0.8, 2.0, 2.98, 1.4, 0, 0xbfd9f2, { rough: 0.2 });  // para-brisa
  for (const [x, z] of [[-3, 1.2], [-3, -1.2], [-1.5, 1.2], [-1.5, -1.2], [2.3, 1.2], [2.3, -1.2]]) cyl(g, 0.45, 0.4, x, 0, z, 0x1d242d, { rx: Math.PI / 2 });
  return g;
}
function empilhadeira() {
  const g = new THREE.Group();
  box(g, 1.7, 0.7, 1.1, 0, 0.3, 0, 0xf2c230);
  box(g, 0.9, 1.0, 1.0, -0.3, 1.0, 0, 0xf2c230, { op: 0.35 });
  box(g, 0.14, 1.9, 0.9, 0.95, 0.2, 0, 0x2d3640);
  box(g, 0.8, 0.08, 0.14, 1.25, 0.28, 0.3, 0x2d3640); box(g, 0.8, 0.08, 0.14, 1.25, 0.28, -0.3, 0x2d3640);
  for (const [x, z] of [[-0.5, 0.55], [-0.5, -0.55], [0.55, 0.55], [0.55, -0.55]]) cyl(g, 0.28, 0.22, x, 0, z, 0x1d242d, { rx: Math.PI / 2 });
  return g;
}

/* ---- conteúdo de cada área (coordenadas locais, centro em 0,0) ---- */
const CONSTRUTORES = {
  projeto_especial(g, w, d) {
    for (const x of [-7, -2, 3]) { box(g, 3.6, 0.9, 1.4, x, 0.2, 2.6, 0xd9dee5); box(g, 3.6, 0.1, 1.4, x, 1.1, 2.6, 0x1f5fbf); }
    cyl(g, 0.9, 7, -6, 0.2, -1.8, 0xb7c2d0, { rz: Math.PI / 2, seg: 24 }); cyl(g, 0.9, 7, 2, 0.2, -1.8, 0xb7c2d0, { rz: Math.PI / 2, seg: 24 });
    for (const x of [-8.5, -3.5, 5.5]) box(g, 0.4, 0.5, 1.6, x, 0.2, -1.8, 0x6b7787);
    // ponte rolante
    for (const x of [-9, 9]) box(g, 0.35, 4.2, 0.35, x, 0.2, -3.4, 0x2f4a73);
    for (const x of [-9, 9]) box(g, 0.35, 4.2, 0.35, x, 0.2, 3.6, 0x2f4a73);
    box(g, 18.6, 0.4, 0.4, 0, 4.3, -3.4, 0xf2c230); box(g, 18.6, 0.4, 0.4, 0, 4.3, 3.6, 0xf2c230);
    const ponte = box(g, 0.5, 0.4, 7.4, 1.5, 4.3, 0.1, 0xf2c230); ponte.name = "ponte";
    box(g, 0.5, 1.2, 0.5, 1.5, 3.2, 0.1, 0x2d3640);
    paleteComCaixas(g, 8, -2.5, 2); paleteComCaixas(g, 8, 0, 1, 0xd8b078);
    pessoa(g, -4.5, 0.6, 0x1f5fbf);
  },
  corte(g, w, d) {
    for (let r = 0; r < 2; r++) for (let i = 0; i < 4; i++) box(g, 2.1, 1.5, 1.7, -8.5 + i * 2.3, 0.2, -2.8 + r * 2.1, i % 2 ? 0xf3e7a6 : 0xf8efbd);
    box(g, 9, 0.9, 2.6, 3, 0.2, 2, 0xcfd6df);                                              // mesa de corte
    box(g, 9, 0.12, 2.6, 3, 1.1, 2, 0x2f4a73);
    box(g, 0.5, 1.7, 3.4, 4.2, 0.2, 2, 0x1f5fbf);                                          // ponte da serra
    box(g, 0.6, 0.35, 3.4, 4.2, 1.85, 2, 0x2f4a73);
    box(g, 0.08, 1.0, 2.7, 4.2, 0.9, 2, 0xdfe8f2, { metal: 0.6 });                         // lâmina
    for (let i = 0; i < 3; i++) box(g, 1.7, 0.45, 1.3, 8 + (i % 2) * 0.1, 0.2 + i * 0.45, -2.5, 0xf8efbd);
    pessoa(g, 0.5, 3.6, 0x1f5fbf);
  },
  espumagem(g, w, d) {
    for (const x of [-5.5, 0.5]) { box(g, 5, 0.8, 3.2, x, 0.2, 1.2, 0xcfd6df); box(g, 4.6, 0.25, 2.8, x, 1.0, 1.2, 0x1f5fbf); box(g, 4.4, 0.5, 2.6, x, 1.25, 1.2, 0x3f7fe0, { op: 0.8 }); }
    for (const x of [6.4, 8.2]) { cyl(g, 0.9, 3.2, x, 0.2, -2, 0xdfe5ec, { seg: 20 }); cyl(g, 0.9, 0.3, x, 3.4, -2, 0x1f5fbf, { seg: 20 }); }
    box(g, 4.2, 0.08, 0.1, 7.3, 3.2, -2, 0x9aa7b8);
    for (let i = 0; i < 3; i++) box(g, 1.8, 1.4, 1.6, -8.5 + i * 2, 0.2, -2.8, 0xf8efbd);
    for (const x of [-8.4, -6.4]) paleteComCaixas(g, x, 3.4, 1, 0xf3e7a6);
    pessoa(g, -2.5, -1.3, 0x1f5fbf);
  },
  expedicao(g, w, d) {
    for (let i = 0; i < 3; i++) for (let j = 0; j < 2; j++) paleteComCaixas(g, -3.6 + i * 1.6, -2.8 + j * 1.5, 2 + ((i + j) % 2), (i + j) % 2 ? 0xc89b63 : 0xd8b078);
    for (let i = 0; i < 3; i++) box(g, 0.4, 1.8, 0.12, -4.4, 0.2, -2.8 + i * 2.8, 0x2d3640);   // portas de doca
    for (let i = 0; i < 3; i++) box(g, 0.5, 0.12, 2, -4.6, 0.2, -2.8 + i * 2.8, 0xf2c230);
    box(g, 0.9, 0.5, 5.2, 0.5, 0.2, 0.3, 0x6b7787); box(g, 0.9, 0.08, 5.2, 0.5, 0.7, 0.3, 0xdfe5ec);   // esteira
    pessoa(g, -1.4, 3, 0xf26b21); pessoa(g, 2.3, -2.5, 0xf26b21);
    const f = empilhadeira(); f.position.set(-2.5, 0.2, 2.8); f.name = "empilhadeiraInterna"; g.add(f);
    cena.moveis.push({ obj: f, tipo: "vaiVem", eixo: "x", ini: -3.6, fim: 1.6, vel: 0.5, base: f.position.clone(), fase: 1 });
  },
  qualidade(g, w, d) {
    for (let i = 0; i < 2; i++) { box(g, 3.4, 0.9, 1.3, -1.8, 0.2, -2.8 + i * 2.6, 0xeef2f6); box(g, 3.4, 0.08, 1.3, -1.8, 1.1, -2.8 + i * 2.6, 0xffffff); box(g, 0.1, 0.55, 0.8, -1.8, 1.18, -2.8 + i * 2.6, 0x2d3640); box(g, 0.05, 0.4, 0.7, -1.74, 1.28, -2.8 + i * 2.6, 0x5bd0ff, { emi: 0x2fa3ff }); }
    box(g, 3, 0.8, 2.2, 2.3, 0.2, 1.2, 0x59636f);                                            // granito da MMC
    box(g, 0.3, 1.6, 0.3, 1.1, 1.0, 1.2, 0xdfe5ec); box(g, 0.3, 1.6, 0.3, 3.5, 1.0, 1.2, 0xdfe5ec); box(g, 2.7, 0.25, 0.3, 2.3, 2.45, 1.2, 0xdfe5ec);
    cyl(g, 0.45, 5, 2.2, 1.0, -2.6, 0xb7c2d0, { rz: Math.PI / 2 });
    box(g, 0.5, 0.5, 0.5, 0.2, 0.2, 3.3, 0x1f5fbf);
    pessoa(g, -0.4, 0.6, 0xffffff, 0x1f5fbf);
  },
  metalmecanica(g, w, d) {
    for (let i = 0; i < 2; i++) { box(g, 4.4, 0.8, 1.1, 0, 0.2, -3.6 + i * 2.6, 0x6b7787); box(g, 1.3, 1.5, 1.4, -1.7, 0.2, -3.6 + i * 2.6, 0x1f5fbf); box(g, 2.6, 0.2, 0.7, 0.4, 1.0, -3.6 + i * 2.6, 0xdfe5ec, { metal: 0.6 }); }
    box(g, 2.2, 2.0, 2.0, -0.6, 0.2, 2.2, 0xeef2f6); box(g, 1.6, 1.0, 0.1, -0.6, 0.9, 3.25, 0x9fd3ff, { op: 0.6, rough: 0.2 });
    box(g, 0.5, 2.1, 1.6, 2.4, 0.2, 3, 0x59636f);
    paleteComCaixas(g, 1.6, 4.6, 1, 0x9aa7b8, 0.7);
  },
  pig_mandril(g, w, d) {
    for (let i = 0; i < 3; i++) cyl(g, 0.38, 7.6, 0, 0.9 + i * 0.1, -3.5 + i * 1.3, i % 2 ? 0x3f7fe0 : 0x1f5fbf, { rz: 0, rx: Math.PI / 2, seg: 20 }).position.set(0, 0.7 + (i === 2 ? 0 : 0), -3.5 + i * 1.3);
    box(g, 0.3, 1.1, 0.3, -2.4, 0.2, -3.9, 0x6b7787); box(g, 0.3, 1.1, 0.3, 2.4, 0.2, -3.9, 0x6b7787);
    box(g, 4.6, 0.15, 0.3, 0, 1.3, -3.9, 0x6b7787);
    for (let i = 0; i < 3; i++) cyl(g, 0.55, 2.4, -1.6 + i * 1.6, 0.2, 3.2, 0xb7c2d0, { seg: 20 });
    box(g, 0.4, 3.4, 0.4, 2.6, 0.2, 0.7, 0xf2c230); box(g, 4.4, 0.3, 0.3, 0.6, 3.5, 0.7, 0xf2c230);
    pessoa(g, -1.5, 1, 0x1f5fbf);
  },
  borracha(g, w, d) {
    box(g, 2.4, 0.9, 2, -0.5, 0.2, -3.4, 0x59636f); box(g, 0.4, 2.6, 0.4, -1.4, 1.1, -3.4, 0x1f5fbf); box(g, 0.4, 2.6, 0.4, 0.4, 1.1, -3.4, 0x1f5fbf);
    box(g, 2.4, 0.5, 1.4, -0.5, 3.1, -3.4, 0x1f5fbf); cyl(g, 0.3, 1.5, -0.5, 1.6, -3.4, 0xdfe5ec);
    for (let i = 0; i < 5; i++) torus(g, 0.7, 0.2, -1.3, 0.35 + i * 0.4, 0.8, 0x2d3640);
    for (let i = 0; i < 4; i++) torus(g, 0.5, 0.16, 1.2, 0.3 + i * 0.34, 1.4, 0x3a434e);
    for (let i = 0; i < 3; i++) cyl(g, 0.5, 2.6, -1.6 + i * 1.2, 0.2, 3.6, 0x2d3640, { rz: Math.PI / 2 });
  },
  silicone(g, w, d) {
    for (let i = 0; i < 3; i++) { cyl(g, 1.0, 3.0, -8 + i * 2.8, 0.2, -2.4, 0xdfe5ec, { seg: 22 }); cyl(g, 1.0, 0.3, -8 + i * 2.8, 3.2, -2.4, 0x1f5fbf, { seg: 22 }); }
    box(g, 11.6, 0.1, 0.12, -5.6, 3.6, -2.4, 0x9aa7b8);
    for (let i = 0; i < 2; i++) { box(g, 3.6, 2.2, 2.4, 3.4 + i * 4.2, 0.2, -2.2, 0xeef2f6); box(g, 2.8, 0.9, 0.1, 3.4 + i * 4.2, 1.0, -0.95, 0xffb26b, { emi: 0xff7a1a, op: 0.9 }); box(g, 0.9, 0.2, 0.9, 3.4 + i * 4.2, 2.4, -2.2, 0x9aa7b8); }
    for (let i = 0; i < 3; i++) { box(g, 3, 0.18, 1.2, -7 + i * 4, 1.0, 3, 0x9aa7b8); box(g, 3, 0.18, 1.2, -7 + i * 4, 2.0, 3, 0x9aa7b8); for (const x of [-1.4, 1.4]) box(g, 0.14, 2.4, 1.2, -7 + i * 4 + x, 0.2, 3, 0x59636f); box(g, 0.8, 0.5, 0.8, -7.7 + i * 4, 1.18, 3, 0xe9eef3); box(g, 0.8, 0.5, 0.8, -6.3 + i * 4, 2.18, 3, 0xe9eef3); }
    pessoa(g, 8.5, 2.6, 0x1f5fbf);
  },
  pu(g, w, d) {
    for (let i = 0; i < 3; i++) { cyl(g, 1.1, 3.6, -8 + i * 3.2, 0.2, -4.4, 0xdfe5ec, { seg: 22 }); cyl(g, 1.1, 0.35, -8 + i * 3.2, 3.8, -4.4, 0x2f9e75, { seg: 22 }); }
    box(g, 4.4, 2.6, 3.2, 5.2, 0.2, -4, 0xeef2f6); box(g, 3.4, 1.3, 0.1, 5.2, 0.9, -2.35, 0xffb26b, { emi: 0xff7a1a, op: 0.9 });
    for (let i = 0; i < 5; i++) cyl(g, 0.45, 2.2, -8.5 + i * 1.1, 0.2, 0.6, 0x3f7fe0, { seg: 16 });
    for (let i = 0; i < 4; i++) cyl(g, 0.7, 2.6, 0.5 + i * 1.7, 0.2, 0.9, 0xb7c2d0, { seg: 18 });
    box(g, 3.4, 0.9, 2.2, 8, 0.2, 3.6, 0x59636f); cyl(g, 0.5, 5, 8, 1.2, 3.6, 0x1f5fbf, { rz: Math.PI / 2 });
    box(g, 12, 0.14, 0.14, -3, 4.6, -4.4, 0x9aa7b8);
    for (let i = 0; i < 3; i++) paleteComCaixas(g, -8 + i * 1.5, 4.8, 1 + (i % 2), 0xc89b63);
    pessoa(g, -2.5, 3.2, 0x1f5fbf); pessoa(g, 3.2, 3, 0xf26b21);
  },
  pcp(g, w, d) {
    for (let i = 0; i < 3; i++) for (let j = 0; j < 2; j++) {
      box(g, 3, 0.1, 1.3, -2.8 + j * 4.4 + 0.2, 0.9, -3.8 + i * 3.4 + 0.2, 0xffffff); box(g, 0.1, 0.9, 0.1, -3.9 + j * 4.4 + 0.2, 0.2, -3.8 + i * 3.4 + 0.2, 0x9aa7b8);
      box(g, 0.1, 0.55, 0.9, -2.8 + j * 4.4, 1.0, -3.8 + i * 3.4, 0x2d3640); box(g, 0.04, 0.4, 0.8, -2.75 + j * 4.4, 1.07, -3.8 + i * 3.4, 0x5bd0ff, { emi: 0x2fa3ff });
      cyl(g, 0.25, 0.5, -2.2 + j * 4.4, 0.2, -3 + i * 3.4, 0x1f5fbf);
    }
    box(g, 0.2, 2.2, 4, 4.7, 0.2, 0, 0x2d3640); box(g, 0.1, 1.7, 3.6, 4.58, 0.45, 0, 0x2f7fe0, { emi: 0x1f5fe0 });
    pessoa(g, 1.6, 1.2, 0x2f4a73, 0xffffff);
  },
  almoxarifado(g, w, d) {
    const rack = (x, z, len, cor) => {
      for (let i = 0; i <= 3; i++) box(g, 0.15, 3.2, 0.15, x - len / 2 + i * len / 3, 0.2, z, 0x1f5fbf);
      for (const y of [0.7, 1.7, 2.7]) box(g, len, 0.1, 1.1, x, y, z, 0x9aa7b8);
      for (const y of [0.8, 1.8]) for (let i = 0; i < 3; i++) box(g, 1.4, 0.7, 0.9, x - len / 3 + i * len / 3, y, z, i % 2 ? cor : 0xc89b63);
    };
    rack(-4.8, -3.6, 8.6, 0xd8b078); rack(4.8, -3.6, 8.6, 0xc89b63);
    rack(-4.8, -0.6, 8.6, 0xc89b63); rack(4.8, -0.6, 8.6, 0xd8b078);
    paleteComCaixas(g, -7, 3.4, 2); paleteComCaixas(g, -5.4, 3.4, 1, 0xd8b078); paleteComCaixas(g, 6, 3.4, 2, 0xd8b078);
    box(g, 3.2, 0.9, 1.4, 1, 0.2, 3.5, 0xeef2f6); box(g, 3.2, 0.08, 1.4, 1, 1.1, 3.5, 0x1f5fbf);
    pessoa(g, 1.2, 2.4, 0x1f5fbf);
  },
  pd(g, w, d) {
    for (let i = 0; i < 2; i++) { box(g, 4.6, 0.9, 1.4, -1.5, 0.2, -4 + i * 3, 0xeef2f6); box(g, 4.6, 0.08, 1.4, -1.5, 1.1, -4 + i * 3, 0x1f5fbf); }
    box(g, 1.6, 1.4, 1.6, 3, 0.2, -3.3, 0xffffff); box(g, 1.3, 0.8, 0.1, 3, 0.55, -2.45, 0x9fd3ff, { op: 0.5, rough: 0.2 }); box(g, 0.6, 0.6, 0.6, 3, 1.6, -3.3, 0xf26b21);
    box(g, 0.12, 2.0, 3.6, 4.7, 0.3, 2, 0xffffff); box(g, 0.05, 1.5, 3.2, 4.6, 0.55, 2, 0xf4f7fb);
    cyl(g, 0.4, 3.8, -1.5, 1.2, 3.4, 0x3f7fe0, { rz: Math.PI / 2 }); box(g, 0.3, 1.1, 0.3, -2.9, 0.2, 3.4, 0x6b7787); box(g, 0.3, 1.1, 0.3, -0.1, 0.2, 3.4, 0x6b7787);
    pessoa(g, 1.8, -0.2, 0xffffff, 0x1f5fbf);
  },
};

/* ------------------------------------------------------------------ montagem */
function montarCena() {
  scene = new THREE.Scene();
  const w = stage.clientWidth, h = stage.clientHeight;
  renderer = new THREE.WebGLRenderer({ antialias: !celular, alpha: true, powerPreference: "high-performance" });
  renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, celular ? 1.5 : 2));
  renderer.setSize(w, h);
  renderer.shadowMap.enabled = true; renderer.shadowMap.type = THREE.PCFSoftShadowMap;
  stage.querySelector(".p360-canvas").appendChild(renderer.domElement);

  camera = new THREE.OrthographicCamera(-40, 40, 40, -40, 1, 500);
  resetarCamera(true);
  controls = new OrbitControls(camera, renderer.domElement);
  controls.enableDamping = true; controls.dampingFactor = 0.09; controls.screenSpacePanning = true;
  controls.minPolarAngle = THREE.MathUtils.degToRad(18); controls.maxPolarAngle = THREE.MathUtils.degToRad(74);
  controls.minZoom = 0.55; controls.maxZoom = 5; controls.zoomSpeed = 0.9; controls.rotateSpeed = 0.7;
  if (cena.alvo0) controls.target.copy(cena.alvo0); controls.update();
  controls.addEventListener("change", () => { atualizarRotulos(); });

  scene.add(new THREE.HemisphereLight(0xffffff, 0xb7c4d6, 1.25));
  const sol = new THREE.DirectionalLight(0xffffff, 2.1);
  sol.position.set(-40, 70, 35); sol.castShadow = true;
  sol.shadow.mapSize.set(celular ? 1024 : 2048, celular ? 1024 : 2048);
  Object.assign(sol.shadow.camera, { left: -52, right: 52, top: 52, bottom: -52, near: 10, far: 220 });
  sol.shadow.bias = -0.0005; sol.shadow.normalBias = 0.04;
  scene.add(sol);

  // chão geral, ruas e pátio
  box(scene, 100, 0.4, 96, 0, -0.4, TZ + 2, 0xe6ebf2, { sombra: false });
  box(scene, 104, 0.1, 7, 0, 0, 25, 0xc9d1dc, { sombra: false });            // rua da frente: os caminhões passam aqui
  for (let x = -48; x < 50; x += 6) box(scene, 2.6, 0.04, 0.2, x, 0.12, 25, 0xf8fafc, { sombra: false });
  box(scene, 7, 0.1, 40, -29, 0, 5, 0xc9d1dc, { sombra: false });           // acesso às docas (oeste)
  // piso do galpão (azul clarinho, como o piso real) + corredor central cinza, que desce até a rua
  const G = GALPAO, GW = G.x1 - G.x0, GL = G.z1 - G.z0, CL = 25 - G.z0;
  box(scene, GW, 0.2, GL, 0, 0, (G.z0 + G.z1) / 2, 0xdce6f4, { sombra: false });
  box(scene, G.corr * 2, 0.24, CL, 0, 0, G.z0 + CL / 2, 0xcbd3de, { sombra: false });
  for (const sx of [-G.corr, G.corr]) box(scene, 0.22, 0.06, CL, sx, 0.24, G.z0 + CL / 2, 0xf2c230, { sombra: false });   // faixas amarelas
  for (let z = G.z0 + 2; z < 21; z += 4) box(scene, 0.2, 0.04, 1.6, 0, 0.27, z, 0xf8fafc, { sombra: false });
  box(scene, 20, 0.2, 12, -13, 0, 13, 0xf6f8fb, { sombra: false });         // piso PCP / P&D
  box(scene, 20, 0.2, 12, 13, 0, 13, 0xe9edf3, { sombra: false });          // piso do almoxarifado
  // paredes: as que dão para a câmera (leste e frente) ficam baixas para o interior aparecer
  const alta = 3.4, baixa = 0.55, div = 1.5;
  parede(G.x0, G.z0, G.x0, G.z1, alta); parede(G.x0, G.z0, G.x1, G.z0, alta);                      // oeste e fundo
  parede(G.x1, G.z0, G.x1, G.z1, baixa);                                                             // leste
  parede(G.x0, G.z1, -G.corr, G.z1, baixa); parede(G.corr, G.z1, G.x1, G.z1, baixa);                // frente (abre no corredor)
  for (const z of [-26, -16, -6]) parede(G.x0, z, -G.corr, z, div, 0xe9eef5, 0.22);                 // divisórias das baias à esquerda
  parede(-13, -6, -13, G.z1, div, 0xe9eef5, 0.22);                                                    // Expedição | Qualidade
  for (const z of [-24, -12]) parede(G.corr, z, G.x1, z, div, 0xe9eef5, 0.22);                       // baias à direita
  for (const x of [9.67, 16.33]) parede(x, G.z0, x, -24, div, 0xe9eef5, 0.22);                       // Metal | PIG | Borracha
  // PCP e P&D (canto esquerdo, abaixo de Qualidade/Expedição)
  parede(-23, 7, -23, 19, alta); parede(-23, 7, -G.corr, 7, alta);
  parede(-G.corr, 7, -G.corr, 19, baixa); parede(-23, 19, -G.corr, 19, baixa); parede(-13, 7, -13, 19, div, 0xe9eef5, 0.22);
  // almoxarifado: aberto, só um muro baixo marcando o espaço
  parede(G.corr, 7, G.x1, 7, baixa, 0xe9eef5, 0.22); parede(G.x1, 7, G.x1, 19, baixa, 0xe9eef5, 0.22); parede(G.corr, 19, G.x1, 19, baixa, 0xe9eef5, 0.22);
  // faixa azul (identidade) no topo das paredes altas
  for (const [x1, z1, x2, z2] of [[G.x0, G.z0, G.x0, G.z1], [G.x0, G.z0, G.x1, G.z0], [-23, 7, -23, 19], [-23, 7, -G.corr, 7]])
    box(scene, Math.abs(x2 - x1) || 0.34, 0.25, Math.abs(z2 - z1) || 0.34, (x1 + x2) / 2, 0.2 + alta, (z1 + z2) / 2, 0x1f5fbf, { sombra: false });
  // paisagismo nas bordas
  [[-34, -32], [-34, -18], [-34, 26], [36, -32], [36, -14], [36, 4], [36, 20], [-30, 33], [-16, 33], [-2, 33], [12, 33], [26, 33], [-14, -42], [0, -42], [14, -42]]
    .forEach(([x, z], i) => arvore(x, z, 0.9 + (i % 3) * 0.15));

  // áreas
  Object.entries(LAYOUT).forEach(([id, L]) => {
    const g = new THREE.Group(); g.position.set(L.cx, 0.2, L.cz); scene.add(g);
    CONSTRUTORES[id] && CONSTRUTORES[id](g, L.w, L.d);
    const pad = new THREE.Mesh(new THREE.PlaneGeometry(L.w - 0.5, L.d - 0.5), new THREE.MeshBasicMaterial({ color: COR_STATUS.sem_dados, transparent: true, opacity: 0.18, depthWrite: false }));
    pad.rotation.x = -Math.PI / 2; pad.position.set(L.cx, 0.24, L.cz); pad.renderOrder = 1; scene.add(pad);
    const bordas = [];
    for (const [bw, bd, bx, bz] of [[L.w - 0.5, 0.22, 0, -(L.d - 0.5) / 2], [L.w - 0.5, 0.22, 0, (L.d - 0.5) / 2], [0.22, L.d - 0.5, -(L.w - 0.5) / 2, 0], [0.22, L.d - 0.5, (L.w - 0.5) / 2, 0]]) {
      const b = new THREE.Mesh(new THREE.BoxGeometry(bw, 0.08, bd), new THREE.MeshBasicMaterial({ color: COR_STATUS.sem_dados }));
      b.position.set(L.cx + bx, 0.27, L.cz + bz); b.renderOrder = 2; scene.add(b); bordas.push(b);
    }
    const hit = new THREE.Mesh(new THREE.BoxGeometry(L.w - 0.3, 5, L.d - 0.3), new THREE.MeshBasicMaterial({ visible: false }));
    hit.position.set(L.cx, 2.7, L.cz); hit.userData.areaId = id; scene.add(hit); cena.hits.push(hit);
    const halo = new THREE.Mesh(new THREE.PlaneGeometry(L.w + 1.8, L.d + 1.8), new THREE.MeshBasicMaterial({ color: COR_STATUS.critico, transparent: true, opacity: 0, depthWrite: false }));
    halo.rotation.x = -Math.PI / 2; halo.position.set(L.cx, 0.21, L.cz); halo.renderOrder = 0; scene.add(halo);   // halo vermelho pulsando sob a área crítica
    cena.areas[id] = { grupo: g, pad, bordas, L, halo };
    // rótulo (HTML)
    const el = document.createElement("div"); el.className = "p360-label"; el.dataset.id = id;
    el.innerHTML = `<span class="p360-dot"></span><span>${esc(L.curto)}</span><span class="p360-cont" title="Itens atrasados"></span>`;
    stage.querySelector(".p360-labels").appendChild(el); cena.labels[id] = el;
    el.addEventListener("mouseenter", () => definirHover(id));
    cena.pos = cena.pos || {};
    el.addEventListener("mouseleave", () => definirHover(null));
    el.addEventListener("click", ev => { ev.stopPropagation(); abrirModal(id); });
  });

  montarFluxos();
  // veículos: um caminhão parado nas docas (oeste); dois passam pela rua da frente, em sentidos opostos; duas empilhadeiras no corredor
  const doca = caminhao(0x1f5fbf); doca.rotation.y = Math.PI / 2; doca.position.set(-27.2, 0.1, -2.6); scene.add(doca);
  const t2 = caminhao(0xf26b21); t2.position.set(-52, 0.1, 23.4); scene.add(t2);
  cena.moveis.push({ obj: t2, tipo: "percurso", eixo: "x", ini: -54, fim: 54, vel: 3.6 });
  const t3 = caminhao(0x1f5fbf); t3.rotation.y = Math.PI; t3.position.set(20, 0.1, 26.6); scene.add(t3);
  cena.moveis.push({ obj: t3, tipo: "percurso", eixo: "x", ini: 54, fim: -54, vel: 2.8 });
  const f1 = empilhadeira(); f1.position.set(-1.5, 0.1, -20); scene.add(f1);
  cena.moveis.push({ obj: f1, tipo: "vaiVem", eixo: "z", ini: -30, fim: -2, vel: 2.2, rot: true });
  const f2 = empilhadeira(); f2.position.set(1.5, 0.1, 0); scene.add(f2);
  cena.moveis.push({ obj: f2, tipo: "vaiVem", eixo: "z", ini: -14, fim: 9, vel: 1.6, rot: true, fase: 2 });

  window.addEventListener("resize", ajustar);
  if (window.ResizeObserver) new ResizeObserver(() => ajustar()).observe(stage);   // o palco muda de altura quando a página termina de carregar
  ajustar();
  ligarInteracao();
  cena.pronta = true;
  atualizarCena();
  atualizarRotulos();
  laco();
}

/* ------------------------------------------------------------------ setas de fluxo de produção (editável) */
/* De onde o trabalho sai para onde ele vai. A cor segue o status da área de ORIGEM: o ponto que está segurando o fluxo fica evidente.
   pts = caminho [x, z] pelo corredor central (cada fluxo usa uma raia própria para as setas não se sobreporem). */
const FLUXOS = [
  { de: "corte", pts: [[-2.4, -19.5], [-0.9, -19.5], [-0.9, -12.5], [-2.4, -12.5]] },        // Corte → Espumagem
  { de: "espumagem", pts: [[-2.4, -9.5], [-0.9, -9.5], [-0.9, -2.5], [-2.4, -2.5]] },       // Espumagem → Qualidade
  { de: "silicone", pts: [[2.4, -16.5], [0.9, -16.5], [0.9, 0.5], [-2.4, 0.5]] },           // Silicone → Qualidade
  { de: "pu", pts: [[2.6, -3], [2.0, -3], [2.0, 1.8], [-2.4, 1.8]] },                       // PU → Qualidade
  { de: "qualidade", pts: [[-9.5, -1], [-16.5, -1]] },                                       // Qualidade → Expedição
];
function montarFluxos() {
  const shape = new THREE.Shape(); shape.moveTo(0, 0.55); shape.lineTo(-0.5, -0.3); shape.lineTo(0, -0.05); shape.lineTo(0.5, -0.3); shape.closePath();
  const geo = new THREE.ShapeGeometry(shape); geo.rotateX(-Math.PI / 2);   // deitada no chão, "frente" = -z
  cena.fluxos = FLUXOS.map(f => {
    const pts = f.pts.map(([x, z]) => new THREE.Vector3(x, 0.34, z)), seg = []; let len = 0;
    for (let i = 0; i < pts.length - 1; i++) { const d = pts[i + 1].distanceTo(pts[i]); seg.push({ a: pts[i], b: pts[i + 1], d, ini: len }); len += d; }
    const n = Math.max(2, Math.round(len / 2.4)), chev = [];
    const m = new THREE.MeshBasicMaterial({ color: COR_STATUS.sem_dados, transparent: true, opacity: 0.9, depthWrite: false, side: THREE.DoubleSide });
    for (let i = 0; i < n; i++) { const c = new THREE.Mesh(geo, m); c.renderOrder = 4; scene.add(c); chev.push(c); }
    return { de: f.de, seg, len, chev, mat: m, esp: len / n };
  });
  cena.fluxoVisivel = true;
}
function atualizarFluxos() {
  if (!cena.fluxos) return;
  cena.fluxos.forEach(f => f.mat.color.setHex(COR_STATUS[corStatus(f.de)]));
}
function mostrarFluxos(v) { cena.fluxoVisivel = v; (cena.fluxos || []).forEach(f => f.chev.forEach(c => { c.visible = v; })); }
function animarFluxos(t) {
  if (!cena.fluxos || !cena.fluxoVisivel) return;
  cena.fluxos.forEach(f => {
    const off = reduzMovimento ? 0 : (t * 1.6) % f.esp;
    f.chev.forEach((c, i) => {
      const sdist = (i * f.esp + off) % f.len; let sg = f.seg[f.seg.length - 1];
      for (const x of f.seg) if (sdist <= x.ini + x.d) { sg = x; break; }
      const u = Math.min(1, Math.max(0, (sdist - sg.ini) / sg.d)), dx = sg.b.x - sg.a.x, dz = sg.b.z - sg.a.z;
      c.position.set(sg.a.x + dx * u, 0.34, sg.a.z + dz * u); c.rotation.y = Math.atan2(-dx, -dz);
    });
  });
}

const FIT = { hw: 40, hh: 36 };
function resetarCamera(semControles) {
  // vista "de cima inclinada": o comprimento da planta corre na vertical da tela
  const el = THREE.MathUtils.degToRad(52), az = THREE.MathUtils.degToRad(10), dist = 150;
  camera.position.set(dist * Math.sin(az) * Math.cos(el), dist * Math.sin(el), TZ + dist * Math.cos(az) * Math.cos(el));
  camera.zoom = 1; camera.lookAt(0, 0, TZ); camera.updateMatrixWorld(); camera.updateProjectionMatrix();
  // centraliza: mede a caixa da planta (galpão, administração, docas e rua da frente) na tela e desloca a câmera para o meio dela
  let mnx = 1e9, mxx = -1e9, mny = 1e9, mxy = -1e9; const v = new THREE.Vector3();
  for (const x of [-31, 25]) for (const y of [0, 4]) for (const z of [-38, 29]) {
    v.set(x, y, z).applyMatrix4(camera.matrixWorldInverse); mnx = Math.min(mnx, v.x); mxx = Math.max(mxx, v.x); mny = Math.min(mny, v.y); mxy = Math.max(mxy, v.y);
  }
  const cx = (mnx + mxx) / 2, cy = (mny + mxy) / 2, dir = new THREE.Vector3(), dre = new THREE.Vector3(), dup = new THREE.Vector3();
  camera.matrixWorld.extractBasis(dre, dup, dir);
  const desl = dre.multiplyScalar(cx).add(dup.multiplyScalar(cy));
  camera.position.add(desl);
  const alvo = new THREE.Vector3(0, 0, TZ).add(desl); camera.lookAt(alvo); camera.updateMatrixWorld();
  FIT.hw = (mxx - mnx) / 2; FIT.hh = (mxy - mny) / 2;
  if (controls) { controls.target.copy(alvo); if (!semControles) controls.update(); } else cena.alvo0 = alvo;
  if (!semControles) { ajustar(); atualizarRotulos(); }
}
function ajustar() {
  const w = stage.clientWidth, h = stage.clientHeight; if (!w || !h) return;
  renderer.setSize(w, h);
  const asp = w / h, meio = Math.max(FIT.hh, FIT.hw / asp) * 1.1;   // a planta inteira, centralizada, em qualquer proporção de tela
  camera.left = -meio * asp; camera.right = meio * asp; camera.top = meio; camera.bottom = -meio;
  camera.updateProjectionMatrix(); atualizarRotulos();
}

/* ------------------------------------------------------------------ status, hover, rótulos */
function corStatus(id) { const a = ESTADO.dados[id]; return a ? a.status : "sem_dados"; }
function atualizarCena() {
  Object.entries(cena.areas).forEach(([id, A]) => {
    const st = corStatus(id), cor = COR_STATUS[st];
    A.pad.material.color.setHex(cor); A.bordas.forEach(b => b.material.color.setHex(cor));
    const el = cena.labels[id]; el.querySelector(".p360-dot").style.background = CSS_STATUS[st];
    const a = ESTADO.dados[id], n = a ? a.atrasados : 0, c = el.querySelector(".p360-cont");
    c.textContent = n ? "⚠ " + n : "";
  });
  atualizarFluxos(); pintarRotulos();
}
/* classes dos rótulos: status, destaque (mouse / modo TV), atrasados, filtro por pedido, piscada de piora */
function pintarRotulos() {
  const dest = idDestaque(), f = ESTADO.filtroAreas;
  Object.entries(cena.labels).forEach(([id, el]) => {
    const a = ESTADO.dados[id];
    el.className = "p360-label st-" + corStatus(id) + (dest === id ? " hover" : "") + (a && a.atrasados ? " tem-atraso" : "") +
      (f ? (f.has(id) ? " acesa" : " apagado") : "") + (ESTADO.piscou && ESTADO.piscou.has(id) ? " piscou" : "");
  });
  colabSincronizar();
}
function idDestaque() { return ESTADO.hover || ESTADO.foco || null; }
function definirHover(id) {
  if (ESTADO.hover === id) return;
  ESTADO.hover = id;
  pintarRotulos();
  if (renderer) renderer.domElement.style.cursor = id ? "pointer" : "grab";
  agendarTip();
}

/* ---- plaquinha translúcida de KPIs (passar o mouse; no modo TV acompanha o rodízio) ---- */
const tipEl = document.getElementById("p360Tip");
function tipHtml(id) {
  const a = ESTADO.dados[id], L = LAYOUT[id] || {}, st = a ? a.status : "sem_dados";
  if (L.placeholder) return `<h5>🏗️ ${esc(L.curto)}</h5><div class="mais">Área ainda a estruturar no sistema.</div>`;
  const ks = a ? (a.kpis && a.kpis.length ? a.kpis : (a.metricas || []).map(m => ({ rot: m.rot, valor: String(m.valor), tom: m.alerta ? "ruim" : "" }))) : [];
  return `<h5><span class="p360-dot" style="width:10px;height:10px;border-radius:50%;display:inline-block;background:${CSS_STATUS[st]}"></span>${esc(a ? a.rotulo : L.curto)} <span class="p360-badge" style="background:${CSS_STATUS[st]}">${ROT_STATUS[st]}</span></h5>` +
    (ks.length ? ks.map(k => `<div class="k t-${esc(k.tom || "")}"><span>${esc(k.rot)}</span><b>${esc(k.valor)}</b></div>`).join("") : `<div class="mais">Sem dados disponíveis agora.</div>`) +
    `<div class="mais">Clique na área para ver pedidos e riscos</div>`;
}
function agendarTip() {
  clearTimeout(ESTADO.tipT);
  const id = idDestaque();
  if (!id || ESTADO.modal || celular) { esconderTip(); return; }
  if (ESTADO.tv && ESTADO.foco === id && !ESTADO.hover) { mostrarTip(id); return; }
  ESTADO.tipT = setTimeout(() => mostrarTip(id), 280);   // aparece "brevemente" depois de parar o mouse na área
}
function mostrarTip(id) {
  if (!tipEl || idDestaque() !== id || ESTADO.modal) return;
  tipEl.innerHTML = tipHtml(id); tipEl.hidden = false; ESTADO.tipId = id; posicionarTip();
  requestAnimationFrame(() => tipEl.classList.add("on"));
}
function esconderTip() { if (!tipEl) return; tipEl.classList.remove("on"); ESTADO.tipId = null; clearTimeout(ESTADO.tipT); setTimeout(() => { if (!ESTADO.tipId) tipEl.hidden = true; }, 200); }
function atualizarTip() { if (ESTADO.tipId && idDestaque() === ESTADO.tipId) { tipEl.innerHTML = tipHtml(ESTADO.tipId); posicionarTip(); } }
function posicionarTip() {
  const id = ESTADO.tipId, pos = cena.pos && cena.pos[id]; if (!pos || tipEl.hidden) return;
  const w = stage.clientWidth, h = stage.clientHeight, tw = tipEl.offsetWidth, th = tipEl.offsetHeight;
  const lw = (cena.labels[id] ? cena.labels[id].offsetWidth : 80) / 2 + 12;   // sai ao lado do rótulo, sem cobri-lo
  let x = pos.x + lw; if (x + tw > w - 8) x = pos.x - tw - lw;
  x = Math.max(8, Math.min(x, w - tw - 8));
  const y = Math.max(8, Math.min(pos.y - th / 2, h - th - 8));
  tipEl.style.left = x + "px"; tipEl.style.top = y + "px";
}

/* ---- janela centralizada (abre no clique, não ao passar o mouse) ---- */
const modal = document.getElementById("p360Modal"), modalCaixa = document.getElementById("p360ModalCaixa");
function abrirModal(id) {
  const a = ESTADO.dados[id], L = LAYOUT[id], nome = a ? a.rotulo : (L ? L.curto : id), st = a ? a.status : "sem_dados";
  const vazio = !a || !((a.blocos && a.blocos.length) || (a.metricas && a.metricas.length));
  const corpo = vazio ? `<div class="p360-vazio-grande">${L && L.placeholder ? "🏗️ Área ainda a estruturar no sistema. Aqui entrará o Almoxarifado." : "Sem dados disponíveis agora para esta área."}</div>` : detalhesHtml(a);
  document.getElementById("p360ModalTitulo").innerHTML = `<span class="p360-humor-t">${a && a.risco ? a.risco.humor : "🏭"}</span> ${esc(nome)} <span class="p360-badge" style="background:${CSS_STATUS[st]}">${L && L.placeholder ? "A estruturar" : ROT_STATUS[st]}</span>`;
  const ir = document.getElementById("p360ModalAbrir");
  if (a && a.url) { ir.href = a.url; ir.textContent = a.url_texto + " →"; ir.style.display = ""; } else ir.style.display = "none";
  document.getElementById("p360ModalCorpo").innerHTML = corpo;
  document.getElementById("p360ModalCorpo").scrollTop = 0;
  modal.hidden = false; ESTADO.modal = id; document.documentElement.classList.add("p360-sem-rolagem");
  modalCaixa.focus({ preventScroll: true });
}
function fecharModal() { modal.hidden = true; ESTADO.modal = null; if (ESTADO.pendente) { const j = ESTADO.pendente; ESTADO.pendente = null; aplicarDados(j); } modalCaixa.classList.remove("expandida"); document.getElementById("p360ModalExpandir").textContent = "⤢ Expandir"; document.documentElement.classList.remove("p360-sem-rolagem"); }
document.getElementById("p360ModalFechar").addEventListener("click", fecharModal);
modal.addEventListener("click", ev => { if (ev.target === modal) fecharModal(); });
document.addEventListener("keydown", ev => { if (ev.key === "Escape" && ESTADO.modal) fecharModal(); });
document.getElementById("p360ModalExpandir").addEventListener("click", ev => {
  const ex = modalCaixa.classList.toggle("expandida"); ev.currentTarget.textContent = ex ? "⤡ Reduzir" : "⤢ Expandir";
});
const _v = new THREE.Vector3();
function atualizarRotulos() {
  if (!cena.pronta) return;
  const w = stage.clientWidth, h = stage.clientHeight;
  Object.entries(cena.labels).forEach(([id, el]) => {
    const L = LAYOUT[id]; _v.set(L.cx, 4.3, L.cz).project(camera);
    const dy = (L.dy || 0) * (celular ? 0.85 : 1), dx = (L.dx || 0) * (celular ? 1.6 : 1);
    const px = (_v.x * 0.5 + 0.5) * w + dx, py = (-_v.y * 0.5 + 0.5) * h + dy;
    el.style.transform = `translate(-50%,-50%) translate(${px}px,${py}px)`;
    (cena.pos = cena.pos || {})[id] = { x: px, y: py };
  });
  if (ESTADO.tipId) posicionarTip();
}

/* ------------------------------------------------------------------ interação */
function pegarArea(ev) {
  const r = renderer.domElement.getBoundingClientRect();
  raycaster.setFromCamera(new THREE.Vector2(((ev.clientX - r.left) / r.width) * 2 - 1, -((ev.clientY - r.top) / r.height) * 2 + 1), camera);
  const h = raycaster.intersectObjects(cena.hits, false);
  return h.length ? h[0].object.userData.areaId : null;
}
function ligarInteracao() {
  raycaster = new THREE.Raycaster();
  const cv = renderer.domElement; let ini = null;
  cv.style.cursor = "grab";
  cv.addEventListener("pointerdown", e => { ini = { x: e.clientX, y: e.clientY }; cv.style.cursor = "grabbing"; esconderTip(); });
  cv.addEventListener("pointermove", e => {
    if (e.pointerType === "touch" || (e.buttons && e.buttons !== 0)) return;
    const cid = pegarColab(e);          // avatar de colaborador tem prioridade sobre a área
    if (cid != null) {
      if (COLAB.hoverAv !== cid) { COLAB.hoverAv = cid; colabMostrarTip(cid, false); colabMarcarLista(); }
      cv.style.cursor = "pointer"; definirHover(null); return;
    }
    if (COLAB.hoverAv != null) { COLAB.hoverAv = null; colabMarcarLista(); if (COLAB.sel) colabMostrarTip(COLAB.sel, true); else colabEsconderTip(); }
    definirHover(pegarArea(e));        // só destaca o setor; a janela abre no clique
  });
  cv.addEventListener("pointerleave", () => { definirHover(null); if (COLAB.hoverAv != null) { COLAB.hoverAv = null; colabMarcarLista(); if (!COLAB.sel) colabEsconderTip(); } });
  cv.addEventListener("pointerup", e => {
    cv.style.cursor = ESTADO.hover ? "pointer" : "grab";
    if (!ini) return; const moveu = Math.hypot(e.clientX - ini.x, e.clientY - ini.y) > 6; ini = null; if (moveu) return;
    const cid = pegarColab(e);          // clique num avatar: seleciona (e rola a lista até o nome)
    if (cid != null) { colabSelecionar(cid, { rolar: true, alternar: true }); return; }
    const id = pegarArea(e);
    if (id) abrirModal(id);
  });
}

/* ------------------------------------------------------------------ animação */
const relogio = new THREE.Clock();
function laco() {
  requestAnimationFrame(laco);
  const dt = Math.min(relogio.getDelta(), 0.1), t = relogio.elapsedTime;
  if (!reduzMovimento) cena.moveis.forEach(m => {
    if (m.tipo === "percurso") { const p = m.obj.position, sg = Math.sign(m.fim - m.ini); p[m.eixo] += sg * m.vel * dt; if ((p[m.eixo] - m.fim) * sg > 0) p[m.eixo] = m.ini; }
    else {
      const amp = (m.fim - m.ini) / 2, c = (m.fim + m.ini) / 2, s = Math.sin(t * m.vel * 0.25 + (m.fase || 0));
      m.obj.position[m.eixo] = c + amp * s;
      if (m.rot) m.obj.rotation.y = (m.eixo === "z" ? (Math.cos(t * m.vel * 0.25 + (m.fase || 0)) > 0 ? -Math.PI / 2 : Math.PI / 2) : 0);
      if (m.eixo === "x") m.obj.rotation.y = Math.cos(t * m.vel * 0.25 + (m.fase || 0)) > 0 ? 0 : Math.PI;
    }
  });
  const ponte = cena.areas.projeto_especial && cena.areas.projeto_especial.grupo.getObjectByName("ponte");
  if (ponte && !reduzMovimento) ponte.position.x = 1.5 + 6 * Math.sin(t * 0.25);
  const filtro = ESTADO.filtroAreas;
  Object.entries(cena.areas).forEach(([id, A]) => {
    const st = corStatus(id), acesa = filtro && filtro.has(id), hov = ESTADO.hover === id || ESTADO.foco === id || ESTADO.modal === id || acesa;
    const pulso = st === "critico" && !reduzMovimento ? 0.12 * Math.sin(t * 4) : 0;
    A.pad.material.opacity = filtro && !acesa ? 0.06 : (hov ? 0.5 : 0.18) + pulso;
    const esc_ = hov ? 1.9 : 1; A.bordas.forEach(b => { b.scale.y = esc_; });
    A.halo.material.opacity = st === "critico" && !(filtro && !acesa) ? (reduzMovimento ? 0.22 : 0.12 + 0.14 * (0.5 + 0.5 * Math.sin(t * 3))) : 0;   // halo pulsando sob a área crítica
  });
  animarFluxos(t);
  if (COLAB.pronto) colabAnimar(t, dt);
  controls.update();
  renderer.render(scene, camera);
}

/* ------------------------------------------------------------------ início */
function webglOk() { try { const c = document.createElement("canvas"); return !!(window.WebGLRenderingContext && (c.getContext("webgl2") || c.getContext("webgl"))); } catch (e) { return false; } }

function trocarVisao(v) {
  document.querySelectorAll("[data-visao]").forEach(b => b.classList.toggle("active", b.dataset.visao === v));
  document.getElementById("p360Cena").style.display = v === "3d" ? "" : "none";
  document.getElementById("p360Lista").style.display = v === "lista" ? "" : "none";
  if (v === "3d" && cena.pronta) { ajustar(); }
  try { localStorage.setItem("planta360Visao", v); } catch (e) {}
}
document.querySelectorAll("[data-visao]").forEach(b => b.addEventListener("click", () => trocarVisao(b.dataset.visao)));
document.getElementById("p360Reset").addEventListener("click", () => resetarCamera(false));
document.getElementById("p360Tela").addEventListener("click", () => { const el = document.getElementById("p360Raiz"); if (document.fullscreenElement) document.exitFullscreen(); else if (el.requestFullscreen) el.requestFullscreen(); });
document.addEventListener("fullscreenchange", () => setTimeout(() => cena.pronta && ajustar(), 100));
async function recarregar(forcar) {
  try { const r = await fetch(CFG.urlStatus + (forcar ? "?forcar=1" : ""), { headers: { "X-Requested-With": "fetch" } }); if (r.ok) { const j = await r.json(); if (ESTADO.modal) ESTADO.pendente = j; else aplicarDados(j); } } catch (e) {}   // janela aberta: não mexe na tela (guarda e aplica ao fechar)
}
document.getElementById("p360Atualizar").addEventListener("click", () => recarregar(true));

/* ------------------------------------------------------------------ busca por PV / cliente */
const qEl = document.getElementById("p360Q"), sugEl = document.getElementById("p360Sug"), pedEl = document.getElementById("p360Pedido");
const norm = t => String(t == null ? "" : t).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
function nomeArea(id) { const a = ESTADO.dados[id]; return a ? a.rotulo : ((LAYOUT[id] && LAYOUT[id].curto) || id); }
function sugestoes(q) {
  const n = norm(q).trim(); if (!n) return [];
  const achados = (ESTADO.busca || []).filter(e => norm(e.pv).includes(n) || norm(e.cliente).includes(n));
  const lista = achados.sort((a, b) => (norm(a.pv).startsWith(n) ? 0 : 1) - (norm(b.pv).startsWith(n) ? 0 : 1) || a.pv.localeCompare(b.pv, "pt", { numeric: true })).slice(0, 6)
    .map(e => ({ rot: `<b>PV ${esc(e.pv)}</b> · ${esc(e.cliente)}`, pvs: [e.pv] }));
  const porCli = {}; achados.forEach(e => { (porCli[e.cliente] = porCli[e.cliente] || []).push(e.pv); });
  const cli = Object.entries(porCli).filter(([c, v]) => v.length > 1 && norm(c).includes(n)).slice(0, 3).map(([c, v]) => ({ rot: `👥 Todos os pedidos de <b>${esc(c)}</b> (${v.length})`, pvs: v }));
  return cli.concat(lista);
}
function mostrarSug() {
  const q = qEl.value, sg = ESTADO.sug = sugestoes(q); ESTADO.sugI = -1;
  if (!q.trim()) { sugEl.hidden = true; return; }
  sugEl.innerHTML = sg.length ? sg.map((x, i) => `<button type="button" data-i="${i}">${x.rot}</button>`).join("") : `<button type="button" disabled>Nenhum pedido em aberto encontrado</button>`;
  sugEl.hidden = false;
}
function escolherFiltro(pvs, rot) {
  ESTADO.filtro = { pvs, rot }; sugEl.hidden = true; qEl.value = rot || ""; reaplicarFiltro();
}
function limparFiltro() { ESTADO.filtro = null; ESTADO.filtroAreas = null; qEl.value = ""; sugEl.hidden = true; pedEl.hidden = true; pintarRotulos(); }
function reaplicarFiltro() {
  const f = ESTADO.filtro; if (!f) { ESTADO.filtroAreas = null; if (pedEl) pedEl.hidden = true; return; }
  const porPv = new Map((ESTADO.busca || []).map(e => [e.pv, e]));
  const ents = f.pvs.map(pv => porPv.get(pv)).filter(Boolean);
  ESTADO.filtroAreas = new Set(ents.flatMap(e => e.onde.map(o => o.area)));
  const EMO = { atrasado: "🔴", risco: "🟡", sem_data: "⚪", ok: "🟢", liberado: "✅" };
  pedEl.innerHTML = `<h4><span>🔎 ${f.pvs.length > 1 ? esc(f.rot) : "Onde está o pedido"}</span><button type="button" id="p360LimparBusca" aria-label="Limpar busca">✕</button></h4>` +
    (ents.length ? ents.slice(0, 8).map(e => `<div class="pv">PV ${esc(e.pv)} <span>· ${esc(e.cliente)}</span></div>` +
      e.onde.map(o => `<a class="r-${esc(o.r)}" data-area="${esc(o.area)}" title="${esc(o.m)}">${EMO[o.r] || "•"} <span><b>${esc(nomeArea(o.area))}</b> — ${esc(o.txt)}${o.m ? " · " + esc(o.m) : ""}</span></a>`).join("")).join("") +
      (ents.length > 8 ? `<div class="pv"><span>+ ${ents.length - 8} pedidos</span></div>` : "") : `<div class="pv"><span>Este pedido não está mais em aberto em nenhuma área.</span></div>`);
  pedEl.hidden = false; pintarRotulos();
}
qEl.addEventListener("input", mostrarSug);
qEl.addEventListener("focus", () => { if (qEl.value.trim()) mostrarSug(); });
qEl.addEventListener("keydown", ev => {
  const n = (ESTADO.sug || []).length;
  if (ev.key === "ArrowDown" && n) { ESTADO.sugI = (ESTADO.sugI + 1) % n; }
  else if (ev.key === "ArrowUp" && n) { ESTADO.sugI = (ESTADO.sugI - 1 + n) % n; }
  else if (ev.key === "Enter") { const x = (ESTADO.sug || [])[Math.max(0, ESTADO.sugI)]; if (x) escolherFiltro(x.pvs, x.pvs.length > 1 ? x.rot.replace(/<[^>]+>/g, "") : "PV " + x.pvs[0]); ev.preventDefault(); return; }
  else if (ev.key === "Escape") { limparFiltro(); return; } else return;
  sugEl.querySelectorAll("button").forEach((b, i) => b.classList.toggle("on", i === ESTADO.sugI)); ev.preventDefault();
});
sugEl.addEventListener("click", ev => { const b = ev.target.closest("button[data-i]"); if (!b) return; const x = ESTADO.sug[+b.dataset.i]; escolherFiltro(x.pvs, x.pvs.length > 1 ? x.rot.replace(/<[^>]+>/g, "") : "PV " + x.pvs[0]); });
document.addEventListener("click", ev => { if (!ev.target.closest("#p360Busca")) sugEl.hidden = true; });
pedEl.addEventListener("click", ev => {
  if (ev.target.closest("#p360LimparBusca")) { limparFiltro(); return; }
  const a = ev.target.closest("a[data-area]"); if (a) abrirModal(a.dataset.area);
});

/* ------------------------------------------------------------------ setas de fluxo (liga/desliga) e modo TV */
const btnFluxo = document.getElementById("p360Fluxo"), btnTv = document.getElementById("p360Tv"), raiz = document.getElementById("p360Raiz");
let fluxoOn = true; try { fluxoOn = localStorage.getItem("planta360Fluxo") !== "0"; } catch (e) {}
function aplicarFluxoBtn() { btnFluxo.classList.toggle("active", fluxoOn); mostrarFluxos(fluxoOn); }
btnFluxo.addEventListener("click", () => { fluxoOn = !fluxoOn; try { localStorage.setItem("planta360Fluxo", fluxoOn ? "1" : "0"); } catch (e) {} aplicarFluxoBtn(); });

/* Modo TV: tela cheia, rótulos maiores e rodízio automático (a cada 8 s) pelas áreas críticas e em atenção, mostrando os KPIs de cada uma */
function sequenciaTv() {
  const as = Object.values(ESTADO.dados).filter(a => a.status !== "sem_dados");
  const crit = as.filter(a => a.status === "critico").sort((x, y) => y.pct_atraso - x.pct_atraso), aten = as.filter(a => a.status === "atencao");
  const lista = crit.concat(aten); return (lista.length ? lista : as).map(a => a.id);
}
function passoTv() {
  if (!ESTADO.tv) return;
  if (ESTADO.modal || ESTADO.filtro) return;                      // não atrapalha quem está olhando uma janela ou um pedido
  const seq = sequenciaTv(); if (!seq.length) return;
  ESTADO.tvI = ((ESTADO.tvI ?? -1) + 1) % seq.length; ESTADO.foco = seq[ESTADO.tvI];
  pintarRotulos(); agendarTip();
}
function entrarTv() {
  ESTADO.tv = true; raiz.classList.add("tv"); btnTv.classList.add("active"); btnTv.textContent = "✕ Sair do modo TV";
  if (raiz.requestFullscreen && !document.fullscreenElement) raiz.requestFullscreen().then(() => { ESTADO.tvFs = true; }).catch(() => {});
  ESTADO.tvI = -1; passoTv(); clearInterval(ESTADO.tvT); ESTADO.tvT = setInterval(passoTv, 8000);
  setTimeout(() => cena.pronta && ajustar(), 200);
}
function sairTv() {
  ESTADO.tv = false; ESTADO.foco = null; ESTADO.tvFs = false; clearInterval(ESTADO.tvT);
  raiz.classList.remove("tv"); btnTv.classList.remove("active"); btnTv.textContent = "📺 Modo TV";
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
  pintarRotulos(); agendarTip(); setTimeout(() => cena.pronta && ajustar(), 200);
}
btnTv.addEventListener("click", () => (ESTADO.tv ? sairTv() : entrarTv()));
document.addEventListener("fullscreenchange", () => { if (ESTADO.tv && ESTADO.tvFs && !document.fullscreenElement) sairTv(); });


/* ------------------------------------------------------------------ QUADRO DE COLABORADORES (05/10/2026) */
/* Avatares 3D por área + painel lateral. Os dados vêm do banco (tabela colaboradores_planta) via CFG.colab e as rotas
   /planta-360/colaboradores*. O posicionamento é automático: mede os obstáculos (máquinas, estoques) de cada área, monta uma
   grade de pontos livres e espalha os avatares neles; recalcula toda vez que o quadro muda. */
const COR_SETOR = {
  pu: "#1f9e89", rebarba: "#8e5bd6", espumagem: "#3f7fe0", corte: "#e0752d", metalmecanica: "#b5446e", projeto_especial: "#2c7a7b",
  pig_mandril: "#5a67d8", borracha: "#8a6a47", silicone: "#d97706", expedicao: "#0f766e", qualidade: "#4d7c0f", pcp: "#4338ca",
  pd: "#a21caf", almoxarifado: "#475569", geral: "#1e293b",
};
const AREA_PAI = { rebarba: "pu" };                       // a zona REBARBA fica dentro da área PU
const REBARBA = { x0: 7.3, x1: 9.5, z0: -7.4, z1: -5.0 };  // retângulo (coordenadas locais da área PU)
const GERAL_POS = { x: 0, z0: -7.5, passo: 1.5 };          // visão geral: corredor central, entre as raias das empilhadeiras
const COLAB = { lista: [], areas: [], editar: false, av: new Map(), sel: null, q: "", chip: null, visivel: true, obst: {}, tip: null, edit: null, confirma: null };
const hexNum = h => parseInt(h.replace("#", ""), 16);
const rotArea = id => { const a = COLAB.areas.find(x => x.id === id); return a ? a.rotulo : id; };
const corSetor = id => COR_SETOR[id] || "#475569";

/* ---- avatar ---- */
const GEO_AV = {};
function geoAv(k, f) { return GEO_AV[k] || (GEO_AV[k] = f()); }
function criarAvatar(c) {
  const g = new THREE.Group(); g.userData.colabId = c.id;
  const mt = (cor, o = {}) => new THREE.MeshStandardMaterial({ color: cor, roughness: 0.7, metalness: 0.05, ...o });
  const lider = !!c.lider, geral = c.area === "geral";
  const mats_ = [];
  const mk = (geo, material, x, y, z) => { mats_.push(material); const m = new THREE.Mesh(geo, material); m.position.set(x, y, z); m.castShadow = true; g.add(m); return m; };
  const base = new THREE.Mesh(geoAv("base", () => new THREE.CircleGeometry(0.46, 24)), new THREE.MeshBasicMaterial({ color: hexNum(corSetor(c.area)), transparent: true, opacity: 0.55, depthWrite: false }));
  base.rotation.x = -Math.PI / 2; base.position.y = 0.04; base.renderOrder = 3; g.add(base); mats_.push(base.material); base.userData.base = true;
  const anel = new THREE.Mesh(geoAv("anelBase", () => new THREE.RingGeometry(0.46, 0.56, 28)), new THREE.MeshBasicMaterial({ color: lider ? 0xf2c230 : 0xffffff, transparent: true, opacity: lider ? 0.95 : 0.7, depthWrite: false, side: THREE.DoubleSide }));
  anel.rotation.x = -Math.PI / 2; anel.position.y = 0.05; anel.renderOrder = 3; g.add(anel); mats_.push(anel.material);
  mk(geoAv("corpo", () => new THREE.CapsuleGeometry(0.2, 0.5, 3, 8)), mt(hexNum(corSetor(c.area))), 0, 0.55, 0);
  mk(geoAv("cab", () => new THREE.SphereGeometry(0.17, 12, 10)), mt(0xf1c9a5), 0, 1.1, 0);
  if (lider || geral) {   // capacete + aro flutuante
    const cor = geral ? 0xffffff : 0xf2c230, aro = geral ? 0x19b5a5 : 0xffcf33;
    mk(geoAv("capacete", () => new THREE.SphereGeometry(0.2, 12, 8, 0, Math.PI * 2, 0, Math.PI / 2)), mt(cor), 0, 1.13, 0);
    mk(geoAv("aba", () => new THREE.CylinderGeometry(0.27, 0.27, 0.03, 16)), mt(cor), 0, 1.12, 0);
    const ar = mk(geoAv("aro", () => new THREE.TorusGeometry(0.26, 0.035, 8, 22)), mt(aro, { emissive: aro, emissiveIntensity: 0.55 }), 0, 1.6, 0);
    ar.rotation.x = Math.PI / 2; ar.userData.aro = true; ar.castShadow = false;
  } else {
    mk(geoAv("cabelo", () => new THREE.SphereGeometry(0.175, 12, 8, 0, Math.PI * 2, 0, Math.PI * 0.45)), mt(0x3b2f2a), 0, 1.12, -0.01);
  }
  const sel = new THREE.Mesh(geoAv("sel", () => new THREE.RingGeometry(0.62, 0.74, 32)), new THREE.MeshBasicMaterial({ color: 0x1f5fbf, transparent: true, opacity: 0.95, depthWrite: false, side: THREE.DoubleSide }));
  sel.rotation.x = -Math.PI / 2; sel.position.y = 0.06; sel.renderOrder = 4; sel.visible = false; g.add(sel);
  const hit = new THREE.Mesh(geoAv("hit", () => new THREE.CylinderGeometry(0.5, 0.5, 2, 8)), new THREE.MeshBasicMaterial({ visible: false }));
  hit.position.y = 1; g.add(hit);
  g.scale.setScalar(1.8);
  mats_.forEach(m => { m.userData.t0 = m.transparent; m.userData.op0 = m.opacity; m.userData.dw = m.depthWrite; });
  g.userData.mats = mats_; g.userData.sel = sel; g.userData.dim = false;
  return g;
}
function avatarDim(g, dim) {
  if (g.userData.dim === dim) return; g.userData.dim = dim;
  g.userData.mats.forEach(m => { m.transparent = dim || m.userData.t0; m.opacity = dim ? 0.16 : m.userData.op0; m.depthWrite = dim ? false : m.userData.dw; m.needsUpdate = true; });
}

/* ---- obstáculos e grade de pontos livres ---- */
function obstaculosArea(id) {
  if (COLAB.obst[id]) return COLAB.obst[id];
  const A = cena.areas[id], out = []; if (!A) return (COLAB.obst[id] = out);
  const g = A.grupo; g.updateMatrixWorld(true);
  const deco = new Set(cena.deco);
  g.traverse(o => {
    if (!o.isMesh || deco.has(o)) return;
    const b = new THREE.Box3().setFromObject(o);
    if (b.min.y > 2.8 || b.max.y < 0.62) return;          // ponte rolante / tubulação aérea e coisas rasteiras
    out.push(b);
  });
  cena.moveis.forEach(m => {                              // empilhadeira interna: reserva o trecho por onde ela anda
    if (m.obj.parent !== g || m.tipo !== "vaiVem") return;
    const b = new THREE.Box3().setFromObject(m.obj);
    if (m.eixo === "x") { b.min.x = g.position.x + m.ini - 1.3; b.max.x = g.position.x + m.fim + 1.3; } else { b.min.z = g.position.z + m.ini - 1.3; b.max.z = g.position.z + m.fim + 1.3; }
    out.push(b);
  });
  return (COLAB.obst[id] = out);
}
function rebarbaMundo() { const L = LAYOUT.pu; return { x0: L.cx + REBARBA.x0, x1: L.cx + REBARBA.x1, z0: L.cz + REBARBA.z0, z1: L.cz + REBARBA.z1 }; }
function livre(x, z, obs, r, rects) {
  for (const b of obs) if (x > b.min.x - r && x < b.max.x + r && z > b.min.z - r && z < b.max.z + r) return false;
  for (const q of rects) if (x > q.x0 && x < q.x1 && z > q.z0 && z < q.z1) return false;
  return true;
}
function espalhar(n, cand, ancora) {
  if (!n || !cand.length) return [];
  const esc = [];
  let melhor = null, md = 1e9;
  cand.forEach(p => { const d = Math.hypot(p[0] - ancora[0], p[1] - ancora[1]); if (d < md) { md = d; melhor = p; } });
  esc.push(melhor);
  while (esc.length < n) {
    let b = null, bs = -1;
    cand.forEach(p => { const d = Math.min(...esc.map(e => Math.hypot(p[0] - e[0], p[1] - e[1]))); if (d > bs) { bs = d; b = p; } });
    if (!b || bs < 0.5) break; esc.push(b);
  }
  return esc;
}
function posicoesArea(id, n) {
  if (id === "geral") return Array.from({ length: n }, (_, i) => [GERAL_POS.x + (i % 2 ? 1 : 0) * 0.0, GERAL_POS.z0 + i * GERAL_POS.passo]);
  const pai = AREA_PAI[id] || id, L = LAYOUT[pai]; if (!L) return [];
  const obs = obstaculosArea(pai), rb = rebarbaMundo();
  const rects = id === "pu" ? [{ x0: rb.x0 - 0.9, x1: rb.x1 + 0.9, z0: rb.z0 - 0.9, z1: rb.z1 + 0.9 }] : [];
  let area = id === "rebarba" ? { x0: rb.x0, x1: rb.x1, z0: rb.z0, z1: rb.z1 } : { x0: L.cx - L.w / 2, x1: L.cx + L.w / 2, z0: L.cz - L.d / 2, z1: L.cz + L.d / 2 };
  let ancora = id === "rebarba" ? [(rb.x0 + rb.x1) / 2, (rb.z0 + rb.z1) / 2] : [L.cx, L.cz + L.d * 0.25];
  const tentativas = id === "rebarba" ? [[0.55, 0.2, 0.3], [0.4, 0.1, 0.1]] : [[0.9, 1.1, 0.6], [0.6, 0.9, 0.5], [0.45, 0.7, 0.35]];
  let res = [];
  for (const [passo, margem, raio] of tentativas) {
    const cand = [];
    for (let x = area.x0 + margem; x <= area.x1 - margem + 1e-6; x += passo) for (let z = area.z0 + margem; z <= area.z1 - margem + 1e-6; z += passo)
      if (livre(x, z, obs, raio, rects)) cand.push([x, z]);
    res = espalhar(n, cand, ancora);
    if (res.length >= n) break;
  }
  while (res.length < n) res.push([ancora[0] + (res.length % 3) * 0.9, ancora[1] + Math.floor(res.length / 3) * 0.9]);   // último recurso: perto da âncora
  return res;
}

/* ---- cena: zona REBARBA + avatares ---- */
function desenharZonaRebarba() {
  const rb = rebarbaMundo(), w = rb.x1 - rb.x0, d = rb.z1 - rb.z0;
  const cv = document.createElement("canvas"); cv.width = 256; cv.height = Math.round(256 * d / w); const c = cv.getContext("2d");
  c.fillStyle = "rgba(142,91,214,.38)"; c.fillRect(0, 0, cv.width, cv.height);
  c.strokeStyle = "#6d3fc0"; c.lineWidth = 12; c.setLineDash([26, 14]); c.strokeRect(5, 5, cv.width - 10, cv.height - 10);
  c.setLineDash([]); c.fillStyle = "#5b34a3"; c.font = "bold 34px sans-serif"; c.textAlign = "center"; c.textBaseline = "middle"; c.fillText("REBARBA", cv.width / 2, cv.height / 2);
  const tx = new THREE.CanvasTexture(cv); tx.anisotropy = 4;
  const m = new THREE.Mesh(new THREE.PlaneGeometry(w, d), new THREE.MeshBasicMaterial({ map: tx, transparent: true, depthWrite: false }));
  m.rotation.x = -Math.PI / 2; m.position.set((rb.x0 + rb.x1) / 2, 0.32, (rb.z0 + rb.z1) / 2); m.renderOrder = 5;
  scene.add(m); COLAB.zona = m;
}
function colabReposicionar(imediato) {
  if (!cena.pronta) return;
  const porArea = {};
  COLAB.lista.forEach(c => { (porArea[c.area] = porArea[c.area] || []).push(c); });
  const vivos = new Set(COLAB.lista.map(c => c.id));
  COLAB.av.forEach((g, id) => { if (!vivos.has(id)) { scene.remove(g); COLAB.av.delete(id); if (COLAB.sel === id) COLAB.sel = null; } });
  Object.entries(porArea).forEach(([area, cs]) => {
    cs.sort((a, b) => (b.lider - a.lider) || (a.ordem - b.ordem) || (a.id - b.id));
    const pos = posicoesArea(area, cs.length);
    cs.forEach((c, i) => {
      let g = COLAB.av.get(c.id);
      if (g && (g.userData.area !== c.area || g.userData.lider !== !!c.lider)) { scene.remove(g); COLAB.av.delete(c.id); g = null; }   // trocou de setor/destaque: refaz o boneco
      if (!g) { g = criarAvatar(c); g.userData.area = c.area; g.userData.lider = !!c.lider; g.userData.alvo = new THREE.Vector3(); g.position.set(pos[i][0], 0.2, pos[i][1]); scene.add(g); COLAB.av.set(c.id, g); }
      g.userData.alvo.set(pos[i][0], 0.2, pos[i][1]);
      if (imediato) g.position.copy(g.userData.alvo);
      g.rotation.y = area === "geral" ? Math.PI * 0.15 : 0.5;
    });
  });
  COLAB.aplicaVisibilidade();
}

/* ---- visibilidade / filtros / destaque ---- */
function colabCorresponde(c) {
  const n = norm(COLAB.q).trim();
  if (n && !(norm(c.nome).includes(n) || norm(rotArea(c.area)).includes(n))) return false;
  if (COLAB.chip && c.area !== COLAB.chip) return false;
  return true;
}
function colabEmFiltroPedido(c) {                    // sincroniza com a busca de pedido já existente (áreas acesas)
  const f = ESTADO.filtroAreas; if (!f) return true;
  return c.area === "geral" || f.has(AREA_PAI[c.area] || c.area);
}
COLAB.aplicaVisibilidade = function () {
  COLAB.av.forEach((g, id) => {
    const c = COLAB.lista.find(x => x.id === id); if (!c) return;
    g.visible = COLAB.visivel;
    avatarDim(g, !(colabCorresponde(c) && colabEmFiltroPedido(c)) && COLAB.sel !== id);
    g.userData.sel.visible = COLAB.sel === id;
  });
  if (COLAB.zona) COLAB.zona.visible = true;
  cena.deco.forEach(o => { o.visible = !COLAB.visivel; });   // os bonequinhos decorativos saem de cena quando o quadro real aparece
};
function colabSincronizar() {                        // chamado a cada mudança de hover/filtro (pintarRotulos)
  if (!COLAB.pronto) return;
  COLAB.aplicaVisibilidade(); colabMarcarLista();
}
function colabSelecionar(id, opc = {}) {
  COLAB.sel = COLAB.sel === id && opc.alternar ? null : id;
  COLAB.aplicaVisibilidade(); colabMarcarLista();
  const g = COLAB.sel && COLAB.av.get(COLAB.sel);
  if (g && COLAB.visivel) { if (opc.camera) colabFocarCamera(g.userData.alvo); colabMostrarTip(COLAB.sel, true); }
  else if (!COLAB.sel) colabEsconderTip();
  if (COLAB.sel && opc.rolar) { const li = document.querySelector(`#p360ColabLista [data-cid="${COLAB.sel}"]`); if (li) li.scrollIntoView({ block: "nearest", behavior: "smooth" }); }
}
function colabFocarCamera(p) {
  COLAB.foco = { alvo: new THREE.Vector3(p.x, 0, p.z), n: 0 };
}
function colabPassoCamera() {
  const f = COLAB.foco; if (!f || !controls) return;
  const d = new THREE.Vector3(f.alvo.x - controls.target.x, 0, f.alvo.z - controls.target.z);
  if (d.length() < 0.05 || f.n++ > 90) { COLAB.foco = null; return; }
  d.multiplyScalar(0.14); controls.target.add(d); camera.position.add(d);
}

/* ---- cartão (tooltip) do avatar ---- */
function colabTipHtml(c) {
  const papel = c.area === "geral" ? "👁 Responsável geral / coordenação" : (c.lider ? "⭐ Líder / destaque da área" : "Colaborador");
  return `<b>${esc(c.nome)}</b><div><i class="cdot" style="background:${corSetor(c.area)}"></i>${esc(rotArea(c.area))}</div><div class="papel${c.lider ? " lider" : ""}">${papel}</div>`;
}
function colabMostrarTip(id, fixo) {
  const c = COLAB.lista.find(x => x.id === id), el = COLAB.tipEl; if (!c || !el) return;
  el.innerHTML = colabTipHtml(c); el.hidden = false; COLAB.tip = id; COLAB.tipFixo = !!fixo;
  clearTimeout(COLAB.tipT); if (fixo) COLAB.tipT = setTimeout(() => { if (COLAB.tipFixo && COLAB.tip === id) colabEsconderTip(); }, 5000);
  colabPosicionarTip();
}
function colabEsconderTip() { if (!COLAB.tipEl) return; COLAB.tipEl.hidden = true; COLAB.tip = null; COLAB.tipFixo = false; clearTimeout(COLAB.tipT); }
function colabPosicionarTip() {
  const g = COLAB.tip && COLAB.av.get(COLAB.tip), el = COLAB.tipEl; if (!g || el.hidden) return;
  const v = new THREE.Vector3(g.position.x, 3.3, g.position.z).project(camera), w = stage.clientWidth, h = stage.clientHeight;
  const x = Math.max(8, Math.min((v.x * 0.5 + 0.5) * w - el.offsetWidth / 2, w - el.offsetWidth - 8)), y = Math.max(8, (-v.y * 0.5 + 0.5) * h - el.offsetHeight - 6);
  el.style.left = x + "px"; el.style.top = y + "px";
}
function pegarColab(ev) {
  if (!COLAB.visivel || !COLAB.av.size) return null;
  const r = renderer.domElement.getBoundingClientRect();
  raycaster.setFromCamera(new THREE.Vector2(((ev.clientX - r.left) / r.width) * 2 - 1, -((ev.clientY - r.top) / r.height) * 2 + 1), camera);
  const h = raycaster.intersectObjects([...COLAB.av.values()].filter(g => g.visible && !g.userData.dim), true);
  for (const x of h) { let o = x.object; while (o && o.userData.colabId == null) o = o.parent; if (o) return o.userData.colabId; }
  return null;
}
function colabAnimar(t, dt) {
  const k = 1 - Math.exp(-dt * 7);
  COLAB.av.forEach((g, id) => {
    if (g.userData.alvo && g.position.distanceToSquared(g.userData.alvo) > 1e-4) g.position.lerp(g.userData.alvo, k);
    const sel = COLAB.sel === id;
    g.position.y = 0.2 + (sel && !reduzMovimento ? 0.12 * Math.abs(Math.sin(t * 5)) : 0);
    if (sel) g.userData.sel.scale.setScalar(1 + (reduzMovimento ? 0 : 0.12 * Math.sin(t * 5)));
    const aro = g.children.find(o => o.userData.aro); if (aro && !reduzMovimento) { aro.position.y = 1.6 + 0.04 * Math.sin(t * 3 + id); aro.rotation.z = t * 1.2; }
  });
  colabPassoCamera();
  if (COLAB.tip) colabPosicionarTip();
}

/* ---- painel lateral ---- */
const colabEl = id => document.getElementById(id);
function colabAgrupar() {
  const ordem = COLAB.areas.map(a => a.id), grupos = {};
  COLAB.lista.forEach(c => { (grupos[c.area] = grupos[c.area] || []).push(c); });
  return ordem.filter(a => grupos[a]).map(a => ({ id: a, itens: grupos[a].slice().sort((x, y) => (y.lider - x.lider) || x.nome.localeCompare(y.nome, "pt")) }));
}
function colabRender() {
  const lista = colabEl("p360ColabLista"); if (!lista) return;
  const total = COLAB.lista.length, grupos = colabAgrupar();
  colabEl("p360ColabTotal").textContent = total;
  colabEl("p360ColabTabN").textContent = total;
  colabEl("p360ColabChips").innerHTML = grupos.map(g => `<button type="button" class="cchip${COLAB.chip === g.id ? " on" : ""}" data-chip="${esc(g.id)}" title="Filtrar por ${esc(rotArea(g.id))}"><i style="background:${corSetor(g.id)}"></i>${esc(rotArea(g.id))} <b>${g.itens.length}</b></button>`).join("");
  let html = "", achou = 0;
  grupos.forEach(g => {
    const its = g.itens.filter(colabCorresponde); if (!its.length) return; achou += its.length;
    html += `<div class="cgrupo" data-area="${esc(g.id)}"><div class="cg-h" data-area="${esc(g.id)}" title="Destacar a área na planta"><i style="background:${corSetor(g.id)}"></i><span>${esc(rotArea(g.id))}</span><b>${g.itens.length}</b></div>`;
    its.forEach(c => {
      const conf = COLAB.confirma === c.id;
      html += `<div class="cli${COLAB.sel === c.id ? " sel" : ""}" data-cid="${c.id}"><span class="cav" style="background:${corSetor(c.area)}">${c.lider ? "⭐" : esc((c.nome[0] || "?"))}</span><span class="cn">${esc(c.nome)}${c.lider ? ' <em>líder</em>' : ""}</span>` +
        (COLAB.editar ? (conf ? `<span class="cconf">Remover? <button type="button" data-ac="sim" data-cid="${c.id}">Sim</button><button type="button" data-ac="nao">Não</button></span>` : `<span class="cacoes"><button type="button" data-ac="edit" data-cid="${c.id}" title="Editar">✎</button><button type="button" data-ac="del" data-cid="${c.id}" title="Remover">🗑</button></span>`) : "") + `</div>`;
    });
    html += `</div>`;
  });
  lista.innerHTML = html || `<div class="cvazio">${total ? "Ninguém encontrado com esse filtro." : "Quadro vazio."}</div>`;
  colabEl("p360ColabAcha").textContent = (COLAB.q || COLAB.chip) ? `${achou} de ${total}` : "";
  colabMarcarLista();
}
function colabMarcarLista() {
  const f = ESTADO.filtroAreas;
  document.querySelectorAll("#p360ColabLista .cli").forEach(li => { li.classList.toggle("sel", +li.dataset.cid === COLAB.sel); li.classList.toggle("hov", +li.dataset.cid === COLAB.hoverAv); });
  document.querySelectorAll("#p360ColabLista .cgrupo").forEach(gr => {
    const a = gr.dataset.area, pai = AREA_PAI[a] || a;
    gr.classList.toggle("apagado", !!f && a !== "geral" && !f.has(pai));
    gr.classList.toggle("quente", ESTADO.hover === pai || ESTADO.foco === pai || (!!f && f.has(pai)));
  });
}
function colabFormAbrir(c) {
  COLAB.edit = c ? c.id : 0;
  const f = colabEl("p360ColabForm"); f.hidden = false;
  colabEl("p360ColabFormTit").textContent = c ? "Editar colaborador" : "Novo colaborador";
  colabEl("cfNome").value = c ? c.nome : ""; colabEl("cfArea").value = c ? c.area : (COLAB.chip || "pu"); colabEl("cfLider").checked = c ? !!c.lider : false;
  colabEl("cfErro").textContent = ""; colabEl("cfNome").focus();
}
function colabFormFechar() { COLAB.edit = null; colabEl("p360ColabForm").hidden = true; }
async function colabApi(url, corpo) {
  try {
    const r = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" }, body: JSON.stringify(corpo || {}) });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.ok) return { erro: j.erro || (r.status === 403 ? "Sem permissão para alterar o quadro." : "Não foi possível salvar. Tente de novo.") };
    return j;
  } catch (e) { return { erro: "Sem conexão com o servidor." }; }
}
function colabAplicar(j, imediato) {
  COLAB.lista = (j.lista || []).map((c, i) => ({ ordem: i, ...c })); COLAB.areas = j.areas || COLAB.areas; COLAB.editar = !!j.pode_editar;
  COLAB.confirma = null;
  colabRender(); colabReposicionar(imediato); colabSincronizar();
}
function colabLigarPainel() {
  const q = colabEl("p360ColabQ");
  q.addEventListener("input", () => { COLAB.q = q.value; colabRender(); COLAB.aplicaVisibilidade(); });
  colabEl("p360ColabChips").addEventListener("click", ev => { const b = ev.target.closest("[data-chip]"); if (!b) return; COLAB.chip = COLAB.chip === b.dataset.chip ? null : b.dataset.chip; colabRender(); COLAB.aplicaVisibilidade(); });
  const lista = colabEl("p360ColabLista");
  lista.addEventListener("click", async ev => {
    const ac = ev.target.closest("[data-ac]");
    if (ac) {
      const id = +ac.dataset.cid, c = COLAB.lista.find(x => x.id === id);
      if (ac.dataset.ac === "edit" && c) colabFormAbrir(c);
      else if (ac.dataset.ac === "del") { COLAB.confirma = id; colabRender(); }
      else if (ac.dataset.ac === "nao") { COLAB.confirma = null; colabRender(); }
      else if (ac.dataset.ac === "sim") { const j = await colabApi(`${CFG.urlColab}/${id}/remover`); if (j.erro) alert(j.erro); else colabAplicar(j); }
      return;
    }
    const li = ev.target.closest(".cli"); if (li) { colabSelecionar(+li.dataset.cid, { camera: true, alternar: true }); return; }
    const h = ev.target.closest(".cg-h"); if (h) { const a = AREA_PAI[h.dataset.area] || h.dataset.area; if (h.dataset.area !== "geral" && LAYOUT[a]) { ESTADO.foco = ESTADO.foco === a ? null : a; pintarRotulos(); if (ESTADO.foco) colabFocarCamera({ x: LAYOUT[a].cx, z: LAYOUT[a].cz }); } }
  });
  lista.addEventListener("mouseover", ev => { const li = ev.target.closest(".cli"); const id = li ? +li.dataset.cid : null; if (id !== COLAB.hoverLi) { COLAB.hoverLi = id; if (id && COLAB.visivel) colabMostrarTip(id, false); else if (!COLAB.sel) colabEsconderTip(); } });
  lista.addEventListener("mouseleave", () => { COLAB.hoverLi = null; if (!COLAB.sel) colabEsconderTip(); else colabMostrarTip(COLAB.sel, true); });
  const fa = colabEl("p360ColabAdd"); if (fa) fa.addEventListener("click", () => colabFormAbrir(null));
  const formEl = colabEl("p360ColabForm");   // some do DOM para quem só visualiza
  if (formEl) colabEl("cfCancelar").addEventListener("click", colabFormFechar);
  if (formEl) formEl.addEventListener("submit", async ev => {
    ev.preventDefault();
    const corpo = { nome: colabEl("cfNome").value, area: colabEl("cfArea").value, lider: colabEl("cfLider").checked };
    const j = await colabApi(COLAB.edit ? `${CFG.urlColab}/${COLAB.edit}` : CFG.urlColab, corpo);
    if (j.erro) { colabEl("cfErro").textContent = j.erro; return; }
    colabFormFechar(); colabAplicar(j);
    if (!COLAB.edit) { const novo = [...COLAB.lista].sort((a, b) => b.id - a.id)[0]; if (novo) colabSelecionar(novo.id, { camera: true, rolar: true }); }
  });
  const rs = colabEl("p360ColabRestaurar");
  if (rs) rs.addEventListener("click", async () => {
    if (!COLAB.restaurarOk) { COLAB.restaurarOk = true; rs.textContent = "Confirmar: substitui TODO o quadro pela lista inicial"; rs.classList.add("perigo"); setTimeout(() => { COLAB.restaurarOk = false; rs.textContent = "↺ Restaurar lista inicial"; rs.classList.remove("perigo"); }, 6000); return; }
    COLAB.restaurarOk = false; rs.textContent = "↺ Restaurar lista inicial"; rs.classList.remove("perigo");
    const j = await colabApi(`${CFG.urlColab}/restaurar`); if (j.erro) alert(j.erro); else colabAplicar(j);
  });
  const abrir = v => { colabEl("p360Colab").hidden = !v; colabEl("p360ColabTab").hidden = v; try { localStorage.setItem("planta360ColabPainel", v ? "1" : "0"); } catch (e) {} setTimeout(() => cena.pronta && ajustar(), 60); };
  colabEl("p360ColabFechar").addEventListener("click", () => abrir(false));
  colabEl("p360ColabTab").addEventListener("click", () => abrir(true));
  let painel = !celular; try { const s = localStorage.getItem("planta360ColabPainel"); if (s != null) painel = s === "1"; } catch (e) {}
  abrir(painel);
  const bt = colabEl("p360ColabToggle");
  const aplicaToggle = () => { bt.classList.toggle("active", COLAB.visivel); bt.setAttribute("aria-pressed", COLAB.visivel ? "true" : "false"); COLAB.aplicaVisibilidade(); if (!COLAB.visivel) colabEsconderTip(); };
  try { COLAB.visivel = localStorage.getItem("planta360Colab") !== "0"; } catch (e) {}
  bt.addEventListener("click", () => { COLAB.visivel = !COLAB.visivel; try { localStorage.setItem("planta360Colab", COLAB.visivel ? "1" : "0"); } catch (e) {} aplicaToggle(); });
  COLAB.aplicaToggle = aplicaToggle;
}
function colabIniciar() {
  COLAB.tipEl = colabEl("p360ColabTip");
  COLAB.areas = (CFG.colab && CFG.colab.areas) || []; COLAB.editar = !!(CFG.colab && CFG.colab.pode_editar);
  const sel = colabEl("cfArea"); if (sel) sel.innerHTML = COLAB.areas.map(a => `<option value="${esc(a.id)}">${esc(a.rotulo)}</option>`).join("");
  if (!COLAB.editar) document.querySelectorAll(".p360-colab .so-editor").forEach(e => e.remove());
  colabLigarPainel();
  if (cena.pronta) desenharZonaRebarba();
  COLAB.lista = ((CFG.colab && CFG.colab.lista) || []).map((c, i) => ({ ordem: i, ...c }));
  COLAB.pronto = true;
  colabRender(); colabReposicionar(true); COLAB.aplicaToggle();
}

aplicarDados(CFG.dados);
let visao = "3d"; try { visao = localStorage.getItem("planta360Visao") || "3d"; } catch (e) {}
if (!webglOk()) {
  document.getElementById("p360SemWebgl").style.display = "";
  document.querySelector('[data-visao="3d"]').style.display = "none";
  trocarVisao("lista");
} else {
  try { montarCena(); try { colabIniciar(); } catch (e) { console.error(e); } aplicarFluxoBtn(); atualizarCena(); trocarVisao(visao === "lista" ? "lista" : "3d"); }
  catch (e) { console.error(e); document.getElementById("p360SemWebgl").style.display = ""; trocarVisao("lista"); }
}
setInterval(() => { if (!document.hidden && !ESTADO.modal) recarregar(false); }, 60000);   // só atualiza sozinho com o mapa/lista à vista; com a janela de detalhes aberta, a tela fica parada
