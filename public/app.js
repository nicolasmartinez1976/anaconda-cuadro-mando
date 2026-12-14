/* Cuadro de mando integral · Anaconda Foods
   Motor de cálculo + vistas. Sin dependencias salvo Chart.js y SheetJS (exportar a Excel). */
"use strict";

// ---------------------------------------------------------------- estado
let M = null;            // modelo
let R = null;            // resultados calculados
let sucio = false;
let vista = "resumen";
let anio = "2026";
let esAdmin = false;     // solo los administradores cambian los datos reales (también lo controla el servidor)
const PROTEGIDOS = ["real", "ultimoReal", "facturacionClientes"];
// Al cargar otra versión o el Excel original, un no administrador conserva los datos reales actuales.
function conservarReales(nuevo) { if (!esAdmin && M) for (const k of PROTEGIDOS) nuevo[k] = M[k]; return nuevo; }
const charts = {};
const COLORES = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"];
const MESES_ES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
const CONCEPTOS = { material: "Material", logistica: "Logística", film: "Film", caja: "Caja" };
// Colores de familia sacados de los envases (paleta validada para daltonismo en este orden)
const FAM_COLOR = { "Palomitas": "#c94f8c", "Popped": "#e07a1f", "Nachos": "#a3253a", "Guisantos": "#c99a06", "Popped Ametller": "#2e8b47", "Ñam": "#2f6db5", "Coco": "#9a5530" };
const FAM_ORDEN = Object.keys(FAM_COLOR);
const famColor = (f) => FAM_COLOR[f] || "#8c8c86";
const IMG_SKUS = new Set(["2701", "2703", "2712", "2709", "2715", "2705", "2704", "BLACK"]);
// Productos dados de alta en la web pueden tener otro código: se reconocen también por nombre.
const IMG_NOMBRES = { "black nachos": "BLACK" };
const normNombre = (t) => String(t ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, " ").trim();
const imgSku = (s) => {
  if (s.img) return s.img;
  if (IMG_SKUS.has(String(s.id))) return `img/sku-${s.id}.webp`;
  const porNombre = IMG_NOMBRES[normNombre(s.nombre)];
  return porNombre ? `img/sku-${porNombre}.webp` : null;
};
const iniciales = (t) => String(t).split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0]).join("").toUpperCase();
function thumb(s, cls = "thumb") {
  const src = imgSku(s);
  if (src) return `<img class="${cls}" src="${esc(src)}" alt="" loading="lazy">`;
  return `<span class="${cls === "thumb" ? "thumb ph" : "ph-big"}" style="background:${famColor(s.familia)}">${esc(iniciales(s.nombre))}</span>`;
}
const skuEt = (s, texto) => `<span class="con-thumb">${thumb(s)}<span>${texto}</span></span>`;

// ---------------------------------------------------------------- utilidades
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const nf0 = new Intl.NumberFormat("es-ES", { maximumFractionDigits: 0, useGrouping: "always" });
const nf2 = new Intl.NumberFormat("es-ES", { minimumFractionDigits: 2, maximumFractionDigits: 2, useGrouping: "always" });
const nf3 = new Intl.NumberFormat("es-ES", { minimumFractionDigits: 3, maximumFractionDigits: 3, useGrouping: "always" });
const eur = (v) => (v == null || isNaN(v) ? "–" : nf0.format(Math.round(v)) + " €");
const num = (v) => (v == null || isNaN(v) || v === 0 ? "–" : nf0.format(Math.round(v)));
const k = (v) => (v == null || isNaN(v) ? "–" : (Math.abs(v) >= 1000 ? nf2.format(v / 1000).replace(/,?0+$/, "") + " k€" : nf0.format(v) + " €"));
const pct = (v) => (v == null || !isFinite(v) ? "–" : nf2.format(v * 100).replace(/,00$/, "") + " %");
const pctS = (v) => (v == null || !isFinite(v) ? "–" : (v * 100).toFixed(1).replace(".", ",") + " %");
const cls = (v) => (v < 0 ? "neg" : "");
const etMes = (m) => { const [y, mm] = m.split("-"); return MESES_ES[+mm - 1] + "-" + y.slice(2); };
const sumaMes = (m, n) => { let [y, mm] = m.split("-").map(Number); mm += n; while (mm > 12) { mm -= 12; y++; } while (mm < 1) { mm += 12; y--; } return `${y}-${String(mm).padStart(2, "0")}`; };
const leerNum = (s) => { if (s == null) return 0; s = String(s).trim().replace(/\s|€|%/g, ""); if (s.includes(",")) s = s.replace(/\./g, "").replace(",", "."); const v = parseFloat(s); return isNaN(v) ? 0 : v; };
const costeTotal = (s) => Object.values(s.costes || {}).reduce((a, b) => a + (+b || 0), 0);
const esReal = (m) => m <= M.ultimoReal;
const sku = (id) => M.skus.find((s) => s.id === id);
const canal = (id) => M.canales.find((c) => c.id === id);
const mesesPeriodo = () => (anio === "todo" ? M.meses : M.meses.filter((m) => m.startsWith(anio)));

// ---------------------------------------------------------------- motor
function calcular() {
  const out = { meses: {}, compras: {}, caja: {} };
  const cero = () => ({ ventas: 0, coste: 0, portes: 0, marketing: 0, otros: 0 });
  for (const m of M.meses) {
    const r = { mes: m, real: esReal(m), canales: {}, skus: {}, familias: {}, otrosIngresos: 0, otrosCostes: 0, otrosGastosExpl: 0, estructura: 0, estructuraDet: {} };
    M.canales.forEach((c) => (r.canales[c.id] = cero()));
    if (r.real) {
      const d = M.real[m] || { canales: {}, estructura: {} };
      for (const c of M.canales) Object.assign(r.canales[c.id], d.canales?.[c.id] || {});
      r.otrosIngresos = d.otrosIngresos || 0;
      r.otrosCostes = d.otrosCostes || 0;
      r.otrosGastosExpl = d.otrosGastosExpl || 0;
      r.estructuraDet = { ...(d.estructura || {}) };
      for (const [cid, fams] of Object.entries(d.familias || {})) for (const [f, v] of Object.entries(fams)) r.familias[f] = (r.familias[f] || 0) + v;
    } else {
      for (const [clave, serie] of Object.entries(M.objetivosEur)) {
        const v = +serie[m] || 0;
        if (!v) continue;
        const [cid, , sid] = clave.split("|");
        const s = sku(sid), c = canal(cid);
        if (!s || !c || s.activo === false) continue;
        const precio = +s.precios[cid] || 0;
        const uds = precio ? v / precio : 0, co = uds * costeTotal(s);
        const rc = r.canales[cid];
        rc.ventas += v; rc.coste += co;
        rc.portes += v * (c.pctPortes || 0); rc.marketing += v * (c.pctMarketing || 0); rc.otros += v * (c.pctOtros || 0);
        const rs = (r.skus[sid] ||= { uds: 0, ventas: 0, coste: 0, canales: {} });
        rs.uds += uds; rs.ventas += v; rs.coste += co; rs.canales[cid] = (rs.canales[cid] || 0) + uds;
        r.familias[s.familia] = (r.familias[s.familia] || 0) + v;
      }
      for (const p of M.estructura) { const v = +p.valores?.[m] || 0; if (v) r.estructuraDet[p.nombre] = v; }
    }
    r.estructura = Object.values(r.estructuraDet).reduce((a, b) => a + b, 0);
    let V = r.otrosIngresos, C = r.otrosCostes, G = r.otrosGastosExpl;
    for (const c of M.canales) {
      const x = r.canales[c.id];
      x.gastos = (x.portes || 0) + (x.marketing || 0) + (x.otros || 0);
      x.mb = x.ventas - x.coste; x.mn = x.mb - x.gastos;
      V += x.ventas; C += x.coste; G += x.gastos;
    }
    Object.assign(r, { ventas: V, coste: C, mb: V - C, gastosExpl: G, mn: V - C - G });
    r.ebitda = r.mn - r.estructura;
    r.pctMb = V ? r.mb / V : null; r.pctMn = V ? r.mn / V : null; r.pctEbitda = V ? r.ebitda / V : null;
    r.equilibrio = r.pctMn > 0 ? r.estructura / r.pctMn : null;
    out.meses[m] = r;
  }
  out.compras = calcularCompras(out);
  out.caja = calcularCaja(out);
  return out;
}

function calcularCompras(out) {
  // Compras de producto, film y cajas necesarias para cubrir la demanda prevista + cobertura.
  const meses = M.meses.filter((m) => !esReal(m));
  const cob = Math.max(0, +M.supuestos.mesesCobertura || 0);
  const res = { meses: {}, skus: {} };
  meses.forEach((m) => (res.meses[m] = { producto: 0, logistica: 0, film: 0, cajas: 0, total: 0 }));
  for (const s of M.skus) {
    const st = M.stock[s.id] || { producto: 0, film: 0, cajas: 0 };
    const dem = meses.map((m) => out.meses[m].skus[s.id]?.uds || 0);
    if (!dem.some((x) => x) && !st.producto) continue;
    const udc = +s.udsCaja || 1;
    let sp = +st.producto || 0, sf = +st.film || 0, sc = +st.cajas || 0;
    const fila = (res.skus[s.id] = {});
    meses.forEach((m, i) => {
      let futuro = 0; for (let j = 1; j <= cob; j++) futuro += dem[i + j] ?? dem[dem.length - 1] ?? 0;
      const necesita = dem[i] + futuro;
      const cp = Math.max(0, Math.ceil(necesita - sp));                  // unidades de producto
      const cf = Math.max(0, Math.ceil(cp - sf));                         // bolsas de film (1 por unidad)
      const cc = Math.max(0, Math.ceil(cp / udc - sc));                   // cajas (cartones)
      sf = Math.max(0, sf - cp); sc = Math.max(0, sc - cp / udc);
      sp = sp + cp - dem[i];
      const e = {
        uds: cp, film: cf, cajas: cc, stockFin: sp, demanda: dem[i],
        eProducto: cp * (+s.costes.material || 0), eLogistica: cp * (+s.costes.logistica || 0),
        eFilm: cf * (+s.costes.film || 0), eCajas: cc * (+s.costes.caja || 0) * udc,
      };
      e.total = e.eProducto + e.eLogistica + e.eFilm + e.eCajas;
      fila[m] = e;
      const t = res.meses[m];
      t.producto += e.eProducto; t.logistica += e.eLogistica; t.film += e.eFilm; t.cajas += e.eCajas; t.total += e.total;
    });
  }
  return res;
}

function calcularCaja(out) {
  const S = M.supuestos;
  const inicio = S.mesCajaInicial;
  const meses = M.meses.filter((m) => m >= inicio);
  const res = {};
  meses.forEach((m) => (res[m] = { inicial: 0, cobros: 0, cobrosConocidos: +S.cobrosConocidos?.[m] || 0, pagosCompras: 0, pagosGastos: 0, pagosEstructura: 0, pagosConocidos: +S.pagosConocidos?.[m] || 0, aportaciones: +S.aportaciones?.[m] || 0, ajustes: +S.ajustesCaja?.[m] || 0 }));
  const desfasePago = Math.round((+S.diasPagoProveedores || 0) / 30);
  for (const m of meses) {
    const r = out.meses[m];
    for (const c of M.canales) {
      const dest = sumaMes(m, Math.round((+c.diasCobro || 0) / 30));
      if (res[dest]) res[dest].cobros += r.canales[c.id].ventas;
    }
    if (res[m]) {
      res[m].cobros += 0;
      res[m].pagosGastos += r.gastosExpl;
      res[m].pagosEstructura += r.estructura;
    }
    const comp = out.compras.meses[m];
    if (comp) { const dest = sumaMes(m, desfasePago); if (res[dest]) res[dest].pagosCompras += comp.total; }
  }
  let saldo = +S.cajaInicial || 0;
  for (const m of meses) {
    const x = res[m];
    x.inicial = saldo;
    x.entradas = x.cobros + x.cobrosConocidos + x.aportaciones;
    x.salidas = x.pagosCompras + x.pagosGastos + x.pagosEstructura + x.pagosConocidos;
    x.final = saldo + x.entradas - x.salidas + x.ajustes;
    saldo = x.final;
  }
  return res;
}

function agregado(meses) {
  const a = { ventas: 0, coste: 0, mb: 0, gastosExpl: 0, mn: 0, estructura: 0, ebitda: 0, canales: {}, familias: {} };
  M.canales.forEach((c) => (a.canales[c.id] = { ventas: 0, coste: 0, mb: 0, gastos: 0, mn: 0 }));
  for (const m of meses) {
    const r = R.meses[m];
    for (const f of ["ventas", "coste", "mb", "gastosExpl", "mn", "estructura", "ebitda"]) a[f] += r[f];
    for (const c of M.canales) for (const f of ["ventas", "coste", "mb", "gastos", "mn"]) a.canales[c.id][f] += r.canales[c.id][f] || 0;
    for (const [f, v] of Object.entries(r.familias)) a.familias[f] = (a.familias[f] || 0) + v;
  }
  a.pctMb = a.ventas ? a.mb / a.ventas : null; a.pctMn = a.ventas ? a.mn / a.ventas : null; a.pctEbitda = a.ventas ? a.ebitda / a.ventas : null;
  return a;
}

function alertas() {
  const out = [];
  for (const m of M.meses.filter(esReal)) {
    const r = R.meses[m];
    if (r.ventas > 0 && r.coste / r.ventas < 0.45) out.push(["bad", `${etMes(m)}: el coste de producto es solo el ${pctS(r.coste / r.ventas)} de la venta (margen bruto ${pctS(r.pctMb)}). Parece que faltan compras imputadas; el EBITDA del mes está inflado.`]);
  }
  const cajaNeg = Object.entries(R.caja).filter(([, x]) => x.final < 0);
  if (cajaNeg.length) out.push(["bad", `La caja prevista es negativa en ${cajaNeg.length} meses (mínimo ${eur(Math.min(...cajaNeg.map(([, x]) => x.final)))} en ${etMes(cajaNeg.sort((a, b) => a[1].final - b[1].final)[0][0])}).`]);
  const prev = M.meses.filter((m) => !esReal(m));
  const negEb = prev.filter((m) => R.meses[m].ebitda < 0);
  if (negEb.length) out.push(["warn", `EBITDA previsto negativo en ${negEb.map(etMes).join(", ")}.`]);
  for (const s of M.skus.filter((x) => x.activo !== false)) {
    for (const c of M.canales) {
      const p = +s.precios[c.id] || 0;
      const usado = Object.entries(M.objetivosEur).some(([kk, serie]) => { const [cid, , sid] = kk.split("|"); return cid === c.id && sid === s.id && prev.some((m) => +serie[m] > 0); });
      if (!usado) continue;
      if (!p) { out.push(["bad", `${s.nombre} tiene objetivo en ${c.nombre} pero no tiene precio en ese canal: no se puede calcular su coste. Ponle precio en «Precios».`]); continue; }
      const mn = (p - costeTotal(s)) / p - (c.pctPortes + c.pctMarketing + c.pctOtros);
      if (mn < 0.15) out.push(["warn", `${s.nombre} en ${c.nombre}: margen neto unitario ${pctS(mn)} (precio ${nf2.format(p)} €, coste ${nf3.format(costeTotal(s))} €).`]);
    }
  }
  if (!Object.values(M.stock).some((x) => x.producto || x.film || x.cajas)) out.push(["info", "No hay stock cargado: la previsión de compras supone almacén vacío. Súbelo en «Compras y stock»."]);
  return out;
}

// ---------------------------------------------------------------- persistencia
async function cargar(params = "") {
  const r = await fetch("/api/modelo" + params, { cache: "no-store" });
  if (!r.ok) throw new Error("No se pudo cargar el modelo (" + r.status + ")");
  return r.json();
}
async function guardar() {
  const b = $("#btnGuardar"); b.disabled = true; b.textContent = "Guardando…";
  try {
    const r = await fetch("/api/modelo", { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify(M) });
    if (r.status === 401) throw new Error("tu sesión ha caducado. Abre esta web en otra pestaña, vuelve a entrar y después pulsa Guardar aquí otra vez (tus cambios siguen en esta pestaña).");
    const j = await r.json();
    if (!r.ok) throw new Error(j.error || r.status);
    M.guardado = j.guardado;
    if (j.reales) { Object.assign(M, j.reales); R = calcular(); pintar(); }
    marcar(false);
  } catch (e) { alert("No se ha podido guardar: " + e.message); b.disabled = false; }
  b.textContent = "Guardar";
}
function marcar(s) {
  sucio = s;
  $("#btnGuardar").disabled = !s;
  const e = $("#estadoGuardado");
  e.textContent = s ? "Cambios sin guardar" : (M.guardado ? "Guardado " + new Date(M.guardado).toLocaleString("es-ES", { dateStyle: "short", timeStyle: "short" }) : "Datos del Excel");
  e.classList.toggle("sucio", s);
}
function cambio(rerender = true) { R = calcular(); marcar(true); if (rerender) setTimeout(pintar, 0); }
window.addEventListener("beforeunload", (e) => { if (sucio) { e.preventDefault(); e.returnValue = ""; } });

// ---------------------------------------------------------------- navegación
function pintar() {
  Object.values(charts).forEach((c) => c.destroy()); for (const k in charts) delete charts[k];
  const wrap = $(".tabla-wrap");
  const scroll = wrap?.scrollLeft, scrollTop = wrap?.scrollTop, winY = window.scrollY;
  const act = document.activeElement;
  const attr = act && act.tagName === "INPUT" ? [...act.attributes].find((a) => a.name.startsWith("data-")) : null;
  const V = { resumen: vResumen, pyg: vPyG, canales: vCanales, objetivos: vObjetivos, precios: vPrecios, costes: vCostes, compras: vCompras, caja: vCaja, estructura: vEstructura, reales: vReales }[vista];
  $("#vista").innerHTML = V();
  (posPintado[vista] || (() => {}))();
  decorar();
  const w2 = $(".tabla-wrap");
  if (w2) { if (scroll) w2.scrollLeft = scroll; if (scrollTop) w2.scrollTop = scrollTop; }
  window.scrollTo(0, winY);
  if (attr) { const el = $(`input[${attr.name}="${CSS.escape(attr.value)}"]`); if (el) { el.focus({ preventScroll: true }); el.select?.(); } }
}
const posPintado = {};

// ---------------------------------------------------------------- plegar y ampliar
// Todas las tarjetas y tablas se pueden plegar o ampliar a pantalla completa; las filas de
// agrupación de las tablas se pliegan con un clic. El estado se mantiene al recalcular.
const plegados = new Set();   // tarjetas plegadas
const abiertos = new Set();   // filas de agrupación desplegadas (por defecto todo plegado)
let ultimoPrefijo = null;
let ampliado = null;
const prefijo = () => `${vista}|${vista === "objetivos" ? filtroCanal : vista === "compras" ? subCompras + (subCompras === "stock" ? subStock : "") : ""}`;
const esCabecera = (tr) => tr.classList.contains("sec") || tr.classList.contains("cli");
function filasDeGrupo(tr) {
  const out = [];
  const fuerte = esCabecera(tr);
  if (!fuerte && tr.classList.contains("sub")) return out;
  for (let x = tr.nextElementSibling; x; x = x.nextElementSibling) {
    if (fuerte ? esCabecera(x) || x.classList.contains("tot") : !x.classList.contains("sub")) break;
    out.push(x);
  }
  return out;
}
function decorar() {
  const pre = prefijo();
  if (pre !== ultimoPrefijo) { abiertos.clear(); ultimoPrefijo = pre; } // cada vista se abre plegada
  // tarjetas con título
  $$("#vista .card").forEach((card) => {
    const h3 = card.querySelector(":scope > h3");
    if (!h3 || card.classList.contains("kpi")) return;
    const key = `${pre}|card|${h3.textContent.trim()}`;
    card.dataset.clave = key;
    h3.classList.add("plegable");
    const herr = document.createElement("span");
    herr.className = "herr-card";
    herr.innerHTML = `<button class="ico" data-amp title="Ampliar">⤢</button>`;
    h3.appendChild(herr);
    if (plegados.has(key)) card.classList.add("plegada");
    h3.addEventListener("click", (e) => {
      if (e.target.closest("[data-amp]")) { alternarAmpliado(card, key); return; }
      card.classList.toggle("plegada");
      card.classList.contains("plegada") ? plegados.add(key) : plegados.delete(key);
    });
  });
  // tablas
  $$("#vista .tabla-wrap").forEach((wrap, i) => {
    const key = `${pre}|tabla|${i}`;
    wrap.dataset.clave = key;
    const cabs = wrap.querySelector("table.sin-grupos") ? [] : [...wrap.querySelectorAll("tbody > tr")].filter((tr) => filasDeGrupo(tr).length);
    cabs.forEach((tr) => {
      const rk = `${key}|${tr.rowIndex}|${tr.cells[0].textContent.trim()}|${tr.querySelector("td.g2")?.textContent.trim() || ""}`;
      tr.classList.add("grupo");
      tr._rk = rk;
      tr.cells[0].addEventListener("click", (e) => {
        if (e.target.closest("button, input, a")) return;
        abiertos.has(rk) ? abiertos.delete(rk) : abiertos.add(rk);
        aplicarTodo(cabs);
      });
    });
    // filas anidadas: recordar qué cabeceras las ocultan
    cabs.forEach((tr) => filasDeGrupo(tr).forEach((x) => (x.dataset.ocultaPor = [...(x.dataset.ocultaPor ? x.dataset.ocultaPor.split(",") : []), tr._rk].join(","))));
    aplicarTodo(cabs);
    const herr = document.createElement("div");
    herr.className = "herr-tabla";
    herr.innerHTML = (cabs.length ? `<button class="sec peq" data-todo="plegar">Plegar todo</button><button class="sec peq" data-todo="desplegar">Desplegar todo</button>` : "") + `<button class="sec peq" data-amp>⤢ Ampliar</button>`;
    wrap.before(herr);
    herr.querySelectorAll("[data-todo]").forEach((b) => (b.onclick = () => { cabs.forEach((tr) => (b.dataset.todo === "plegar" ? abiertos.delete(tr._rk) : abiertos.add(tr._rk))); aplicarTodo(cabs); }));
    herr.querySelector("[data-amp]").onclick = () => alternarAmpliado(wrap, key);
  });
  if (ampliado) { const el = $(`#vista [data-clave="${CSS.escape(ampliado)}"]`); if (el) ponerAmpliado(el); else quitarAmpliado(); }
}
function aplicarTodo(cabs) {
  cabs.forEach((tr) => tr.classList.toggle("cerrado", !abiertos.has(tr._rk)));
  const todas = new Set(cabs.flatMap((tr) => filasDeGrupo(tr)));
  todas.forEach((x) => x.classList.toggle("oculta", (x.dataset.ocultaPor || "").split(",").some((o) => o && !abiertos.has(o))));
}
function ponerAmpliado(el) {
  $$(".ampliado").forEach((x) => x.classList.remove("ampliado"));
  el.classList.add("ampliado"); el.classList.remove("plegada");
  document.body.classList.add("con-ampliado");
  let b = $("#cerrarAmpliado");
  if (!b) { b = document.createElement("button"); b.id = "cerrarAmpliado"; b.className = "prim"; b.textContent = "✕ Cerrar (Esc)"; b.onclick = quitarAmpliado; document.body.appendChild(b); }
}
function quitarAmpliado() {
  ampliado = null;
  $$(".ampliado").forEach((x) => x.classList.remove("ampliado"));
  document.body.classList.remove("con-ampliado");
  $("#cerrarAmpliado")?.remove();
}
function alternarAmpliado(el, key) {
  if (ampliado === key) return quitarAmpliado();
  ampliado = key; ponerAmpliado(el);
}
document.addEventListener("keydown", (e) => { if (e.key === "Escape" && ampliado && $("#modal").classList.contains("oculto")) quitarAmpliado(); });

// ---------------------------------------------------------------- vistas
function cabMeses(meses, extra = "") {
  return meses.map((m) => `<th>${etMes(m)}<br><span class="chip ${esReal(m) ? "real" : "prev"}">${esReal(m) ? "real" : "prev."}</span></th>`).join("") + extra;
}

let resDesde = null, resHasta = null; // filtro de fechas del Resumen (null = año elegido arriba)
function mesesResumen() { return resDesde && resHasta ? M.meses.filter((m) => m >= resDesde && m <= resHasta) : mesesPeriodo(); }
function vResumen() {
  const meses = mesesResumen();
  const filtrado = !!(resDesde && resHasta);
  const a = agregado(meses);
  const reales = meses.filter(esReal), prev = meses.filter((m) => !esReal(m));
  const ar = agregado(reales);
  const cajaMeses = Object.entries(R.caja).filter(([m]) => meses.includes(m));
  const cajaMin = cajaMeses.length ? cajaMeses.reduce((x, y) => (y[1].final < x[1].final ? y : x)) : null;
  const eqMedio = prev.length ? prev.reduce((s, m) => s + (R.meses[m].equilibrio || 0), 0) / prev.length : null;
  const ventasMediaReal = reales.length ? ar.ventas / reales.length : null;
  const al = alertas();
  posPintado.resumen = () => {
    const aplicar = () => { let d = $("#rDesde").value, h2 = $("#rHasta").value; if (d > h2) [d, h2] = [h2, d]; resDesde = d; resHasta = h2; pintar(); };
    $("#rDesde").onchange = aplicar; $("#rHasta").onchange = aplicar;
    $("#rQuitar")?.addEventListener("click", () => { resDesde = resHasta = null; pintar(); });
    $$("[data-rapido]").forEach((b) => (b.onclick = () => { const [d, h2] = rangoRapido(b.dataset.rapido); resDesde = d; resHasta = h2; pintar(); }));
    chartLinea("chVentas", meses);
    chartEbitda("chEbitda", meses);
    chartCanales("chCanales", a);
    chartFamilias("chFamilias");
  };
  return `
  <h2>Resumen ${filtrado ? `${etMes(meses[0])} – ${etMes(meses[meses.length - 1])}` : anio === "todo" ? "nov-25 a dic-27" : anio}</h2>
  <div class="barra filtro-fechas">
    <label>Desde <select id="rDesde">${M.meses.map((m) => `<option value="${m}" ${m === meses[0] ? "selected" : ""}>${etMes(m)}</option>`).join("")}</select></label>
    <label>Hasta <select id="rHasta">${M.meses.map((m) => `<option value="${m}" ${m === meses[meses.length - 1] ? "selected" : ""}>${etMes(m)}</option>`).join("")}</select></label>
    <span class="rapidos">${[["ult3", "Últimos 3 reales"], ["ult12", "Últimos 12 reales"], ["ytd", "Año en curso"], ["prox12", "Próximos 12"]].map(([id, et]) => `<button class="sec peq" data-rapido="${id}">${et}</button>`).join("")}</span>
    ${filtrado ? `<button class="sec peq" id="rQuitar">Quitar filtro</button>` : `<span class="mini">Sin filtro: se usa el año elegido arriba</span>`}
  </div>
  <p class="intro">${reales.length ? `${reales.length} meses reales` : "Sin meses reales"}${prev.length ? ` y ${prev.length} de previsión` : ""}. La previsión se calcula con los objetivos por SKU y canal, el coste de cada producto puesto en almacén y los gastos de cada canal.</p>
  <div class="grid g4">
    ${kpi("Ventas", k(a.ventas), reales.length && prev.length ? `Real ${k(ar.ventas)} · previsto ${k(a.ventas - ar.ventas)}` : ventasMediaReal ? `Media mensual ${k(ventasMediaReal)}` : "")}
    ${kpi("Margen bruto", pctS(a.pctMb), `${k(a.mb)} · venta menos coste de producto`)}
    ${kpi("Margen neto de explotación", pctS(a.pctMn), `${k(a.mn)} · tras portes, marketing y otros del canal`)}
    ${kpi("EBITDA", `<span class="${cls(a.ebitda)}">${k(a.ebitda)}</span>`, `${pctS(a.pctEbitda)} de la venta · estructura ${k(a.estructura)}`)}
  </div>
  <div class="grid g4" style="margin-top:14px">
    ${kpi("Punto de equilibrio", eqMedio ? k(eqMedio) + "/mes" : "–", eqMedio && ventasMediaReal ? `Venta media real ${k(ventasMediaReal)}/mes` : "Venta mensual necesaria con la estructura prevista")}
    ${kpi("Caja mínima prevista", cajaMin ? `<span class="${cls(cajaMin[1].final)}">${k(cajaMin[1].final)}</span>` : "–", cajaMin ? `en ${etMes(cajaMin[0])}` : "Sin previsión de caja en el periodo")}
    ${kpi("Compras previstas", k(prev.reduce((s, m) => s + (R.compras.meses[m]?.total || 0), 0)), "Producto, logística, film y cajas")}
    ${kpi("Desviación vs. previsión del Excel", (() => { const ex = prev.reduce((s, m) => s + (M.previsionExcel?.[m] || 0), 0); const mi = prev.reduce((s, m) => s + R.meses[m].ventas, 0); return ex ? pctS(mi / ex - 1) : "–"; })(), "Ventas por objetivos frente a la previsión original")}
  </div>
  <div class="grid g2" style="margin-top:14px">
    <div class="card"><h3>Ventas por mes y canal</h3><div class="chart-box"><canvas id="chVentas"></canvas></div></div>
    <div class="card"><h3>EBITDA mensual y acumulado</h3><div class="chart-box"><canvas id="chEbitda"></canvas></div></div>
  </div>
  <div class="grid g2" style="margin-top:14px">
    <div class="card"><h3>Margen por canal en el periodo</h3><div class="chart-box"><canvas id="chCanales"></canvas></div></div>
    <div class="card"><h3>Alertas</h3><ul class="alertas">${al.length ? al.map(([t, x]) => `<li class="${t}"><span class="ic">${t === "bad" ? "!" : t === "warn" ? "▲" : "i"}</span><span>${esc(x)}</span></li>`).join("") : "<li>Sin alertas.</li>"}</ul></div>
  </div>
  ${bloqueProductos()}`;
}
function rangoRapido(id) {
  const reales = M.meses.filter(esReal), prev = M.meses.filter((m) => !esReal(m));
  if (id === "ult3") return [reales.slice(-3)[0], reales[reales.length - 1]];
  if (id === "ult12") return [reales.slice(-12)[0], reales[reales.length - 1]];
  if (id === "prox12") return [prev[0], prev.slice(0, 12).pop()];
  const y = M.ultimoReal.slice(0, 4); const delAnio = M.meses.filter((m) => m.startsWith(y));
  return [delAnio[0], delAnio[delAnio.length - 1]];
}
const kpi = (et, val, det) => `<div class="card kpi"><div class="et">${et}</div><div class="val">${val}</div><div class="det">${det || ""}</div></div>`;

function proximos12() { return M.meses.filter((m) => !esReal(m)).slice(0, 12); }
function ventasSku12() {
  const ms = proximos12(); const out = {};
  for (const s of M.skus) {
    const x = { ventas: 0, coste: 0, uds: 0 };
    for (const m of ms) { const r = R.meses[m].skus[s.id]; if (r) { x.ventas += r.ventas; x.coste += r.coste; x.uds += r.uds; } }
    out[s.id] = x;
  }
  return out;
}
function bloqueProductos() {
  const v = ventasSku12();
  const ms = proximos12();
  const lista = M.skus.filter((s) => s.activo !== false).sort((x, y) => v[y.id].ventas - v[x.id].ventas);
  const total = lista.reduce((t, s) => t + v[s.id].ventas, 0);
  return `<div class="seccion-t"><h3>Productos</h3><span class="mini">Objetivo de ventas de ${etMes(ms[0])} a ${etMes(ms[ms.length - 1])}, unidades y margen bruto que salen de él</span></div>
  <div class="grid g2" style="grid-template-columns: minmax(0,1fr) minmax(0,2fr)">
    <div class="card"><h3>Ventas previstas por familia</h3><div class="chart-box alto"><canvas id="chFamilias"></canvas></div></div>
    <div class="productos">${lista.map((s) => { const x = v[s.id]; const mb = x.ventas ? (x.ventas - x.coste) / x.ventas : null;
      return `<div class="prod" style="--fc:${famColor(s.familia)}">${thumb(s, "")}<div><div class="n">${esc(s.nombre)}</div><div class="f"><span class="fam-dot" style="background:${famColor(s.familia)}"></span>${esc(s.familia)} · ${esc(s.id)}</div><div class="v">${k(x.ventas)}</div><div class="d">${num(x.uds)} uds · ${pctS(total ? x.ventas / total : null)} del total</div><div class="d">Margen bruto <b class="${mb != null && mb < 0.2 ? "neg" : ""}">${pctS(mb)}</b></div></div></div>`; }).join("")}</div>
  </div>`;
}
function chartFamilias(id) {
  if (!$("#" + id)) return;
  const v = ventasSku12(); const fam = {};
  for (const s of M.skus) fam[s.familia] = (fam[s.familia] || 0) + v[s.id].ventas;
  const fs = [...FAM_ORDEN.filter((f) => fam[f] > 0), ...Object.keys(fam).filter((f) => !FAM_ORDEN.includes(f) && fam[f] > 0)];
  const tot = fs.reduce((t, f) => t + fam[f], 0);
  charts[id] = new Chart($("#" + id), { type: "bar", data: { labels: fs, datasets: [{ label: "Ventas previstas", data: fs.map((f) => fam[f]), backgroundColor: fs.map(famColor), borderRadius: 4, borderSkipped: false }] },
    options: baseOpts({ indexAxis: "y", plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => `${eur(c.parsed.x)} · ${pctS(c.parsed.x / tot)}` } } },
      scales: { x: { grid: { color: "#efefea" }, border: { display: false }, ticks: { color: "#8c8c86", callback: (x) => k(x) } }, y: { grid: { display: false }, ticks: { color: "#5f5f5a" } } } }) });
}
function baseOpts(extra = {}) {
  return Object.assign({
    responsive: true, maintainAspectRatio: false, animation: false,
    interaction: { mode: "index", intersect: false },
    plugins: { legend: { position: "bottom", labels: { boxWidth: 10, boxHeight: 10, useBorderRadius: true, borderRadius: 2, color: "#5f5f5a" } },
      tooltip: { callbacks: { label: (c) => `${c.dataset.label}: ${eur(c.parsed.y ?? c.parsed.x)}` } } },
    scales: { x: { grid: { display: false }, ticks: { color: "#8c8c86" } }, y: { grid: { color: "#efefea" }, border: { display: false }, ticks: { color: "#8c8c86", callback: (v) => k(v) } } },
  }, extra);
}
function chartLinea(id, meses) {
  const ds = M.canales.map((c, i) => ({ label: c.nombre, data: meses.map((m) => R.meses[m].canales[c.id].ventas), backgroundColor: COLORES[i], borderRadius: 3, borderSkipped: "bottom", stack: "v", borderColor: "#fff", borderWidth: { top: 1 } }));
  const otros = meses.map((m) => R.meses[m].otrosIngresos);
  if (otros.some((x) => x)) ds.push({ label: "Otros ingresos", data: otros, backgroundColor: "#b9b9b3", stack: "v", borderRadius: 3 });
  const ex = meses.map((m) => (esReal(m) ? null : M.previsionExcel?.[m] ?? null));
  if (ex.some((x) => x)) ds.push({ type: "line", label: "Previsión Excel original", data: ex, borderColor: "#191919", borderDash: [4, 4], borderWidth: 2, pointRadius: 3, backgroundColor: "#191919" });
  charts[id] = new Chart($("#" + id), { type: "bar", data: { labels: meses.map(etMes), datasets: ds }, options: baseOpts({ scales: { ...baseOpts().scales, x: { ...baseOpts().scales.x, stacked: true }, y: { ...baseOpts().scales.y, stacked: true } } }) });
}
function chartEbitda(id, meses) {
  let acc = 0;
  const accData = meses.map((m) => (acc += R.meses[m].ebitda));
  charts[id] = new Chart($("#" + id), { type: "bar", data: { labels: meses.map(etMes), datasets: [
    { label: "EBITDA mensual", data: meses.map((m) => R.meses[m].ebitda), backgroundColor: meses.map((m) => (R.meses[m].ebitda < 0 ? "#ec4647" : "#008a17")), borderRadius: 3 },
    { type: "line", label: "EBITDA acumulado", data: accData, borderColor: "#257de0", backgroundColor: "#257de0", borderWidth: 2, pointRadius: 3 },
  ] }, options: baseOpts() });
}
function chartCanales(id, a) {
  const cs = M.canales.filter((c) => a.canales[c.id].ventas > 0);
  charts[id] = new Chart($("#" + id), { type: "bar", data: { labels: cs.map((c) => c.nombre), datasets: [
    { label: "Ventas", data: cs.map((c) => a.canales[c.id].ventas), backgroundColor: "#b6d5f8", borderRadius: 3 },
    { label: "Margen bruto", data: cs.map((c) => a.canales[c.id].mb), backgroundColor: "#519ced", borderRadius: 3 },
    { label: "Margen neto", data: cs.map((c) => a.canales[c.id].mn), backgroundColor: "#1757ac", borderRadius: 3 },
  ] }, options: baseOpts({ indexAxis: "y", scales: { x: { grid: { color: "#efefea" }, ticks: { color: "#8c8c86", callback: (v) => k(v) } }, y: { grid: { display: false }, ticks: { color: "#5f5f5a" } } },
    plugins: { ...baseOpts().plugins, tooltip: { callbacks: { label: (c) => `${c.dataset.label}: ${eur(c.parsed.x)}${c.datasetIndex ? " (" + pctS(c.parsed.x / a.canales[cs[c.dataIndex].id].ventas) + ")" : ""}` } } } }) });
}

let verGestion = 0; // 0 = año elegido arriba; 3 o 12 = últimos meses reales + próximos 12 meses
function vPyG() {
  const ventana = verGestion > 0;
  const realMeses = ventana ? M.meses.filter(esReal).slice(-verGestion) : [];
  const prevMeses = ventana ? M.meses.filter((m) => !esReal(m)).slice(0, 12) : [];
  const meses = ventana ? [...realMeses, ...prevMeses] : mesesPeriodo();
  const nReal = realMeses.length;
  const anual = !ventana && anio !== "todo";
  const aR = agregado(realMeses), aP = agregado(prevMeses);
  posPintado.pyg = () => {
    $("#gReal3").onchange = (e) => { verGestion = e.target.checked ? 3 : 0; pintar(); };
    $("#gReal").onchange = (e) => { verGestion = e.target.checked ? 12 : 0; pintar(); };
  };
  const suma = (arr) => arr.reduce((a, b) => a + (b || 0), 0);
  // o.tot(mesesDelTramo) calcula el total de un tramo (ratios sobre las ventas del tramo)
  const fila = (et, fn, o = {}) => {
    const vals = meses.map((m) => fn(R.meses[m], m));
    const f = o.fmt || num;
    const td = (v, m) => `<td class="${esReal(m) ? (ventana ? "real" : "") : "prev"} ${o.signo ? cls(v) : ""}">${f(v)}</td>`;
    const tdTot = (v) => `<td class="anual ${o.signo ? cls(v) : ""}">${f(v)}</td>`;
    const totDe = (ms) => (o.tot ? o.tot(ms) : suma(ms.map((m) => vals[meses.indexOf(m)])));
    if (!ventana) {
      return `<tr class="${o.c || ""}"><td>${et}</td>${vals.map((v, i) => td(v, meses[i])).join("")}${anual ? tdTot(totDe(meses)) : ""}</tr>`;
    }
    const tR = totDe(realMeses), tP = totDe(prevMeses);
    return `<tr class="${o.c || ""}"><td>${et}</td>${realMeses.map((m) => td(vals[meses.indexOf(m)], m)).join("")}${tdTot(tR)}${prevMeses.map((m) => td(vals[meses.indexOf(m)], m)).join("")}${tdTot(tP)}</tr>`;
  };
  const ratio = (num_, den) => (ms) => { const a = ms === realMeses ? aR : ms === prevMeses ? aP : agregado(ms); return a[den] ? a[num_] / a[den] : null; };
  const sinTot = { tot: () => null };
  const cab = ventana
    ? `${realMeses.map((m) => `<th class="real">${etMes(m)}<br><span class="chip real">real</span></th>`).join("")}<th class="anual">Real ${nReal} meses</th>${prevMeses.map((m) => `<th>${etMes(m)}<br><span class="chip prev">prev.</span></th>`).join("")}<th class="anual">Próximos 12 meses</th>`
    : cabMeses(meses, anual ? `<th class="anual">Total ${anio}</th>` : "");
  let h = `<h2>Cuadro de gestión</h2><p class="intro">${ventana ? `Últimos ${nReal} meses reales (en gris) y próximos 12 meses de previsión (en azul claro), cada tramo con su total. No depende del año elegido arriba. La comparación entre lo real y la previsión está en «Objetivos» → «Real vs previsión».` : "Meses reales en blanco y meses de previsión en azul claro. Las cifras de previsión salen de los objetivos de venta, el coste de producto y los gastos de cada canal."}</p>
  <div class="barra"><label><input type="checkbox" id="gReal3" ${verGestion === 3 ? "checked" : ""}> Ver últimos 3 meses reales</label>
    <label><input type="checkbox" id="gReal" ${verGestion === 12 ? "checked" : ""}> Ver últimos 12 meses reales</label>${ventana ? "" : `<span class="mini">Sin marcar, se muestra el año elegido arriba.</span>`}</div>
  <div class="tabla-wrap"><table class="t${ventana ? " gest" : ""}"><thead><tr><th>Concepto</th>${cab}</tr></thead><tbody>`;
  h += fila("Ventas", (r) => r.ventas, { c: "tot" });
  M.canales.forEach((c) => (h += fila(c.nombre, (r) => r.canales[c.id].ventas, { c: "sub" })));
  h += fila("Otros ingresos (Ñam directo, transporte…)", (r) => r.otrosIngresos, { c: "sub" });
  h += fila("Coste de producto", (r) => r.coste);
  h += fila("Margen bruto", (r) => r.mb, { c: "tot", signo: 1 });
  h += fila("% margen bruto", (r) => r.pctMb, { c: "pct", fmt: pctS, tot: ratio("mb", "ventas") });
  h += fila("Gastos de explotación de canal", (r) => r.gastosExpl);
  h += fila("Portes", (r) => M.canales.reduce((s, c) => s + (r.canales[c.id].portes || 0), 0) + r.otrosGastosExpl, { c: "sub" });
  h += fila("Marketing", (r) => M.canales.reduce((s, c) => s + (r.canales[c.id].marketing || 0), 0), { c: "sub" });
  h += fila("Otros", (r) => M.canales.reduce((s, c) => s + (r.canales[c.id].otros || 0), 0), { c: "sub" });
  h += fila("Margen neto de explotación", (r) => r.mn, { c: "tot", signo: 1 });
  h += fila("% margen neto", (r) => r.pctMn, { c: "pct", fmt: pctS, tot: ratio("mn", "ventas") });
  h += fila("Estructura", (r) => r.estructura);
  h += fila("EBITDA", (r) => r.ebitda, { c: "tot", signo: 1 });
  h += fila("% EBITDA", (r) => r.pctEbitda, { c: "pct", fmt: pctS, tot: ratio("ebitda", "ventas") });
  let acc = 0;
  h += fila("EBITDA acumulado", (r) => (acc += r.ebitda), { c: "pct", signo: 1, ...sinTot });
  h += fila("Punto de equilibrio (ventas/mes)", (r) => r.equilibrio, { c: "pct", ...sinTot });
  h += `</tbody></table></div>`;
  if (ventana) h += `<p class="nota">«Real ${nReal} meses» y «Próximos 12 meses» suman cada tramo; los porcentajes se calculan sobre las ventas del tramo. «EBITDA acumulado» acumula desde la primera columna visible.</p>`;
  return h;
}

function vCanales() {
  const meses = mesesPeriodo();
  const a = agregado(meses);
  let h = `<h2>Canales y SKU</h2><p class="intro">Resultado de cada canal en el periodo y margen unitario de cada SKU en cada canal con los costes y precios actuales.</p>
  <div class="tabla-wrap" style="max-height:none;margin-bottom:16px"><table class="t"><thead><tr><th>Canal</th><th>Ventas</th><th>Peso</th><th>Coste</th><th>Margen bruto</th><th>% MB</th><th>Gastos canal</th><th>Margen neto</th><th>% MN</th><th>Días cobro</th></tr></thead><tbody>`;
  for (const c of M.canales) {
    const x = a.canales[c.id];
    h += `<tr><td>${esc(c.nombre)}</td><td>${num(x.ventas)}</td><td>${pctS(a.ventas ? x.ventas / a.ventas : null)}</td><td>${num(x.coste)}</td><td>${num(x.mb)}</td><td>${pctS(x.ventas ? x.mb / x.ventas : null)}</td><td>${num(x.gastos)}</td><td class="${cls(x.mn)}">${num(x.mn)}</td><td>${pctS(x.ventas ? x.mn / x.ventas : null)}</td><td>${c.diasCobro}</td></tr>`;
  }
  h += `<tr class="tot"><td>Total canales</td><td>${num(a.ventas)}</td><td></td><td>${num(a.coste)}</td><td>${num(a.mb)}</td><td>${pctS(a.pctMb)}</td><td>${num(a.gastosExpl)}</td><td>${num(a.mn)}</td><td>${pctS(a.pctMn)}</td><td></td></tr></tbody></table></div>`;
  // ventas por familia
  const fams = Object.entries(a.familias).sort((x, y) => y[1] - x[1]);
  if (fams.length) {
    const tf = fams.reduce((s, [, v]) => s + v, 0);
    h += `<div class="grid g2"><div class="card"><h3>Ventas por familia en el periodo</h3><table class="t" style="width:100%"><tbody>${fams.map(([f, v]) => `<tr><td>${esc(f)}</td><td>${num(v)} €</td><td>${pctS(v / tf)}</td></tr>`).join("")}</tbody></table><p class="nota">En los meses reales de ene a abr-26 el Excel no tiene el desglose por familia, así que solo cuentan los meses que lo tienen.</p></div>`;
  } else h += `<div class="grid g2"><div class="card"><h3>Ventas por familia</h3><p class="nota">Sin desglose por familia en el periodo.</p></div>`;
  h += `<div class="card"><h3>Gastos de canal aplicados a la previsión</h3><table class="t" style="width:100%"><thead><tr><th>Canal</th><th>Portes</th><th>Marketing</th><th>Otros</th><th>Total</th></tr></thead><tbody>${M.canales.map((c) => `<tr><td>${esc(c.nombre)}</td><td>${pctS(c.pctPortes)}</td><td>${pctS(c.pctMarketing)}</td><td>${pctS(c.pctOtros)}</td><td>${pctS(c.pctPortes + c.pctMarketing + c.pctOtros)}</td></tr>`).join("")}</tbody></table><p class="nota">Se editan en «Productos y costes».</p></div></div>`;
  // margen unitario sku x canal
  h += `<h3 style="margin-top:18px">Margen neto unitario por SKU y canal</h3><div class="tabla-wrap" style="max-height:none"><table class="t"><thead><tr><th>SKU</th><th>Coste</th>${M.canales.map((c) => `<th>${esc(c.nombre)}</th>`).join("")}</tr></thead><tbody>`;
  for (const s of M.skus.filter((x) => x.activo !== false)) {
    const ct = costeTotal(s);
    h += `<tr><td>${skuEt(s, `${esc(s.id)} · ${esc(s.nombre)}`)}</td><td>${nf3.format(ct)}</td>${M.canales.map((c) => {
      const p = +s.precios[c.id] || 0; if (!p) return `<td class="mini">sin precio</td>`;
      const mn = (p - ct) / p - (c.pctPortes + c.pctMarketing + c.pctOtros);
      return `<td><span class="chip ${mn < 0.15 ? "bad" : mn < 0.25 ? "warn" : "good"}">${pctS(mn)}</span><br><span class="mini">${nf2.format(p)} €</span></td>`;
    }).join("")}</tr>`;
  }
  h += `</tbody></table></div><p class="nota">Margen neto unitario = (precio − coste puesto en almacén) / precio − % de gastos del canal. Verde ≥ 25 %, ámbar 15–25 %, rojo &lt; 15 %.</p>`;
  return h;
}

// ---------------------------------------------------------------- objetivos (€ por canal · cliente · SKU)
let filtroCanal = null;
let verReal = 12; // 0 = sin histórico, 3 o 12 = últimos meses reales
const ACUM = "__acum";
const COMP = "__comp";
const GENERAL = "General";
const claveObj = (cid, cli, sid) => `${cid}|${cli}|${sid}`;
const facturado = (cli) => M.facturacionClientes?.[cli] ?? null;

function tabsObjetivos(p12m, sel) {
  const totCanal = (cid) => p12m.reduce((s, m) => s + R.meses[m].canales[cid].ventas, 0);
  return `<div class="canal-tabs" id="fCanalTabs">${M.canales.map((x) => `<button data-c="${x.id}" class="${x.id === sel ? "on" : ""}">${esc(x.nombre)}<span>${k(totCanal(x.id))} próx. 12 m</span></button>`).join("")}<button data-c="${ACUM}" class="acum ${sel === ACUM ? "on" : ""}">Acumulado<span>${k(M.canales.reduce((a, x) => a + totCanal(x.id), 0))} próx. 12 m</span></button>${(() => { const y = anioComp(); if (!y) return ""; const r12 = M.meses.filter(esReal).slice(-12).reduce((a, m) => a + ventasRealesCanales(m), 0); const oy = M.meses.filter((m) => m.startsWith(y)).reduce((a, m) => a + M.canales.reduce((t, x) => t + objCanal(x.id, m), 0), 0); return `<button data-c="${COMP}" class="acum comp ${sel === COMP ? "on" : ""}">Real vs previsión ${y}<span>${r12 ? pctS(oy / r12 - 1) + " vs últimos 12 m reales" : k(oy) + " objetivo"}</span></button>`; })()}</div>`;
}
const checksReal = () => `<label><input type="checkbox" id="fReal3" ${verReal === 3 ? "checked" : ""}> Ver últimos 3 meses reales</label>
    <label><input type="checkbox" id="fReal" ${verReal === 12 ? "checked" : ""}> Ver últimos 12 meses reales</label>`;
function enlazarBarraObj() {
  $$("#fCanalTabs button").forEach((b) => (b.onclick = () => { filtroCanal = b.dataset.c; pintar(); }));
  const f12 = $("#fReal"), f3 = $("#fReal3");
  if (f12) f12.onchange = (e) => { verReal = e.target.checked ? 12 : 0; pintar(); };
  if (f3) f3.onchange = (e) => { verReal = e.target.checked ? 3 : 0; pintar(); };
}

// Pestaña «Acumulado»: todos los canales juntos, solo lectura.
let agrupAcum = "canal";
function vObjAcumulado() {
  const prevMeses = M.meses.filter((m) => !esReal(m));
  const p12m = prevMeses.slice(0, 12);
  const realMeses = verReal ? M.meses.filter(esReal).slice(-verReal) : [];
  const nReal = realMeses.length;
  const tot = (arr) => arr.reduce((a, b) => a + (b || 0), 0);
  posPintado.objetivos = () => { enlazarBarraObj(); $$("#fAgrup button").forEach((b) => (b.onclick = () => { agrupAcum = b.dataset.g; pintar(); })); };
  const fila = (cls, g, g2, fn, conTot = true) => {
    const rN = tot(realMeses.map(fn)), p12 = tot(p12m.map(fn)), pN = tot(prevMeses.slice(0, nReal).map(fn));
    if (conTot && !rN && !tot(prevMeses.map(fn))) return "";
    return `<tr class="${cls}"><td class="g">${g}</td><td class="g2">${g2}</td>${realMeses.map((m) => `<td class="real">${num(fn(m))}</td>`).join("")}${nReal ? `<td class="anual">${conTot ? num(rN) : ""}</td>` : ""}${prevMeses.map((m) => `<td class="prev">${num(fn(m))}</td>`).join("")}<td class="anual">${conTot ? num(p12) : ""}</td><td class="anual">${conTot && rN && nReal ? pctS(pN / rN - 1) : "–"}</td></tr>`;
  };
  const ventasCanal = (cid, m) => R.meses[m].canales[cid].ventas;
  const totalMes = (m) => M.canales.reduce((a, c) => a + ventasCanal(c.id, m), 0);
  const ytd = (m) => M.meses.filter((x) => x.slice(0, 4) === m.slice(0, 4) && x <= m).reduce((a, x) => a + totalMes(x), 0);
  const famCanal = (cid, f, m) => {
    if (esReal(m)) return M.real[m]?.familias?.[cid]?.[f] || 0;
    let v = 0;
    for (const [kk, serie] of Object.entries(M.objetivosEur)) { const [c2, , sid] = kk.split("|"); const s = sku(sid); if (c2 === cid && s && s.activo !== false && s.familia === f) v += +serie[m] || 0; }
    return v;
  };
  const fams = [...new Set([...M.familias, ...M.skus.map((s) => s.familia)])];
  let h = `<h2>Objetivos de venta</h2>
  <p class="intro">Todos los canales juntos (€ sin IVA): total, acumulado del año y desglose por canal, familia y SKU. Es solo de consulta; los objetivos se cambian en la pestaña de cada canal.</p>
  ${tabsObjetivos(p12m, ACUM)}
  <div class="barra"><span class="seg" id="fAgrup">Agrupar por ${[["canal", "Canal"], ["familia", "Familia"], ["sku", "SKU"]].map(([g, et]) => `<button class="${agrupAcum === g ? "on" : ""}" data-g="${g}">${et}</button>`).join("")}</span><span class="sep"></span>${checksReal()}</div>
  <div class="tabla-wrap"><table class="t obj"><thead>
  <tr><th class="g">Agrupación</th><th class="g2">Línea</th>${realMeses.map((m) => `<th class="real">${etMes(m)}<br><span class="chip real">real</span></th>`).join("")}${nReal ? `<th class="anual">Real ${nReal} meses</th>` : ""}${prevMeses.map((m) => `<th>${etMes(m)}<br><span class="chip prev">objetivo</span></th>`).join("")}<th class="anual">Próximos 12 meses</th><th class="anual">${nReal ? `Var. próx. ${nReal} m<br>vs real ${nReal} m` : "Var."}</th></tr>
  </thead><tbody>`;
  h += fila("sec", "Todos los canales", "Total", totalMes);
  h += fila("sub", "", "Acumulado del año", ytd, false);
  const famRow = (f, et, fn) => fila("sub fam", "", `<span class="fam-dot" style="background:${famColor(f)}"></span>${et}`, fn);
  if (agrupAcum === "canal") {
    for (const c of M.canales) {
      const filasFam = fams.map((f) => famRow(f, esc(f), (m) => famCanal(c.id, f, m))).join("");
      h += fila("cli", esc(c.nombre), "por familia", (m) => ventasCanal(c.id, m)) + filasFam;
    }
  } else if (agrupAcum === "familia") {
    for (const f of fams) {
      const filasCanal = M.canales.map((c) => fila("sub", "", esc(c.nombre), (m) => famCanal(c.id, f, m))).join("");
      if (!filasCanal) continue;
      h += fila("cli", `<span class="fam-dot" style="background:${famColor(f)}"></span>${esc(f)}`, "por canal", (m) => R.meses[m].familias[f] || 0) + filasCanal;
    }
  } else {
    h += fila("cli", "Por SKU", "todos los canales (solo previsión)", (m) => (esReal(m) ? 0 : totalMes(m)));
    for (const s of M.skus.filter((x) => x.activo !== false)) h += fila("sub", "", skuEt(s, `${esc(s.id)} · ${esc(s.nombre)}`), (m) => (esReal(m) ? 0 : R.meses[m].skus[s.id]?.ventas || 0));
  }
  h += `</tbody></table></div>
  <p class="nota">«Acumulado del año» suma desde enero de cada año. Lo real por familia existe desde may-26 y no hay histórico real por SKU. Con «Agrupar por» eliges ver el desglose por canal (y familias dentro), por familia (y canales dentro) o por SKU. Haz clic en una fila de agrupación para plegarla o desplegarla.</p>`;
  return h;
}

// Pestaña «Real vs previsión»: lo que ha pasado (meses reales) frente a los objetivos del año de previsión.
// Solo vive aquí; el cuadro de gestión muestra real y previsión sin compararlos.
let anioCompSel = null, canalComp = "todos";
// Objetivo en € de un canal en un mes, tal como lo puso el director comercial (también en meses ya cerrados).
function objCanal(cid, m, fam = null) {
  let v = 0;
  for (const [kk, serie] of Object.entries(M.objetivosEur)) {
    const [c2, , sid] = kk.split("|"); if (c2 !== cid) continue;
    const s = sku(sid); if (!s || s.activo === false || (fam && s.familia !== fam)) continue;
    v += +serie[m] || 0;
  }
  return v;
}
const ventasRealesCanales = (m) => M.canales.reduce((a, c) => a + (M.real[m]?.canales?.[c.id]?.ventas || 0), 0);
// Años completos con objetivos en casi todos sus meses (deja fuera 2026, que solo tiene previsión en nov y dic).
const aniosComp = () => [...new Set(M.meses.map((m) => m.slice(0, 4)))].filter((y) => { const ms = M.meses.filter((m) => m.startsWith(y)); return ms.length === 12 && ms.filter((m) => M.canales.some((c) => objCanal(c.id, m))).length >= 10; });
function anioComp() {
  const ys = aniosComp(); if (!ys.length) return null;
  if (anioCompSel && ys.includes(anioCompSel)) return anioCompSel;
  return ys.includes("2027") ? "2027" : ys.find((y) => y > M.ultimoReal.slice(0, 4)) || ys[ys.length - 1];
}
function vObjComparativa() {
  const y = anioComp();
  if (!y) return `<h2>Real vs previsión</h2><p class="intro">No hay ningún año completo con objetivos de venta.</p>`;
  const mesesY = M.meses.filter((m) => m.startsWith(y));
  const real12 = M.meses.filter(esReal).slice(-12);
  const cerradosY = mesesY.filter(esReal);
  const nC = cerradosY.length;
  const cids = canalComp === "todos" ? M.canales.map((c) => c.id) : [canalComp];
  const tot = (arr) => arr.reduce((a, b) => a + (b || 0), 0);
  const realC = (cid, m) => (esReal(m) ? M.real[m]?.canales?.[cid]?.ventas || 0 : null);
  const realF = (cid, f, m) => (esReal(m) ? M.real[m]?.familias?.[cid]?.[f] || 0 : null);
  const hayFam = (m) => esReal(m) && !!M.real[m]?.familias && Object.keys(M.real[m].familias).length > 0;
  const sumC = (fn, ms) => tot(ms.map((m) => tot(cids.map((cid) => fn(cid, m)))));
  const pv = (a, b) => (b ? pctS(a / b - 1) : "–");
  const cv = (a, b) => `<span class="${a - b < 0 ? "neg" : ""}">${b ? pctS(a / b - 1) : "–"}</span>`;
  const difE = (a, b) => `<span class="${a - b < 0 ? "neg" : ""}">${a - b > 0 ? "+" : ""}${num(a - b)}</span>`;
  const r12T = sumC(realC, real12), oyT = sumC(objCanal, mesesY);
  const oCerr = sumC(objCanal, cerradosY), rCerr = sumC(realC, cerradosY);
  const etRango = (ms) => (ms.length ? `${etMes(ms[0])} – ${etMes(ms[ms.length - 1])}` : "");
  const nomSel = canalComp === "todos" ? "todos los canales" : canal(canalComp).nombre;

  posPintado.objetivos = () => {
    enlazarBarraObj();
    $$("#fAnioComp button").forEach((b) => (b.onclick = () => { anioCompSel = b.dataset.y; pintar(); }));
    $$("#fCanalComp button").forEach((b) => (b.onclick = () => { canalComp = b.dataset.c; pintar(); }));
    const ant = mesesY.map((m) => sumC(realC, [sumaMes(m, -12)]) || null);
    const ds = [
      { label: `Real ${+y - 1}`, data: ant, backgroundColor: "#c9c4b8", borderRadius: 3 },
      { label: `Objetivo ${y}`, data: mesesY.map((m) => sumC(objCanal, [m])), backgroundColor: "#9cc3ef", borderRadius: 3 },
    ];
    if (nC) ds.push({ type: "line", label: `Real ${y}`, data: mesesY.map((m) => (esReal(m) ? sumC(realC, [m]) : null)), borderColor: "#191919", backgroundColor: "#191919", borderWidth: 2, pointRadius: 4 });
    charts.chComp = new Chart($("#chComp"), { type: "bar", data: { labels: mesesY.map((m) => MESES_ES[+m.slice(5) - 1]), datasets: ds }, options: baseOpts() });
  };

  let h = `<h2>Real vs previsión ${y}</h2>
  <p class="intro">Lo que ha pasado de verdad (meses cerrados) frente a los objetivos de venta de ${y} (€ sin IVA). Sirve para ver si la previsión es coherente con el histórico y, según se vayan cerrando meses de ${y}, cuánto se está cumpliendo. Es solo de consulta: los objetivos se cambian en la pestaña de cada canal.</p>
  ${tabsObjetivos(proximos12(), COMP)}
  <div class="barra">${aniosComp().length > 1 ? `<span class="seg" id="fAnioComp">Año ${aniosComp().map((a) => `<button class="${a === y ? "on" : ""}" data-y="${a}">${a}</button>`).join("")}</span><span class="sep"></span>` : ""}<span class="seg" id="fCanalComp">Canal <button class="${canalComp === "todos" ? "on" : ""}" data-c="todos">Todos</button>${M.canales.map((c) => `<button class="${canalComp === c.id ? "on" : ""}" data-c="${c.id}">${esc(c.nombre)}</button>`).join("")}</span></div>
  <div class="grid g4">
    ${kpi("Real últimos 12 meses", k(r12T), `${etRango(real12)} · ${nomSel}`)}
    ${kpi(`Objetivo ${y}`, k(oyT), `ene – dic ${y} · ${nomSel}`)}
    ${kpi("Crecimiento previsto", `<span class="${oyT < r12T ? "neg" : ""}">${pv(oyT, r12T)}</span>`, `${oyT - r12T >= 0 ? "+" : ""}${k(oyT - r12T)} sobre los últimos 12 meses reales`)}
    ${nC ? kpi(`Cumplimiento ${y} hasta ${etMes(cerradosY[nC - 1])}`, pctS(oCerr ? rCerr / oCerr : null), `Real ${k(rCerr)} frente a objetivo ${k(oCerr)}`) : kpi(`Cumplimiento ${y}`, "–", `Aparecerá al cerrar el primer mes de ${y} en «Datos reales»`)}
  </div>
  <div class="card" style="margin-top:14px"><h3>Mes a mes: real ${+y - 1}, objetivo ${y}${nC ? ` y real ${y}` : ""} · ${esc(nomSel)}</h3><div class="chart-box"><canvas id="chComp"></canvas></div></div>`;

  // Tabla 1: por canal (12 meses reales frente al año objetivo, y cumplimiento si ya hay meses cerrados)
  h += `<div class="seccion-t"><h3>Por canal</h3><span class="mini">Últimos 12 meses reales (${etRango(real12)}) frente al objetivo de todo ${y}</span></div>
  <div class="tabla-wrap"><table class="t obj sin-grupos"><thead><tr><th class="g">Canal</th><th class="real">Real 12 meses<br><span class="chip real">${etRango(real12)}</span></th><th class="real">Peso</th><th>Objetivo ${y}<br><span class="chip prev">ene – dic</span></th><th>Peso</th><th class="anual">Diferencia €</th><th class="anual">Var. %</th>${nC ? `<th>Objetivo hasta ${etMes(cerradosY[nC - 1])}</th><th class="real">Real hasta ${etMes(cerradosY[nC - 1])}</th><th class="anual">Cumplimiento</th>` : ""}</tr></thead><tbody>`;
  const filaCanal = (clase, et, ids) => {
    const r = tot(ids.map((cid) => tot(real12.map((m) => realC(cid, m))))), o = tot(ids.map((cid) => tot(mesesY.map((m) => objCanal(cid, m)))));
    if (!r && !o) return "";
    const oc = tot(ids.map((cid) => tot(cerradosY.map((m) => objCanal(cid, m))))), rc = tot(ids.map((cid) => tot(cerradosY.map((m) => realC(cid, m)))));
    const R12 = tot(M.canales.map((c) => tot(real12.map((m) => realC(c.id, m))))), OY = tot(M.canales.map((c) => tot(mesesY.map((m) => objCanal(c.id, m)))));
    return `<tr class="${clase}"><td class="g">${et}</td><td class="real">${num(r)}</td><td class="real">${pctS(R12 ? r / R12 : null)}</td><td class="prev">${num(o)}</td><td class="prev">${pctS(OY ? o / OY : null)}</td><td class="anual">${difE(o, r)}</td><td class="anual">${cv(o, r)}</td>${nC ? `<td class="prev">${num(oc)}</td><td class="real">${num(rc)}</td><td class="anual">${oc ? `<span class="${rc < oc ? "neg" : ""}">${pctS(rc / oc)}</span>` : "–"}</td>` : ""}</tr>`;
  };
  h += filaCanal("sec", "Todos los canales", M.canales.map((c) => c.id));
  for (const c of M.canales) h += filaCanal(canalComp === c.id ? "cli" : "", esc(c.nombre), [c.id]);
  h += `</tbody></table></div>`;

  // Tabla 2: mes a mes, mismo mes del año anterior
  h += `<div class="seccion-t"><h3>Mes a mes</h3><span class="mini">${esc(nomSel)} · cada mes de ${y} frente al mismo mes de ${+y - 1}${nC ? ` y, en los meses ya cerrados, real ${y} frente a objetivo` : ""}</span></div>
  <div class="tabla-wrap"><table class="t obj sin-grupos"><thead><tr><th class="g">Mes</th><th class="real">Real ${+y - 1}<br><span class="chip real">mismo mes</span></th><th>Objetivo ${y}<br><span class="chip prev">objetivo</span></th><th class="anual">Var. % vs ${+y - 1}</th><th class="real">Real ${y}</th><th class="anual">Desviación €</th><th class="anual">Cumplimiento</th><th class="anual">Objetivo acumulado</th><th class="anual">Real acumulado ${y}</th></tr></thead><tbody>`;
  let accO = 0, accR = 0, accA = 0, accOA = 0;
  for (const m of mesesY) {
    const mA = sumaMes(m, -12), aCerr = esReal(mA);
    const a = aCerr ? sumC(realC, [mA]) : null, o = sumC(objCanal, [m]);
    const r = esReal(m) ? sumC(realC, [m]) : null;
    accO += o; if (r != null) accR += r;
    if (a != null) { accA += a; accOA += o; }
    h += `<tr><td class="g">${etMes(m)}</td><td class="real">${a != null ? num(a) : `<span class="mini">${etMes(mA)} sin cerrar</span>`}</td><td class="prev">${num(o)}</td><td class="anual">${a != null ? cv(o, a) : "–"}</td><td class="real">${r != null ? num(r) : ""}</td><td class="anual">${r != null ? difE(r, o) : ""}</td><td class="anual">${r != null && o ? `<span class="${r < o ? "neg" : ""}">${pctS(r / o)}</span>` : ""}</td><td class="anual">${num(accO)}</td><td class="anual">${r != null ? num(accR) : ""}</td></tr>`;
  }
  h += `<tr class="tot"><td class="g">Total ${y}</td><td class="real">${num(accA)}</td><td class="prev">${num(accO)}</td><td class="anual">${accA ? `${cv(accOA, accA)}<br><span class="mini">meses comparables</span>` : "–"}</td><td class="real">${nC ? num(accR) : ""}</td><td class="anual">${nC ? difE(rCerr, oCerr) : ""}</td><td class="anual">${nC && oCerr ? pctS(rCerr / oCerr) : ""}</td><td class="anual"></td><td class="anual"></td></tr></tbody></table></div>`;

  // Tabla 3: por familia, solo en los meses que tienen desglose real por familia
  const fams = [...new Set([...M.familias, ...M.skus.map((s) => s.familia)])];
  const comparables = mesesY.filter((m) => hayFam(sumaMes(m, -12)));
  if (comparables.length) {
    const ant = comparables.map((m) => sumaMes(m, -12));
    h += `<div class="seccion-t"><h3>Por familia</h3><span class="mini">${esc(nomSel)} · real ${etRango(ant)} frente a objetivo ${etRango(comparables)} (solo los meses con desglose real por familia)</span></div>
    <div class="tabla-wrap"><table class="t obj sin-grupos"><thead><tr><th class="g">Familia</th><th class="real">Real ${etRango(ant)}</th><th class="real">Peso</th><th>Objetivo ${etRango(comparables)}</th><th>Peso</th><th class="anual">Diferencia €</th><th class="anual">Var. %</th></tr></thead><tbody>`;
    const rF = (f) => tot(cids.map((cid) => tot(ant.map((m) => realF(cid, f, m))))), oF = (f) => tot(cids.map((cid) => tot(comparables.map((m) => objCanal(cid, m, f)))));
    const RT = tot(fams.map(rF)), OT = tot(fams.map(oF));
    for (const f of fams) {
      const r = rF(f), o = oF(f); if (!r && !o) continue;
      h += `<tr><td class="g"><span class="fam-dot" style="background:${famColor(f)}"></span>${esc(f)}</td><td class="real">${num(r)}</td><td class="real">${pctS(RT ? r / RT : null)}</td><td class="prev">${num(o)}</td><td class="prev">${pctS(OT ? o / OT : null)}</td><td class="anual">${difE(o, r)}</td><td class="anual">${cv(o, r)}</td></tr>`;
    }
    h += `<tr class="tot"><td class="g">Total</td><td class="real">${num(RT)}</td><td class="real"></td><td class="prev">${num(OT)}</td><td class="prev"></td><td class="anual">${difE(OT, RT)}</td><td class="anual">${cv(OT, RT)}</td></tr></tbody></table></div>`;
  }
  h += `<p class="nota">Real = ventas de los meses cerrados en «Datos reales». Objetivo = cifra de negocio puesta en la pestaña de cada canal; en los meses ya cerrados se sigue guardando para poder medir el cumplimiento. Los meses de ${+y - 1} que aún no están cerrados no entran en la comparación mes a mes. «Otros ingresos» (Ñam directo, transporte…) no forman parte de los objetivos y no se incluyen. En rojo, previsión por debajo de lo real o cumplimiento por debajo del objetivo.</p>`;
  return h;
}

function vObjetivos() {
  filtroCanal ||= M.canales[0].id;
  if (filtroCanal === ACUM) return vObjAcumulado();
  if (filtroCanal === COMP) return vObjComparativa();
  const c = canal(filtroCanal);
  const prevMeses = M.meses.filter((m) => !esReal(m));
  const p12m = prevMeses.slice(0, 12);
  const realMeses = verReal ? M.meses.filter(esReal).slice(-verReal) : [];
  const skusCanal = M.skus.filter((s) => s.activo !== false && (+s.precios[c.id] > 0 || Object.keys(M.objetivosEur).some((kk) => kk.startsWith(c.id + "|") && kk.endsWith("|" + s.id))));
  const clientes = M.clientes[c.id] ||= [GENERAL];
  const val = (cli, sid, m) => +M.objetivosEur[claveObj(c.id, cli, sid)]?.[m] || 0;
  const realCanal = (m) => M.real[m]?.canales?.[c.id]?.ventas || 0;
  const realFam = (f, m) => M.real[m]?.familias?.[c.id]?.[f] || 0;
  const tot = (arr) => arr.reduce((a, b) => a + (b || 0), 0);
  const nReal = realMeses.length, nPrev = prevMeses.length;
  const celdasReal = (fn) => realMeses.map((m) => `<td class="real">${num(fn(m))}</td>`).join("") + (nReal ? `<td class="anual">${num(tot(realMeses.map(fn)))}</td>` : "");
  const celdasPrevRO = (fn) => prevMeses.map((m) => `<td class="prev">${num(fn(m))}</td>`).join("") + `<td class="anual">${num(tot(p12m.map(fn)))}</td>`;
  const pN = (fn) => tot(prevMeses.slice(0, nReal).map(fn));
  const varCol = (rN, p) => `<td class="anual">${rN && nReal ? pctS(p / rN - 1) : "–"}</td>`;

  posPintado.objetivos = () => {
    $$("input[data-obj]").forEach((inp) => inp.addEventListener("change", () => {
      const [cli, sid, m] = inp.dataset.obj.split("@");
      const kk = claveObj(c.id, cli, sid);
      const v = Math.max(0, leerNum(inp.value));
      if (v) (M.objetivosEur[kk] ||= {})[m] = Math.round(v * 100) / 100;
      else if (M.objetivosEur[kk]) delete M.objetivosEur[kk][m];
      cambio();
    }));
    enlazarBarraObj();
    $("#btnCliente").onclick = () => modalCliente(c.id);
    $$("[data-borrarcli]").forEach((b) => (b.onclick = () => {
      const cli = b.dataset.borrarcli;
      if (!confirm(`¿Quitar el cliente «${cli}» de ${c.nombre}? Se borrarán sus objetivos.`)) return;
      M.clientes[c.id] = clientes.filter((x) => x !== cli);
      for (const kk of Object.keys(M.objetivosEur)) if (kk.startsWith(`${c.id}|${cli}|`)) delete M.objetivosEur[kk];
      cambio();
    }));
    $("#btnPlantilla").onclick = () => descargarPlantilla(c.id);
    $("#btnSubir").onclick = () => $("#fileObj").click();
    $("#fileObj").onchange = (e) => { const f = e.target.files[0]; e.target.value = ""; if (f) subirObjetivos(f); };
    // navegación con Enter / flechas arriba-abajo entre celdas de la misma columna
    $$("input[data-obj]").forEach((inp) => inp.addEventListener("keydown", (e) => {
      if (!["Enter", "ArrowDown", "ArrowUp"].includes(e.key)) return;
      const col = inp.closest("td").cellIndex;
      let tr = inp.closest("tr");
      do { tr = e.key === "ArrowUp" ? tr.previousElementSibling : tr.nextElementSibling; } while (tr && !tr.cells[col]?.querySelector("input"));
      if (tr) { e.preventDefault(); inp.dispatchEvent(new Event("change")); setTimeout(() => { const t = $$(`input[data-obj]`).find((x) => x.closest("td").cellIndex === col && x.closest("tr").rowIndex === tr.rowIndex); t?.focus(); t?.select(); }, 30); }
    }));
  };

  if (!nPrev) return `<h2>Objetivos de venta</h2><p class="intro">No hay meses de previsión.</p>`;

  let h = `<h2>Objetivos de venta</h2>
  <p class="intro">Cifra de negocio prevista (€ sin IVA) por canal, cliente y SKU. A la izquierda, lo vendido en los últimos 12 meses; a la derecha, los meses de previsión para rellenar. Las unidades, el coste y los márgenes salen del precio de cada SKU en el canal (pestaña «Precios»).</p>
  ${tabsObjetivos(p12m, c.id)}
  <div class="barra">
    ${checksReal()}
    <span class="mini">Enter o ↓ baja a la fila siguiente</span>
    <span class="sep"></span>
    <button class="sec" id="btnPlantilla">Descargar Excel de ${esc(c.nombre)}</button>
    <button class="sec" id="btnSubir">Subir Excel</button>
    <input type="file" id="fileObj" accept=".xlsx,.xls,.csv" hidden>
    <button class="prim" id="btnCliente">+ Cliente</button>
  </div>
  <div class="tabla-wrap"><table class="t obj"><thead>
  <tr><th class="g">Cliente</th><th class="g2">SKU</th>${realMeses.map((m) => `<th class="real">${etMes(m)}<br><span class="chip real">real</span></th>`).join("")}${nReal ? `<th class="anual">Real ${nReal} meses</th>` : ""}${prevMeses.map((m) => `<th>${etMes(m)}<br><span class="chip prev">objetivo</span></th>`).join("")}<th class="anual">Próximos 12 meses</th><th class="anual">${nReal ? `Var. próx. ${nReal} m<br>vs real ${nReal} m` : "Var."}</th></tr>
  </thead><tbody>`;

  // Bloque histórico del canal
  const prevCanal = (m) => R.meses[m].canales[c.id].ventas;
  h += `<tr class="sec"><td class="g">${esc(c.nombre)}</td><td class="g2">Total canal</td>${celdasReal(realCanal)}${celdasPrevRO(prevCanal)}${varCol(tot(realMeses.map(realCanal)), pN(prevCanal))}</tr>`;
  const fams = [...new Set([...M.familias, ...skusCanal.map((s) => s.familia)])];
  for (const f of fams) {
    const rf = (m) => realFam(f, m);
    const pf = (m) => clientes.reduce((s, cli) => s + skusCanal.filter((x) => x.familia === f).reduce((t, x) => t + val(cli, x.id, m), 0), 0);
    const r12 = tot(realMeses.map(rf)), p12 = tot(p12m.map(pf));
    if (!r12 && !p12) continue;
    h += `<tr class="sub fam"><td class="g"></td><td class="g2"><span class="fam-dot" style="background:${famColor(f)}"></span>${esc(f)}</td>${celdasReal(rf)}${celdasPrevRO(pf)}${varCol(r12, pN(pf))}</tr>`;
  }

  // Bloques por cliente
  for (const cli of clientes) {
    const pc = (m) => skusCanal.reduce((s, x) => s + val(cli, x.id, m), 0);
    const fz = facturado(cli);
    h += `<tr class="cli"><td class="g" title="${esc(cli)}">${esc(cli)}${cli !== GENERAL ? ` <button class="x" data-borrarcli="${esc(cli)}" title="Quitar cliente">×</button>` : ""}</td><td class="g2">${fz != null ? `<span class="mini">Facturado 12 m: ${k(fz)}</span>` : cli === GENERAL ? '<span class="mini">Resto del canal</span>' : ""}</td>${realMeses.map(() => '<td class="real"></td>').join("")}${nReal ? '<td class="anual"></td>' : ""}${celdasPrevRO(pc)}<td class="anual"></td></tr>`;
    for (const s of skusCanal) {
      const p12 = tot(p12m.map((m) => val(cli, s.id, m)));
      const sinPrecio = !(+s.precios[c.id] > 0);
      h += `<tr><td class="g"></td><td class="g2" title="${esc(s.id)} · ${esc(s.nombre)}">${skuEt(s, `${esc(s.id)} · ${esc(s.nombre)}`)}${sinPrecio ? ' <span class="chip bad">sin precio</span>' : ""}</td>${realMeses.map(() => '<td class="real"></td>').join("")}${nReal ? '<td class="anual"></td>' : ""}${prevMeses.map((m) => { const v = val(cli, s.id, m); return `<td class="prev"><input data-obj="${esc(cli)}@${s.id}@${m}" value="${v ? nf0.format(Math.round(v)) : ""}" inputmode="decimal"></td>`; }).join("")}<td class="anual">${num(p12)}</td><td class="anual"></td></tr>`;
    }
  }
  h += `</tbody></table></div>
  <p class="nota">Lo vendido está en el nivel en el que existe en el Excel: total del canal cada mes y por familia desde may-26. No hay histórico por SKU ni por cliente; para orientarte con los clientes se muestra lo facturado a cada uno en los últimos 12 meses según la hoja «Pendiente Clientes» (importe de factura, que puede incluir IVA). «Próximos 12 meses» suma los 12 primeros meses de objetivo para compararlos con los 12 últimos reales. Esta pestaña no depende del año elegido arriba.</p>`;
  return h;
}

function modalCliente(cid) {
  const ya = new Set(M.clientes[cid] || []);
  const lista = Object.entries(M.facturacionClientes || {}).filter(([n]) => !ya.has(n));
  abrirModal(`<h3>Añadir cliente en ${esc(canal(cid).nombre)}</h3>
  <div class="form"><label class="full">Nombre del cliente<input id="mCli" list="lCli" placeholder="Escribe o elige de la lista"><datalist id="lCli">${lista.map(([n, v]) => `<option value="${esc(n)}">${k(v)} facturado en 12 meses</option>`).join("")}</datalist></label></div>
  <p class="nota">La lista sale de los clientes facturados en los últimos 12 meses. Puedes escribir uno nuevo.</p>
  <div class="pie-modal"><button class="sec" onclick="cerrarModal()">Cancelar</button><button class="prim" id="mCliOk">Añadir</button></div>`);
  $("#mCli").focus();
  $("#mCliOk").onclick = () => {
    const n = $("#mCli").value.trim().replace(/\s+/g, " ");
    if (!n || n.includes("|")) return alert("Pon un nombre válido.");
    if (ya.has(n)) return alert("Ese cliente ya está en el canal.");
    (M.clientes[cid] ||= [GENERAL]).push(n);
    cerrarModal(); cambio();
  };
}

function descargarPlantilla(cid) {
  const c = canal(cid);
  const pm = M.meses.filter((m) => !esReal(m));
  const filas = [["Canal", "Cliente", "SKU", "Producto", ...pm]];
  const skusCanal = M.skus.filter((s) => s.activo !== false && +s.precios[cid] > 0);
  for (const cli of M.clientes[cid] || [GENERAL]) for (const s of skusCanal) filas.push([c.nombre, cli, s.id, s.nombre, ...pm.map((m) => Math.round((+M.objetivosEur[claveObj(cid, cli, s.id)]?.[m] || 0) * 100) / 100)]);
  const ws = XLSX.utils.aoa_to_sheet(filas);
  ws["!cols"] = [{ wch: 16 }, { wch: 28 }, { wch: 8 }, { wch: 30 }, ...pm.map(() => ({ wch: 10 }))];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Objetivos");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Instrucciones"], ["Importes en € sin IVA. Una fila por cliente y SKU; las columnas de mes van en formato año-mes (2027-01)."], ["Puedes añadir filas de clientes nuevos. Las celdas vacías no cambian lo que ya hay; pon 0 para borrar un objetivo."], ["El canal y el SKU tienen que coincidir con los de la web (canal por nombre, SKU por código)."]]), "Instrucciones");
  XLSX.writeFile(wb, `Objetivos ${c.nombre.replace(/[^\p{L}\p{N} ]/gu, "")}.xlsx`);
}

async function subirObjetivos(file) {
  let filas;
  try {
    const wb = XLSX.read(await file.arrayBuffer());
    filas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: null });
  } catch (e) { return alert("No se ha podido leer el archivo: " + e.message); }
  const cab = (filas.shift() || []).map((x) => String(x ?? "").trim());
  const iCanal = cab.findIndex((x) => /^canal$/i.test(x)), iCli = cab.findIndex((x) => /^cliente$/i.test(x)), iSku = cab.findIndex((x) => /^sku|c[oó]digo$/i.test(x));
  if (iCanal < 0 || iSku < 0) return alert("El Excel tiene que tener columnas «Canal», «Cliente» y «SKU». Descarga la plantilla para ver el formato.");
  const colMes = [];
  cab.forEach((x, i) => {
    let m = null;
    if (/^\d{4}-\d{2}$/.test(x)) m = x;
    else if (/^\d{5}$/.test(x)) { const d = XLSX.SSF.parse_date_code(+x); m = `${d.y}-${String(d.m).padStart(2, "0")}`; }
    else { const mm = x.toLowerCase().match(/^(ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic)[a-z]*[-\s/]*(\d{2,4})$/); if (mm) { const y = mm[2].length === 2 ? "20" + mm[2] : mm[2]; m = `${y}-${String(MESES_ES.indexOf(mm[1]) + 1).padStart(2, "0")}`; } }
    if (m && M.meses.includes(m) && !esReal(m)) colMes.push([i, m]);
  });
  if (!colMes.length) return alert("No encuentro columnas de meses de previsión (formato 2027-01 o ene-27).");
  let n = 0, nuevosCli = 0; const errores = [];
  filas.forEach((f, idx) => {
    if (!f || f.every((x) => x == null || x === "")) return;
    const nc = String(f[iCanal] ?? "").trim().toLowerCase();
    const c = M.canales.find((x) => x.id === nc || x.nombre.toLowerCase() === nc);
    const s = sku(String(f[iSku] ?? "").trim());
    if (!c || !s) { errores.push(`fila ${idx + 2}: ${!c ? "canal «" + (f[iCanal] ?? "") + "» no existe" : "SKU «" + (f[iSku] ?? "") + "» no existe"}`); return; }
    const cli = (iCli >= 0 && String(f[iCli] ?? "").trim().replace(/\s+/g, " ")) || GENERAL;
    const lc = (M.clientes[c.id] ||= [GENERAL]);
    if (!lc.includes(cli)) { lc.push(cli); nuevosCli++; }
    const kk = claveObj(c.id, cli, s.id);
    for (const [i, m] of colMes) {
      const raw = f[i];
      if (raw == null || raw === "") continue;
      const v = typeof raw === "number" ? raw : leerNum(raw);
      if (v > 0) (M.objetivosEur[kk] ||= {})[m] = Math.round(v * 100) / 100;
      else if (M.objetivosEur[kk]) delete M.objetivosEur[kk][m];
      n++;
    }
  });
  cambio();
  alert(`${n} importes cargados${nuevosCli ? `, ${nuevosCli} clientes nuevos` : ""}.${errores.length ? `\n\nFilas descartadas (${errores.length}):\n` + errores.slice(0, 15).join("\n") : ""}\n\nRevisa y pulsa Guardar.`);
}

// ---------------------------------------------------------------- precios
function vPrecios() {
  posPintado.precios = () => {
    $$("input[data-pr]").forEach((i) => i.addEventListener("change", () => {
      const [sid, cid] = i.dataset.pr.split("@"); const s = sku(sid);
      if (cid === "pvp") s.pvp = leerNum(i.value); else s.precios[cid] = leerNum(i.value);
      cambio();
    }));
    $("#btnSku3").onclick = () => modalSku();
  };
  let h = `<h2>Precios por SKU y canal</h2>
  <p class="intro">Precio de venta unitario sin IVA de cada SKU en cada canal. Se usa para pasar los objetivos en € a unidades, y de ahí al coste, las compras y los márgenes. Los precios iniciales vienen de la hoja «Precios» del Excel. Debajo de cada precio, el margen bruto unitario (precio menos coste puesto en almacén).</p>
  <div class="barra"><span class="sep"></span><button class="prim" id="btnSku3">+ Nuevo SKU</button></div>
  <div class="tabla-wrap" style="max-height:none"><table class="t obj"><thead><tr><th class="g">SKU</th><th class="g2">Producto</th><th>Coste</th>${M.canales.map((c) => `<th>${esc(c.nombre)}</th>`).join("")}<th>PVP recomendado</th></tr></thead><tbody>`;
  for (const s of M.skus.filter((x) => x.activo !== false)) {
    const ct = costeTotal(s);
    h += `<tr><td class="g">${skuEt(s, esc(s.id))}</td><td class="g2" title="${esc(s.nombre)}"><span class="fam-dot" style="background:${famColor(s.familia)}"></span>${esc(s.nombre)}</td><td>${nf3.format(ct)}</td>${M.canales.map((c) => {
      const p = +s.precios[c.id] || 0; const mb = p ? (p - ct) / p : null;
      return `<td><input data-pr="${esc(s.id)}@${c.id}" value="${p ? nf3.format(p) : ""}" placeholder="–"><br><span class="mini ${mb != null && mb < 0.2 ? "neg" : ""}">${mb == null ? "sin precio" : "MB " + pctS(mb)}</span></td>`;
    }).join("")}<td><input data-pr="${esc(s.id)}@pvp" value="${s.pvp ? nf2.format(s.pvp) : ""}"></td></tr>`;
  }
  h += `</tbody></table></div><p class="nota">Si un SKU no tiene precio en un canal, no se le pueden poner objetivos con coste en ese canal. Los SKU desactivados en «Costes» no aparecen.</p>`;
  return h;
}

function modalSku(s0) {
  const nuevo = !s0;
  const s = s0 || { id: "", nombre: "", familia: M.familias[0], activo: true, udsCaja: 12, costes: { material: 0, logistica: 0, film: 0, caja: 0 }, precios: Object.fromEntries(M.canales.map((c) => [c.id, 0])), pvp: 0 };
  abrirModal(`<h3>${nuevo ? "Nuevo SKU" : "Editar SKU " + esc(s.id)}</h3>
  <div class="form">
    <label>Código<input id="mId" value="${esc(s.id)}" ${nuevo ? "" : "disabled"}></label>
    <label>Nombre<input id="mNom" value="${esc(s.nombre)}"></label>
    <label>Familia<input id="mFam" list="lFam" value="${esc(s.familia)}"><datalist id="lFam">${M.familias.map((f) => `<option value="${esc(f)}">`).join("")}</datalist></label>
    <label>Bolsas por caja<input id="mUdc" value="${s.udsCaja}"></label>
    <label>Cajas por pallet<input id="mCpp" value="${s.cajasPallet || ""}"></label>
    <h4>Coste unitario puesto en almacén (€)</h4>
    ${Object.entries(CONCEPTOS).map(([c, n]) => `<label>${n}<input data-coste="${c}" value="${nf3.format(s.costes[c] || 0)}"></label>`).join("")}
    <h4>Precio de venta por canal (€/ud, sin IVA)</h4>
    ${M.canales.map((c) => `<label>${esc(c.nombre)}<input data-precio="${c.id}" value="${s.precios[c.id] ? nf3.format(s.precios[c.id]) : ""}" placeholder="sin precio = no se vende"></label>`).join("")}
    <label>PVP recomendado<input id="mPvp" value="${s.pvp ? nf2.format(s.pvp) : ""}"></label>
  </div>
  <div class="pie-modal"><button class="sec" onclick="cerrarModal()">Cancelar</button><button class="prim" id="mOk">${nuevo ? "Crear SKU" : "Guardar cambios"}</button></div>`);
  $("#mOk").onclick = () => {
    const id = $("#mId").value.trim();
    if (!id) return alert("Pon un código.");
    if (nuevo && sku(id)) return alert("Ya existe un SKU con ese código.");
    s.id = id; s.nombre = $("#mNom").value.trim() || id; s.familia = $("#mFam").value.trim() || "Otros"; s.udsCaja = leerNum($("#mUdc").value) || 1; s.cajasPallet = leerNum($("#mCpp").value);
    $$("[data-coste]").forEach((i) => (s.costes[i.dataset.coste] = leerNum(i.value)));
    $$("[data-precio]").forEach((i) => (s.precios[i.dataset.precio] = leerNum(i.value)));
    s.pvp = leerNum($("#mPvp").value);
    if (!M.familias.includes(s.familia)) M.familias.push(s.familia);
    if (nuevo) { M.skus.push(s); M.stock[s.id] = { producto: 0, film: 0, cajas: 0 }; }
    sincronizarStock(s.id);
    cerrarModal(); cambio();
  };
}
function abrirModal(html) { $("#modalCuerpo").innerHTML = html; $("#modal").classList.remove("oculto"); }
function cerrarModal() { $("#modal").classList.add("oculto"); }
window.cerrarModal = cerrarModal;

function vCostes() {
  posPintado.costes = () => {
    $$("input[data-c]").forEach((i) => i.addEventListener("change", () => {
      const [sid, campo, sub] = i.dataset.c.split(".");
      const s = sku(sid);
      if (campo === "costes" || campo === "precios") s[campo][sub] = leerNum(i.value);
      else if (campo === "activo") s.activo = i.checked;
      else if (campo === "udsCaja") { s.udsCaja = leerNum(i.value) || 1; sincronizarStock(sid); }
      else if (campo === "cajasPallet") { s.cajasPallet = leerNum(i.value); sincronizarStock(sid); }
      else s[campo] = i.value;
      cambio();
    }));
    $$("input[data-canal]").forEach((i) => i.addEventListener("change", () => {
      const [cid, campo] = i.dataset.canal.split(".");
      canal(cid)[campo] = campo === "diasCobro" ? leerNum(i.value) : leerNum(i.value) / 100;
      cambio();
    }));
    $$("[data-editar]").forEach((b) => (b.onclick = () => modalSku(sku(b.dataset.editar))));
    $("#btnSku2").onclick = () => modalSku();
    $("#btnPegar").onclick = modalHistoricos;
    $("#btnRecalc").onclick = recalcularDesdeHistoricos;
  };
  let h = `<h2>Productos y costes</h2>
  <p class="intro">Coste unitario de cada SKU puesto en almacén, separado en material, logística (proveedor → almacén), film y caja. El margen bruto es venta menos coste total; el margen neto resta además los gastos del canal (portes de envío, marketing y otros).</p>
  <div class="barra"><span class="sep"></span><button class="prim" id="btnSku2">+ Nuevo SKU</button></div>
  <div class="tabla-wrap" style="max-height:none"><table class="t"><thead><tr><th>SKU</th><th>Activo</th><th>Familia</th><th>Bolsas/caja</th><th>Cajas/pallet</th>${Object.values(CONCEPTOS).map((n) => `<th>${n}</th>`).join("")}<th class="anual">Coste total</th><th>Margen bruto medio</th><th></th></tr></thead><tbody>`;
  for (const s of M.skus) {
    const ct = costeTotal(s);
    h += `<tr><td>${skuEt(s, `${esc(s.id)} · ${esc(s.nombre)}`)}</td><td><input type="checkbox" data-c="${s.id}.activo" ${s.activo !== false ? "checked" : ""} style="width:auto"></td><td>${esc(s.familia)}</td><td><input data-c="${s.id}.udsCaja" value="${s.udsCaja}" style="width:50px"></td><td><input data-c="${s.id}.cajasPallet" value="${s.cajasPallet || ""}" style="width:50px" placeholder="?"></td>
    ${Object.keys(CONCEPTOS).map((c) => `<td><input data-c="${s.id}.costes.${c}" value="${nf3.format(s.costes[c] || 0)}" style="width:64px"></td>`).join("")}
    <td class="anual">${nf3.format(ct)}</td>
    <td>${(() => { const ps = M.canales.map((c) => +s.precios[c.id] || 0).filter((x) => x); if (!ps.length) return "–"; const pm = ps.reduce((a, b) => a + b, 0) / ps.length; return pctS((pm - ct) / pm); })()}</td>
    <td><button class="sec peq" data-editar="${esc(s.id)}">Editar</button></td></tr>`;
  }
  h += `</tbody></table></div>
  <h3 style="margin-top:20px">Gastos de cada canal (sobre la venta) y días de cobro</h3>
  <div class="tabla-wrap" style="max-height:none"><table class="t"><thead><tr><th>Canal</th><th>Portes de envío %</th><th>Marketing %</th><th>Otros %</th><th>Días de cobro</th></tr></thead><tbody>
  ${M.canales.map((c) => `<tr><td>${esc(c.nombre)}</td><td><input data-canal="${c.id}.pctPortes" value="${nf2.format(c.pctPortes * 100)}"></td><td><input data-canal="${c.id}.pctMarketing" value="${nf2.format(c.pctMarketing * 100)}"></td><td><input data-canal="${c.id}.pctOtros" value="${nf2.format(c.pctOtros * 100)}"></td><td><input data-canal="${c.id}.diasCobro" value="${c.diasCobro}"></td></tr>`).join("")}
  </tbody></table></div>
  <h3 style="margin-top:20px">Histórico de compras</h3>
  <p class="intro">Facturas de compra por SKU y concepto. Con ellas se recalcula el coste unitario de cada componente con el último precio de compra. Puedes pegar filas copiadas de Excel.</p>
  <div class="barra"><button class="sec" id="btnPegar">Pegar compras desde Excel</button><button class="sec" id="btnRecalc" ${M.comprasHistoricas.length ? "" : "disabled"}>Recalcular costes con el último precio</button><span class="mini">${M.comprasHistoricas.length} líneas cargadas</span></div>
  ${M.comprasHistoricas.length ? tablaHistoricos() : ""}`;
  return h;
}
function tablaHistoricos() {
  const filas = [...M.comprasHistoricas].sort((a, b) => (a.fecha < b.fecha ? 1 : -1)).slice(0, 300);
  return `<div class="tabla-wrap"><table class="t"><thead><tr><th>Fecha</th><th>Proveedor</th><th>SKU</th><th>Concepto</th><th>Cantidad</th><th>Importe €</th><th>€/ud</th></tr></thead><tbody>${filas.map((f) => `<tr><td>${esc(f.fecha)}</td><td style="text-align:left">${esc(f.proveedor)}</td><td style="text-align:left">${esc(f.sku)}</td><td style="text-align:left">${esc(CONCEPTOS[f.concepto] || f.concepto)}</td><td>${num(f.cantidad)}</td><td>${nf2.format(f.importe)}</td><td>${f.cantidad ? nf3.format(f.importe / f.cantidad) : "–"}</td></tr>`).join("")}</tbody></table></div>`;
}
function modalHistoricos() {
  abrirModal(`<h3>Pegar compras desde Excel</h3>
  <p class="nota">Columnas en este orden: <b>Fecha · Proveedor · SKU · Concepto · Cantidad · Importe</b>. Concepto: material, logística, film o caja. Copia las filas en Excel (sin cabecera) y pégalas aquí.</p>
  <textarea class="pegar" id="txtPegar" placeholder="2026-11-03	Añavieja	2701	material	12000	3360"></textarea>
  <div class="pie-modal"><button class="sec" onclick="cerrarModal()">Cancelar</button><button class="prim" id="okPegar">Añadir</button></div>`);
  $("#okPegar").onclick = () => {
    const mapa = { material: "material", producto: "material", "logística": "logistica", logistica: "logistica", portes: "logistica", film: "film", caja: "caja", cajas: "caja" };
    let n = 0, malas = 0;
    for (const linea of $("#txtPegar").value.split(/\r?\n/)) {
      if (!linea.trim()) continue;
      const c = linea.split("\t");
      const concepto = mapa[(c[3] || "").trim().toLowerCase()];
      if (c.length < 6 || !concepto) { malas++; continue; }
      M.comprasHistoricas.push({ fecha: c[0].trim(), proveedor: c[1].trim(), sku: c[2].trim(), concepto, cantidad: leerNum(c[4]), importe: leerNum(c[5]) });
      n++;
    }
    cerrarModal(); cambio();
    alert(`${n} líneas añadidas${malas ? `, ${malas} descartadas por formato` : ""}.`);
  };
}
function recalcularDesdeHistoricos() {
  const ult = {};
  for (const f of M.comprasHistoricas) {
    if (!f.cantidad) continue;
    const kk = f.sku + "|" + f.concepto;
    if (!ult[kk] || f.fecha > ult[kk].fecha) ult[kk] = f;
  }
  const cambios = [];
  for (const [kk, f] of Object.entries(ult)) {
    const s = sku(f.sku); if (!s) continue;
    const nuevo = f.importe / f.cantidad;
    cambios.push(`${s.nombre} · ${CONCEPTOS[f.concepto]}: ${nf3.format(s.costes[f.concepto] || 0)} → ${nf3.format(nuevo)}`);
    s.costes[f.concepto] = +nuevo.toFixed(4);
  }
  if (!cambios.length) return alert("Ninguna compra coincide con un código de SKU.");
  cambio();
  alert("Costes actualizados:\n" + cambios.join("\n"));
}

let subCompras = "compras";
// Meses de previsión con venta prevista: de primer mes previsto al último con objetivos.
function mesesHorizonte() {
  const prev = M.meses.filter((m) => !esReal(m));
  let ult = -1; prev.forEach((m, i) => { if (R.meses[m].ventas > 0) ult = i; });
  return prev.slice(0, ult + 1);
}
// Stock por SKU: producto terminado en pallets + cajas + bolsas sueltas, y embalaje sin usar
// (cajas sin armar y film). st.producto (total de bolsas) se mantiene para el cálculo de compras.
const bolsasPallet = (s) => (+s.udsCaja || 0) * (+s.cajasPallet || 0);
function sincronizarStock(sid) {
  const s = sku(sid), st = (M.stock[sid] ||= {});
  if (!s) return;
  st.producto = (+st.pallets || 0) * bolsasPallet(s) + (+st.cajasPT || 0) * (+s.udsCaja || 1) + (+st.bolsasPT || 0);
}
const valorPT = (s) => (+M.stock[s.id]?.producto || 0) * costeTotal(s);   // bolsa terminada = material + logística + film + caja
const valorEmbalaje = (s) => { const st = M.stock[s.id] || {}; return (+st.film || 0) * (+s.costes.film || 0) + (+st.cajas || 0) * (+s.costes.caja || 0) * (+s.udsCaja || 1); };
const valorStock = (s) => valorPT(s) + valorEmbalaje(s);
const nf1d = (v) => (v == null || !isFinite(v) ? "–" : v.toFixed(1).replace(".", ","));

function vCompras() {
  const hor = mesesHorizonte();
  const totHor = hor.reduce((a, m) => a + (R.compras.meses[m]?.total || 0), 0);
  const skusAct = M.skus.filter((s) => s.activo !== false);
  const valTot = skusAct.reduce((a, s) => a + valorStock(s), 0);
  posPintado.compras = () => {
    $$("#fSubCompras button").forEach((b) => (b.onclick = () => { subCompras = b.dataset.c; pintar(); }));
    $$("input[data-st]").forEach((i) => i.addEventListener("change", () => { const [sid, c] = i.dataset.st.split("."); (M.stock[sid] ||= {})[c] = leerNum(i.value); sincronizarStock(sid); cambio(); }));
    $$("input[data-skuemb]").forEach((i) => i.addEventListener("change", () => { const [sid, c] = i.dataset.skuemb.split("."); const s = sku(sid); s[c] = leerNum(i.value) || (c === "udsCaja" ? 1 : 0); sincronizarStock(sid); cambio(); }));
    $("#cob")?.addEventListener("change", (e) => { M.supuestos.mesesCobertura = leerNum(e.target.value); cambio(); });
    $("#fStock")?.addEventListener("change", (e) => { M.supuestos.fechaStock = e.target.value; marcar(true); });
  };
  let h = `<h2>Compras y stock</h2>
  <div class="canal-tabs" id="fSubCompras">
    <button data-c="compras" class="${subCompras === "compras" ? "on" : ""}">Compras<span>${k(totHor)} en ${hor.length} meses</span></button>
    <button data-c="stock" class="${subCompras === "stock" ? "on" : ""}">Stock<span>${k(valTot)} en almacén</span></button>
  </div>`;
  return h + (subCompras === "stock" ? vStock(skusAct, valTot) : vPlanCompras(hor, totHor));
}

function vPlanCompras(meses, totHor) {
  let h = `<p class="intro">Compras que hay que hacer cada mes para servir los objetivos de venta y dejar cubiertos los meses de cobertura elegidos, descontando el stock actual. El plan abarca todos los meses con previsión de ventas (${meses.length ? etMes(meses[0]) + " – " + etMes(meses[meses.length - 1]) : "ninguno"}), sin depender del año elegido arriba.</p>
  <div class="barra"><label>Meses de cobertura de stock <input id="cob" type="number" min="0" max="6" value="${M.supuestos.mesesCobertura}"></label></div>`;
  if (!meses.length) return h + `<p class="nota">No hay objetivos de venta en los meses de previsión.</p>`;
  const sumC = (c) => meses.reduce((a, m) => a + (R.compras.meses[m]?.[c] || 0), 0);
  const m1 = meses[0], c1 = R.compras.meses[m1]?.total || 0;
  const pico = meses.reduce((a, m) => ((R.compras.meses[m]?.total || 0) > (R.compras.meses[a]?.total || 0) ? m : a), meses[0]);
  const ventasHor = meses.reduce((a, m) => a + R.meses[m].ventas, 0);
  h += `<div class="grid g4">
    ${kpi("Compras del plan", k(totHor), `${meses.length} meses · ${pctS(ventasHor ? totHor / ventasHor : null)} de la venta prevista`)}
    ${kpi(`Compras ${etMes(m1)}`, k(c1), "Primer mes de previsión")}
    ${kpi("Mes de más compra", k(R.compras.meses[pico]?.total || 0), etMes(pico))}
    ${kpi("Media mensual", k(totHor / meses.length), `Producto ${k(sumC("producto"))} · Logística ${k(sumC("logistica"))} · Film ${k(sumC("film"))} · Cajas ${k(sumC("cajas"))}`)}
  </div>
  <div class="grid" style="margin-top:12px;grid-template-columns:minmax(0,1fr) minmax(0,1.15fr)"><div class="card"><h3>Compras previstas por mes</h3><div class="chart-box"><canvas id="chCompras"></canvas></div></div>
  <div class="card"><h3>Resumen por SKU</h3><div class="tabla-wrap" style="max-height:320px"><table class="t" style="width:100%"><thead><tr><th>SKU</th><th>Uds a comprar</th><th>Pallets</th><th>Importe €</th><th>% total</th><th>1ª compra</th></tr></thead><tbody>`;
  const filas = Object.entries(R.compras.skus).map(([sid, f]) => {
    const uds = meses.reduce((a, m) => a + (f[m]?.uds || 0), 0), eur = meses.reduce((a, m) => a + (f[m]?.total || 0), 0);
    return { s: sku(sid), uds, eur, primera: meses.find((m) => (f[m]?.total || 0) > 0) };
  }).filter((x) => x.eur > 0 || x.uds > 0).sort((x, y) => y.eur - x.eur);
  for (const x of filas) h += `<tr><td>${skuEt(x.s, `${esc(x.s.id)} · ${esc(x.s.nombre)}`)}</td><td>${num(x.uds)}</td><td>${bolsasPallet(x.s) ? nf1d(x.uds / bolsasPallet(x.s)) : "–"}</td><td>${num(x.eur)}</td><td>${pctS(totHor ? x.eur / totHor : null)}</td><td>${x.primera ? etMes(x.primera) : "–"}</td></tr>`;
  h += `<tr class="tot"><td>Total</td><td>${num(filas.reduce((a, x) => a + x.uds, 0))}</td><td>${nf1d(filas.reduce((a, x) => a + (bolsasPallet(x.s) ? x.uds / bolsasPallet(x.s) : 0), 0))}</td><td>${num(totHor)}</td><td>100 %</td><td></td></tr></tbody></table></div></div></div>`;
  posPintado.compras = ((prev) => () => {
    prev();
    const ds = [["producto", "Producto", COLORES[0]], ["logistica", "Logística", COLORES[1]], ["film", "Film", COLORES[2]], ["cajas", "Cajas", COLORES[3]]].map(([c, n, col]) => ({ label: n, data: meses.map((m) => R.compras.meses[m]?.[c] || 0), backgroundColor: col, stack: "c", borderRadius: 3 }));
    charts.chCompras = new Chart($("#chCompras"), { type: "bar", data: { labels: meses.map(etMes), datasets: ds }, options: baseOpts({ scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, ticks: { callback: (v) => k(v) } } } }) });
  })(posPintado.compras);
  h += `<h3 style="margin-top:18px">Detalle por SKU (unidades a comprar y €)</h3><div class="tabla-wrap"><table class="t"><thead><tr><th>SKU · concepto</th>${cabMeses(meses)}<th class="anual">Total</th></tr></thead><tbody>`;
  for (const [sid, fila] of Object.entries(R.compras.skus)) {
    const s = sku(sid);
    const lin = (et, fn, f = num, c = "sub") => { const v = meses.map((m) => (fila[m] ? fn(fila[m]) : 0)); return `<tr class="${c}"><td>${et}</td>${v.map((x) => `<td class="prev">${f(x)}</td>`).join("")}<td class="anual">${f(v.reduce((a, b) => a + b, 0))}</td></tr>`; };
    h += `<tr class="sec"><td>${skuEt(s, `${esc(s.id)} · ${esc(s.nombre)}`)}</td>${meses.map(() => "<td></td>").join("")}<td></td></tr>`;
    h += lin("Demanda (uds)", (e) => e.demanda);
    h += lin("Compra producto (uds)", (e) => e.uds);
    h += lin("Compra film (bolsas)", (e) => e.film);
    h += lin("Compra cajas", (e) => e.cajas);
    if (bolsasPallet(s)) h += lin("Equivale a pallets", (e) => e.uds / bolsasPallet(s), nf1d);
    h += lin("Importe compra €", (e) => e.total, num, "");
  }
  h += `<tr class="tot"><td>Total compras €</td>${meses.map((m) => `<td>${num(R.compras.meses[m]?.total)}</td>`).join("")}<td class="anual">${num(totHor)}</td></tr></tbody></table></div>
  <p class="nota">Se supone 1 bolsa de film por unidad. El stock de film y cajas se consume antes de comprar más. Las compras se pagan a ${M.supuestos.diasPagoProveedores} días (se cambia en «Caja»).</p>`;
  return h;
}

let subStock = "inventario";
function vStock(skusAct, valTot) {
  // Rotación con la demanda prevista de los próximos 12 meses (a coste puesto en almacén).
  const p12 = M.meses.filter((m) => !esReal(m)).slice(0, 12);
  const inp = (sid, c, v, w = 64) => `<input data-st="${sid}.${c}" value="${v ? nf0.format(v) : ""}" style="width:${w}px">`;
  const sinPallet = skusAct.filter((s) => !(+s.cajasPallet > 0)).length;
  const datos = skusAct.map((s) => {
    const st = M.stock[s.id] || {};
    const cons = p12.reduce((a, m) => a + (R.meses[m].skus[s.id]?.uds || 0), 0);
    const sp = +st.producto || 0;
    return { s, st, cons, sp, vpt: valorPT(s), vem: valorEmbalaje(s), rot: sp > 0 && cons > 0 ? cons / sp : null, dias: cons > 0 ? sp / (cons / 365) : null };
  });
  const sum = (f) => datos.reduce((a, d) => a + (f(d) || 0), 0);
  const tCosteCons = sum((d) => d.cons * costeTotal(d.s)), tValPT = sum((d) => d.vpt);
  const rotT = tValPT > 0 && tCosteCons > 0 ? tCosteCons / tValPT : null;
  const sinStock = datos.filter((d) => d.cons > 0 && !d.sp).length;
  const bajos = datos.filter((d) => d.sp && d.dias != null && d.dias < 30).length;
  posPintado.compras = ((prev) => () => { prev(); $$("#fSubStock button").forEach((b) => (b.onclick = () => { subStock = b.dataset.c; pintar(); })); })(posPintado.compras);
  let h = `<div class="canal-tabs" id="fSubStock">
    <button data-c="inventario" class="${subStock === "inventario" ? "on" : ""}">Inventario<span>${num(sum((d) => d.sp))} bolsas · ${k(valTot)}</span></button>
    <button data-c="rotacion" class="${subStock === "rotacion" ? "on" : ""}">Rotación<span>${nf1d(rotT)} veces/año · ${rotT ? num(365 / rotT) : "–"} días</span></button>
  </div>`;
  if (subStock === "rotacion") {
    h += `<p class="intro">Rotación del producto terminado frente al consumo previsto de los próximos 12 meses (${p12.length ? etMes(p12[0]) + " – " + etMes(p12[p12.length - 1]) : "–"}): veces que se renueva el stock al año y días de venta que cubre.${sinStock || bajos ? ` <b class="neg">${[sinStock ? `${sinStock} SKU sin stock con venta prevista` : "", bajos ? `${bajos} con menos de 30 días` : ""].filter(Boolean).join(" · ")}.</b>` : ""}</p>
    <div class="tabla-wrap" style="max-height:none"><table class="t"><thead><tr><th>SKU</th><th>Stock (bolsas)</th><th>Stock en pallets</th><th>Valor stock €</th><th>Consumo 12 m (uds)</th><th>Consumo medio/mes</th><th>Rotación (veces/año)</th><th>Cobertura (días)</th><th>Cobertura (meses)</th></tr></thead><tbody>`;
    for (const d of datos) {
      const clase = d.dias == null ? "" : d.dias < 30 ? "neg" : d.dias > 180 ? "aviso" : "";
      const bp = bolsasPallet(d.s);
      h += `<tr><td>${skuEt(d.s, `${esc(d.s.id)} · ${esc(d.s.nombre)}`)}</td><td>${num(d.sp)}</td><td>${bp && d.sp ? nf1d(d.sp / bp) : "–"}</td><td>${num(d.vpt)}</td><td>${num(d.cons)}</td><td>${num(d.cons / 12)}</td><td><b>${nf1d(d.rot)}</b></td><td class="${clase}"><b>${d.sp ? (d.dias == null ? "sin consumo" : num(d.dias)) : d.cons > 0 ? "sin stock" : "–"}</b></td><td class="${clase}">${d.sp && d.dias != null ? nf1d(d.dias / 30.4) : "–"}</td></tr>`;
    }
    h += `<tr class="tot"><td>Total</td><td>${num(sum((d) => d.sp))}</td><td></td><td>${num(tValPT)}</td><td>${num(sum((d) => d.cons))}</td><td>${num(sum((d) => d.cons) / 12)}</td><td>${nf1d(rotT)}</td><td>${rotT ? num(365 / rotT) : "–"}</td><td>${rotT ? nf1d(12 / rotT) : "–"}</td></tr></tbody></table></div>
    <p class="nota">Rotación = consumo previsto de 12 meses ÷ stock de producto terminado (en el total, a coste puesto en almacén). Cobertura = stock ÷ consumo diario previsto. En rojo, menos de 30 días; en ámbar, más de 180. El stock se edita en «Inventario».</p>`;
    return h;
  }
  h += `<p class="intro">Stock actual por SKU en unidades y en euros. El producto terminado se cuenta en pallets, cajas y bolsas sueltas, y se pasa a bolsas con las bolsas por caja y las cajas por pallet de cada SKU. Aparte va el embalaje sin usar: cajas sin armar y film. Se valora con los costes de la pestaña «Costes»: la bolsa terminada a coste completo (material, logística, film y caja), la caja sin armar a coste de caja y el film a coste de film.</p>
  <div class="barra"><label>Stock a fecha <input id="fStock" type="date" value="${esc(M.supuestos.fechaStock || "")}"></label>${sinPallet ? `<span class="chip bad">${sinPallet} SKU sin cajas por pallet</span>` : ""}</div>
  <div class="tabla-wrap" style="max-height:none"><table class="t stock"><thead>
  <tr class="grupo-cab"><th></th><th colspan="2" class="gc">Formato</th><th colspan="5" class="gc">Producto terminado</th><th colspan="3" class="gc">Embalaje sin usar</th><th class="gc"></th></tr>
  <tr><th>SKU</th><th>Bolsas/caja</th><th>Cajas/pallet</th><th>Pallets</th><th>Cajas</th><th>Bolsas sueltas</th><th>Total bolsas</th><th>Valor €</th><th>Cajas sin armar</th><th>Film (bolsas)</th><th>Valor €</th><th>Valor total €</th></tr></thead><tbody>`;
  for (const { s, st, sp, vpt, vem } of datos) {
    const pal = bolsasPallet(s);
    h += `<tr><td>${skuEt(s, `${esc(s.id)} · ${esc(s.nombre)}`)}</td>
      <td><input data-skuemb="${s.id}.udsCaja" value="${s.udsCaja || ""}" style="width:46px"></td><td><input data-skuemb="${s.id}.cajasPallet" value="${s.cajasPallet || ""}" style="width:52px" placeholder="?"></td>
      <td>${inp(s.id, "pallets", st.pallets, 52)}</td><td>${inp(s.id, "cajasPT", st.cajasPT)}</td><td>${inp(s.id, "bolsasPT", st.bolsasPT)}</td>
      <td title="${pal ? nf0.format(pal) + " bolsas por pallet" : "Falta cajas por pallet"}"><b>${num(sp)}</b></td><td>${num(vpt)}</td>
      <td>${inp(s.id, "cajas", st.cajas)}</td><td>${inp(s.id, "film", st.film, 72)}</td><td>${num(vem)}</td><td class="anual">${num(vpt + vem)}</td></tr>`;
  }
  h += `<tr class="tot"><td>Total</td><td></td><td></td><td>${num(sum((d) => +d.st.pallets))}</td><td>${num(sum((d) => +d.st.cajasPT))}</td><td>${num(sum((d) => +d.st.bolsasPT))}</td><td>${num(sum((d) => d.sp))}</td><td>${num(tValPT)}</td><td>${num(sum((d) => +d.st.cajas))}</td><td>${num(sum((d) => +d.st.film))}</td><td>${num(sum((d) => d.vem))}</td><td class="anual">${num(valTot)}</td></tr></tbody></table></div>
  <p class="nota">Total bolsas = pallets × cajas/pallet × bolsas/caja + cajas × bolsas/caja + bolsas sueltas. Las compras previstas descuentan el producto terminado y consumen antes el film y las cajas sin armar.</p>`;
  return h;
}

function vCaja() {
  const meses = mesesPeriodo().filter((m) => R.caja[m]);
  const S = M.supuestos;
  posPintado.caja = () => {
    $$("input[data-sup]").forEach((i) => i.addEventListener("change", () => {
      const [campo, m] = i.dataset.sup.split("@");
      if (m) (S[campo] ||= {})[m] = leerNum(i.value); else S[campo] = leerNum(i.value);
      cambio();
    }));
    if (!meses.length) return;
    charts.chCaja = new Chart($("#chCaja"), { type: "bar", data: { labels: meses.map(etMes), datasets: [
      { type: "line", label: "Saldo final", data: meses.map((m) => R.caja[m].final), borderColor: "#191919", backgroundColor: "#191919", borderWidth: 2, pointRadius: 3 },
      { label: "Entradas", data: meses.map((m) => R.caja[m].entradas), backgroundColor: "#00b894", borderRadius: 3 },
      { label: "Salidas", data: meses.map((m) => -R.caja[m].salidas), backgroundColor: "#ec4647", borderRadius: 3 },
    ] }, options: baseOpts() });
  };
  let h = `<h2>Previsión de caja</h2>
  <p class="intro">Parte del saldo de bancos al inicio de ${etMes(S.mesCajaInicial)}. Cobra las ventas previstas según los días de cobro de cada canal y paga las compras previstas a ${S.diasPagoProveedores} días; los gastos de canal y la estructura se pagan en el mes. Importes sin IVA.</p>
  <div class="barra"><label>Saldo inicial € <input data-sup="cajaInicial" value="${nf0.format(S.cajaInicial)}" style="width:110px"></label><label>Días de pago a proveedores <input data-sup="diasPagoProveedores" value="${S.diasPagoProveedores}"></label></div>`;
  if (!meses.length) return h + `<p class="nota">La previsión de caja empieza en ${etMes(S.mesCajaInicial)}. Elige 2026, 2027 o «Todo».</p>`;
  h += `<div class="card" style="margin-bottom:14px"><div class="chart-box"><canvas id="chCaja"></canvas></div></div>
  <div class="tabla-wrap"><table class="t sin-grupos"><thead><tr><th>Concepto</th>${cabMeses(meses)}</tr></thead><tbody>`;
  const fila = (et, fn, c = "") => `<tr class="${c}"><td>${et}</td>${meses.map((m) => { const v = fn(R.caja[m], m); return `<td class="prev ${cls(v)}">${num(v)}</td>`; }).join("")}</tr>`;
  const edit = (et, campo) => `<tr class="sub"><td>${et}</td>${meses.map((m) => `<td class="prev"><input data-sup="${campo}@${m}" value="${S[campo]?.[m] ? nf0.format(S[campo][m]) : ""}"></td>`).join("")}</tr>`;
  h += fila("Saldo inicial", (x) => x.inicial, "tot");
  h += fila("Cobros de ventas previstas", (x) => x.cobros, "sub");
  h += edit("Cobros de facturas ya emitidas", "cobrosConocidos");
  h += edit("Aportaciones de capital / préstamos", "aportaciones");
  h += fila("Total entradas", (x) => x.entradas, "sec");
  h += fila("Pagos de compras previstas", (x) => x.pagosCompras, "sub");
  h += fila("Pagos de gastos de canal", (x) => x.pagosGastos, "sub");
  h += fila("Pagos de estructura", (x) => x.pagosEstructura, "sub");
  h += edit("Pagos pendientes conocidos", "pagosConocidos");
  h += fila("Total salidas", (x) => x.salidas, "sec");
  h += edit("Ajustes (IVA, impuestos, otros ±)", "ajustesCaja");
  h += fila("Saldo final", (x) => x.final, "tot");
  h += `</tbody></table></div><p class="nota">${esc(S.notas || "")}</p>`;
  return h;
}

function vEstructura() {
  const meses = mesesPeriodo();
  posPintado.estructura = () => {
    $$("input[data-es]").forEach((i) => i.addEventListener("change", () => {
      const [idx, m] = i.dataset.es.split("@"); const p = M.estructura[+idx];
      if (m === "nombre") p.nombre = i.value; else (p.valores ||= {})[m] = leerNum(i.value);
      cambio();
    }));
    $$("[data-rell]").forEach((b) => (b.onclick = () => {
      const p = M.estructura[+b.dataset.rell]; const prev = M.meses.filter((m) => !esReal(m));
      const v = +p.valores?.[prev[0]] || 0;
      if (!confirm(`Poner ${eur(v)} en todos los meses de previsión de «${p.nombre}»?`)) return;
      prev.forEach((m) => (p.valores[m] = v)); cambio();
    }));
    $("#btnPartida").onclick = () => { const n = prompt("Nombre de la partida"); if (n) { M.estructura.push({ nombre: n, valores: {} }); cambio(); } };
  };
  let h = `<h2>Gastos de estructura</h2><p class="intro">Los meses reales vienen de la contabilidad y se cambian en «Datos reales». En los meses de previsión cada partida se edita aquí. Con «→» se copia el primer mes de previsión al resto.</p>
  <div class="barra"><span class="sep"></span><button class="prim" id="btnPartida">+ Nueva partida</button></div>
  <div class="tabla-wrap"><table class="t"><thead><tr><th>Partida</th>${cabMeses(meses)}<th class="anual">Total</th></tr></thead><tbody>`;
  const nombres = M.estructura.map((p) => p.nombre);
  M.estructura.forEach((p, idx) => {
    let t = 0;
    const cel = meses.map((m) => {
      if (esReal(m)) { const v = M.real[m]?.estructura?.[p.nombre] || 0; t += v; return `<td>${num(v)}</td>`; }
      const v = +p.valores?.[m] || 0; t += v;
      return `<td class="prev"><input data-es="${idx}@${m}" value="${v ? nf0.format(v) : ""}"></td>`;
    }).join("");
    if (!t && !Object.keys(p.valores || {}).length && meses.every(esReal)) return;
    h += `<tr><td><input class="txt" data-es="${idx}@nombre" value="${esc(p.nombre)}"> <button class="sec peq" data-rell="${idx}" title="Copiar el primer mes de previsión al resto">→</button></td>${cel}<td class="anual">${num(t)}</td></tr>`;
  });
  // partidas reales que no existen en la lista
  const extra = new Set(); meses.filter(esReal).forEach((m) => Object.keys(M.real[m]?.estructura || {}).forEach((n) => { if (!nombres.includes(n)) extra.add(n); }));
  for (const n of extra) h += `<tr><td>${esc(n)}</td>${meses.map((m) => `<td>${esReal(m) ? num(M.real[m]?.estructura?.[n]) : ""}</td>`).join("")}<td class="anual">${num(meses.reduce((s, m) => s + (M.real[m]?.estructura?.[n] || 0), 0))}</td></tr>`;
  h += `<tr class="tot"><td>Total estructura</td>${meses.map((m) => `<td>${num(R.meses[m].estructura)}</td>`).join("")}<td class="anual">${num(meses.reduce((s, m) => s + R.meses[m].estructura, 0))}</td></tr></tbody></table></div>`;
  return h;
}

function vReales() {
  const meses = M.meses.filter(esReal).filter((m) => anio === "todo" || m.startsWith(anio));
  const siguiente = M.meses.find((m) => !esReal(m));
  const ed = esAdmin;
  posPintado.reales = () => {
    if (!ed) return;
    $$("input[data-re]").forEach((i) => i.addEventListener("change", () => {
      const [m, cid, campo] = i.dataset.re.split(".");
      const d = (M.real[m] ||= { canales: {}, estructura: {}, familias: {} });
      if (cid === "_") d[campo] = leerNum(i.value);
      else ((d.canales[cid] ||= {})[campo] = leerNum(i.value));
      cambio();
    }));
    $("#btnCerrar") && ($("#btnCerrar").onclick = () => {
      if (!confirm(`¿Cerrar ${etMes(siguiente)} como mes real? Se copiará la previsión del mes como punto de partida para que metas las cifras reales.`)) return;
      const r = R.meses[siguiente];
      M.real[siguiente] = { canales: Object.fromEntries(M.canales.map((c) => [c.id, { ventas: Math.round(r.canales[c.id].ventas), coste: Math.round(r.canales[c.id].coste), portes: Math.round(r.canales[c.id].portes), marketing: Math.round(r.canales[c.id].marketing), otros: Math.round(r.canales[c.id].otros) }])), estructura: { ...r.estructuraDet }, familias: {}, otrosIngresos: 0, otrosCostes: 0, otrosGastosExpl: 0 };
      M.ultimoReal = siguiente;
      if (M.supuestos.mesCajaInicial <= siguiente) M.supuestos.mesCajaInicial = sumaMes(siguiente, 1);
      anio = siguiente.slice(0, 4); $("#selAnio").value = anio;
      cambio();
      alert(`${etMes(siguiente)} es ahora mes real. Revisa sus cifras y actualiza el saldo inicial de caja en «Caja».`);
    });
  };
  let h = `<h2>Datos reales</h2><p class="intro">Ventas, coste de producto y gastos de canal de los meses cerrados. Último mes real: <b>${etMes(M.ultimoReal)}</b>. Cuando cierres un mes, ese mes deja de calcularse con los objetivos y pasa a usar las cifras de aquí.</p>
  ${ed ? "" : `<p class="aviso-ro">🔒 Solo lectura. Los datos reales los carga dirección cuando contabilidad los facilita; el resto de pestañas se pueden editar.</p>`}
  <div class="barra">${ed && siguiente ? `<button class="prim" id="btnCerrar">Cerrar ${etMes(siguiente)} como mes real</button>` : ""}</div>`;
  if (!meses.length) return h + `<p class="nota">No hay meses reales en el periodo elegido.</p>`;
  h += `<div class="tabla-wrap"><table class="t"><thead><tr><th>Canal · concepto</th>${cabMeses(meses)}</tr></thead><tbody>`;
  const campos = [["ventas", "Ventas"], ["coste", "Coste de producto"], ["portes", "Portes"], ["marketing", "Marketing"], ["otros", "Otros gastos"]];
  for (const c of M.canales) {
    h += `<tr class="sec"><td>${esc(c.nombre)}</td>${meses.map(() => "<td></td>").join("")}</tr>`;
    for (const [f, n] of campos) h += `<tr class="sub"><td>${n}</td>${meses.map((m) => { const v = M.real[m]?.canales?.[c.id]?.[f] || 0; return ed ? `<td><input data-re="${m}.${c.id}.${f}" value="${v ? nf0.format(v) : ""}"></td>` : `<td>${num(v)}</td>`; }).join("")}</tr>`;
  }
  h += `<tr class="sec"><td>Fuera de canal</td>${meses.map(() => "<td></td>").join("")}</tr>`;
  for (const [f, n] of [["otrosIngresos", "Otros ingresos"], ["otrosCostes", "Otros costes (muestras…)"], ["otrosGastosExpl", "Otros gastos de explotación"]])
    h += `<tr class="sub"><td>${n}</td>${meses.map((m) => { const v = M.real[m]?.[f] || 0; return ed ? `<td><input data-re="${m}._.${f}" value="${v ? nf0.format(v) : ""}"></td>` : `<td>${num(v)}</td>`; }).join("")}</tr>`;
  h += `<tr class="tot"><td>EBITDA</td>${meses.map((m) => `<td class="${cls(R.meses[m].ebitda)}">${num(R.meses[m].ebitda)}</td>`).join("")}</tr>`;
  h += `<tr class="pct"><td>EBITDA según el Excel</td>${meses.map((m) => `<td>${num(M.real[m]?.ebitdaExcel)}</td>`).join("")}</tr>`;
  h += `</tbody></table></div><p class="nota">La estructura real de cada mes se ve en «Estructura». El detalle por familia de los meses reales se conserva del Excel.</p>`;
  return h;
}

// ---------------------------------------------------------------- exportar
function exportarExcel() {
  const wb = XLSX.utils.book_new();
  const meses = M.meses;
  const cab = ["Concepto", ...meses.map((m) => etMes(m) + (esReal(m) ? " (real)" : " (prev.)"))];
  const f = (et, fn) => [et, ...meses.map((m) => Math.round(fn(R.meses[m]) * 100) / 100)];
  const pyg = [cab, f("Ventas", (r) => r.ventas), ...M.canales.map((c) => f("  " + c.nombre, (r) => r.canales[c.id].ventas)), f("  Otros ingresos", (r) => r.otrosIngresos), f("Coste de producto", (r) => r.coste), f("Margen bruto", (r) => r.mb), f("Gastos de canal", (r) => r.gastosExpl), f("Margen neto de explotación", (r) => r.mn), f("Estructura", (r) => r.estructura), f("EBITDA", (r) => r.ebitda)];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(pyg), "Cuenta de resultados");
  const pm = M.meses.filter((m) => !esReal(m));
  const obj = [["Canal", "Cliente", "SKU", "Producto", "Precio", ...pm]];
  for (const [clave, serie] of Object.entries(M.objetivosEur)) { const [cid, cli, sid] = clave.split("|"); const s = sku(sid); if (!s) continue; obj.push([canal(cid)?.nombre, cli, sid, s.nombre, s.precios[cid] || 0, ...pm.map((m) => serie[m] || 0)]); }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(obj), "Objetivos (€)");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["SKU", "Nombre", "Familia", "Bolsas/caja", "Cajas/pallet", "Material", "Logística", "Film", "Caja", "Coste total", ...M.canales.map((c) => "Precio " + c.nombre)], ...M.skus.map((s) => [s.id, s.nombre, s.familia, s.udsCaja, s.cajasPallet || 0, s.costes.material, s.costes.logistica, s.costes.film, s.costes.caja, costeTotal(s), ...M.canales.map((c) => s.precios[c.id] || 0)])]), "Productos y costes");
  const cm = Object.keys(R.caja);
  const cj = [["Concepto", ...cm.map(etMes)], ...[["Saldo inicial", "inicial"], ["Entradas", "entradas"], ["Salidas", "salidas"], ["Ajustes", "ajustes"], ["Saldo final", "final"]].map(([n, c]) => [n, ...cm.map((m) => Math.round(R.caja[m][c]))])];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cj), "Caja");
  const co = [["Concepto", ...pm.map(etMes)], ...[["Producto", "producto"], ["Logística", "logistica"], ["Film", "film"], ["Cajas", "cajas"], ["Total", "total"]].map(([n, c]) => [n, ...pm.map((m) => Math.round(R.compras.meses[m]?.[c] || 0))])];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(co), "Compras previstas");
  XLSX.writeFile(wb, `Anaconda cuadro de mando ${new Date().toISOString().slice(0, 10)}.xlsx`);
}
function descargar(nombre, texto) { const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([texto], { type: "application/json" })); a.download = nombre; a.click(); }

// ---------------------------------------------------------------- arranque
function migrar() {
  // v1 guardaba objetivos en unidades por SKU|canal; v2 en € por canal|cliente|SKU.
  if (!M.objetivosEur) {
    M.objetivosEur = {};
    for (const [kk, serie] of Object.entries(M.objetivos || {})) {
      const [sid, cid] = kk.split("|"); const s = sku(sid); const p = +s?.precios?.[cid] || 0;
      const o = {}; for (const [m, u] of Object.entries(serie)) if (u && p) o[m] = Math.round(u * p * 100) / 100;
      if (Object.keys(o).length) M.objetivosEur[`${cid}|General|${sid}`] = o;
    }
    delete M.objetivos;
    M.version = 2;
  }
  M.clientes ||= {};
  for (const c of M.canales) { M.clientes[c.id] ||= []; if (!M.clientes[c.id].includes("General")) M.clientes[c.id].unshift("General"); }
  for (const kk of Object.keys(M.objetivosEur)) { const [cid, cli] = kk.split("|"); if (M.clientes[cid] && !M.clientes[cid].includes(cli)) M.clientes[cid].push(cli); }
  M.facturacionClientes ||= {};
  aplicarAjustes();
}

// Cambios de catálogo pedidos por dirección. Cada uno se aplica una sola vez por modelo
// (queda anotado en M.ajustes), así que después se puede volver a editar a mano.
const AJUSTES = [
  ["2026-12-coco-fuera-2027", () => {
    // Coco Chips (2706) deja de venderse en 2027: se borran sus objetivos desde enero de 2027.
    for (const [kk, serie] of Object.entries(M.objetivosEur)) {
      if (kk.split("|")[2] !== "2706") continue;
      for (const m of Object.keys(serie)) if (m >= "2027-01") delete serie[m];
      if (!Object.keys(serie).length) delete M.objetivosEur[kk];
    }
  }],
  ["2026-12-alta-black-nachos", () => {
    // Nueva referencia Black Nachos, aún sin costes ni precios (pendiente de información).
    if (sku("BLACK") || M.skus.some((s) => /black\s*nachos/i.test(s.nombre))) return;
    M.skus.push({ id: "BLACK", nombre: "Black Nachos", familia: "Nachos", activo: true, udsCaja: 10,
      costes: { material: 0, logistica: 0, film: 0, caja: 0 },
      precios: Object.fromEntries(M.canales.map((c) => [c.id, 0])), pvp: 0 });
    M.stock.BLACK ||= { producto: 0, film: 0, cajas: 0 };
  }],
];
let ajustesNuevos = false;
AJUSTES.push(["2026-12-stock-pallets", () => {
  for (const [sid, st] of Object.entries(M.stock)) if (+st.producto && st.pallets == null && st.cajasPT == null && st.bolsasPT == null) st.bolsasPT = +st.producto;
}]);
// Formatos y stock de la hoja INVENTARIOS del Excel (último mes con datos: sep-26).
// Film y cajas sin armar de los nachos son de ago-26 porque sep-26 está vacío.
const INVENTARIO_SEP26 = {
  "2701": { bpc: 12, cpp: 88, pt: 6893, film: 63524, cajas: 1050 },
  "2703": { bpc: 12, cpp: 88, pt: 9385, film: 40983, cajas: 900 },
  "2712": { bpc: 12, cpp: 88, pt: 4409, film: 6147, cajas: 1500 },
  "2709": { bpc: 10, cpp: 64, pt: 353, film: 68603, cajas: 1227 },
  "2715": { bpc: 10, cpp: 64, pt: 651, film: 57824, cajas: 869 },
  "2705": { bpc: 10, cpp: 64, pt: 2622, film: 0, cajas: 0 },
  "2704": { bpc: 14, cpp: 80, pt: 19126, film: 0, cajas: 0 },
  "2706": { bpc: 12, cpp: 110, pt: 0, film: 0, cajas: 0 },
};
AJUSTES.push(["2026-12-inventario-sep26", () => {
  for (const [sid, x] of Object.entries(INVENTARIO_SEP26)) {
    const s = sku(sid); if (!s) continue;
    s.udsCaja ||= x.bpc;
    if (!(+s.cajasPallet > 0)) s.cajasPallet = x.cpp;
    const st = (M.stock[sid] ||= {});
    if (+st.producto || +st.film || +st.cajas) continue; // no pisar stock ya metido a mano
    const bp = s.udsCaja * s.cajasPallet;
    st.pallets = Math.floor(x.pt / bp);
    st.cajasPT = Math.floor((x.pt - st.pallets * bp) / s.udsCaja);
    st.bolsasPT = x.pt - st.pallets * bp - st.cajasPT * s.udsCaja;
    st.film = x.film; st.cajas = x.cajas;
    sincronizarStock(sid);
  }
  M.supuestos.fechaStock ||= "2026-09-30";
}]);
// Palomitas Sal Rosa del Himalaya (2701): 2.000 bolsas al mes de enero a diciembre de 2027.
// Los objetivos se guardan en €, así que se escala cada canal/cliente para que la suma de
// unidades (€ / precio del canal) dé 2.000, manteniendo el reparto entre canales.
// Solo se tocan las líneas del cliente «General»; los clientes con nombre no cambian.
AJUSTES.push(["2026-12-palomitas-sal-2000", () => {
  const s = sku("2701") || M.skus.find((x) => /palomitas/i.test(x.nombre) && /\bsal\b/i.test(x.nombre));
  if (!s) return;
  const UDS = 2000, meses = M.meses.filter((m) => m >= "2027-01" && m <= "2027-12");
  const claves = Object.keys(M.objetivosEur).filter((kk) => { const [, cli, sid] = kk.split("|"); return sid === s.id && cli === "General"; });
  const precio = (kk) => +s.precios[kk.split("|")[0]] || 0;
  const udsMes = (m) => claves.reduce((a, kk) => a + (precio(kk) ? (+M.objetivosEur[kk][m] || 0) / precio(kk) : 0), 0);
  // Mes de referencia para el reparto si un mes no tiene objetivos: el último 2027 con datos.
  const ref = [...meses].reverse().find((m) => udsMes(m) > 0);
  for (const m of meses) {
    let base = m, u = udsMes(m);
    if (!(u > 0)) { if (ref) { base = ref; u = udsMes(ref); } }
    if (u > 0) {
      for (const kk of claves) {
        const v = +M.objetivosEur[kk][base] || 0;
        if (v && precio(kk)) M.objetivosEur[kk][m] = Math.round(v * (UDS / u) * 100) / 100;
        else delete M.objetivosEur[kk][m];
      }
    } else {
      // Sin ningún objetivo previo: todo a Retail, cliente General.
      const cid = M.canales.find((c) => c.id === "ret" && +s.precios.ret) ? "ret" : M.canales.find((c) => +s.precios[c.id])?.id;
      if (!cid) return;
      (M.objetivosEur[`${cid}|General|${s.id}`] ||= {})[m] = Math.round(UDS * s.precios[cid] * 100) / 100;
    }
  }
}]);
function aplicarAjustes() {
  M.ajustes ||= [];
  M.stock ||= {};
  for (const [id, fn] of AJUSTES) if (!M.ajustes.includes(id)) { fn(); M.ajustes.push(id); ajustesNuevos = true; }
  for (const [sid, st] of Object.entries(M.stock)) if (st.pallets != null || st.cajasPT != null || st.bolsasPT != null) sincronizarStock(sid);
}

async function iniciar() {
  try { M = await cargar(); } catch (e) { $("#vista").innerHTML = `<div class="cargando">${esc(e.message)}</div>`; return; }
  M.supuestos ||= {}; M.comprasHistoricas ||= []; M.stock ||= {};
  migrar();
  R = calcular();
  const anios = [...new Set(M.meses.map((m) => m.slice(0, 4)))];
  $("#selAnio").innerHTML = anios.map((a) => `<option value="${a}">${a}</option>`).join("") + `<option value="todo">Todo</option>`;
  $("#selAnio").value = anio;
  $("#selAnio").onchange = (e) => { anio = e.target.value; resDesde = resHasta = null; pintar(); };
  $$("#tabs button").forEach((b) => (b.onclick = () => { $$("#tabs button").forEach((x) => x.classList.remove("on")); b.classList.add("on"); vista = b.dataset.v; quitarAmpliado(); pintar(); }));
  $("#btnGuardar").onclick = guardar;
  try { const r = await fetch("/api/yo", { cache: "no-store" }); const j = r.ok ? await r.json() : null; if (j) { $("#usuario").textContent = j.email + (j.admin ? " · administrador" : ""); esAdmin = !!j.admin; } } catch {}
  $("#btnMas").onclick = (e) => { e.stopPropagation(); $("#menuMas").classList.toggle("oculto"); };
  document.addEventListener("click", () => $("#menuMas").classList.add("oculto"));
  $("#modal").addEventListener("click", (e) => { if (e.target.id === "modal") cerrarModal(); });
  $("#fileJson").onchange = async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try { const j = JSON.parse(await f.text()); if (!j.skus || !j.meses) throw new Error("no es un modelo"); M = conservarReales(j); cambio(); } catch (err) { alert("Archivo no válido: " + err.message); }
  };
  $$("#menuMas button").forEach((b) => (b.onclick = async () => {
    const a = b.dataset.a;
    if (a === "excel") exportarExcel();
    if (a === "json") descargar(`anaconda-cmi-${new Date().toISOString().slice(0, 10)}.json`, JSON.stringify(M, null, 1));
    if (a === "importar") $("#fileJson").click();
    if (a === "semilla" && confirm("Se cargarán los datos del Excel original. Tus cambios no se pierden hasta que pulses Guardar (y las versiones anteriores quedan en el historial). ¿Seguir?")) { M = conservarReales(await cargar("?semilla=1")); migrar(); cambio(); }
    if (a === "historial") {
      const lista = await cargar("?historial=1");
      abrirModal(`<h3>Versiones guardadas</h3><p class="nota">Cada vez que guardas, la versión anterior queda aquí. Abrir una versión la carga en pantalla; no se guarda hasta que pulses Guardar.</p>
      ${lista.length ? `<ul class="alertas">${lista.map((v) => `<li><span>${esc(v.replace(/T(\d\d)-(\d\d)-(\d\d)-\d+Z/, " $1:$2 UTC"))}</span><span class="sep"></span><button class="sec peq" data-ver="${esc(v)}">Abrir</button></li>`).join("")}</ul>` : "<p>Todavía no hay versiones anteriores.</p>"}
      <div class="pie-modal"><button class="sec" onclick="cerrarModal()">Cerrar</button></div>`);
      $$("[data-ver]").forEach((x) => (x.onclick = async () => { M = conservarReales(await cargar("?version=" + encodeURIComponent(x.dataset.ver))); migrar(); cerrarModal(); cambio(); }));
    }
  }));
  marcar(ajustesNuevos); // si se acaban de aplicar cambios de catálogo, quedan pendientes de guardar
  pintar();
}
iniciar();
