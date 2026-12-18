import { firebaseConfig } from "./config.js";
import { initializeApp } from "https://www.gstatic.com/firebasejs/13.5.1/firebase-app.js";
import { getAuth, GoogleAuthProvider, signInWithPopup, onAuthStateChanged, signOut }
  from "https://www.gstatic.com/firebasejs/13.5.1/firebase-auth.js";
import { getFirestore, doc, getDoc, setDoc, addDoc, updateDoc, deleteDoc, collection, query, orderBy,
  onSnapshot, serverTimestamp, writeBatch, getDocs, deleteField, Bytes }
  from "https://www.gstatic.com/firebasejs/13.5.1/firebase-firestore.js";
import { getFunctions, httpsCallable } from "https://www.gstatic.com/firebasejs/13.5.1/firebase-functions.js";

/*
  Presentación colaborativa sobre un PowerPoint original.
  - El admin carga un .pptx; se guarda en Firestore en trozos (no usa Storage).
  - Cada diapositiva se asigna a una persona (por correo).
  - El responsable edita textos o reemplaza imágenes/gráficas/cuadros por capturas, dentro del mismo marco.
  - Puede agregar diapositivas duplicando una suya (mismo formato).
  - "Descargar PPTX" arma el archivo original con todos los cambios.
*/

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
const generarContenido = httpsCallable(getFunctions(app, "us-central1"), "generarContenido", { timeout: 130000 });

const NS = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  rel: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
};
const TIPO_IMAGEN = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const TIPO_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const TROZO = 900 * 1024; // tamaño de cada trozo del .pptx en Firestore

const S = {
  user: null, perfil: null, email: "", permitidos: [], presentaciones: [],
  pid: null, pres: null, diapos: [], capturas: {},
  original: null, origPid: null, formas: {}, tamSlide: { cx: 12192000, cy: 6858000 },
  layouts: [], layoutDe: {}, nueva: null,
  selId: null, selForma: null,
  subs: [], presSubs: [], renderPendiente: null, renderEnCurso: false,
};

const $ = (s) => document.querySelector(s);
const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const esAdmin = () => S.perfil?.rol === "admin";
const esMia = (d) => !!d && !!d.ownerEmail && d.ownerEmail === S.email;
const puedeEditar = (d) => esAdmin() || esMia(d);
const nombreDe = (email) => S.permitidos.find((p) => p.id === email)?.nombre || email || "Sin asignar";
const diapoRef = (did) => doc(db, "presentaciones", S.pid, "diapos", did);
const ordenadas = () => [...S.diapos].sort((a, b) => (a.orden ?? 0) - (b.orden ?? 0));

function toast(msg, ms = 3500) {
  const t = $("#toast");
  t.textContent = msg; t.hidden = false;
  clearTimeout(toast._t); toast._t = setTimeout(() => (t.hidden = true), ms);
}
function mostrarVista(id) {
  for (const v of ["#vista-login", "#vista-sin-acceso", "#vista-app"]) $(v).hidden = v !== id;
}
function cargando(texto) {
  const el = $("#cargando");
  if (!texto) { el.hidden = true; return; }
  el.textContent = texto; el.hidden = false;
}

/* ================= Sesión y acceso ================= */
$("#btn-login").onclick = () => signInWithPopup(auth, new GoogleAuthProvider()).catch((e) => toast(e.message));
$("#btn-salir").onclick = () => signOut(auth);
$("#btn-salir-sin-acceso").onclick = () => signOut(auth);

onAuthStateChanged(auth, async (user) => {
  [...S.subs, ...S.presSubs].forEach((u) => u());
  Object.assign(S, { subs: [], presSubs: [], pid: null, pres: null, diapos: [], selId: null, selForma: null, permitidos: [] });
  S.user = user;
  if (!user) { mostrarVista("#vista-login"); return; }
  S.email = String(user.email || "").toLowerCase();

  try {
    const refU = doc(db, "users", user.uid);
    let snap = await getDoc(refU);
    const admin = snap.exists() && snap.data().rol === "admin";
    if (!admin) {
      const permiso = await getDoc(doc(db, "permitidos", S.email));
      if (!permiso.exists()) {
        $("#correo-sin-acceso").textContent = user.email;
        mostrarVista("#vista-sin-acceso");
        return;
      }
      if (!snap.exists()) {
        await setDoc(refU, { nombre: permiso.data().nombre || user.displayName || user.email, email: S.email, rol: "editor", creado: serverTimestamp() });
        snap = await getDoc(refU);
      }
    }
    S.perfil = snap.data();
    if (admin) {
      await setDoc(doc(db, "permitidos", S.email), { email: S.email, nombre: S.perfil.nombre || user.displayName || S.email }, { merge: true });
      S.subs.push(onSnapshot(collection(db, "permitidos"), (qs) => {
        S.permitidos = qs.docs.map((d) => ({ id: d.id, ...d.data() })).sort((a, b) => (a.nombre || a.id).localeCompare(b.nombre || b.id));
        renderPanel(); renderPersonas();
      }));
    }
  } catch (e) {
    console.error(e);
    $("#correo-sin-acceso").textContent = user.email;
    mostrarVista("#vista-sin-acceso");
    return;
  }

  document.body.classList.toggle("es-admin", esAdmin());
  $("#usuario").textContent = `${S.perfil.nombre}${esAdmin() ? " · admin" : ""}`;
  mostrarVista("#vista-app");

  S.subs.push(onSnapshot(query(collection(db, "presentaciones"), orderBy("creado", "desc")), (qs) => {
    S.presentaciones = qs.docs.map((d) => ({ id: d.id, ...d.data() }));
    renderSelector();
    if ((!S.pid || !S.presentaciones.some((p) => p.id === S.pid)) && S.presentaciones.length) abrirPresentacion(S.presentaciones[0].id);
    if (!S.presentaciones.length) {
      S.pid = null;
      $("#panel").innerHTML = ""; $("#editor").innerHTML = "";
      $("#deck").innerHTML = `<p class="vacio-deck">${esAdmin() ? "Carga tu primera presentación con “Cargar presentación (.pptx)”." : "Aún no hay presentaciones. Pide a un administrador que cargue una."}</p>`;
    }
  }));
});

/* ================= Personas con acceso (admin) ================= */
$("#btn-personas").onclick = () => { renderPersonas(); $("#dlg-personas").showModal(); };
$("#btn-cerrar-personas").onclick = () => $("#dlg-personas").close();

function renderPersonas() {
  const ul = $("#lista-personas");
  if (!ul) return;
  ul.innerHTML = S.permitidos.map((p) => {
    const n = S.diapos.filter((d) => d.ownerEmail === p.id).length;
    return `<li>
      <div><strong>${esc(p.nombre || p.id)}</strong><br><span class="meta">${esc(p.id)}${n ? ` · ${n} diapositiva(s) en esta presentación` : ""}</span></div>
      ${p.id === S.email ? `<span class="meta">Tú (admin)</span>` : `<button class="btn chico peligro" data-quitar="${esc(p.id)}">Quitar</button>`}
    </li>`;
  }).join("") || `<li class="meta">Aún no hay personas.</li>`;
  ul.querySelectorAll("[data-quitar]").forEach((b) => (b.onclick = async () => {
    const correo = b.dataset.quitar;
    if (!confirm(`¿Quitar el acceso a ${correo}? Ya no podrá entrar. Sus diapositivas quedan sin responsable hasta que las reasignes.`)) return;
    await deleteDoc(doc(db, "permitidos", correo));
    toast("Acceso retirado.");
  }));
}

$("#form-persona").onsubmit = async (e) => {
  e.preventDefault();
  const f = e.target;
  const email = f.email.value.trim().toLowerCase();
  const nombre = f.nombre.value.trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return toast("Escribe un correo válido.");
  await setDoc(doc(db, "permitidos", email), { email, nombre, agregadoPor: S.email, creado: serverTimestamp() }, { merge: true });
  f.reset();
  toast(`${nombre} ya tiene acceso. Ahora puedes asignarle diapositivas.`);
};

/* ================= Presentaciones ================= */
function renderSelector() {
  $("#sel-pres").innerHTML = S.presentaciones
    .map((p) => `<option value="${p.id}" ${p.id === S.pid ? "selected" : ""}>${esc(p.titulo)}</option>`).join("");
}
$("#sel-pres").onchange = (e) => abrirPresentacion(e.target.value);

function abrirPresentacion(pid) {
  S.presSubs.forEach((u) => u());
  Object.assign(S, { presSubs: [], pid, pres: null, diapos: [], capturas: {}, selId: null, selForma: null });
  renderSelector();
  const base = ["presentaciones", pid];
  S.presSubs.push(onSnapshot(doc(db, ...base), async (d) => {
    if (!d.exists()) return;
    S.pres = { id: d.id, ...d.data() };
    if (S.pres.tipo !== "pptx") {
      $("#deck").innerHTML = `<p class="vacio-deck">Esta presentación es del formato anterior y no se puede abrir aquí. ${esAdmin() ? "Puedes eliminarla con “Eliminar presentación”." : ""}</p>`;
      $("#panel").innerHTML = ""; $("#editor").innerHTML = "";
      return;
    }
    if (S.origPid !== pid) await descargarOriginal(pid);
    programarRender();
  }));
  S.presSubs.push(onSnapshot(collection(db, ...base, "diapos"), (qs) => {
    S.diapos = qs.docs.map((d) => ({ id: d.id, ...d.data() }));
    renderPanel(); renderEditor(); programarRender();
  }));
  S.presSubs.push(onSnapshot(collection(db, ...base, "capturas"), (qs) => {
    S.capturas = Object.fromEntries(qs.docs.map((d) => [d.id, d.data()]));
    programarRender();
  }));
}

async function descargarOriginal(pid) {
  cargando("Descargando presentación…");
  try {
    const qs = await getDocs(query(collection(db, "presentaciones", pid, "archivo"), orderBy("n")));
    const partes = qs.docs.map((d) => d.data().datos.toUint8Array());
    const total = partes.reduce((a, p) => a + p.length, 0);
    const buf = new Uint8Array(total);
    let o = 0; for (const p of partes) { buf.set(p, o); o += p.length; }
    S.original = buf.buffer; S.origPid = pid;
    await analizarOriginal();
  } finally { cargando(""); }
}

/* ---- Cargar un .pptx nuevo (admin) ---- */
$("#archivo-pptx").onchange = async (e) => {
  const file = e.target.files[0];
  e.target.value = "";
  if (!file) return;
  if (file.size > 60 * 1024 * 1024) return toast("El archivo pesa más de 60 MB. Comprime las imágenes en PowerPoint (Archivo → Comprimir imágenes) e intenta de nuevo.", 7000);
  const titulo = prompt("Nombre de la presentación:", file.name.replace(/\.(pptx|potx)$/i, ""));
  if (!titulo?.trim()) return;
  try {
    cargando("Leyendo la presentación…");
    const buf = await file.arrayBuffer();
    const zip = await JSZip.loadAsync(buf);
    const orden = await ordenDeSlides(zip);
    if (!orden.length) throw new Error("No encontré diapositivas en el archivo.");

    cargando("Subiendo presentación…");
    const pres = await addDoc(collection(db, "presentaciones"), {
      titulo: titulo.trim(), tipo: "pptx", nombreArchivo: file.name, tamano: file.size,
      subiendo: true, creado: serverTimestamp(), creadoPor: S.email,
    });
    const bytes = new Uint8Array(buf);
    const n = Math.ceil(bytes.length / TROZO);
    for (let i = 0; i < n; i++) {
      cargando(`Subiendo presentación… ${Math.round(((i + 1) / n) * 100)}%`);
      await setDoc(doc(db, "presentaciones", pres.id, "archivo", String(i).padStart(4, "0")),
        { n: i, datos: Bytes.fromUint8Array(bytes.subarray(i * TROZO, (i + 1) * TROZO)) });
    }
    const batch = writeBatch(db);
    orden.forEach((ruta, i) => batch.set(doc(collection(db, "presentaciones", pres.id, "diapos")), {
      orden: (i + 1) * 1000, base: ruta, duplicada: false, ownerEmail: "", ownerNombre: "",
      ediciones: { textos: {}, imagenes: {} },
    }));
    batch.update(doc(db, "presentaciones", pres.id), { subiendo: false, diapositivas: orden.length });
    await batch.commit();
    S.origPid = null;
    abrirPresentacion(pres.id);
    toast(`Presentación cargada: ${orden.length} diapositivas. Ahora asígnalas a cada responsable.`, 6000);
  } catch (err) {
    console.error(err);
    toast(err.message || "No se pudo cargar la presentación.", 6000);
  } finally { cargando(""); }
};

$("#btn-borrar-pres").onclick = async () => {
  if (!S.pid || !S.pres) return;
  const titulo = S.pres.titulo || "esta presentación";
  const escrito = prompt(`Se eliminará "${titulo}" con todas sus diapositivas y capturas. No se puede deshacer.\n\nPara confirmar, escribe el nombre de la presentación:`);
  if (escrito === null) return;
  if (escrito.trim() !== titulo.trim()) return toast("El nombre no coincide. No se eliminó nada.");
  const pid = S.pid;
  try {
    cargando("Eliminando…");
    S.presSubs.forEach((u) => u());
    Object.assign(S, { presSubs: [], pid: null, pres: null, diapos: [], capturas: {}, selId: null, origPid: null, original: null });
    const refs = [];
    for (const sub of ["diapos", "archivo", "capturas", "slides", "secciones", "recursos"]) {
      (await getDocs(collection(db, "presentaciones", pid, sub))).forEach((d) => refs.push(d.ref));
    }
    for (let k = 0; k < refs.length; k += 400) {
      const b = writeBatch(db);
      refs.slice(k, k + 400).forEach((r) => b.delete(r));
      await b.commit();
    }
    await deleteDoc(doc(db, "presentaciones", pid));
    toast(`Presentación "${titulo}" eliminada.`);
  } catch (e) {
    console.error(e);
    toast("No se pudo eliminar por completo. Intenta de nuevo.", 6000);
  } finally { cargando(""); }
};

/* ================= Lectura del PowerPoint ================= */
const parseXml = (t) => new DOMParser().parseFromString(t, "application/xml");
const serializar = (d) => new XMLSerializer().serializeToString(d);
const hijosNS = (el, ns, nombre) => (el ? [...el.children].filter((c) => c.namespaceURI === ns && c.localName === nombre) : []);
const primero = (el, ns, nombre) => (el ? el.getElementsByTagNameNS(ns, nombre)[0] || null : null);
const resolver = (dir, destino) => {
  if (destino.startsWith("/")) return destino.slice(1);
  const out = [];
  for (const p of (dir + destino).split("/")) { if (p === "..") out.pop(); else if (p && p !== ".") out.push(p); }
  return out.join("/");
};
const rutaRels = (ruta) => ruta.replace(/([^/]+)$/, "_rels/$1.rels");

async function leerRels(zip, ruta) {
  const f = zip.file(rutaRels(ruta));
  const dir = ruta.replace(/[^/]+$/, "");
  if (!f) return [];
  const d = parseXml(await f.async("string"));
  return [...d.getElementsByTagNameNS(NS.rel, "Relationship")].map((r) => ({
    id: r.getAttribute("Id"), tipo: r.getAttribute("Type"), destino: r.getAttribute("Target"),
    ruta: r.getAttribute("TargetMode") === "External" ? null : resolver(dir, r.getAttribute("Target")),
  }));
}

async function ordenDeSlides(zip) {
  const pres = parseXml(await zip.file("ppt/presentation.xml").async("string"));
  const rels = await leerRels(zip, "ppt/presentation.xml");
  return [...pres.getElementsByTagNameNS(NS.p, "sldId")]
    .map((s) => rels.find((r) => r.id === s.getAttributeNS(NS.r, "id"))?.ruta)
    .filter(Boolean);
}

// Lista los elementos editables de cada diapositiva base (textos, imágenes, gráficas/tablas, grupos).
async function analizarOriginal() {
  const zip = await JSZip.loadAsync(S.original);
  const pres = parseXml(await zip.file("ppt/presentation.xml").async("string"));
  const sz = primero(pres, NS.p, "sldSz");
  S.tamSlide = { cx: Number(sz?.getAttribute("cx")) || 12192000, cy: Number(sz?.getAttribute("cy")) || 6858000 };
  S.formas = {}; S.layoutDe = {};
  for (const ruta of await ordenDeSlides(zip)) {
    S.formas[ruta] = await formasDeSlide(zip, ruta);
    S.layoutDe[ruta] = (await leerRels(zip, ruta)).find((r) => /slideLayout$/.test(r.tipo))?.ruta || null;
  }
  // Diseños (layouts) de la plantilla, con su zona de título y de contenido.
  S.layouts = [];
  const rutas = Object.keys(zip.files).filter((p) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(p))
    .sort((a, b) => +a.match(/(\d+)\.xml$/)[1] - +b.match(/(\d+)\.xml$/)[1]);
  for (const ruta of rutas) {
    const d = parseXml(await zip.file(ruta).async("string"));
    const nombre = primero(d, NS.p, "cSld")?.getAttribute("name") || ruta.split("/").pop();
    let titulo = null, cuerpo = null, idxCuerpo = null;
    for (const sp of d.getElementsByTagNameNS(NS.p, "sp")) {
      const ph = nvDe(sp).ph;
      if (!ph) continue;
      const t = ph.getAttribute("type") || "", idx = ph.getAttribute("idx") || "";
      const caja = cajaDe(sp);
      if (!titulo && (t === "title" || t === "ctrTitle")) titulo = caja || await cajaMaster(zip, ruta, "title");
      if (!cuerpo && (t === "body" || t === "obj" || (t === "" && idx))) { cuerpo = caja || await cajaMaster(zip, ruta, "body"); idxCuerpo = idx || "1"; }
    }
    S.layouts.push({ ruta, nombre, titulo, cuerpo, idxCuerpo, tipo: d.documentElement.getAttribute("type") || "" });
  }
}

async function cajaMaster(zip, rutaLayout, tipo) {
  const rel = (await leerRels(zip, rutaLayout)).find((r) => /slideMaster$/.test(r.tipo));
  if (!rel?.ruta || !zip.file(rel.ruta)) return null;
  const d = parseXml(await zip.file(rel.ruta).async("string"));
  for (const sp of d.getElementsByTagNameNS(NS.p, "sp")) {
    const ph = nvDe(sp).ph;
    if (ph && (ph.getAttribute("type") || "") === tipo) return cajaDe(sp);
  }
  return null;
}

function nvDe(el) {
  const nv = [...el.children].find((c) => c.localName.startsWith("nv"));
  return { cNvPr: primero(nv, NS.p, "cNvPr"), ph: primero(nv, NS.p, "ph") };
}
function cajaDe(el) {
  const xf = el.localName === "graphicFrame" ? hijosNS(el, NS.p, "xfrm")[0]
    : primero(hijosNS(el, NS.p, el.localName === "grpSp" ? "grpSpPr" : "spPr")[0], NS.a, "xfrm");
  const off = primero(xf, NS.a, "off"), ext = primero(xf, NS.a, "ext");
  if (!off || !ext) return null;
  return { x: +off.getAttribute("x"), y: +off.getAttribute("y"), w: +ext.getAttribute("cx"), h: +ext.getAttribute("cy") };
}
function textoDe(sp) {
  const tx = hijosNS(sp, NS.p, "txBody")[0];
  if (!tx) return null;
  return hijosNS(tx, NS.a, "p").map((p) => [...p.getElementsByTagNameNS(NS.a, "t")].map((t) => t.textContent).join("")).join("\n");
}

async function cajaDePlaceholder(zip, rutaSlide, ph) {
  // Un marcador sin posición propia hereda la del diseño (layout) o del patrón (master).
  const tipo = ph.getAttribute("type") || "", idx = ph.getAttribute("idx") || "";
  let ruta = rutaSlide;
  for (let nivel = 0; nivel < 2; nivel++) {
    const rel = (await leerRels(zip, ruta)).find((r) => /slideLayout$|slideMaster$/.test(r.tipo));
    if (!rel?.ruta || !zip.file(rel.ruta)) return null;
    ruta = rel.ruta;
    const d = parseXml(await zip.file(ruta).async("string"));
    for (const sp of d.getElementsByTagNameNS(NS.p, "sp")) {
      const p2 = nvDe(sp).ph;
      if (!p2) continue;
      const t2 = p2.getAttribute("type") || "", i2 = p2.getAttribute("idx") || "";
      const mismo = (idx && i2 === idx) || (!idx && t2 === tipo) || (tipo && t2 === tipo);
      if (mismo) { const c = cajaDe(sp); if (c) return c; }
    }
  }
  return null;
}

async function formasDeSlide(zip, ruta) {
  const d = parseXml(await zip.file(ruta).async("string"));
  const arbol = primero(d, NS.p, "spTree");
  const formas = [];
  for (const el of [...(arbol?.children || [])]) {
    if (!["sp", "pic", "graphicFrame", "grpSp"].includes(el.localName)) continue;
    const { cNvPr, ph } = nvDe(el);
    if (!cNvPr) continue;
    let caja = cajaDe(el);
    if (!caja && ph) caja = await cajaDePlaceholder(zip, ruta, ph);
    const texto = el.localName === "sp" ? textoDe(el) : null;
    const tipo = el.localName === "pic" ? "imagen" : el.localName === "graphicFrame" ? "grafica" : el.localName === "grpSp" ? "grupo" : texto !== null ? "texto" : "forma";
    if (tipo === "forma" && !caja) continue;
    // Formas decorativas sin texto (bandas, fondos) no se editan, para no estorbar.
    if (tipo === "texto" && !ph && !(texto || "").trim()) continue;
    formas.push({ id: cNvPr.getAttribute("id"), nombre: cNvPr.getAttribute("name") || "", tipo, caja, texto: texto ?? "" });
  }
  return formas;
}

/* ================= Armar el PowerPoint con los cambios ================= */
async function construirPptx({ final = false } = {}) {
  const zip = await JSZip.loadAsync(S.original);
  const lista = ordenadas();
  const bases = [...new Set(lista.map((d) => d.base))];
  const xmlOriginal = {}, relsOriginal = {};
  for (const b of bases) {
    if (!zip.file(b)) continue;
    xmlOriginal[b] = await zip.file(b).async("string");
    relsOriginal[b] = zip.file(rutaRels(b)) ? await zip.file(rutaRels(b)).async("string") : null;
  }
  const ct = parseXml(await zip.file("[Content_Types].xml").async("string"));
  const asegurarDefault = (ext, tipo) => {
    if ([...ct.getElementsByTagNameNS(NS.ct, "Default")].some((e) => e.getAttribute("Extension").toLowerCase() === ext)) return;
    const e = ct.createElementNS(NS.ct, "Default"); e.setAttribute("Extension", ext); e.setAttribute("ContentType", tipo);
    ct.documentElement.insertBefore(e, ct.documentElement.firstChild);
  };
  asegurarDefault("jpg", "image/jpeg"); asegurarDefault("jpeg", "image/jpeg"); asegurarDefault("png", "image/png");

  const presDoc = parseXml(await zip.file("ppt/presentation.xml").async("string"));
  const presRelsRuta = "ppt/_rels/presentation.xml.rels";
  const presRels = parseXml(await zip.file(presRelsRuta).async("string"));
  const relsPorRuta = {};
  [...presRels.getElementsByTagNameNS(NS.rel, "Relationship")].forEach((r) => {
    if (r.getAttribute("Type") === TIPO_SLIDE) relsPorRuta[resolver("ppt/", r.getAttribute("Target"))] = r;
  });
  const sldIdLst = primero(presDoc, NS.p, "sldIdLst");
  const idsPorRid = {};
  [...sldIdLst.getElementsByTagNameNS(NS.p, "sldId")].forEach((s) => (idsPorRid[s.getAttributeNS(NS.r, "id")] = s.getAttribute("id")));
  let maxId = Math.max(255, ...Object.values(idsPorRid).map(Number));
  let numSlide = Math.max(0, ...Object.keys(zip.files).map((p) => +(p.match(/^ppt\/slides\/slide(\d+)\.xml$/)?.[1] || 0)));
  let numMedia = 0, numRel = 0;
  // Las capturas se guardan como ppt/media/imageN.jpg (nombre estándar de PowerPoint).
  let numImagen = Math.max(0, ...Object.keys(zip.files).map((p) => +(p.match(/^ppt\/media\/image(\d+)\.\w+$/)?.[1] || 0)));
  const mediaDe = {};
  const usados = new Set();
  const nuevosIds = [];

  for (const d of lista) {
    if (!xmlOriginal[d.base]) continue;
    let ruta = d.base, rid;
    if (!d.duplicada && !d.generada && !usados.has(d.base)) {
      usados.add(d.base);
      rid = relsPorRuta[d.base]?.getAttribute("Id");
    } else {
      // Diapositiva agregada: copia del formato de su diapositiva base.
      numSlide += 1;
      ruta = `ppt/slides/slide${numSlide}.xml`;
      if (relsOriginal[d.base] && !d.generada) {
        const rd = parseXml(relsOriginal[d.base]);
        [...rd.getElementsByTagNameNS(NS.rel, "Relationship")]
          .filter((r) => /notesSlide$|comments$|commentAuthors$/.test(r.getAttribute("Type")))
          .forEach((r) => r.remove());
        zip.file(rutaRels(ruta), serializar(rd));
      }
      const ov = ct.createElementNS(NS.ct, "Override");
      ov.setAttribute("PartName", "/" + ruta);
      ov.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml");
      ct.documentElement.appendChild(ov);
      rid = `rIdColab${++numRel}`;
      const r = presRels.createElementNS(NS.rel, "Relationship");
      r.setAttribute("Id", rid); r.setAttribute("Type", TIPO_SLIDE); r.setAttribute("Target", `slides/slide${numSlide}.xml`);
      presRels.documentElement.appendChild(r);
    }
    const id = idsPorRid[rid] && !d.duplicada && !d.generada ? idsPorRid[rid] : String(++maxId);
    nuevosIds.push({ id, rid, ruta });

    if (d.generada) {
      // Diapositiva creada a partir de datos: se arma con el diseño elegido.
      const gen = generarSlide(d, xmlOriginal[d.base], relsOriginal[d.base], zip, () => ++numImagen, mediaDe);
      zip.file(ruta, gen.xml);
      zip.file(rutaRels(ruta), gen.rels);
      continue;
    }

    const ed = d.ediciones || {};
    const tieneCambios = Object.keys(ed.textos || {}).length || Object.keys(ed.imagenes || {}).length;
    if (tieneCambios) {
      const sd = parseXml(xmlOriginal[d.base]);
      const relsXml = zip.file(rutaRels(ruta)) ? parseXml(await zip.file(rutaRels(ruta)).async("string"))
        : parseXml(`<Relationships xmlns="${NS.rel}"/>`);
      for (const [fid, texto] of Object.entries(ed.textos || {})) cambiarTexto(sd, fid, texto);
      for (const [fid, cid] of Object.entries(ed.imagenes || {})) {
        const cap = S.capturas[cid];
        if (!cap?.data) continue;
        const ext = cap.data.startsWith("data:image/png") ? "png" : "jpg";
        if (!mediaDe[cid]) {
          mediaDe[cid] = `image${++numImagen}.${ext}`;
          zip.file(`ppt/media/${mediaDe[cid]}`, cap.data.split(",")[1], { base64: true });
        }
        const relId = `rIdCap${++numMedia}`;
        const r = relsXml.createElementNS(NS.rel, "Relationship");
        r.setAttribute("Id", relId); r.setAttribute("Type", TIPO_IMAGEN); r.setAttribute("Target", `../media/${mediaDe[cid]}`);
        relsXml.documentElement.appendChild(r);
        const forma = (S.formas[d.base] || []).find((f) => f.id === fid);
        reemplazarPorImagen(sd, fid, relId, forma?.caja, cap);
      }
      zip.file(ruta, serializar(sd));
      zip.file(rutaRels(ruta), serializar(relsXml));
    } else if (ruta !== d.base) {
      zip.file(ruta, xmlOriginal[d.base]);
    }
  }

  // Diapositivas eliminadas: se quitan del índice, sus relaciones y su archivo.
  const enUso = new Set(nuevosIds.map((n) => n.rid));
  for (const [ruta, rel] of Object.entries(relsPorRuta)) {
    if (enUso.has(rel.getAttribute("Id"))) continue;
    rel.remove();
    for (const r of await leerRels(zip, ruta)) {
      if (/notesSlide$/.test(r.tipo) && r.ruta) {
        [...ct.getElementsByTagNameNS(NS.ct, "Override")].filter((o) => o.getAttribute("PartName") === "/" + r.ruta).forEach((o) => o.remove());
        zip.remove(r.ruta); zip.remove(rutaRels(r.ruta));
      }
    }
    [...ct.getElementsByTagNameNS(NS.ct, "Override")].filter((o) => o.getAttribute("PartName") === "/" + ruta).forEach((o) => o.remove());
    zip.remove(ruta); zip.remove(rutaRels(ruta));
  }

  // Renombrar las diapositivas en su orden final (slide1, slide2…): algunos visores ordenan por nombre de archivo.
  const mapa = {};
  nuevosIds.forEach((n, k) => (mapa[n.ruta] = `ppt/slides/slide${k + 1}.xml`));
  const contenidos = {};
  for (const n of nuevosIds) {
    contenidos[n.ruta] = {
      xml: await zip.file(n.ruta).async("string"),
      rels: zip.file(rutaRels(n.ruta)) ? await zip.file(rutaRels(n.ruta)).async("string") : null,
    };
  }
  for (const n of nuevosIds) { zip.remove(n.ruta); zip.remove(rutaRels(n.ruta)); }
  for (const n of nuevosIds) {
    zip.file(mapa[n.ruta], contenidos[n.ruta].xml);
    if (contenidos[n.ruta].rels) zip.file(rutaRels(mapa[n.ruta]), contenidos[n.ruta].rels);
  }
  const relativo = (desdeDir, a) => {
    const d = desdeDir.split("/").filter(Boolean), t = a.split("/");
    let i = 0; while (i < d.length && i < t.length - 1 && d[i] === t[i]) i++;
    return "../".repeat(d.length - i) + t.slice(i).join("/");
  };
  const actualizarRels = (docRels, dirBase) => {
    let cambio = false;
    for (const r of docRels.getElementsByTagNameNS(NS.rel, "Relationship")) {
      if (r.getAttribute("TargetMode") === "External") continue;
      const abs = resolver(dirBase, r.getAttribute("Target"));
      if (mapa[abs]) { r.setAttribute("Target", relativo(dirBase, mapa[abs])); cambio = true; }
    }
    return cambio;
  };
  actualizarRels(presRels, "ppt/");
  for (const ruta of Object.keys(zip.files).filter((p) => p.endsWith(".rels") && p !== presRelsRuta)) {
    const dirBase = ruta.replace(/_rels\/[^/]+$/, "");
    const d = parseXml(await zip.file(ruta).async("string"));
    if (actualizarRels(d, dirBase)) zip.file(ruta, serializar(d));
  }
  [...ct.getElementsByTagNameNS(NS.ct, "Override")]
    .filter((o) => /^\/ppt\/slides\/slide\d+\.xml$/.test(o.getAttribute("PartName"))).forEach((o) => o.remove());
  nuevosIds.forEach((n, k) => {
    const ov = ct.createElementNS(NS.ct, "Override");
    ov.setAttribute("PartName", `/ppt/slides/slide${k + 1}.xml`);
    ov.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml");
    ct.documentElement.appendChild(ov);
  });
  // Nuevo orden de diapositivas
  while (sldIdLst.firstChild) sldIdLst.removeChild(sldIdLst.firstChild);
  for (const n of nuevosIds) {
    const s = presDoc.createElementNS(NS.p, "p:sldId");
    s.setAttribute("id", n.id); s.setAttributeNS(NS.r, "r:id", n.rid);
    sldIdLst.appendChild(s);
  }
  // Las "secciones" de PowerPoint hacen referencia a diapositivas; se quitan para evitar reparaciones.
  [...presDoc.getElementsByTagNameNS("*", "sectionLst")].forEach((s) => {
    const ext = s.parentNode;
    if (ext && ext.localName === "ext") ext.parentNode.removeChild(ext); else s.parentNode.removeChild(s);
  });

  zip.file("ppt/presentation.xml", serializar(presDoc));
  zip.file(presRelsRuta, serializar(presRels));
  zip.file("[Content_Types].xml", serializar(ct));
  return zip.generateAsync({ type: final ? "blob" : "arraybuffer", compression: final ? "DEFLATE" : "STORE" });
}

function buscarElemento(sd, fid) {
  const arbol = primero(sd, NS.p, "spTree");
  return [...(arbol?.children || [])].find((el) => nvDe(el).cNvPr?.getAttribute("id") === String(fid)) || null;
}

function cambiarTexto(sd, fid, texto) {
  const sp = buscarElemento(sd, fid);
  const tx = sp && hijosNS(sp, NS.p, "txBody")[0];
  if (!tx) return;
  const parrafos = hijosNS(tx, NS.a, "p");
  const p0 = parrafos[0];
  const pPr = p0 ? hijosNS(p0, NS.a, "pPr")[0] : null;
  const r0 = p0 ? hijosNS(p0, NS.a, "r")[0] : null;
  let rPr = r0 ? hijosNS(r0, NS.a, "rPr")[0] : null;
  if (!rPr && p0) {
    const end = hijosNS(p0, NS.a, "endParaRPr")[0];
    if (end) { rPr = sd.createElementNS(NS.a, "a:rPr"); [...end.attributes].forEach((at) => rPr.setAttribute(at.name, at.value)); [...end.children].forEach((c) => rPr.appendChild(c.cloneNode(true))); }
  }
  const end0 = p0 ? hijosNS(p0, NS.a, "endParaRPr")[0] : null;
  parrafos.forEach((p) => p.remove());
  for (const linea of String(texto).split("\n")) {
    const p = sd.createElementNS(NS.a, "a:p");
    if (pPr) p.appendChild(pPr.cloneNode(true));
    if (linea.length) {
      const r = sd.createElementNS(NS.a, "a:r");
      if (rPr) r.appendChild(rPr.cloneNode(true));
      const t = sd.createElementNS(NS.a, "a:t"); t.textContent = linea;
      r.appendChild(t); p.appendChild(r);
    }
    if (end0) p.appendChild(end0.cloneNode(true));
    tx.appendChild(p);
  }
}

function reemplazarPorImagen(sd, fid, relId, cajaBase, cap) {
  const el = buscarElemento(sd, fid);
  if (!el) return;
  const caja = cajaDe(el) || cajaBase;
  if (!caja) return;
  // Ajuste "contener": la captura cabe completa dentro del marco original, centrada, sin deformarse.
  const escala = Math.min(caja.w / (cap.w || 1), caja.h / (cap.h || 1));
  const w = Math.round((cap.w || 1) * escala), h = Math.round((cap.h || 1) * escala);
  const x = Math.round(caja.x + (caja.w - w) / 2), y = Math.round(caja.y + (caja.h - h) / 2);
  const nombre = (nvDe(el).cNvPr?.getAttribute("name") || "Captura").replace(/[<&"]/g, "");
  const pic = parseXml(`<p:pic xmlns:p="${NS.p}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">
    <p:nvPicPr><p:cNvPr id="${fid}" name="${nombre}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
    <p:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  </p:pic>`).documentElement;
  el.parentNode.replaceChild(sd.importNode(pic, true), el);
}

/* ================= Diapositivas generadas con el diseño de la presentación ================= */
// Firestore no acepta listas dentro de listas: cada fila se guarda como { c: [celdas] }.
const filasDe = (tabla) => (tabla?.filas || []).map((f) => (Array.isArray(f) ? f : (f?.c || [])));
const escXml = (t) => String(t ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const NSDECL = `xmlns:a="${NS.a}" xmlns:p="${NS.p}" xmlns:r="${NS.r}"`;
const RELLENO_SUAVE = `<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr></a:solidFill>`;
const RELLENO_ACENTO = `<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>`;
const TEXTO_CLARO = `<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>`;
const TEXTO_ACENTO = `<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>`;

function estiloTexto(el) {
  const r = el && (el.getElementsByTagNameNS(NS.a, "rPr")[0] || el.getElementsByTagNameNS(NS.a, "endParaRPr")[0] || el.getElementsByTagNameNS(NS.a, "defRPr")[0]);
  const latin = r && primero(r, NS.a, "latin");
  const fill = r && hijosNS(r, NS.a, "solidFill")[0];
  let relleno = null;
  if (fill) relleno = serializar(fill).replace(/\sxmlns(:\w+)?="[^"]*"/g, "");
  return { sz: r?.getAttribute("sz") ? +r.getAttribute("sz") : null, fuente: latin?.getAttribute("typeface") || "+mn-lt", relleno };
}
function corrida(texto, est, { sz, b = false, relleno } = {}) {
  const color = relleno ?? est.relleno ?? "";
  return `<a:r><a:rPr lang="es-MX" sz="${Math.round(sz)}"${b ? ' b="1"' : ""} dirty="0">${color}<a:latin typeface="${escXml(est.fuente || "+mn-lt")}"/></a:rPr><a:t>${escXml(texto)}</a:t></a:r>`;
}
function cuadroTexto(id, nombre, c, parrafos, { anchor = "t", relleno = "<a:noFill/>", geom = "rect" } = {}) {
  return `<p:sp ${NSDECL}><p:nvSpPr><p:cNvPr id="${id}" name="${escXml(nombre)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="${Math.round(c.x)}" y="${Math.round(c.y)}"/><a:ext cx="${Math.round(c.w)}" cy="${Math.round(c.h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${relleno}</p:spPr>
    <p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="${anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>${parrafos}</p:txBody></p:sp>`;
}
// Tamaño de letra (centésimas de punto) que cabe en la caja.
function tamQueCabe(lineas, c, maximo = 2400, minimo = 1100) {
  const anchoPt = c.w / 12700, altoPt = c.h / 12700;
  for (let sz = maximo; sz >= minimo; sz -= 100) {
    const pt = sz / 100, porLinea = Math.max(8, anchoPt / (pt * 0.52));
    const total = lineas.reduce((a, l) => a + Math.max(1, Math.ceil(l.length / porLinea)), 0);
    if (total * pt * 1.45 <= altoPt) return sz;
  }
  return minimo;
}

function contenidoXml(c, area, est, sigId, relImagen) {
  const piezas = [];
  const lay = c.layout;
  let zona = { ...area };
  if (c.nota) zona.h = area.h * 0.9;
  if (lay === "tabla" && c.tabla?.encabezados?.length) {
    const filas = [c.tabla.encabezados, ...filasDe(c.tabla)];
    const cols = Math.max(...filas.map((f) => f.length));
    const altoFila = Math.min(zona.h / filas.length, 520000);
    const sz = Math.round(Math.max(900, Math.min(1800, (altoFila / 12700) * 0.42 * 100)));
    const anchoCol = Math.round(zona.w / cols);
    const celda = (t, i) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${corrida(t, est, { sz, b: i === 0, relleno: i === 0 ? TEXTO_CLARO : undefined })}</a:p></a:txBody>
      <a:tcPr anchor="ctr">${i === 0 ? RELLENO_ACENTO : i % 2 ? RELLENO_SUAVE : `<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>`}</a:tcPr></a:tc>`;
    piezas.push(`<p:graphicFrame ${NSDECL}><p:nvGraphicFramePr><p:cNvPr id="${sigId()}" name="Tabla"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
      <p:xfrm><a:off x="${Math.round(zona.x)}" y="${Math.round(zona.y)}"/><a:ext cx="${anchoCol * cols}" cy="${Math.round(altoFila * filas.length)}"/></p:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/>
      <a:tblGrid>${Array.from({ length: cols }, () => `<a:gridCol w="${anchoCol}"/>`).join("")}</a:tblGrid>
      ${filas.map((f, i) => `<a:tr h="${Math.round(altoFila)}">${Array.from({ length: cols }, (_, k) => celda(f[k] ?? "", i)).join("")}</a:tr>`).join("")}
      </a:tbl></a:graphicData></a:graphic></p:graphicFrame>`);
  } else if (lay === "kpis" && c.kpis?.length) {
    const n = c.kpis.length, sep = zona.w * 0.03, w = (zona.w - sep * (n - 1)) / n;
    const h = Math.min(zona.h * 0.7, w * 0.8), y = zona.y + (zona.h - h) / 2;
    const szValor = Math.max(2000, Math.min(5400, Math.round((h / 12700) * 0.38 * 100)));
    c.kpis.forEach((k, i) => piezas.push(cuadroTexto(sigId(), `Indicador ${i + 1}`, { x: zona.x + i * (w + sep), y, w, h },
      `<a:p><a:pPr algn="ctr"/>${corrida(k.valor, est, { sz: szValor, b: true, relleno: TEXTO_ACENTO })}</a:p>
       <a:p><a:pPr algn="ctr"/>${corrida(k.etiqueta, est, { sz: Math.round(szValor * 0.33) })}</a:p>`,
      { anchor: "ctr", relleno: RELLENO_SUAVE, geom: "roundRect" })));
  } else if (lay === "imagen" && relImagen) {
    const { rid, w: iw, h: ih } = relImagen;
    const esc2 = Math.min(zona.w / iw, zona.h / ih), w = iw * esc2, h = ih * esc2;
    piezas.push(`<p:pic ${NSDECL}><p:nvPicPr><p:cNvPr id="${sigId()}" name="Captura"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="${Math.round(zona.x + (zona.w - w) / 2)}" y="${Math.round(zona.y + (zona.h - h) / 2)}"/><a:ext cx="${Math.round(w)}" cy="${Math.round(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`);
  } else {
    const lineas = (c.vinetas || []).length ? c.vinetas : (c.subtitulo ? [c.subtitulo] : []);
    if (lineas.length) {
      const sz = tamQueCabe(lineas, zona, est.sz ? Math.min(est.sz, 2800) : 2400);
      piezas.push(cuadroTexto(sigId(), "Contenido", zona, lineas.map((l) =>
        `<a:p><a:pPr marL="285750" indent="-285750"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>${corrida(l, est, { sz })}</a:p>`).join("")));
    }
  }
  if (c.nota) piezas.push(cuadroTexto(sigId(), "Nota", { x: area.x, y: area.y + area.h * 0.9, w: area.w, h: area.h * 0.1 },
    `<a:p>${corrida(c.nota, est, { sz: 1100 })}</a:p>`, { anchor: "b" }));
  return piezas;
}

// Arma el XML de una diapositiva generada.
// diseno.modo = "copia": conserva fondos, franjas, logos y el título de la diapositiva de referencia y
//   coloca el contenido nuevo en la zona donde estaba el contenido anterior, con su misma fuente y color.
// diseno.modo = "layout": usa un diseño (layout) de la plantilla, con sus marcadores de título y contenido.
function generarSlide(d, xmlBase, relsBase, zip, nuevoNumImagen, mediaDe) {
  const c = d.contenido || {};
  const rels = [];
  let relImagen = null;
  const cap = c.capturaId && S.capturas[c.capturaId];
  if (c.layout === "imagen" && cap?.data) {
    if (!mediaDe[c.capturaId]) {
      mediaDe[c.capturaId] = `image${nuevoNumImagen()}.jpg`;
      zip.file(`ppt/media/${mediaDe[c.capturaId]}`, cap.data.split(",")[1], { base64: true });
    }
    relImagen = { rid: "rIdGenImg", w: cap.w || 1600, h: cap.h || 900 };
    rels.push(`<Relationship Id="rIdGenImg" Type="${TIPO_IMAGEN}" Target="../media/${mediaDe[c.capturaId]}"/>`);
  }
  const W = S.tamSlide.cx, H = S.tamSlide.cy;

  if (d.diseno?.modo === "layout" && d.diseno.layout) {
    const L = S.layouts.find((l) => l.ruta === d.diseno.layout) || {};
    let n = 2; const sigId = () => ++n;
    const area = L.cuerpo || { x: W * 0.06, y: H * 0.24, w: W * 0.88, h: H * 0.66 };
    const est = { sz: null, fuente: "+mn-lt", relleno: `<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>` };
    const titulo = L.titulo
      ? `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Título"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${L.tipo === "title" ? "ctrTitle" : "title"}"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="es-MX" dirty="0"/><a:t>${escXml(c.titulo)}</a:t></a:r></a:p></p:txBody></p:sp>`
      : cuadroTexto(2, "Título", { x: W * 0.06, y: H * 0.06, w: W * 0.88, h: H * 0.14 }, `<a:p>${corrida(c.titulo, { fuente: "+mj-lt", relleno: TEXTO_ACENTO }, { sz: 3200, b: true })}</a:p>`, { anchor: "ctr" });
    let cuerpo;
    if ((c.layout === "vinetas" || !c.layout) && L.cuerpo && (c.vinetas || []).length) {
      cuerpo = [`<p:sp><p:nvSpPr><p:cNvPr id="${sigId()}" name="Contenido"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="${L.idxCuerpo || 1}"/></p:nvPr></p:nvSpPr><p:spPr/>
        <p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>${c.vinetas.map((v) => `<a:p><a:r><a:rPr lang="es-MX" dirty="0"/><a:t>${escXml(v)}</a:t></a:r></a:p>`).join("")}</p:txBody></p:sp>`];
      if (c.nota) cuerpo.push(cuadroTexto(sigId(), "Nota", { x: area.x, y: area.y + area.h, w: area.w, h: H * 0.05 }, `<a:p>${corrida(c.nota, est, { sz: 1100 })}</a:p>`));
    } else {
      cuerpo = contenidoXml(c, area, est, sigId, relImagen);
    }
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NSDECL}><p:cSld><p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${titulo}${cuerpo.map((x) => x.replace(` ${NSDECL}`, "")).join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
    const layoutRel = "../slideLayouts/" + d.diseno.layout.split("/").pop();
    rels.unshift(`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="${layoutRel}"/>`);
    return { xml, rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.rel}">${rels.join("")}</Relationships>` };
  }

  // Modo "copia" del diseño de la diapositiva de referencia
  const sd = parseXml(xmlBase);
  const arbol = primero(sd, NS.p, "spTree");
  const formas = S.formas[d.base] || [];
  let maxId = Math.max(1, ...[...sd.getElementsByTagNameNS(NS.p, "cNvPr")].map((e) => +e.getAttribute("id") || 0));
  const sigId = () => ++maxId;
  const info = [...arbol.children].filter((el) => ["sp", "pic", "graphicFrame", "grpSp"].includes(el.localName)).map((el) => {
    const { cNvPr, ph } = nvDe(el);
    const f = formas.find((x) => x.id === cNvPr?.getAttribute("id"));
    const caja = cajaDe(el) || f?.caja || null;
    const texto = el.localName === "sp" ? (textoDe(el) || "") : "";
    const tam = Math.max(0, ...[...el.getElementsByTagNameNS(NS.a, "rPr")].map((r) => +r.getAttribute("sz") || 0));
    return { el, ph: ph?.getAttribute("type") || (ph ? "obj" : ""), caja, texto, tam, area: caja ? (caja.w * caja.h) / (W * H) : 0, tipo: el.localName };
  });
  let titulo = info.find((i) => i.ph === "title" || i.ph === "ctrTitle");
  if (!titulo) {
    // El título es el texto más grande de la parte superior con una frase (no un logo o etiqueta corta).
    const arriba = info.filter((i) => i.tipo === "sp" && i.texto.trim() && i.caja && i.caja.y < H * 0.35);
    titulo = arriba.filter((i) => i.texto.trim().length >= 8).sort((a, b) => (b.tam - a.tam) || (b.texto.length - a.texto.length))[0]
      || arriba.sort((a, b) => (b.tam - a.tam) || (a.caja.y - b.caja.y))[0];
  }
  // Textos de marca o margen (logo en texto, "INTRANET…", número de página): se conservan.
  const esMarca = (i) => i.tipo === "sp" && i.caja && i.texto.trim().length <= 30 &&
    (i.caja.y + i.caja.h <= H * 0.16 || i.caja.y >= H * 0.86 || (titulo?.caja && i.caja.y + i.caja.h <= titulo.caja.y + H * 0.01));
  const esContenido = (i) => i !== titulo && !esMarca(i) && (
    (i.tipo === "sp" && (i.texto.trim() || ["body", "obj"].includes(i.ph)) && !["dt", "ftr", "sldNum"].includes(i.ph)) ||
    ((i.tipo === "pic" || i.tipo === "grpSp") && i.area >= 0.06 && i.area < 0.85) || i.tipo === "graphicFrame");
  const contenido = info.filter(esContenido);
  const conCaja = contenido.filter((i) => i.caja);
  let area;
  if (conCaja.length) {
    const x1 = Math.min(...conCaja.map((i) => i.caja.x)), y1 = Math.min(...conCaja.map((i) => i.caja.y));
    const x2 = Math.max(...conCaja.map((i) => i.caja.x + i.caja.w)), y2 = Math.max(...conCaja.map((i) => i.caja.y + i.caja.h));
    area = { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
  } else {
    const top = titulo?.caja ? titulo.caja.y + titulo.caja.h + H * 0.03 : H * 0.22;
    area = { x: W * 0.06, y: top, w: W * 0.88, h: H * 0.9 - top };
  }
  // Formas sin texto que forman parte del contenido anterior (puntos, líneas, recuadros de una línea de tiempo):
  // las que quedan casi completas dentro de la zona de contenido y no son grandes se quitan también.
  const dentro = (cj) => {
    const ix = Math.max(0, Math.min(cj.x + cj.w, area.x + area.w) - Math.max(cj.x, area.x));
    const iy = Math.max(0, Math.min(cj.y + cj.h, area.y + area.h) - Math.max(cj.y, area.y));
    return (ix * iy) / Math.max(1, cj.w * cj.h);
  };
  info.filter((i) => i !== titulo && !contenido.includes(i) && !esMarca(i) && i.caja && i.area < 0.25 && dentro(i.caja) >= 0.7)
    .forEach((i) => contenido.push(i));
  const plantillaTexto = contenido.filter((i) => i.tipo === "sp" && i.texto.trim()).sort((a, b) => b.texto.length - a.texto.length)[0];
  const est = plantillaTexto ? estiloTexto(plantillaTexto.el) : { sz: null, fuente: "+mn-lt", relleno: `<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>` };
  if (!est.relleno) est.relleno = `<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>`;
  contenido.forEach((i) => i.el.parentNode.removeChild(i.el));

  if (titulo) cambiarTexto(sd, nvDe(titulo.el).cNvPr.getAttribute("id"), c.titulo || "");
  else if (c.titulo) {
    const t = parseXml(`<x ${NSDECL}>${cuadroTexto(sigId(), "Título", { x: W * 0.06, y: H * 0.05, w: W * 0.88, h: H * 0.13 },
      `<a:p>${corrida(c.titulo, { fuente: "+mj-lt", relleno: TEXTO_ACENTO }, { sz: 3200, b: true })}</a:p>`, { anchor: "ctr" })}</x>`).documentElement.firstElementChild;
    arbol.appendChild(sd.importNode(t, true));
  }
  for (const pieza of contenidoXml(c, area, est, sigId, relImagen)) {
    const el = parseXml(pieza).documentElement;
    arbol.appendChild(sd.importNode(el, true));
  }
  // Relaciones de la diapositiva de referencia (diseño, imágenes decorativas), sin notas ni comentarios.
  const relsDoc = relsBase ? parseXml(relsBase) : parseXml(`<Relationships xmlns="${NS.rel}"/>`);
  [...relsDoc.getElementsByTagNameNS(NS.rel, "Relationship")]
    .filter((r) => /notesSlide$|comments$|commentAuthors$/.test(r.getAttribute("Type"))).forEach((r) => r.remove());
  for (const r of rels) relsDoc.documentElement.appendChild(relsDoc.importNode(parseXml(r.replace("<Relationship ", `<Relationship xmlns="${NS.rel}" `)).documentElement, true));
  return { xml: serializar(sd), rels: serializar(relsDoc) };
}

/* ================= Vista previa ================= */
function programarRender() {
  clearTimeout(S.renderPendiente);
  S.renderPendiente = setTimeout(renderDeck, 250);
}

async function renderDeck() {
  if (!S.original || S.origPid !== S.pid || S.pres?.tipo !== "pptx") return;
  if (S.renderEnCurso) { programarRender(); return; }
  S.renderEnCurso = true;
  const deck = $("#deck");
  const scroll = deck.scrollTop;
  try {
    const buf = await construirPptx();
    const ancho = Math.min(1100, Math.max(480, deck.clientWidth - 48));
    const alto = Math.round(ancho * S.tamSlide.cy / S.tamSlide.cx);
    const cont = document.createElement("div");
    cont.className = "visor";
    const previo = pptxPreview.init(cont, { width: ancho, height: alto, mode: "list" });
    await previo.preview(buf);
    deck.innerHTML = "";
    deck.appendChild(cont);
    colocarCapas(cont);
    deck.scrollTop = scroll;
  } catch (e) {
    console.error(e);
    deck.innerHTML = `<p class="vacio-deck">No se pudo mostrar la presentación: ${esc(e.message)}</p>`;
  } finally { S.renderEnCurso = false; }
}

// Capa sobre cada diapositiva: responsable, candado y zonas clicables de los elementos editables.
function colocarCapas(cont) {
  const lista = ordenadas();
  lista.forEach((d, i) => {
    const w = cont.querySelector(`.pptx-preview-slide-wrapper-${i}`);
    if (!w) return;
    w.dataset.id = d.id;
    w.classList.toggle("sel", d.id === S.selId);
    const capa = document.createElement("div");
    capa.className = "capa" + (puedeEditar(d) ? " editable" : " bloqueada");
    capa.innerHTML = `<span class="etiqueta">${i + 1} · ${esc(d.ownerNombre || nombreDe(d.ownerEmail))}${puedeEditar(d) ? "" : " 🔒"}${d.generada ? " · nueva" : d.duplicada ? " · agregada" : ""}</span>`;
    if (d.id === S.selId && puedeEditar(d) && !d.generada) {
      for (const f of S.formas[d.base] || []) {
        if (!f.caja) continue;
        const z = document.createElement("div");
        const editado = d.ediciones?.textos?.[f.id] !== undefined || d.ediciones?.imagenes?.[f.id];
        z.className = `zona ${f.tipo}${S.selForma === f.id ? " activa" : ""}${editado ? " editada" : ""}`;
        const area = (f.caja.w * f.caja.h) / (S.tamSlide.cx * S.tamSlide.cy);
        z.style.cssText = `left:${(f.caja.x / S.tamSlide.cx) * 100}%;top:${(f.caja.y / S.tamSlide.cy) * 100}%;width:${(f.caja.w / S.tamSlide.cx) * 100}%;height:${(f.caja.h / S.tamSlide.cy) * 100}%;z-index:${Math.max(1, 1000 - Math.round(area * 1000))}`;
        z.title = `${etiquetaTipo(f.tipo)}: ${f.nombre}`;
        z.onclick = (ev) => { ev.stopPropagation(); seleccionarForma(f.id); };
        capa.appendChild(z);
      }
    }
    capa.onclick = () => seleccionar(d.id);
    w.appendChild(capa);
  });
}

const etiquetaTipo = (t) => ({ texto: "Texto", imagen: "Imagen", grafica: "Gráfica / tabla", grupo: "Grupo", forma: "Forma" }[t] || t);

function seleccionar(id) {
  if (S.selId === id) return;
  S.selId = id; S.selForma = null;
  renderPanel(); renderEditor(); refrescarCapas();
  document.querySelector(`.pptx-preview-slide-wrapper[data-id="${id}"]`)?.scrollIntoView({ behavior: "smooth", block: "center" });
}
function seleccionarForma(fid) {
  S.selForma = fid; renderEditor(); refrescarCapas();
}
function refrescarCapas() {
  const cont = $("#deck .visor");
  if (!cont) return;
  cont.querySelectorAll(".capa").forEach((c) => c.remove());
  colocarCapas(cont);
}

/* ================= Panel izquierdo: diapositivas y asignación ================= */
function renderPanel() {
  const panel = $("#panel");
  if (!S.pid || S.pres?.tipo !== "pptx") { panel.innerHTML = ""; return; }
  const lista = ordenadas();
  const opciones = (sel) => `<option value="">Sin asignar</option>` + S.permitidos
    .map((p) => `<option value="${esc(p.id)}" ${p.id === sel ? "selected" : ""}>${esc(p.nombre || p.id)}</option>`).join("");
  const mias = lista.filter(esMia).length;
  panel.innerHTML = `
    ${esAdmin() ? `<form id="form-rango" class="form-rango">
      <strong>Asignar diapositivas</strong>
      <div class="fila"><label>De <input name="de" type="number" min="1" max="${lista.length}" value="1"></label>
      <label>a <input name="a" type="number" min="1" max="${lista.length}" value="${lista.length}"></label></div>
      <select name="persona" required>${opciones("")}</select>
      <button class="btn chico primario">Asignar</button>
      <div class="meta">¿No aparece alguien? Agrégalo en “Personas”.</div>
    </form>` : `<p class="meta">Tienes ${mias} diapositiva(s) asignada(s). Las demás aparecen con 🔒.</p>`}
    <ol class="lista-diapos">${lista.map((d, i) => `
      <li class="${d.id === S.selId ? "sel" : ""} ${puedeEditar(d) ? "" : "bloq"}" data-sel="${d.id}">
        <span class="num">${i + 1}</span>
        <span class="quien">${esc(d.ownerNombre || nombreDe(d.ownerEmail))}${d.duplicada ? " <em>(agregada)</em>" : ""}</span>
        ${esAdmin() ? `<select data-asignar="${d.id}" title="Responsable">${opciones(d.ownerEmail)}</select>` : (puedeEditar(d) ? "✏️" : "🔒")}
      </li>`).join("")}
    </ol>`;
  panel.querySelectorAll("[data-sel]").forEach((li) => (li.onclick = (e) => { if (e.target.tagName !== "SELECT") seleccionar(li.dataset.sel); }));
  panel.querySelectorAll("[data-asignar]").forEach((s) => (s.onchange = () => asignar([s.dataset.asignar], s.value)));
  const f = panel.querySelector("#form-rango");
  if (f) f.onsubmit = (e) => {
    e.preventDefault();
    const de = Math.max(1, +f.de.value), a = Math.min(lista.length, +f.a.value);
    if (de > a) return toast("El rango no es válido.");
    asignar(lista.slice(de - 1, a).map((d) => d.id), f.persona.value);
  };
}

async function asignar(ids, email) {
  const nombre = email ? (S.permitidos.find((p) => p.id === email)?.nombre || email) : "";
  const b = writeBatch(db);
  ids.forEach((id) => b.update(diapoRef(id), { ownerEmail: email, ownerNombre: nombre }));
  await b.commit();
  toast(email ? `${ids.length} diapositiva(s) asignada(s) a ${nombre}.` : "Diapositivas sin responsable.");
}

/* ================= Editor (panel derecho) ================= */
function renderEditor() {
  const ed = $("#editor");
  const d = S.diapos.find((x) => x.id === S.selId);
  if (!d) { ed.innerHTML = `<p class="meta">Haz clic en una diapositiva para verla. En las tuyas podrás editar textos y reemplazar imágenes por capturas.</p>`; return; }
  const num = ordenadas().findIndex((x) => x.id === d.id) + 1;
  const cab = `<h3>Diapositiva ${num}</h3><div class="meta">Responsable: ${esc(d.ownerNombre || nombreDe(d.ownerEmail))}${d.duplicada ? " · agregada" : ""}</div>`;
  if (!puedeEditar(d)) {
    ed.innerHTML = `${cab}<div class="bloqueado">🔒 Esta diapositiva le corresponde a <strong>${esc(d.ownerNombre || "otra persona")}</strong>. Solo su responsable o un administrador pueden editarla.</div>`;
    return;
  }
  const accionesDiapo = `
    <h4>Diapositiva</h4>
    <div class="fila-botones">
      <button class="btn primario" id="btn-reemplazar">✨ Reemplazar con datos nuevos</button>
      <button class="btn" id="btn-nueva-despues">✨ Nueva diapositiva después</button>
      <button class="btn" id="btn-duplicar">⧉ Duplicar</button>
      <button class="btn peligro" id="btn-eliminar-diapo">Eliminar</button>
    </div>
    <div class="ayuda">“Datos nuevos”: pega texto, cifras, una tabla de Excel o una captura; la IA lo ordena y se arma con el diseño de esta diapositiva.</div>
    ${esAdmin() ? `<div class="fila-botones"><button class="btn chico" id="btn-arriba">↑ Subir</button><button class="btn chico" id="btn-abajo">↓ Bajar</button></div>` : ""}`;
  const conectar = () => {
    $("#btn-reemplazar").onclick = () => abrirNueva("reemplazar", d);
    $("#btn-nueva-despues").onclick = () => abrirNueva("despues", d);
    $("#btn-duplicar").onclick = () => duplicar(d);
    $("#btn-eliminar-diapo").onclick = () => eliminarDiapo(d);
    const bAr = $("#btn-arriba"); if (bAr) bAr.onclick = () => mover(d, -1);
    const bAb = $("#btn-abajo"); if (bAb) bAb.onclick = () => mover(d, +1);
  };
  if (d.generada) {
    const c = d.contenido || {};
    ed.innerHTML = `${cab}<div class="detalle"><strong>Diapositiva creada con datos</strong>
      <div class="meta">Diseño: ${d.diseno?.modo === "layout" ? esc(S.layouts.find((l) => l.ruta === d.diseno.layout)?.nombre || "plantilla") : "igual que la diapositiva de referencia"} · Tipo: ${esc(c.layout || "")}</div>
      <p><strong>${esc(c.titulo)}</strong></p>
      <button class="btn primario" id="btn-editar-gen">Editar contenido</button></div>${accionesDiapo}`;
    $("#btn-editar-gen").onclick = () => abrirNueva("editar", d);
    conectar();
    return;
  }
  const formas = S.formas[d.base] || [];
  const f = formas.find((x) => x.id === S.selForma);
  const ediciones = d.ediciones || {};
  let detalle = `<div class="aviso">Haz clic en un <strong>texto</strong>, <strong>imagen</strong> o <strong>gráfica</strong> de la diapositiva (los recuadros punteados) o elígelo de la lista.</div>`;
  if (f) {
    const capId = ediciones.imagenes?.[f.id];
    const textoActual = ediciones.textos?.[f.id] ?? f.texto;
    detalle = `<div class="detalle">
      <strong>${etiquetaTipo(f.tipo)}</strong> <span class="meta">${esc(f.nombre)}</span>
      ${f.tipo === "texto" && !capId ? `
        <label>Texto</label>
        <textarea id="txt-forma">${esc(textoActual)}</textarea>
        <div class="ayuda">Cada línea es un párrafo. Se conserva la fuente, tamaño y color originales.</div>
        <button class="btn primario" id="btn-guardar-texto">Guardar texto</button>` : ""}
      ${f.caja ? `<div class="zona-captura" id="zona">
        <strong>${capId ? "Cambiar la captura" : "Reemplazar con una captura"}</strong><br>
        Pégala con Cmd+V / Ctrl+V, arrástrala aquí o
        <label class="enlace">elígela<input type="file" id="archivo-cap" accept="image/*" hidden></label>
        <div class="ayuda">Se ajusta dentro del mismo marco, sin deformarse.</div>
        <div class="estado" id="estado"></div>
      </div>` : `<div class="meta">Este elemento no tiene posición propia; solo se puede editar su texto.</div>`}
      ${(capId || ediciones.textos?.[f.id] !== undefined) ? `<button class="btn" id="btn-restaurar">Restaurar original</button>` : ""}
    </div>`;
  }
  ed.innerHTML = `${cab}${detalle}
    <h4>Elementos de la diapositiva</h4>
    <ul class="lista-formas">${formas.map((x) => {
      const editado = ediciones.textos?.[x.id] !== undefined || ediciones.imagenes?.[x.id];
      return `<li class="${x.id === S.selForma ? "sel" : ""}" data-forma="${esc(x.id)}">
        <span class="tipo ${x.tipo}">${etiquetaTipo(x.tipo)}</span>
        <span>${esc((x.tipo === "texto" ? (ediciones.textos?.[x.id] ?? x.texto) : x.nombre).slice(0, 60) || x.nombre)}</span>
        ${editado ? `<span class="editado">editado</span>` : ""}
      </li>`;
    }).join("") || `<li class="meta">Esta diapositiva no tiene elementos editables.</li>`}</ul>
    ${accionesDiapo}`;

  ed.querySelectorAll("[data-forma]").forEach((li) => (li.onclick = () => seleccionarForma(li.dataset.forma)));
  conectar();
  if (!f) return;
  const bT = $("#btn-guardar-texto");
  if (bT) bT.onclick = async () => {
    await updateDoc(diapoRef(d.id), { [`ediciones.textos.${f.id}`]: $("#txt-forma").value, actualizado: serverTimestamp(), actualizadoPor: S.email });
    toast("Texto guardado.");
  };
  const bR = $("#btn-restaurar");
  if (bR) bR.onclick = async () => {
    await updateDoc(diapoRef(d.id), {
      [`ediciones.textos.${f.id}`]: deleteField(), [`ediciones.imagenes.${f.id}`]: deleteField(),
      actualizado: serverTimestamp(), actualizadoPor: S.email,
    });
    toast("Elemento restaurado al original.");
  };
  const zona = $("#zona");
  if (zona) {
    $("#archivo-cap").onchange = (e) => e.target.files[0] && ponerCaptura(d, f, e.target.files[0]);
    zona.ondragover = (e) => { e.preventDefault(); zona.classList.add("arrastrando"); };
    zona.ondragleave = () => zona.classList.remove("arrastrando");
    zona.ondrop = (e) => {
      e.preventDefault(); zona.classList.remove("arrastrando");
      const file = [...e.dataTransfer.files].find((x) => x.type.startsWith("image/"));
      if (file) ponerCaptura(d, f, file);
    };
  }
}

document.addEventListener("paste", (e) => {
  if ($("#dlg-nueva").open) {
    const item = [...(e.clipboardData?.items || [])].find((i) => i.type.startsWith("image/"));
    if (item) { e.preventDefault(); ponerCapturaNueva(item.getAsFile()); }
    return;
  }
  const d = S.diapos.find((x) => x.id === S.selId);
  const f = d && (S.formas[d.base] || []).find((x) => x.id === S.selForma);
  if (!d || !f?.caja || !puedeEditar(d)) return;
  const item = [...(e.clipboardData?.items || [])].find((i) => i.type.startsWith("image/"));
  if (!item) return;
  e.preventDefault();
  ponerCaptura(d, f, item.getAsFile());
});

async function ponerCaptura(d, f, file) {
  const estado = (t) => { const el = $("#estado"); if (el) el.textContent = t; };
  if (!file.type.startsWith("image/")) return toast("El archivo debe ser una imagen.");
  try {
    estado("Preparando captura…");
    const { data, w, h } = await comprimir(file);
    estado("Guardando…");
    const cap = await addDoc(collection(db, "presentaciones", S.pid, "capturas"), {
      data, w, h, ownerEmail: S.email, diapo: d.id, creado: serverTimestamp(),
    });
    await updateDoc(diapoRef(d.id), {
      [`ediciones.imagenes.${f.id}`]: cap.id, [`ediciones.textos.${f.id}`]: deleteField(),
      actualizado: serverTimestamp(), actualizadoPor: S.email,
    });
    estado("");
    toast("Captura colocada en el marco del elemento.");
  } catch (e) {
    console.error(e); estado("");
    toast(e.message || "No se pudo guardar la captura.", 6000);
  }
}

// Reduce la captura para que quepa en Firestore (máx. ~900 KB) conservando buena calidad.
async function comprimir(file) {
  const img = await createImageBitmap(file);
  let ancho = Math.min(2000, img.width);
  for (let intento = 0; intento < 7; intento++) {
    const alto = Math.round(img.height * (ancho / img.width));
    const c = document.createElement("canvas");
    c.width = ancho; c.height = alto;
    const ctx = c.getContext("2d");
    ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, ancho, alto);
    ctx.drawImage(img, 0, 0, ancho, alto);
    for (const q of [0.9, 0.8, 0.65]) {
      const data = c.toDataURL("image/jpeg", q);
      if (data.length < 900000) return { data, w: img.width, h: img.height };
    }
    ancho = Math.round(ancho * 0.8);
  }
  throw new Error("La captura es demasiado grande. Recórtala un poco e intenta de nuevo.");
}

async function duplicar(d) {
  const lista = ordenadas();
  const i = lista.findIndex((x) => x.id === d.id);
  const sig = lista[i + 1];
  const orden = sig ? (d.orden + sig.orden) / 2 : d.orden + 1000;
  const nueva = await addDoc(collection(db, "presentaciones", S.pid, "diapos"), {
    orden, base: d.base, duplicada: !d.generada, duplicadaDe: d.id,
    ...(d.generada ? { generada: true, diseno: d.diseno, contenido: d.contenido } : {}),
    ownerEmail: d.ownerEmail || S.email, ownerNombre: d.ownerNombre || S.perfil.nombre,
    ediciones: { textos: { ...(d.ediciones?.textos || {}) }, imagenes: { ...(d.ediciones?.imagenes || {}) } },
    creado: serverTimestamp(), actualizadoPor: S.email,
  });
  S.selId = nueva.id; S.selForma = null;
  toast("Diapositiva agregada con el mismo formato. Ahora edita sus elementos.");
}

async function eliminarDiapo(d) {
  if (!confirm("¿Eliminar esta diapositiva? Se quitará del PowerPoint final.")) return;
  await deleteDoc(diapoRef(d.id));
  S.selId = null; S.selForma = null;
  toast("Diapositiva eliminada.");
}

async function mover(d, dir) {
  const lista = ordenadas();
  const i = lista.findIndex((x) => x.id === d.id);
  const otra = lista[i + dir];
  if (!otra) return;
  const b = writeBatch(db);
  b.update(diapoRef(d.id), { orden: otra.orden });
  b.update(diapoRef(otra.id), { orden: d.orden });
  await b.commit();
}

/* ================= Nueva diapositiva a partir de datos ================= */
const CAMPOS = { titulo: ["vinetas", "tabla", "kpis", "imagen"], vinetas: ["vinetas"], tabla: ["tabla"], kpis: ["kpis"], nota: ["vinetas", "tabla", "kpis", "imagen"] };
const lineas = (t) => t.split("\n").map((l) => l.trim()).filter(Boolean);
const celdas = (l) => (l.includes("\t") ? l.split("\t") : l.split("|")).map((x) => x.trim());

function abrirNueva(modo, d) {
  S.nueva = { modo, ref: d, captura: null };
  const f = $("#form-nueva");
  f.reset();
  $("#titulo-nueva").textContent = modo === "reemplazar" ? "Reemplazar diapositiva con datos nuevos"
    : modo === "despues" ? "Nueva diapositiva después de esta" : "Editar contenido";
  const layoutRef = S.layoutDe[d.base];
  f.diseno.innerHTML = `<option value="copia">Igual que la diapositiva seleccionada (fondo, franjas, logo, fuentes)</option>`
    + S.layouts.filter((l) => l.titulo || l.cuerpo).map((l) => `<option value="${esc(l.ruta)}">Diseño de la plantilla: ${esc(l.nombre)}${l.ruta === layoutRef ? " (el de esta diapositiva)" : ""}</option>`).join("");
  const c = modo === "editar" ? (d.contenido || {}) : {};
  f.diseno.value = modo === "editar" && d.diseno?.modo === "layout" ? d.diseno.layout : "copia";
  f.layout.value = c.layout || "vinetas";
  f.titulo.value = c.titulo || "";
  f.vinetas.value = (c.vinetas || []).join("\n");
  f.tabla.value = [c.tabla?.encabezados || [], ...filasDe(c.tabla)].filter((x) => x.length).map((x) => x.join(" | ")).join("\n");
  f.kpis.value = (c.kpis || []).map((k) => `${k.valor} | ${k.etiqueta}`).join("\n");
  f.nota.value = c.nota || "";
  if (c.capturaId && S.capturas[c.capturaId]) S.nueva.capturaId = c.capturaId;
  pintarCapturaNueva();
  mostrarCamposNueva();
  $("#paso-resultado").hidden = modo !== "editar";
  $("#estado-ia").textContent = "";
  $("#dlg-nueva").showModal();
}

function mostrarCamposNueva() {
  const f = $("#form-nueva");
  f.querySelectorAll("[data-campo]").forEach((el) => (el.hidden = !CAMPOS[el.dataset.campo].includes(f.layout.value)));
}
$("#form-nueva").layout.onchange = mostrarCamposNueva;
$("#btn-cancelar-nueva").onclick = () => $("#dlg-nueva").close();
$("#archivo-nueva").onchange = (e) => e.target.files[0] && ponerCapturaNueva(e.target.files[0]);

async function ponerCapturaNueva(file) {
  if (!file?.type.startsWith("image/")) return toast("El archivo debe ser una imagen.");
  try {
    S.nueva.captura = await comprimir(file);
    S.nueva.capturaId = null;
    pintarCapturaNueva();
  } catch (e) { toast(e.message); }
}
function pintarCapturaNueva() {
  const cap = S.nueva?.captura || (S.nueva?.capturaId && S.capturas[S.nueva.capturaId]);
  $("#vista-captura").innerHTML = cap ? `<img src="${cap.data}" alt=""><button type="button" class="btn chico" id="btn-quitar-cap">Quitar</button>` : "";
  const b = $("#btn-quitar-cap");
  if (b) b.onclick = () => { S.nueva.captura = null; S.nueva.capturaId = null; pintarCapturaNueva(); };
}

$("#btn-generar-ia").onclick = async () => {
  const f = $("#form-nueva");
  const texto = f.datos.value;
  const cap = S.nueva.captura || (S.nueva.capturaId && S.capturas[S.nueva.capturaId]);
  if (!texto.trim() && !cap) return toast("Pega tus datos o una captura primero.");
  const estado = $("#estado-ia");
  try {
    estado.textContent = "La IA está ordenando tus datos… (unos segundos)";
    $("#btn-generar-ia").disabled = true;
    const r = await generarContenido({
      texto, indicacion: f.indicacion.value.trim(),
      imagen: cap ? cap.data.split(",")[1] : null, mime: "image/jpeg",
    });
    const c = r.data.contenido;
    f.layout.value = ["tabla", "kpis", "vinetas"].includes(c.layout) ? c.layout : "vinetas";
    f.titulo.value = c.titulo || tituloActual(S.nueva.ref);
    f.vinetas.value = (c.vinetas || []).join("\n");
    f.tabla.value = [c.tabla?.encabezados || [], ...filasDe(c.tabla)].filter((x) => x.length).map((x) => x.join(" | ")).join("\n");
    f.kpis.value = (c.kpis || []).map((k) => `${k.valor} | ${k.etiqueta}`).join("\n");
    f.nota.value = c.nota || "";
    mostrarCamposNueva();
    $("#paso-resultado").hidden = false;
    estado.textContent = "Listo. Revisa y corrige lo que haga falta antes de crear la diapositiva.";
  } catch (e) {
    console.error(e);
    estado.textContent = "";
    toast(e.message || "La IA no pudo procesar los datos. Puedes llenarlo a mano.", 7000);
  } finally { $("#btn-generar-ia").disabled = false; }
};
$("#btn-manual").onclick = () => {
  const f = $("#form-nueva");
  if (!f.vinetas.value && f.datos.value) f.vinetas.value = f.datos.value;
  $("#paso-resultado").hidden = false; mostrarCamposNueva();
};

// Título actual de una diapositiva (para conservarlo cuando solo se pone una captura).
function tituloActual(d) {
  if (d.generada) return d.contenido?.titulo || "";
  const H = S.tamSlide.cy;
  const arriba = (S.formas[d.base] || []).filter((f) => f.tipo === "texto" && f.caja && f.caja.y < H * 0.35 && f.texto.trim().length >= 8);
  return (arriba.sort((a, b) => a.caja.y - b.caja.y)[0]?.texto || "").split("\n")[0];
}

$("#form-nueva").onsubmit = async (e) => {
  e.preventDefault();
  const f = e.target;
  const { modo, ref } = S.nueva;
  if ($("#paso-resultado").hidden) {
    const cap = S.nueva.captura || (S.nueva.capturaId && S.capturas[S.nueva.capturaId]);
    if (f.datos.value.trim()) {
      toast("Primero la IA ordena tus datos; revisa el resultado y vuelve a pulsar “Crear diapositiva”.");
      $("#btn-generar-ia").click();
      return;
    }
    if (!cap) return toast("Pega tus datos o una captura.");
    // Solo captura: se coloca como imagen en la zona de contenido, conservando el título actual.
    f.layout.value = "imagen";
    if (!f.titulo.value.trim()) f.titulo.value = tituloActual(ref);
  }
  const filas = lineas(f.tabla.value).map(celdas);
  const contenido = {
    layout: f.layout.value,
    titulo: f.titulo.value.trim(),
    vinetas: lineas(f.vinetas.value),
    tabla: { encabezados: filas[0] || [], filas: filas.slice(1).map((c) => ({ c })) },
    kpis: lineas(f.kpis.value).slice(0, 4).map((l) => { const [valor, ...r] = celdas(l); return { valor, etiqueta: r.join(" ") }; }),
    nota: f.nota.value.trim(),
    capturaId: null,
  };
  if (contenido.layout === "imagen") {
    if (S.nueva.captura) {
      const capDoc = await addDoc(collection(db, "presentaciones", S.pid, "capturas"), {
        ...S.nueva.captura, ownerEmail: S.email, creado: serverTimestamp(),
      });
      contenido.capturaId = capDoc.id;
    } else if (S.nueva.capturaId) contenido.capturaId = S.nueva.capturaId;
    else return toast("Para el tipo “Captura como imagen”, pega una captura.");
  }
  const diseno = f.diseno.value === "copia" ? { modo: "copia" } : { modo: "layout", layout: f.diseno.value };
  try {
    cargando("Creando diapositiva…");
    if (modo === "editar") {
      await updateDoc(diapoRef(ref.id), { contenido, diseno, actualizado: serverTimestamp(), actualizadoPor: S.email });
    } else {
      const lista = ordenadas();
      const i = lista.findIndex((x) => x.id === ref.id);
      const sig = lista[i + 1];
      const orden = modo === "reemplazar" ? ref.orden + 0.001 : (sig ? (ref.orden + sig.orden) / 2 : ref.orden + 1000);
      const nueva = await addDoc(collection(db, "presentaciones", S.pid, "diapos"), {
        orden, base: ref.base, generada: true, duplicada: false, duplicadaDe: ref.id, diseno, contenido,
        ownerEmail: ref.ownerEmail || S.email, ownerNombre: ref.ownerNombre || S.perfil.nombre,
        ediciones: { textos: {}, imagenes: {} }, creado: serverTimestamp(), actualizadoPor: S.email,
      });
      if (modo === "reemplazar") await deleteDoc(diapoRef(ref.id));
      S.selId = nueva.id; S.selForma = null;
    }
    $("#dlg-nueva").close();
    toast(modo === "reemplazar" ? "Diapositiva reemplazada con el diseño de la presentación." : "Diapositiva lista.");
  } catch (err) {
    console.error(err);
    toast(err.message || "No se pudo crear la diapositiva.", 6000);
  } finally { cargando(""); }
};

/* ================= Descargar ================= */
$("#btn-pptx").onclick = async () => {
  if (!S.original || S.pres?.tipo !== "pptx") return toast("Abre una presentación primero.");
  try {
    cargando("Generando PowerPoint…");
    const blob = await construirPptx({ final: true });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `${(S.pres.titulo || "presentacion").replace(/[\\/:*?"<>|]/g, "")}.pptx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  } catch (e) {
    console.error(e);
    toast("No se pudo generar el archivo: " + e.message, 6000);
  } finally { cargando(""); }
};

window.addEventListener("resize", () => programarRender());
