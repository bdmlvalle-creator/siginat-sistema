"use strict";
/* =========================================================
   Sistema de Gestión Médica Bomberil · v3.0
   Datos guardados en localStorage (prototipo académico).
   ========================================================= */

const STORAGE_KEY = "bomberos_db_v3";
const MAX_INTENTOS = 5;
const BLOQUEO_MS = 30000;
const LIMITE_FILAS = 200;

const TIPOS_INCIDENTE = [
    "Accidente de tránsito - moto", "Accidente de tránsito - vehículo", "Incendio", "Choque / colisión",
    "Colapso estructural / derrumbe", "Emergencia médica", "Otro"
];
const ZONAS = ["Centro", "La Concordia", "San Juan Bautista", "Pedro María Morantes", "Francisco Romero Lobo", "Otra"];
const TIPOS_SANGRE = ["", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"];

const ROLES = {
    admin:      { nombre: "Administrador", modulos: ["inicio", "admision", "historias", "signos", "minutas", "movilidad", "insumos", "reportes", "usuarios", "configuracion"] },
    medico:     { nombre: "Médico",        modulos: ["inicio", "admision", "historias", "signos", "minutas", "movilidad", "insumos", "reportes", "configuracion"] },
    enfermero:  { nombre: "Enfermería",    modulos: ["inicio", "admision", "historias", "signos", "minutas", "insumos", "configuracion"] },
    paramedico: { nombre: "Paramédico",    modulos: ["inicio", "admision", "historias", "signos", "movilidad", "configuracion"] }
};

/* Rangos de referencia (adultos). Apoyo, no sustituye criterio médico. */
const PARAMS = {
    sistolica:  { label: "PA sistólica",       unidad: "mmHg",  min: 30, max: 300,  crit: v => v < 80 || v >= 180, alerta: v => v < 90 || v >= 140 },
    diastolica: { label: "PA diastólica",      unidad: "mmHg",  min: 20, max: 200,  crit: v => v < 50 || v >= 120, alerta: v => v < 60 || v >= 90 },
    fc:         { label: "Frec. cardíaca",     unidad: "lpm",   min: 20, max: 300,  crit: v => v < 40 || v >= 150, alerta: v => v < 60 || v > 100 },
    fr:         { label: "Frec. respiratoria", unidad: "rpm",   min: 4,  max: 80,   crit: v => v < 8 || v >= 30,   alerta: v => v < 12 || v > 20 },
    temp:       { label: "Temperatura",        unidad: "°C",    min: 25, max: 45,   crit: v => v < 35 || v >= 40,  alerta: v => v < 36 || v >= 37.5 },
    spo2:       { label: "SpO₂",               unidad: "%",     min: 40, max: 100,  crit: v => v < 90,             alerta: v => v < 95 },
    glicemia:   { label: "Glicemia",           unidad: "mg/dL", min: 10, max: 1000, crit: v => v < 54 || v >= 400, alerta: v => v < 70 || v >= 180 }
};
const COLOR_NIVEL = { normal: "#178a43", alerta: "#d39a12", critico: "#e0242b" };
const COLORES_TORTA = ["#1e4a8a", "#e0242b", "#e8c778", "#178a43", "#9b59b6", "#f39c12", "#34495e"];

/* ===================== UTILIDADES ===================== */
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ahoraISO = () => new Date().toISOString();
const fmtFecha = iso => new Date(iso).toLocaleDateString("es-ES");
const fmtFH = iso => new Date(iso).toLocaleString("es-ES", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" });
function hoyLocal() { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); }
function inicioDelDia() { const d = new Date(); d.setHours(0, 0, 0, 0); return d; }
function edad(nac) {
    if (!nac) return "—";
    const n = new Date(nac), h = new Date();
    let e = h.getFullYear() - n.getFullYear();
    const m = h.getMonth() - n.getMonth();
    if (m < 0 || (m === 0 && h.getDate() < n.getDate())) e--;
    return isNaN(e) ? "—" : e + " años";
}
function llenarSelect(id, lista, placeholder) {
    const el = $(id);
    el.innerHTML = (placeholder !== undefined ? `<option value="">${esc(placeholder)}</option>` : "") +
        lista.map(x => `<option>${esc(x)}</option>`).join("");
}
function llenarTabla(id, filas, cols, vacio) {
    $(id).innerHTML = filas.length ? filas.join("") : `<tr><td colspan="${cols}" class="vacio">${esc(vacio)}</td></tr>`;
}
function pieTabla(id, mostradas, total) {
    const el = $(id);
    if (!el) return;
    el.style.display = total > mostradas ? "block" : "none";
    el.textContent = `Mostrando los últimos ${mostradas} de ${total} registros. Use el buscador o los reportes para ver el resto.`;
}
function descargarArchivo(nombre, contenido, mime) {
    const blob = new Blob([contenido], { type: mime });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = nombre;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}
function celdaCSV(v) {
    let s = String(v ?? "");
    if (/^[=+\-@]/.test(s)) s = "'" + s;           // evita inyección de fórmulas en Excel
    return '"' + s.replace(/"/g, '""') + '"';
}
function exportarCSV(nombre, encabezados, filas) {
    const lineas = [encabezados, ...filas].map(f => f.map(celdaCSV).join(";"));
    descargarArchivo(nombre, "\ufeff" + lineas.join("\r\n"), "text/csv;charset=utf-8");
}
function imprimirHTML(titulo, cuerpo) {
    const w = window.open("", "_blank");
    if (!w) { toast("El navegador bloqueó la ventana de impresión. Permita las ventanas emergentes.", "error"); return; }
    w.document.write(`<html><head><meta charset="UTF-8"><title>${esc(titulo)}</title>
        <style>body{font-family:Arial,sans-serif;padding:30px;color:#22314a}
        h1{color:#0c1f3f;font-size:17px;margin:0}h2{font-size:14px;color:#0c1f3f;margin:18px 0 6px}
        .enc{border-bottom:3px solid #e0242b;padding-bottom:8px;margin-bottom:14px}.enc p{margin:4px 0 0;font-size:12px;color:#555}
        table{width:100%;border-collapse:collapse;margin-top:8px}td,th{padding:6px 5px;border-bottom:1px solid #ddd;font-size:12.5px;text-align:left;vertical-align:top}
        td:first-child{font-weight:700;width:190px}.tabla-datos td:first-child{width:auto;font-weight:400}
        .alerta{border:2px solid #e0242b;background:#fff1f1;padding:10px 12px;margin:10px 0;font-size:13px}
        img{max-width:240px;margin-top:12px;border-radius:6px}.firma{margin-top:50px;display:flex;gap:60px}.firma div{border-top:1px solid #333;padding-top:4px;width:220px;font-size:12px}</style></head>
        <body><div class="enc"><h1>CUERPO DE BOMBEROS TÁCHIRA · ÁREA MÉDICA</h1>
        <p>San Cristóbal · ${esc(titulo)} · Emitido: ${esc(fmtFH(ahoraISO()))} por ${esc(sesion ? sesion.nombre : "—")}</p></div>${cuerpo}</body></html>`);
    w.document.close();
    setTimeout(() => { w.focus(); w.print(); }, 400);
}
const filasDatos = pares => "<table>" + pares.map(([k, v]) => `<tr><td>${esc(k)}</td><td>${esc(v || "—")}</td></tr>`).join("") + "</table>";

/* ===================== TOASTS Y MODAL ===================== */
function toast(mensaje, tipo = "ok") {
    const t = document.createElement("div");
    t.className = "toast " + tipo;
    const ico = document.createElement("b");
    ico.textContent = tipo === "error" ? "⚠️" : "✅";
    const sp = document.createElement("span");
    sp.textContent = mensaje;
    t.append(ico, sp);
    $("toasts").appendChild(t);
    setTimeout(() => { t.classList.add("saliendo"); setTimeout(() => t.remove(), 350); }, tipo === "error" ? 6500 : 3800);
}
function abrirModal(html) {
    $("modalContenido").innerHTML = '<button class="cerrar-modal" onclick="cerrarModal()" aria-label="Cerrar">✖</button>' + html;
    $("modalOverlay").classList.add("activo");
}
function cerrarModal() { $("modalOverlay").classList.remove("activo"); }
$("modalOverlay").addEventListener("click", e => { if (e.target.id === "modalOverlay") cerrarModal(); });
document.addEventListener("keydown", e => { if (e.key === "Escape") cerrarModal(); });

/* ===================== BASE DE DATOS LOCAL ===================== */
function dbVacia() {
    return {
        version: 3,
        contadores: { paciente: 0, signos: 0, minuta: 0, traslado: 0, insumo: 3, usuario: 0 },
        pacientes: [], historias: [], signos: [], minutas: [], traslados: [],
        inventario: [
            { id: 1, nombre: "Gasas estériles", categoria: "Material de curación", cantidad: 30, unidad: "Paquetes", minimo: 10 },
            { id: 2, nombre: "Vendas", categoria: "Vendajes", cantidad: 4, unidad: "Unidades", minimo: 10 },
            { id: 3, nombre: "Guantes desechables", categoria: "Protección personal", cantidad: 0, unidad: "Cajas", minimo: 5 }
        ],
        movimientos: [], usuarios: [], bitacora: []
    };
}
function cargarDB() {
    try {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) return Object.assign(dbVacia(), JSON.parse(raw));
    } catch (e) { console.error("No se pudo leer la base de datos local", e); }
    return dbVacia();
}
let db = cargarDB();
function guardarDB() {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(db)); return true; }
    catch (e) {
        console.error(e);
        toast("No se pudo guardar: el almacenamiento del navegador está lleno. Descargue un respaldo en Configuración.", "error");
        return false;
    }
}

/* ===================== SEGURIDAD: HASH, SESIÓN, AUDITORÍA ===================== */
async function hashClave(t) {
    if (window.crypto && crypto.subtle) {
        const b = await crypto.subtle.digest("SHA-256", new TextEncoder().encode("bomberos::" + t));
        return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, "0")).join("");
    }
    let h = 0;                                      // respaldo si el navegador no ofrece crypto.subtle
    for (const c of "bomberos::" + t) { h = ((h << 5) - h + c.charCodeAt(0)) | 0; }
    return "f" + h;
}
async function sembrarUsuarios() {
    if (db.usuarios.length) return;
    const base = [
        ["admin", "Administrador del sistema", "admin", "12345"],
        ["medico", "Médico de guardia", "medico", "medico123"],
        ["enfermero", "Enfermero de guardia", "enfermero", "enfermero123"],
        ["paramedico", "Paramédico de guardia", "paramedico", "paramedico123"]
    ];
    for (const [usuario, nombre, rol, clave] of base) {
        db.usuarios.push({ id: ++db.contadores.usuario, usuario, nombre, rol, hash: await hashClave(clave), activo: true, creado: ahoraISO(), debeCambiar: true });
    }
    guardarDB();
}
let sesion = null;
const puede = m => !!sesion && ROLES[sesion.rol].modulos.includes(m);

function auditar(accion, detalle = "") {
    db.bitacora.unshift({ fecha: ahoraISO(), usuario: sesion ? sesion.usuario : "(sin sesión)", rol: sesion ? sesion.rol : "-", accion, detalle });
    if (db.bitacora.length > 2000) db.bitacora.length = 2000;
    guardarDB();
}

let intentos = 0, bloqueadoHasta = 0;
$("formLogin").addEventListener("submit", async e => {
    e.preventDefault();
    const ahora = Date.now();
    if (ahora < bloqueadoHasta) {
        $("errorLogin").textContent = "⏳ Demasiados intentos. Espere " + Math.ceil((bloqueadoHasta - ahora) / 1000) + " s.";
        return;
    }
    const usuario = $("usuarioLogin").value.trim().toLowerCase();
    const h = await hashClave($("claveLogin").value);
    const u = db.usuarios.find(x => x.usuario === usuario);
    if (u && u.activo && u.hash === h) {
        intentos = 0;
        iniciarSesion(u);
    } else {
        intentos++;
        auditar("Inicio de sesión fallido", "usuario intentado: " + usuario);
        if (intentos >= MAX_INTENTOS) { bloqueadoHasta = Date.now() + BLOQUEO_MS; intentos = 0; }
        $("errorLogin").textContent = "❌ Usuario o contraseña incorrectos.";
    }
});

function iniciarSesion(u) {
    sesion = { usuario: u.usuario, nombre: u.nombre, rol: u.rol };
    $("login").style.display = "none";
    $("sistema").style.display = "block";
    $("nombreUsuario").textContent = u.nombre;
    $("rolUsuario").textContent = ROLES[u.rol].nombre;
    $("avatarUsuario").textContent = u.nombre.charAt(0).toUpperCase();
    $("errorLogin").textContent = "";
    aplicarPermisos();
    auditar("Inicio de sesión");
    refrescarTodo();
    mostrar("inicio");
    lanzarConfeti();
    toast("¡Bienvenido, " + u.nombre + "!");
    if (u.debeCambiar) setTimeout(() => toast("Su contraseña es provisional. Cámbiela en Configuración.", "error"), 1200);
}
function cerrarSesion() {
    if (sesion) auditar("Cierre de sesión");
    sesion = null;
    fichaActual = null;
    $("sistema").style.display = "none";
    $("login").style.display = "flex";
    $("formLogin").reset();
    cerrarModal();
}
function aplicarPermisos() {
    document.querySelectorAll("[data-modulo]").forEach(el => { el.style.display = puede(el.dataset.modulo) ? "" : "none"; });
    document.querySelectorAll("[data-solo-admin]").forEach(el => { el.style.display = sesion.rol === "admin" ? "" : "none"; });
}

/* ===================== NAVEGACIÓN ===================== */
function mostrar(id) {
    if (!puede(id)) { toast("No tiene permiso para acceder a este módulo.", "error"); return; }
    document.querySelectorAll(".pagina").forEach(p => p.classList.toggle("activa", p.id === id));
    document.querySelectorAll(".menu button[data-modulo]").forEach(b => b.classList.toggle("activo", b.dataset.modulo === id));
    const alEntrar = {
        inicio: actualizarInicio, admision: dibujarPacientes,
        historias: renderFicha, signos: () => { actualizarListasPacientes(); dibujarSignos(); dibujarEvolucion(); },
        minutas: () => { actualizarListasPacientes(); prepararMinuta(); dibujarMinutas(); },
        movilidad: () => { actualizarListasPacientes(); dibujarTraslados(); },
        insumos: () => { dibujarInventario(); dibujarMovimientos(); },
        reportes: dibujarReporte, usuarios: () => { dibujarUsuarios(); dibujarBitacora(); }
    };
    if (alEntrar[id]) alEntrar[id]();
    window.scrollTo(0, 0);
}
function refrescarTodo() {
    actualizarListasPacientes(); dibujarPacientes(); dibujarInventario(); dibujarMovimientos();
    dibujarTraslados(); dibujarSignos(); dibujarMinutas(); actualizarEstadisticas(); actualizarInicio();
}

/* ===================== APARIENCIA: CONFETI, RELOJ, TEMA ===================== */
function lanzarConfeti() {
    const colores = ["#e0242b", "#e8c778", "#1e4a8a", "#22c55e", "#f5f5f5"];
    for (let i = 0; i < 60; i++) {
        const c = document.createElement("div");
        c.className = "confeti";
        c.style.left = Math.random() * 100 + "vw";
        c.style.background = colores[Math.floor(Math.random() * colores.length)];
        c.style.animationDuration = 2.2 + Math.random() * 2 + "s";
        c.style.animationDelay = Math.random() * .8 + "s";
        c.style.borderRadius = Math.random() > .5 ? "50%" : "2px";
        document.body.appendChild(c);
        setTimeout(() => c.remove(), 5500);
    }
}
function actualizarReloj() {
    const ahora = new Date();
    $("horaViva").textContent = ahora.toLocaleTimeString("es-ES", { hour: "2-digit", minute: "2-digit", hour12: true });
    $("fechaViva").textContent = ahora.toLocaleDateString("es-ES", { weekday: "long", day: "numeric", month: "long" });
}
setInterval(actualizarReloj, 1000);
actualizarReloj();

function cambiarTema() {
    document.body.classList.toggle("oscuro");
    const oscuro = document.body.classList.contains("oscuro");
    $("btnTema").textContent = oscuro ? "☀️" : "🌙";
    localStorage.setItem("tema", oscuro ? "oscuro" : "claro");
}
if (localStorage.getItem("tema") === "oscuro") {
    document.body.classList.add("oscuro");
    $("btnTema").textContent = "☀️";
}
function animarContador(el, valorFinal) {
    if (!el) return;
    const inicio = parseInt(el.textContent) || 0;
    if (inicio === valorFinal) { el.textContent = valorFinal; return; }
    const t0 = performance.now();
    (function paso(t) {
        const p = Math.min((t - t0) / 600, 1);
        el.textContent = Math.round(inicio + (valorFinal - inicio) * (1 - Math.pow(1 - p, 3)));
        if (p < 1) requestAnimationFrame(paso);
    })(t0);
}

/* ===================== PACIENTES (helpers) ===================== */
function pacientesUnicos() {
    const m = new Map();
    db.pacientes.forEach(p => m.set(p.cedula, { cedula: p.cedula, nombre: p.nombre }));
    return [...m.values()];
}
function resolverPaciente(texto) {
    const t = String(texto || "").trim().toLowerCase();
    if (!t) return null;
    return pacientesUnicos().find(p => `${p.nombre} - ${p.cedula}`.toLowerCase() === t || p.cedula.toLowerCase() === t) || null;
}
function actualizarListasPacientes() {
    const opciones = pacientesUnicos().map(p => `<option value="${esc(p.nombre + " - " + p.cedula)}">`).join("");
    ["listaPacientes", "listaPacientesSignos", "listaPacientesMinuta"].forEach(id => { $(id).innerHTML = opciones; });
}
function buscarPacientes(q) {
    q = q.trim().toLowerCase();
    if (!q) return [];
    return pacientesUnicos().filter(p => p.cedula.toLowerCase().includes(q) || p.nombre.toLowerCase().includes(q)).slice(0, 8);
}
function renderResultados(q, contId) {
    const cont = $(contId);
    if (!q.trim()) { cont.innerHTML = ""; return; }
    const res = buscarPacientes(q);
    cont.innerHTML = res.length ? res.map(p => {
        const h = db.historias.find(x => x.cedula === p.cedula);
        const flag = h && (h.alergias || h.condiciones) ? '<span class="v v-critico">⚠ datos críticos</span>' : "";
        return `<button type="button" class="resultado-pac" data-ficha="${esc(p.cedula)}"><span><strong>${esc(p.nombre)}</strong> · ${esc(p.cedula)}</span>${flag}</button>`;
    }).join("") : '<p class="sin-datos">No se encontraron pacientes. Regístrelo primero en Gestión de admisión.</p>';
}
function alertaCriticaHTML(cedula) {
    const h = db.historias.find(x => x.cedula === cedula);
    if (!h || !(h.alergias || h.condiciones)) return "";
    const partes = [];
    if (h.alergias) partes.push(`<strong>Alergias:</strong> ${esc(h.alergias)}`);
    if (h.condiciones) partes.push(`<strong>Condiciones críticas:</strong> ${esc(h.condiciones)}`);
    if (h.tipoSangre) partes.push(`<strong>Tipo de sangre:</strong> ${esc(h.tipoSangre)}`);
    return `<div class="alerta-critica">🚨 <strong>ATENCIÓN — datos críticos del paciente</strong><br>${partes.join("<br>")}</div>`;
}

/* ===================== ADMISIÓN ===================== */
let fotoCasoActual = null;
function comprimirImagen(file, maxLado = 800, calidad = .7) {
    return new Promise((res, rej) => {
        const r = new FileReader();
        r.onerror = rej;
        r.onload = () => {
            const img = new Image();
            img.onerror = rej;
            img.onload = () => {
                const factor = Math.min(1, maxLado / Math.max(img.width, img.height));
                const c = document.createElement("canvas");
                c.width = Math.round(img.width * factor);
                c.height = Math.round(img.height * factor);
                c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
                res(c.toDataURL("image/jpeg", calidad));
            };
            img.src = r.result;
        };
        r.readAsDataURL(file);
    });
}
async function previsualizarFoto(e) {
    const archivo = e.target.files[0];
    if (!archivo) return;
    if (!archivo.type.startsWith("image/")) { toast("Seleccione un archivo de imagen.", "error"); e.target.value = ""; return; }
    try {
        fotoCasoActual = await comprimirImagen(archivo);
        const img = $("previewFoto");
        img.src = fotoCasoActual;
        img.style.display = "block";
    } catch (err) { toast("No se pudo procesar la imagen.", "error"); }
}
function limpiarFoto() {
    fotoCasoActual = null;
    const img = $("previewFoto");
    img.style.display = "none";
    img.removeAttribute("src");
}
$("cedula").addEventListener("input", () => {
    const ced = $("cedula").value.trim();
    const previas = db.pacientes.filter(p => p.cedula === ced).length;
    $("alertaAdmision").innerHTML = alertaCriticaHTML(ced) +
        (previas ? `<div class="aviso">Paciente con <b>${previas}</b> consulta(s) previa(s). Puede revisar su historia en <b>Historias clínicas</b>.</div>` : "");
});

$("formPaciente").addEventListener("submit", e => {
    e.preventDefault();
    const p = {
        id: ++db.contadores.paciente,
        creado: ahoraISO(),
        nombre: $("nombres").value.trim() + " " + $("apellidos").value.trim(),
        cedula: $("cedula").value.trim(),
        nacimiento: $("fechaNac").value,
        telefono: $("telefono").value.trim(),
        genero: $("genero").value,
        direccion: $("direccion").value.trim(),
        tipo: $("tipoIncidente").value,
        zona: $("zona").value,
        motivo: $("motivo").value.trim(),
        foto: fotoCasoActual,
        registradoPor: sesion.usuario
    };
    db.pacientes.push(p);
    if (!guardarDB()) { db.pacientes.pop(); db.contadores.paciente--; return; }
    auditar("Registro de paciente", `ID ${p.id} · cédula ${p.cedula} · ${p.tipo}`);
    const critico = alertaCriticaHTML(p.cedula);
    e.target.reset();
    limpiarFoto();
    $("alertaAdmision").innerHTML = "";
    refrescarTodo();
    toast("Paciente registrado correctamente");
    if (critico) toast("⚠️ Este paciente tiene alergias o condiciones críticas registradas. Revise su historia.", "error");
});

function dibujarPacientes() {
    const q = ($("buscarPaciente").value || "").toLowerCase().trim();
    const lista = [...db.pacientes].reverse().filter(p => !q || p.nombre.toLowerCase().includes(q) || p.cedula.toLowerCase().includes(q) || (p.tipo || "").toLowerCase().includes(q));
    const vista = lista.slice(0, LIMITE_FILAS);
    llenarTabla("tablaPacientes", vista.map(p => `<tr>
        <td>${p.id}</td><td>${fmtFecha(p.creado)}</td><td>${esc(p.nombre)}</td><td>${esc(p.cedula)}</td>
        <td><span class="chip">${esc(p.tipo || "—")}</span></td><td>${esc(p.motivo)}</td>
        <td class="acciones">
            <button class="boton gris chico" title="Imprimir ficha" onclick="imprimirFicha(${p.id})">🖨</button>
            <button class="boton dorado chico" title="Generar nota de prensa" onclick="generarNotaPrensa(${p.id})">📰</button>
            <button class="boton azul chico" title="Ver historia clínica" data-ficha="${esc(p.cedula)}">📋</button>
        </td></tr>`), 7, "Sin pacientes registrados aún.");
    pieTabla("pieTablaPacientes", vista.length, lista.length);
}

function imprimirFicha(id) {
    const p = db.pacientes.find(x => x.id === id);
    if (!p) return;
    auditar("Impresión de ficha", `paciente ID ${p.id}`);
    imprimirHTML("Ficha de atención médica #" + p.id,
        alertaCriticaHTML(p.cedula).replace(/class="alerta-critica"/, 'class="alerta"') +
        filasDatos([["Fecha", fmtFH(p.creado)], ["Paciente", p.nombre], ["Cédula", p.cedula], ["Fecha de nacimiento", p.nacimiento ? fmtFecha(p.nacimiento) : ""],
        ["Teléfono", p.telefono], ["Sexo", p.genero], ["Dirección", p.direccion], ["Zona", p.zona], ["Tipo de incidente", p.tipo],
        ["Motivo de consulta", p.motivo], ["Registrado por", p.registradoPor]]) +
        (p.foto ? `<img src="${esc(p.foto)}" alt="Foto del caso">` : "") +
        '<div class="firma"><div>Firma del paciente / familiar</div><div>Firma del personal de salud</div></div>');
}

/* ----- Nota de prensa ----- */
function textoNota(p) {
    return `CUERPO DE BOMBEROS TÁCHIRA — ÁREA MÉDICA
San Cristóbal, ${fmtFecha(p.creado)}

Efectivos del Cuerpo de Bomberos del estado Táchira atendieron una emergencia correspondiente a ${p.tipo || "un incidente"}${p.zona ? " en el sector " + p.zona : ""}, donde se brindó atención médica prehospitalaria a la persona involucrada.

Según el reporte del área médica: ${p.motivo}

El personal actuante realizó la valoración correspondiente y las acciones necesarias según el protocolo institucional.

Nota generada por el Sistema de Gestión Médica Bomberil para su difusión digital.`;
}
function generarNotaPrensa(id) {
    const p = db.pacientes.find(x => x.id === id);
    if (!p) return;
    abrirModal(`<h3>📰 Nota de prensa</h3>
        <p class="sub-modal">Caso #${p.id}. La nota no incluye datos de identidad del paciente. Revise y edite el texto, y verifique que la foto pueda difundirse, antes de enviarla.</p>
        ${p.foto ? `<img class="nota-foto" src="${esc(p.foto)}" alt="Foto del caso">` : ""}
        <textarea class="nota-texto" id="textoNota">${esc(textoNota(p))}</textarea>
        <div class="botones sin-linea">
            <button class="boton azul" onclick="copiarNota()">📋 Copiar texto</button>
            <button class="boton gris" onclick="descargarNota(${p.id})">💾 Descargar .txt</button>
            <button class="boton rojo" onclick="cerrarModal()">Cerrar</button>
        </div>`);
    auditar("Nota de prensa generada", `caso #${p.id}`);
}
function copiarNota() {
    const t = $("textoNota").value;
    (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject())
        .then(() => toast("Texto de la nota copiado"))
        .catch(() => { $("textoNota").select(); toast("Seleccione el texto y cópielo con Ctrl+C.", "error"); });
}
function descargarNota(id) { descargarArchivo(`nota_prensa_caso_${id}.txt`, $("textoNota").value, "text/plain;charset=utf-8"); }

/* ===================== HISTORIAS CLÍNICAS ===================== */
let fichaActual = null;
document.addEventListener("click", e => {
    const f = e.target.closest("[data-ficha]");
    if (f) { abrirFicha(f.dataset.ficha); return; }
    const s = e.target.closest("[data-signos]");
    if (s) irASignos(s.dataset.signos);
});
function abrirFicha(cedula) {
    if (!puede("historias")) { toast("No tiene permiso para consultar historias.", "error"); return; }
    fichaActual = cedula;
    ["buscarHistoria", "buscarRapido"].forEach(id => { $(id).value = ""; });
    ["resultadosHistoria", "resultadosRapido"].forEach(id => { $(id).innerHTML = ""; });
    mostrar("historias");
    auditar("Consulta de historia clínica", "cédula " + cedula);
}
function irASignos(cedula) {
    const p = pacientesUnicos().find(x => x.cedula === cedula);
    mostrar("signos");
    if (p) $("pacienteSignos").value = `${p.nombre} - ${p.cedula}`;
}
function nivel(k, v) {
    if (v === null || v === undefined || v === "" || isNaN(v)) return null;
    const p = PARAMS[k];
    return p.crit(v) ? "critico" : p.alerta(v) ? "alerta" : "normal";
}
function chipsSignos(s) {
    return Object.keys(PARAMS).filter(k => nivel(k, s[k])).map(k =>
        `<span class="v v-${nivel(k, s[k])}" title="${esc(PARAMS[k].label)}">${esc(PARAMS[k].label)}: ${s[k]} ${PARAMS[k].unidad}</span>`).join(" ");
}
function renderFicha() {
    const cont = $("fichaHistoria");
    const consultas = fichaActual ? db.pacientes.filter(p => p.cedula === fichaActual).reverse() : [];
    if (!consultas.length) { cont.innerHTML = ""; return; }
    const ult = consultas[0];
    const h = db.historias.find(x => x.cedula === fichaActual) || {};
    const signos = db.signos.filter(s => s.cedula === fichaActual).reverse();
    const editable = sesion.rol !== "paramedico";
    const critico = alertaCriticaHTML(fichaActual) ||
        '<div class="alerta-neutra">No hay alergias ni condiciones críticas registradas. Esto no garantiza que no existan: confirme con el paciente o sus familiares.</div>';
    const optSangre = TIPOS_SANGRE.map(t => `<option value="${esc(t)}"${h.tipoSangre === t ? " selected" : ""}>${t || "No registrado"}</option>`).join("");
    const campoTxt = (name, label, rows = 2) => `<div class="campo completo"><label>${label}</label><textarea name="${name}" rows="${rows}">${esc(h[name] || "")}</textarea></div>`;

    cont.innerHTML = `
    <div class="tarjeta">
        <div class="tarjeta-titulo">Ficha del paciente</div>
        <div class="tarjeta-contenido">
            <h3 class="ficha-nombre">${esc(ult.nombre)}</h3>
            ${critico}
            <div class="ficha-datos">
                <div><small>Cédula</small>${esc(ult.cedula)}</div>
                <div><small>Edad</small>${esc(edad(ult.nacimiento))}</div>
                <div><small>Sexo</small>${esc(ult.genero || "—")}</div>
                <div><small>Teléfono</small>${esc(ult.telefono || "—")}</div>
                <div><small>Dirección</small>${esc(ult.direccion || "—")}</div>
                <div><small>Tipo de sangre</small>${esc(h.tipoSangre || "No registrado")}</div>
            </div>
            <div class="no-imprimir">
                <button class="boton azul chico" data-signos="${esc(fichaActual)}">❤️ Registrar signos vitales</button>
                <button class="boton gris chico" onclick="imprimirHistoria()">🖨 Imprimir historia</button>
            </div>
            ${signos.length ? `<h3 class="subtitulo-seccion">Últimos signos vitales (${fmtFH(signos[0].fecha)})</h3><div>${chipsSignos(signos[0])}</div>` : ""}
        </div>
    </div>

    <div class="tarjeta">
        <div class="tarjeta-titulo">Datos clínicos y antecedentes</div>
        <div class="tarjeta-contenido">
            <form id="formHistoria">
                <fieldset ${editable ? "" : "disabled"}>
                    <div class="formulario">
                        <div class="campo"><label>Tipo de sangre</label><select name="tipoSangre">${optSangre}</select></div>
                        <div class="campo"><label>Contacto de emergencia (nombre)</label><input name="contacto" value="${esc(h.contacto || "")}"></div>
                        <div class="campo"><label>Teléfono del contacto</label><input name="contactoTel" value="${esc(h.contactoTel || "")}"></div>
                        <div class="campo"></div>
                        ${campoTxt("alergias", "🚨 Alergias (medicamentos, alimentos, látex, otras)")}
                        ${campoTxt("condiciones", "🚨 Condiciones críticas (diabetes, hipertensión, epilepsia, anticoagulantes, marcapasos...)")}
                        ${campoTxt("medicacion", "Medicación actual")}
                        ${campoTxt("antPersonales", "Antecedentes personales (cirugías, enfermedades previas)", 3)}
                        ${campoTxt("antFamiliares", "Antecedentes familiares", 3)}
                    </div>
                </fieldset>
                ${editable
                    ? `<p class="ayuda" style="margin-top:12px">${h.actualizado ? "Última actualización: " + esc(fmtFH(h.actualizado)) + " por " + esc(h.actualizadoPor) + "." : "Aún no se han registrado datos clínicos."} Cada cambio queda en la bitácora.</p>
                       <div class="botones"><button class="boton rojo">💾 Guardar historia clínica</button></div>`
                    : '<p class="ayuda" style="margin-top:12px">Su rol permite consultar la historia, pero no modificarla.</p>'}
            </form>
        </div>
    </div>

    <div class="tarjeta">
        <div class="tarjeta-titulo">Consultas anteriores (${consultas.length})</div>
        <div class="tabla-contenedor"><table>
            <thead><tr><th>ID</th><th>Fecha</th><th>Tipo</th><th>Motivo</th></tr></thead>
            <tbody>${consultas.map(c => `<tr><td>${c.id}</td><td>${fmtFH(c.creado)}</td><td><span class="chip">${esc(c.tipo || "—")}</span></td><td>${esc(c.motivo)}</td></tr>`).join("")}</tbody>
        </table></div>
    </div>

    <div class="tarjeta">
        <div class="tarjeta-titulo">Historial de signos vitales (${signos.length})</div>
        <div class="tabla-contenedor"><table>
            <thead><tr><th>Fecha y hora</th><th>Valores</th><th>Conciencia</th></tr></thead>
            <tbody>${signos.length ? signos.slice(0, 15).map(s => `<tr><td>${fmtFH(s.fecha)}</td><td>${chipsSignos(s)}</td><td>${esc(s.avpu || "—")}</td></tr>`).join("") : '<tr><td colspan="3" class="vacio">Sin tomas registradas.</td></tr>'}</tbody>
        </table></div>
    </div>`;
}
$("fichaHistoria").addEventListener("submit", e => {
    if (e.target.id !== "formHistoria") return;
    e.preventDefault();
    if (sesion.rol === "paramedico" || !fichaActual) return;
    const f = e.target.elements;
    const datos = {
        cedula: fichaActual, tipoSangre: f.tipoSangre.value, contacto: f.contacto.value.trim(), contactoTel: f.contactoTel.value.trim(),
        alergias: f.alergias.value.trim(), condiciones: f.condiciones.value.trim(), medicacion: f.medicacion.value.trim(),
        antPersonales: f.antPersonales.value.trim(), antFamiliares: f.antFamiliares.value.trim(),
        actualizado: ahoraISO(), actualizadoPor: sesion.usuario
    };
    const i = db.historias.findIndex(x => x.cedula === fichaActual);
    if (i >= 0) db.historias[i] = datos; else db.historias.push(datos);
    if (!guardarDB()) return;
    auditar("Actualización de historia clínica", "cédula " + fichaActual);
    toast("Historia clínica guardada");
    renderFicha();
});
function imprimirHistoria() {
    const consultas = db.pacientes.filter(p => p.cedula === fichaActual).reverse();
    if (!consultas.length) return;
    const ult = consultas[0], h = db.historias.find(x => x.cedula === fichaActual) || {};
    const signos = db.signos.filter(s => s.cedula === fichaActual).reverse().slice(0, 10);
    auditar("Impresión de historia clínica", "cédula " + fichaActual);
    imprimirHTML("Historia clínica · " + ult.nombre,
        alertaCriticaHTML(fichaActual).replace(/class="alerta-critica"/, 'class="alerta"') +
        filasDatos([["Paciente", ult.nombre], ["Cédula", ult.cedula], ["Edad", edad(ult.nacimiento)], ["Sexo", ult.genero], ["Teléfono", ult.telefono],
        ["Dirección", ult.direccion], ["Tipo de sangre", h.tipoSangre], ["Contacto de emergencia", [h.contacto, h.contactoTel].filter(Boolean).join(" · ")],
        ["Alergias", h.alergias], ["Condiciones críticas", h.condiciones], ["Medicación actual", h.medicacion],
        ["Antecedentes personales", h.antPersonales], ["Antecedentes familiares", h.antFamiliares]]) +
        "<h2>Consultas</h2><table class='tabla-datos'>" + consultas.map(c => `<tr><td>${esc(fmtFH(c.creado))}</td><td>${esc(c.tipo || "")}</td><td>${esc(c.motivo)}</td></tr>`).join("") + "</table>" +
        "<h2>Últimos signos vitales</h2><table class='tabla-datos'>" + (signos.map(s => `<tr><td>${esc(fmtFH(s.fecha))}</td><td>${Object.keys(PARAMS).filter(k => nivel(k, s[k])).map(k => esc(PARAMS[k].label + ": " + s[k] + " " + PARAMS[k].unidad)).join(" · ")}</td></tr>`).join("") || "<tr><td>Sin tomas registradas</td></tr>") + "</table>");
}

/* ===================== SIGNOS VITALES ===================== */
$("formSignos").addEventListener("submit", e => {
    e.preventDefault();
    const pac = resolverPaciente($("pacienteSignos").value);
    if (!pac) { toast("Elija un paciente registrado en admisión (use la lista desplegable).", "error"); return; }
    const val = {};
    let alguno = false;
    for (const k of Object.keys(PARAMS)) {
        const raw = $("sv_" + k).value;
        if (raw === "") { val[k] = null; continue; }
        const n = Number(raw);
        if (isNaN(n) || n < PARAMS[k].min || n > PARAMS[k].max) {
            toast(`${PARAMS[k].label}: valor fuera de lo posible (${PARAMS[k].min}–${PARAMS[k].max} ${PARAMS[k].unidad}). Revise el dato.`, "error");
            return;
        }
        val[k] = n; alguno = true;
    }
    if (!alguno) { toast("Ingrese al menos un signo vital.", "error"); return; }
    const criticos = Object.keys(PARAMS).filter(k => nivel(k, val[k]) === "critico");
    const alertas = Object.keys(PARAMS).filter(k => nivel(k, val[k]) === "alerta");
    const reg = Object.assign({
        id: ++db.contadores.signos, cedula: pac.cedula, nombre: pac.nombre, fecha: ahoraISO(),
        avpu: $("avpu").value, obs: $("obsSignos").value.trim(), registradoPor: sesion.usuario, criticos
    }, val);
    db.signos.push(reg);
    if (!guardarDB()) { db.signos.pop(); db.contadores.signos--; return; }
    auditar(criticos.length ? "ALERTA CRÍTICA · signos vitales" : "Registro de signos vitales",
        `${pac.nombre} (${pac.cedula})` + (criticos.length ? " · críticos: " + criticos.map(k => `${PARAMS[k].label} ${val[k]}`).join(", ") : ""));
    $("formSignos").reset();
    if (criticos.length) {
        $("alertaSignos").innerHTML = `<div class="alerta-critica">🚨 <strong>VALORES CRÍTICOS — ${esc(pac.nombre)}</strong><br>
            ${criticos.map(k => `${esc(PARAMS[k].label)}: <b>${val[k]} ${PARAMS[k].unidad}</b>`).join(" · ")}<br>
            Notifique de inmediato al médico de guardia. ${alertaCriticaHTML(pac.cedula) ? "<br>Revise alergias y condiciones críticas en su historia." : ""}</div>`;
        toast("🚨 Valores críticos en " + pac.nombre + ": " + criticos.map(k => PARAMS[k].label).join(", "), "error");
    } else {
        $("alertaSignos").innerHTML = "";
        alertas.length ? toast("Valores fuera de rango: " + alertas.map(k => PARAMS[k].label).join(", "), "error") : toast("Signos vitales registrados");
    }
    dibujarSignos(); dibujarEvolucion(); actualizarEstadisticas(); actualizarInicio();
});
function dibujarSignos() {
    const q = ($("filtroSignos").value || "").toLowerCase().trim();
    const lista = [...db.signos].reverse().filter(s => !q || s.nombre.toLowerCase().includes(q) || s.cedula.toLowerCase().includes(q));
    const vista = lista.slice(0, LIMITE_FILAS);
    llenarTabla("tablaSignos", vista.map(s => `<tr><td>${fmtFH(s.fecha)}</td><td>${esc(s.nombre)}<br><small>${esc(s.cedula)}</small></td>
        <td>${chipsSignos(s)}${s.obs ? `<br><small>${esc(s.obs)}</small>` : ""}</td><td>${esc(s.avpu || "—")}</td><td>${esc(s.registradoPor)}</td></tr>`), 5, "Sin tomas de signos vitales registradas.");
    pieTabla("pieTablaSignos", vista.length, lista.length);
}
function dibujarEvolucion() {
    const cont = $("graficaEvolucion");
    const pac = resolverPaciente($("pacienteEvolucion").value);
    const k = $("paramEvolucion").value;
    if (!pac) { cont.innerHTML = '<p class="sin-datos">Seleccione un paciente para ver su evolución.</p>'; return; }
    const datos = db.signos.filter(s => s.cedula === pac.cedula && s[k] !== null && s[k] !== undefined).slice(-12);
    if (datos.length < 2) { cont.innerHTML = '<p class="sin-datos">Se necesitan al menos 2 tomas de este parámetro para graficar.</p>'; return; }
    const W = 620, H = 230, mx = 50, my = 28;
    const vals = datos.map(d => d[k]);
    let min = Math.min(...vals), max = Math.max(...vals);
    if (min === max) { min -= 1; max += 1; }
    const pad = (max - min) * .15; min -= pad; max += pad;
    const x = i => mx + i * (W - mx - 20) / (datos.length - 1);
    const y = v => H - my - ((v - min) / (max - min)) * (H - 2 * my);
    const dec = k === "temp" ? 1 : 0;
    const puntos = datos.map((d, i) => `${x(i).toFixed(1)},${y(d[k]).toFixed(1)}`).join(" ");
    const circulos = datos.map((d, i) => `<circle cx="${x(i).toFixed(1)}" cy="${y(d[k]).toFixed(1)}" r="5" fill="${COLOR_NIVEL[nivel(k, d[k])]}"><title>${esc(fmtFH(d.fecha))}: ${d[k]} ${PARAMS[k].unidad}</title></circle>
        <text x="${x(i).toFixed(1)}" y="${(y(d[k]) - 9).toFixed(1)}" font-size="10" text-anchor="middle" fill="currentColor">${d[k]}</text>
        <text x="${x(i).toFixed(1)}" y="${H - 8}" font-size="9" text-anchor="middle" fill="currentColor">${esc(new Date(d.fecha).toLocaleDateString("es-ES", { day: "2-digit", month: "2-digit" }))}</text>`).join("");
    cont.innerHTML = `<svg class="grafica-evolucion" viewBox="0 0 ${W} ${H}" role="img" aria-label="Evolución de ${esc(PARAMS[k].label)}">
        <line x1="${mx}" y1="${my / 2}" x2="${mx}" y2="${H - my}" stroke="currentColor" opacity=".3"/>
        <line x1="${mx}" y1="${H - my}" x2="${W - 10}" y2="${H - my}" stroke="currentColor" opacity=".3"/>
        <text x="${mx - 6}" y="${y(max - pad) + 4}" font-size="10" text-anchor="end" fill="currentColor">${(max - pad).toFixed(dec)}</text>
        <text x="${mx - 6}" y="${y(min + pad) + 4}" font-size="10" text-anchor="end" fill="currentColor">${(min + pad).toFixed(dec)}</text>
        <polyline points="${puntos}" fill="none" stroke="#1e4a8a" stroke-width="2.5"/>${circulos}</svg>
        <p class="ayuda">${esc(PARAMS[k].label)} (${PARAMS[k].unidad}) · últimas ${datos.length} tomas. Verde: normal · Amarillo: fuera de rango · Rojo: crítico.</p>`;
}

/* ===================== INSUMOS (núcleo) ===================== */
function obtenerEstado(i) {
    if (i.cantidad === 0) return "Agotado";
    if (i.cantidad <= i.minimo) return "Existencia baja";
    return "Disponible";
}
function registrarMovimiento(insumo, tipo, cantidad, detalle = "") {
    insumo.cantidad += tipo === "Entrada" ? cantidad : -cantidad;
    db.movimientos.unshift({ fecha: ahoraISO(), insumo: insumo.nombre, insumoId: insumo.id, tipo, cantidad, responsable: sesion.nombre, detalle });
    if (db.movimientos.length > 3000) db.movimientos.length = 3000;
}
function notificarInsumo(i) {
    const e = obtenerEstado(i);
    if (e !== "Disponible") toast(`⚠️ "${i.nombre}" quedó en estado: ${e}. Notifique el pedido.`, "error");
}
function dibujarAlertasInsumos() {
    const criticos = db.inventario.filter(i => i.cantidad <= i.minimo);
    const html = criticos.length ? `<div class="aviso critico"><strong>⚠️ Insumos a reabastecer:</strong>
        ${criticos.map(i => `${esc(i.nombre)} (${obtenerEstado(i)})`).join(", ")}. Notifique el pedido a la central de abastecimiento.</div>` : "";
    ["alertaInsumos", "alertaInsumosInicio"].forEach(id => { $(id).innerHTML = html; });
}
function dibujarInventario() {
    const filtro = ($("buscarInsumo").value || "").toLowerCase().trim();
    const lista = db.inventario.filter(i => !filtro || i.nombre.toLowerCase().includes(filtro) || i.categoria.toLowerCase().includes(filtro));
    llenarTabla("tablaInsumos", lista.map(i => {
        const est = obtenerEstado(i);
        const clase = est === "Agotado" ? "agotado" : est === "Existencia baja" ? "bajo" : "disponible";
        return `<tr><td>${i.id}</td><td>${esc(i.nombre)}</td><td>${esc(i.categoria)}</td><td>${i.cantidad}</td><td>${esc(i.unidad)}</td><td>${i.minimo}</td>
            <td><span class="estado ${clase}">${est}</span></td></tr>`;
    }), 7, "No se encontraron insumos.");
    dibujarAlertasInsumos();
    actualizarEstadisticas();
    llenarSelectInsumosMinuta();
}
function dibujarMovimientos() {
    const vista = db.movimientos.slice(0, LIMITE_FILAS);
    llenarTabla("tablaMovimientos", vista.map(m => `<tr><td>${fmtFH(m.fecha)}</td><td>${esc(m.insumo)}</td><td>${esc(m.tipo)}</td><td>${m.cantidad}</td><td>${esc(m.responsable)}</td><td>${esc(m.detalle || "—")}</td></tr>`),
        6, "Sin movimientos registrados aún.");
    pieTabla("pieTablaMovimientos", vista.length, db.movimientos.length);
}
$("formInsumo").addEventListener("submit", e => {
    e.preventDefault();
    const nombre = $("nombreInsumo").value.trim();
    const categoria = $("categoria").value;
    const cantidad = parseInt($("cantidad").value);
    const unidad = $("unidad").value;
    const minimo = parseInt($("minimo").value);
    const tipo = $("movimiento").value === "entrada" ? "Entrada" : "Salida";
    if (!(cantidad > 0) || !(minimo >= 0)) { toast("Revise la cantidad y la existencia mínima.", "error"); return; }

    let insumo = db.inventario.find(i => i.nombre.toLowerCase() === nombre.toLowerCase() && i.unidad === unidad);
    if (!insumo && tipo === "Salida") { toast("El insumo no existe en el inventario.", "error"); return; }
    if (insumo && tipo === "Salida" && cantidad > insumo.cantidad) { toast("No hay suficiente existencia para realizar esta salida.", "error"); return; }

    if (!insumo) {
        insumo = { id: ++db.contadores.insumo, nombre, categoria, cantidad: 0, unidad, minimo };
        db.inventario.push(insumo);
    } else if (tipo === "Entrada") insumo.minimo = minimo;
    registrarMovimiento(insumo, tipo, cantidad, "Registro manual");
    if (!guardarDB()) return;
    auditar("Movimiento de inventario", `${tipo} · ${insumo.nombre} · ${cantidad} ${insumo.unidad}`);
    dibujarInventario(); dibujarMovimientos(); actualizarInicio();
    e.target.reset();
    $("minimo").value = 5;
    toast("Movimiento de inventario registrado");
    notificarInsumo(insumo);
});

/* ===================== MINUTAS DE ENFERMERÍA ===================== */
function prepararMinuta() {
    if (!$("fechaMinuta").value) $("fechaMinuta").value = hoyLocal();
    if (!$("responsableMinuta").value && sesion) $("responsableMinuta").value = sesion.nombre;
}
function llenarSelectInsumosMinuta() {
    const sel = $("insumoMinuta");
    const actual = sel.value;
    sel.innerHTML = '<option value="">Ninguno</option>' + db.inventario.filter(i => i.cantidad > 0)
        .map(i => `<option value="${i.id}">${esc(i.nombre)} (${i.cantidad} ${esc(i.unidad)})</option>`).join("");
    sel.value = actual;
}
$("formMinuta").addEventListener("submit", e => {
    e.preventDefault();
    const insumoId = Number($("insumoMinuta").value) || null;
    const cant = parseInt($("cantInsumoMinuta").value) || 0;
    let insumo = null;
    if (insumoId) {
        insumo = db.inventario.find(i => i.id === insumoId);
        if (!insumo) { toast("El insumo seleccionado ya no existe.", "error"); return; }
        if (cant < 1) { toast("Indique la cantidad de insumo utilizada.", "error"); return; }
        if (cant > insumo.cantidad) { toast(`Solo hay ${insumo.cantidad} ${insumo.unidad} de ${insumo.nombre}.`, "error"); return; }
    }
    const txtPac = $("pacienteMinuta").value.trim();
    const pac = resolverPaciente(txtPac);
    const m = {
        id: ++db.contadores.minuta, creado: ahoraISO(), fecha: $("fechaMinuta").value, turno: $("turnoMinuta").value,
        responsable: $("responsableMinuta").value.trim(), paciente: pac ? `${pac.nombre} - ${pac.cedula}` : txtPac, cedula: pac ? pac.cedula : "",
        procedimientos: $("procMinuta").value.trim(), novedades: $("novedadesMinuta").value.trim(),
        insumo: insumo ? `${insumo.nombre} × ${cant} ${insumo.unidad}` : "", registradoPor: sesion.usuario
    };
    db.minutas.push(m);
    if (insumo) registrarMovimiento(insumo, "Salida", cant, "Minuta #" + m.id);
    if (!guardarDB()) return;
    auditar("Registro de minuta", `#${m.id} · turno ${m.turno} · ${m.fecha}`);
    e.target.reset();
    prepararMinuta();
    dibujarMinutas(); dibujarInventario(); dibujarMovimientos(); actualizarInicio();
    toast("Minuta registrada correctamente");
    if (insumo) notificarInsumo(insumo);
});
function dibujarMinutas() {
    const turno = $("filtroTurnoMinuta").value, fecha = $("filtroFechaMinuta").value;
    const lista = [...db.minutas].reverse().filter(m => (!turno || m.turno === turno) && (!fecha || m.fecha === fecha));
    const vista = lista.slice(0, LIMITE_FILAS);
    llenarTabla("tablaMinutas", vista.map(m => `<tr><td>${m.id}</td><td>${esc(m.fecha)}</td><td><span class="chip">${esc(m.turno)}</span></td><td>${esc(m.responsable)}</td>
        <td>${esc(m.paciente || "—")}</td><td>${esc(m.procedimientos.length > 90 ? m.procedimientos.slice(0, 90) + "…" : m.procedimientos)}</td>
        <td class="acciones"><button class="boton azul chico" title="Ver minuta" onclick="verMinuta(${m.id})">👁</button>
        <button class="boton gris chico" title="Imprimir minuta" onclick="imprimirMinuta(${m.id})">🖨</button></td></tr>`), 7, "Sin minutas registradas.");
    pieTabla("pieTablaMinutas", vista.length, lista.length);
}
function verMinuta(id) {
    const m = db.minutas.find(x => x.id === id);
    if (!m) return;
    abrirModal(`<h3>📝 Minuta #${m.id}</h3><div class="detalle-modal">
        <p><b>Fecha:</b> ${esc(m.fecha)} · <b>Turno:</b> ${esc(m.turno)}</p><p><b>Responsable:</b> ${esc(m.responsable)}</p>
        <p><b>Paciente:</b> ${esc(m.paciente || "—")}</p><p><b>Procedimientos:</b>\n${esc(m.procedimientos)}</p>
        <p><b>Novedades:</b>\n${esc(m.novedades || "—")}</p><p><b>Insumo utilizado:</b> ${esc(m.insumo || "—")}</p>
        <p><b>Registrada:</b> ${esc(fmtFH(m.creado))} por ${esc(m.registradoPor)}</p></div>`);
}
function imprimirMinuta(id) {
    const m = db.minutas.find(x => x.id === id);
    if (!m) return;
    auditar("Impresión de minuta", "#" + m.id);
    imprimirHTML("Minuta de enfermería #" + m.id, filasDatos([["Fecha", m.fecha], ["Turno", m.turno], ["Personal responsable", m.responsable],
        ["Paciente atendido", m.paciente], ["Procedimientos realizados", m.procedimientos], ["Novedades de la guardia", m.novedades],
        ["Insumo utilizado", m.insumo], ["Registrada", fmtFH(m.creado)]]) + '<div class="firma"><div>Firma del enfermero/a</div><div>Firma del médico / jefe de guardia</div></div>');
}

/* ===================== TRASLADOS ===================== */
$("formTraslado").addEventListener("submit", e => {
    e.preventDefault();
    const txt = $("pacienteTraslado").value.trim();
    const pac = resolverPaciente(txt);
    const t = {
        id: ++db.contadores.traslado, creado: ahoraISO(), paciente: pac ? `${pac.nombre} - ${pac.cedula}` : txt, cedula: pac ? pac.cedula : "",
        tipo: $("tipoTraslado").value, unidad: $("unidadTraslado").value.trim() || "—", estado: $("estadoTraslado").value,
        origen: $("origenTraslado").value.trim(), destino: $("destinoTraslado").value.trim(),
        observaciones: $("observacionesTraslado").value.trim(), registradoPor: sesion.usuario
    };
    db.traslados.push(t);
    if (!guardarDB()) { db.traslados.pop(); db.contadores.traslado--; return; }
    auditar("Registro de traslado", `#${t.id} · ${t.tipo} · ${t.origen} → ${t.destino}`);
    e.target.reset();
    dibujarTraslados(); actualizarEstadisticas();
    toast("Traslado registrado correctamente");
});
function dibujarTraslados() {
    const lista = [...db.traslados].reverse();
    const vista = lista.slice(0, LIMITE_FILAS);
    llenarTabla("tablaTraslados", vista.map(t => `<tr><td>${t.id}</td><td>${fmtFH(t.creado)}</td><td>${esc(t.paciente)}</td><td>${esc(t.tipo)}</td><td>${esc(t.unidad)}</td>
        <td>${esc(t.origen)} → ${esc(t.destino)}${t.observaciones ? `<br><small>${esc(t.observaciones)}</small>` : ""}</td>
        <td><span class="chip">${esc(t.estado)}</span></td>
        <td class="acciones">${t.estado === "En traslado" ? `<button class="boton azul chico" title="Marcar como completado" onclick="completarTraslado(${t.id})">✔</button> ` : ""}
        <button class="boton gris chico" title="Imprimir planilla" onclick="imprimirTraslado(${t.id})">🖨</button></td></tr>`), 8, "Sin traslados registrados aún.");
    pieTabla("pieTablaTraslados", vista.length, lista.length);
}
function completarTraslado(id) {
    const t = db.traslados.find(x => x.id === id);
    if (!t || t.estado !== "En traslado") return;
    t.estado = "Completado";
    if (!guardarDB()) return;
    auditar("Traslado completado", "#" + id);
    dibujarTraslados();
    toast("Traslado marcado como completado");
}
function imprimirTraslado(id) {
    const t = db.traslados.find(x => x.id === id);
    if (!t) return;
    auditar("Impresión de planilla de movilidad", "#" + id);
    imprimirHTML("Planilla de movilidad #" + t.id, filasDatos([["Fecha y hora", fmtFH(t.creado)], ["Paciente", t.paciente], ["Tipo de traslado", t.tipo],
        ["Unidad asignada", t.unidad], ["Origen", t.origen], ["Destino", t.destino], ["Estado", t.estado], ["Observaciones", t.observaciones],
        ["Registrado por", t.registradoPor]]) + '<div class="firma"><div>Firma del paramédico</div><div>Firma del receptor en destino</div></div>');
}

/* ===================== INICIO Y ESTADÍSTICAS ===================== */
function criticasRecientes() {
    const desde = Date.now() - 24 * 3600 * 1000;
    return db.signos.filter(s => s.criticos && s.criticos.length && new Date(s.fecha).getTime() >= desde).reverse();
}
function actualizarInicio() {
    const crit = criticasRecientes();
    $("alertasCriticasInicio").innerHTML = crit.length ? `<div class="alerta-critica">🚨 <strong>Alertas críticas de las últimas 24 horas</strong><br>` +
        crit.slice(0, 5).map(s => `${esc(fmtFH(s.fecha))} · <a href="#" data-ficha="${esc(s.cedula)}" onclick="return false">${esc(s.nombre)}</a>: ${s.criticos.map(k => `${esc(PARAMS[k].label)} ${s[k]} ${PARAMS[k].unidad}`).join(", ")}`).join("<br>") + "</div>" : "";
    actualizarEstadisticas();
}
function actualizarEstadisticas() {
    const bajos = db.inventario.filter(i => i.cantidad <= i.minimo).length;
    const unidades = db.inventario.reduce((t, i) => t + i.cantidad, 0);
    const hoy = inicioDelDia();
    animarContador($("cantidadPacientes"), pacientesUnicos().length);
    animarContador($("consultasHoy"), db.pacientes.filter(p => new Date(p.creado) >= hoy).length);
    animarContador($("criticas24h"), criticasRecientes().length);
    animarContador($("cantidadAlertas"), bajos);
    animarContador($("totalTipos"), db.inventario.length);
    animarContador($("totalUnidades"), unidades);
    animarContador($("totalBajos"), bajos);
    $("reporteTipos").textContent = db.inventario.length;
    $("reporteUnidades").textContent = unidades;
    $("reporteBajos").textContent = bajos;
}

/* ===================== REPORTES ===================== */
function desdeDe(periodo) {
    const n = new Date();
    const dias = { semanal: 7, mensual: 30, trimestral: 90, anual: 365 }[periodo];
    if (periodo === "diario") return inicioDelDia();
    if (dias) { n.setDate(n.getDate() - dias); return n; }
    return null;
}
const enRango = (iso, d) => !d || new Date(iso) >= d;
function datosReporte() {
    const periodo = $("periodoReporte").value, tipo = $("tipoReporte").value, d = desdeDe(periodo);
    return {
        periodo, tipo,
        pacientes: db.pacientes.filter(p => enRango(p.creado, d) && (!tipo || p.tipo === tipo)),
        traslados: db.traslados.filter(t => enRango(t.creado, d)),
        minutas: db.minutas.filter(m => enRango(m.creado, d)),
        signos: db.signos.filter(s => enRango(s.fecha, d)),
        salidas: db.movimientos.filter(m => m.tipo === "Salida" && enRango(m.fecha, d))
    };
}
function construirTorta(id, datos) {
    const cont = $(id);
    const entradas = Object.entries(datos).filter(([, v]) => v > 0);
    if (!entradas.length) { cont.innerHTML = '<p class="sin-datos">Sin datos suficientes para graficar.</p>'; return; }
    const total = entradas.reduce((s, [, v]) => s + v, 0);
    let acum = 0;
    const segs = entradas.map(([, v], i) => {
        const ini = acum / total * 360; acum += v;
        return `${COLORES_TORTA[i % COLORES_TORTA.length]} ${ini}deg ${acum / total * 360}deg`;
    });
    cont.innerHTML = `<div class="torta-wrap"><div class="torta" style="background:conic-gradient(${segs.join(",")})"></div>
        <div class="leyenda">${entradas.map(([k, v], i) => `<div><span class="punto" style="background:${COLORES_TORTA[i % COLORES_TORTA.length]}"></span>${esc(k)} (${v} · ${Math.round(v / total * 100)}%)</div>`).join("")}</div></div>`;
}
function construirBarras(id, datos) {
    const cont = $(id);
    const entradas = Object.entries(datos).sort((a, b) => b[1] - a[1]).slice(0, 8);
    if (!entradas.length) { cont.innerHTML = '<p class="sin-datos">Sin salidas de insumos en el período.</p>'; return; }
    const max = entradas[0][1];
    cont.innerHTML = entradas.map(([k, v]) => `<div class="barra-fila"><span>${esc(k)}</span><div class="barra"><span style="width:${Math.max(4, v / max * 100)}%"></span></div><b>${v}</b></div>`).join("");
}
function dibujarReporte() {
    const r = datosReporte();
    const nombres = { diario: "Diario (hoy)", semanal: "Semanal (7 días)", mensual: "Mensual (30 días)", trimestral: "Trimestral (90 días)", anual: "Anual (365 días)", todos: "Todos los registros" };
    $("cabeceraImpresion").innerHTML = `<h2>Reporte del Área Médica · Cuerpo de Bomberos Táchira</h2>
        <p>Período: <b>${esc(nombres[r.periodo])}</b>${r.tipo ? " · Tipo: <b>" + esc(r.tipo) + "</b>" : ""} · Generado: ${esc(fmtFH(ahoraISO()))} por ${esc(sesion ? sesion.nombre : "")}</p>`;
    $("repConsultas").textContent = r.pacientes.length;
    $("repTraslados").textContent = r.traslados.length;
    $("repMinutas").textContent = r.minutas.length;
    $("repCriticos").textContent = r.signos.filter(s => s.criticos && s.criticos.length).length;
    llenarTabla("tablaReporte", [...r.pacientes].reverse().map(p => `<tr><td>${p.id}</td><td>${fmtFecha(p.creado)}</td><td>${esc(p.nombre)}</td><td>${esc(p.cedula)}</td>
        <td>${esc(p.tipo || "—")}</td><td>${esc(p.zona || "—")}</td><td>${esc(p.motivo)}</td></tr>`), 7, "No hay registros para el filtro seleccionado.");
    const porTipo = {}, porZona = {}, porEstado = {}, porInsumo = {};
    r.pacientes.forEach(p => {
        const t = p.tipo || "Sin especificar", z = p.zona || "Sin especificar";
        porTipo[t] = (porTipo[t] || 0) + 1; porZona[z] = (porZona[z] || 0) + 1;
    });
    r.traslados.forEach(t => { porEstado[t.estado] = (porEstado[t.estado] || 0) + 1; });
    r.salidas.forEach(m => { porInsumo[m.insumo] = (porInsumo[m.insumo] || 0) + m.cantidad; });
    construirTorta("tortaTipo", porTipo); construirTorta("tortaZona", porZona);
    construirTorta("tortaTraslados", porEstado); construirBarras("barrasInsumos", porInsumo);
    actualizarEstadisticas();
}
function exportarReporteCSV() {
    const r = datosReporte();
    exportarCSV(`reporte_pacientes_${r.periodo}.csv`, ["ID", "Fecha", "Paciente", "Cédula", "Tipo de incidente", "Zona", "Motivo"],
        r.pacientes.map(p => [p.id, fmtFH(p.creado), p.nombre, p.cedula, p.tipo, p.zona, p.motivo]));
    auditar("Exportación de reporte (CSV)", `período ${r.periodo}`);
}

/* ===================== USUARIOS Y AUDITORÍA ===================== */
function dibujarUsuarios() {
    llenarTabla("tablaUsuarios", db.usuarios.map(u => `<tr><td>${esc(u.usuario)}</td><td>${esc(u.nombre)}</td><td><span class="chip">${esc(ROLES[u.rol]?.nombre || u.rol)}</span></td>
        <td><span class="estado ${u.activo ? "disponible" : "agotado"}">${u.activo ? "Activo" : "Inactivo"}</span></td>
        <td class="acciones"><button class="boton gris chico" title="Restablecer contraseña" onclick="restablecerClave(${u.id})">🔑</button>
        ${u.usuario === sesion.usuario ? "" : `<button class="boton ${u.activo ? "rojo" : "azul"} chico" title="${u.activo ? "Desactivar" : "Activar"}" onclick="alternarUsuario(${u.id})">${u.activo ? "⏸" : "▶"}</button>`}</td></tr>`), 5, "Sin usuarios.");
}
$("formUsuario").addEventListener("submit", async e => {
    e.preventDefault();
    if (sesion.rol !== "admin") return;
    const usuario = $("nuevoUsuario").value.trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,}$/.test(usuario)) { toast("El usuario debe tener 3 o más caracteres: letras, números, punto, guion.", "error"); return; }
    if (db.usuarios.some(u => u.usuario === usuario)) { toast("Ya existe un usuario con ese nombre.", "error"); return; }
    const clave = $("nuevaClave").value;
    if (clave.length < 6) { toast("La contraseña debe tener al menos 6 caracteres.", "error"); return; }
    db.usuarios.push({ id: ++db.contadores.usuario, usuario, nombre: $("nuevoNombre").value.trim(), rol: $("nuevoRol").value,
        hash: await hashClave(clave), activo: true, creado: ahoraISO(), debeCambiar: true });
    if (!guardarDB()) return;
    auditar("Creación de usuario", `${usuario} (${$("nuevoRol").value})`);
    e.target.reset();
    dibujarUsuarios(); dibujarBitacora();
    toast("Usuario creado. Deberá cambiar su contraseña al ingresar.");
});
async function restablecerClave(id) {
    const u = db.usuarios.find(x => x.id === id);
    if (!u || sesion.rol !== "admin") return;
    const nueva = prompt(`Nueva contraseña temporal para "${u.usuario}" (mínimo 6 caracteres):`);
    if (nueva === null) return;
    if (nueva.length < 6) { toast("La contraseña debe tener al menos 6 caracteres.", "error"); return; }
    u.hash = await hashClave(nueva);
    u.debeCambiar = true;
    guardarDB();
    auditar("Restablecimiento de contraseña", u.usuario);
    dibujarBitacora();
    toast("Contraseña restablecida");
}
function alternarUsuario(id) {
    const u = db.usuarios.find(x => x.id === id);
    if (!u || sesion.rol !== "admin" || u.usuario === sesion.usuario) return;
    if (u.activo && u.rol === "admin" && db.usuarios.filter(x => x.rol === "admin" && x.activo).length <= 1) {
        toast("Debe existir al menos un administrador activo.", "error"); return;
    }
    u.activo = !u.activo;
    guardarDB();
    auditar(u.activo ? "Usuario activado" : "Usuario desactivado", u.usuario);
    dibujarUsuarios(); dibujarBitacora();
}
function bitacoraFiltrada() {
    const q = ($("filtroBitacora").value || "").toLowerCase().trim();
    return db.bitacora.filter(b => !q || (b.usuario + " " + b.accion + " " + b.detalle).toLowerCase().includes(q));
}
function dibujarBitacora() {
    const lista = bitacoraFiltrada(), vista = lista.slice(0, LIMITE_FILAS);
    llenarTabla("tablaBitacora", vista.map(b => `<tr><td>${fmtFH(b.fecha)}</td><td>${esc(b.usuario)}</td><td>${esc(ROLES[b.rol]?.nombre || b.rol)}</td>
        <td>${b.accion.startsWith("ALERTA") ? `<b style="color:var(--rojo)">${esc(b.accion)}</b>` : esc(b.accion)}</td><td>${esc(b.detalle)}</td></tr>`), 5, "Sin registros en la bitácora.");
    $("pieBitacora").textContent = `Mostrando ${vista.length} de ${lista.length} registros (la bitácora guarda hasta 2000).`;
}
function exportarBitacoraCSV() {
    exportarCSV("bitacora_auditoria.csv", ["Fecha y hora", "Usuario", "Rol", "Acción", "Detalle"],
        bitacoraFiltrada().map(b => [fmtFH(b.fecha), b.usuario, b.rol, b.accion, b.detalle]));
    auditar("Exportación de bitácora (CSV)");
}

/* ===================== CONFIGURACIÓN: CONTRASEÑA Y RESPALDO ===================== */
$("formClave").addEventListener("submit", async e => {
    e.preventDefault();
    const u = db.usuarios.find(x => x.usuario === sesion.usuario);
    if (!u) return;
    if (await hashClave($("claveActual").value) !== u.hash) { toast("La contraseña actual no es correcta.", "error"); auditar("Cambio de contraseña fallido"); return; }
    if ($("claveNueva").value !== $("claveRepite").value) { toast("Las contraseñas nuevas no coinciden.", "error"); return; }
    if ($("claveNueva").value.length < 6) { toast("La contraseña debe tener al menos 6 caracteres.", "error"); return; }
    u.hash = await hashClave($("claveNueva").value);
    u.debeCambiar = false;
    guardarDB();
    auditar("Cambio de contraseña");
    e.target.reset();
    toast("Contraseña actualizada");
});
function exportarRespaldo() {
    if (sesion.rol !== "admin") return;
    descargarArchivo(`respaldo_bomberos_${hoyLocal()}.json`, JSON.stringify(db, null, 2), "application/json");
    auditar("Respaldo descargado");
    toast("Respaldo descargado. Guárdelo en un lugar seguro: contiene datos médicos.");
}
function importarRespaldo(ev) {
    const archivo = ev.target.files[0];
    ev.target.value = "";
    if (!archivo || sesion.rol !== "admin") return;
    const r = new FileReader();
    r.onload = () => {
        try {
            const d = JSON.parse(r.result);
            const listas = ["pacientes", "historias", "signos", "minutas", "traslados", "inventario", "movimientos", "usuarios", "bitacora"];
            if (!d || !d.contadores || listas.some(k => !Array.isArray(d[k])) || !d.usuarios.some(u => u.rol === "admin" && u.activo)) throw new Error("estructura");
            if (!confirm("Esto reemplazará TODOS los datos actuales por los del respaldo. ¿Desea continuar?")) return;
            db = Object.assign(dbVacia(), d);
            guardarDB();
            auditar("Respaldo restaurado", archivo.name);
            cerrarSesion();
            toast("Respaldo restaurado. Inicie sesión nuevamente.");
        } catch (err) { toast("El archivo no es un respaldo válido de este sistema.", "error"); }
    };
    r.readAsText(archivo);
}
async function restablecerSistema() {
    if (sesion.rol !== "admin") return;
    if (prompt('Se borrarán TODOS los datos (pacientes, historias, usuarios, etc.). Escriba BORRAR para confirmar:') !== "BORRAR") return;
    db = dbVacia();
    await sembrarUsuarios();
    cerrarSesion();
    toast("Datos borrados. Inicie sesión con las cuentas iniciales.");
}

/* ===================== INICIO DE LA APLICACIÓN ===================== */
(async function iniciar() {
    llenarSelect("tipoIncidente", TIPOS_INCIDENTE, "Seleccione");
    llenarSelect("zona", ZONAS, "Seleccione");
    llenarSelect("tipoReporte", TIPOS_INCIDENTE, "Todos");
    $("paramEvolucion").innerHTML = Object.keys(PARAMS).map(k => `<option value="${k}">${esc(PARAMS[k].label)}</option>`).join("");
    await sembrarUsuarios();
})();