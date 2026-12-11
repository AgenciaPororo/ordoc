/* ============================================================
   ORDOC — ERP de gestión de seguros (frontend único)
   Índice del archivo:
     1.  Sesión con cuentas de Ordoc (ordo-auth.js) y constantes
     2.  Utilidades (texto, fechas, IDs) y capa de datos (DB)
     3.  Navegación, modales, paginación y selectores
     3A. Exportación a Excel
     3B. Sistema de notificaciones y registro de actividad
     3C. Compañías
     3D. Comisiones mensuales
     3E. Agenda
     4.  Gestión de asegurados (etiquetas, filtro y selector compartido)
     5.  Gestión de pólizas (cobranza efectivo, botón "Pagó" e historial)
     5A. Premio mensual (historial de aumentos) y etiquetas de póliza
     6.  Carga masiva desde Excel
     7.  Siniestros
     7A. Soporte Ordoc (problemas, sugerencias y pedidos de plan)
     7B. Inicio: recordatorios y pedidos a compañías
     7C. Perfil del PAS y Mi carpeta
     7D. Comercial: venta cruzada (pestaña armada desde el script)
     8.  Helpers de formato y fechas (hoisted: usables en todo el archivo)
   Todos los datos se guardan en localStorage del navegador.
   ============================================================ */

// ==========================================
// 1. SESIÓN (las cuentas viven en ordo-auth.js; ver más abajo)
// ==========================================


const RAMOS_LISTA = [
    "Automotor",
    "Motovehículo",
    "Combinado familiar",
    "Integral de comercio",
    "Incendio",
    "Accidentes personales",
    "Seguro técnico",
    "Responsabilidad Civil",
    "ART",
    "Flota",
    "Seguro de vida",
    "Robo",
    "Vida Obligatorio",
    "Vida Colectivo",
    "Consorcio",
    "Casco - Embarcaciones"
];

// Códigos de ramo del reporte "Pólizas y Certificados Vigentes" de Sancor -> ramo del sistema
const SANCOR_RAMO_CODES = {
    "200": "Automotor",
    "600": "Accidentes personales",
    "1000": "Casco - Embarcaciones",
    "1400": "Seguro técnico",
    "1500": "Responsabilidad Civil",
    "1720": "Vida Obligatorio",
    "1730": "Vida Colectivo",
    "1800": "Combinado familiar",
    "2100": "Integral de comercio",
    "3100": "Motovehículo"
};

const SINIESTRO_ESTADOS = {
    CLEAS: { label: "Cleas", badge: "badge-info", closed: false },
    RECLAMO_TERCERO: { label: "Reclamo de tercero", badge: "badge-warn", closed: false },
    ABIERTO: { label: "Abierto", badge: "badge-manual", closed: false },
    PENDIENTE_PAGO: { label: "Pendiente de pago", badge: "badge-warn", closed: false },
    PENDIENTE_RECEPCION: { label: "Pendiente de recepción", badge: "badge-other-company", closed: false },
    CERRADO_RESUELTO: { label: "Cerrado resuelto", badge: "badge-auto", closed: true },
    CERRADO_RECHAZADO: { label: "Cerrado rechazado", badge: "badge-rejected", closed: true }
};

const MESES_NOMBRE = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
];

// ==========================================
// MODO OSCURO (se recuerda la elección en este navegador)
// ==========================================
function getSavedTheme() {
    try { return localStorage.getItem("mundopas_theme") === "dark" ? "dark" : "light"; } catch (e) { return "light"; }
}

function applyTheme(theme) {
    const t = theme === "dark" ? "dark" : "light";
    document.documentElement.setAttribute("data-theme", t);
    try { localStorage.setItem("mundopas_theme", t); } catch (e) { /* sin almacenamiento disponible */ }
    document.querySelectorAll(".js-theme-toggle").forEach(btn => {
        btn.innerHTML = t === "dark" ? '<i class="fa-solid fa-sun"></i>' : '<i class="fa-solid fa-moon"></i>';
        btn.title = t === "dark" ? "Pasar a modo claro" : "Pasar a modo oscuro";
        btn.setAttribute("aria-label", btn.title);
    });
}

function toggleTheme() {
    applyTheme(document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark");
}

applyTheme(getSavedTheme());

const loginForm = document.getElementById("login-form");
const loginScreen = document.getElementById("login-screen");
const appContainer = document.getElementById("app-container");
const loginError = document.getElementById("login-error");

// ---------- Cuentas de Ordoc (ordo-config.js + ordo-auth.js, en la misma carpeta que index.html) ----------
let ORDO_CUENTA = null;

function cargarScriptOrdo(src) {
    return new Promise((resolve, reject) => {
        const s = document.createElement("script");
        s.src = src;
        s.onload = resolve;
        s.onerror = () => reject(new Error(`Falta el archivo ${src} junto a index.html`));
        document.head.appendChild(s);
    });
}

// Busca los archivos compartidos en la carpeta de arriba (estructura con app/) o en la misma carpeta
async function cargarCompartidoOrdo(nombre) {
    try { await cargarScriptOrdo(`../${nombre}`); }
    catch { await cargarScriptOrdo(nombre); }
}

const ordoAuthListo = (async () => {
    if (!window.ORDO_CONFIG) await cargarCompartidoOrdo("ordo-config.js");
    if (!window.OrdoAuth) await cargarCompartidoOrdo("ordo-auth.js");
    await window.OrdoAuth.listo;
    return window.OrdoAuth;
})();

// Cada cuenta guarda sus datos aparte (claves "mp_..." del navegador), así dos productores
// que usan la misma compu no ven la cartera del otro.
function activarEspacioDeDatos(cuenta) {
    const proto = Storage.prototype;
    if (!proto.__ordoOriginal) {
        proto.__ordoOriginal = { get: proto.getItem, set: proto.setItem, rem: proto.removeItem };
    }
    const o = proto.__ordoOriginal;
    const ns = `ordo:${cuenta.id}:`;
    const clave = (store, k) => (store === window.localStorage && typeof k === "string" && k.startsWith("mp_")) ? ns + k : k;
    proto.getItem = function (k) { return o.get.call(this, clave(this, k)); };
    proto.setItem = function (k, v) { return o.set.call(this, clave(this, k), v); };
    proto.removeItem = function (k) { return o.rem.call(this, clave(this, k)); };

    // Los datos cargados antes de que existieran las cuentas pasan a la primera cuenta que entra en esta compu
    const MARCA = "ordo_datos_previos_asignados";
    if (!o.get.call(localStorage, MARCA)) {
        const todas = Object.keys(localStorage);
        const yaTieneDatos = todas.some(k => k.startsWith(ns));
        if (!yaTieneDatos) {
            todas.filter(k => k.startsWith("mp_")).forEach(k => o.set.call(localStorage, ns + k, o.get.call(localStorage, k)));
        }
        o.set.call(localStorage, MARCA, cuenta.mail || cuenta.id);
    }
}

function entrarConCuenta(cuenta) {
    ORDO_CUENTA = cuenta;
    activarEspacioDeDatos(cuenta);
    const nombre = [cuenta.nombre, cuenta.apellido].filter(Boolean).join(" ") || cuenta.mail;
    const userEl = document.getElementById("current-user");
    if (userEl) userEl.textContent = nombre;
    const tag = document.querySelector(".user-tag");
    if (tag && !document.getElementById("plan-actual-pill")) {
        const plan = (window.OrdoAuth && OrdoAuth.PLANES[cuenta.plan]) ? OrdoAuth.PLANES[cuenta.plan].nombre : cuenta.plan;
        tag.insertAdjacentHTML("beforeend", ` <span id="plan-actual-pill" class="plan-actual-pill" title="Tu plan de Ordoc">${escapeHtml(plan || "")}</span>`);
    }
    // Si el perfil no tiene mail, se completa con el de la cuenta
    try {
        const perfil = DB.getPasProfile();
        if (!perfil.mail && cuenta.mail && cuenta.mail.includes("@")) {
            perfil.mail = cuenta.mail;
            if (!perfil.matricula && cuenta.matricula) perfil.matricula = cuenta.matricula;
            DB.savePasProfile(perfil);
        }
    } catch (err) { console.error(err); }
    showApp();
    aplicarPlanEnInterfaz();
}

// Ajustes de la pantalla de ingreso: mail en vez de usuario, registro y recuperar contraseña
(function prepararPantallaIngreso() {
    const lblUser = document.querySelector('label[for="username"]');
    if (lblUser) lblUser.textContent = "Mail";
    const inpUser = document.getElementById("username");
    if (inpUser) { inpUser.placeholder = "tu@mail.com"; inpUser.autocomplete = "username"; }
    const inpPass = document.getElementById("password");
    if (inpPass) inpPass.autocomplete = "current-password";
    const btn = loginForm.querySelector('button[type="submit"]');
    if (btn) btn.textContent = "Ingresar";

    loginForm.insertAdjacentHTML("afterend", `
        <div class="login-extra">
            <button type="button" class="login-link" onclick="recuperarClaveOrdo()">¿Olvidaste tu contraseña?</button>
            <p>¿No tenés cuenta? <a id="lnk-registro" href="web/index.html#registro">Creala acá</a></p>
            <p id="login-demo" class="login-demo hidden"></p>
        </div>
        <form id="form-nueva-clave" class="hidden">
            <p class="login-info">Elegí tu nueva contraseña.</p>
            <div class="input-group"><label for="nueva-clave-1">Nueva contraseña</label><input type="password" id="nueva-clave-1" autocomplete="new-password" minlength="8" required></div>
            <div class="input-group"><label for="nueva-clave-2">Repetila</label><input type="password" id="nueva-clave-2" autocomplete="new-password" required></div>
            <p id="nueva-clave-error" class="error-msg"></p>
            <button type="submit" class="btn-primary full-width">Guardar contraseña</button>
        </form>`);

    ordoAuthListo.then(A => {
        const lnk = document.getElementById("lnk-registro");
        if (lnk) lnk.href = A.url(A.config.rutas?.registro || "web/index.html") + "#registro";
        if (A.MODO === "DEMO") {
            const d = document.getElementById("login-demo");
            d.innerHTML = `<i class="fa-solid fa-flask"></i> Modo demo: ingresá con <strong>pasprueba</strong> / <strong>paspororo</strong> o con una cuenta registrada y activada en este navegador.`;
            d.classList.remove("hidden");
        }
        A.alRecuperarClave(() => {
            loginForm.classList.add("hidden");
            document.querySelector(".login-extra")?.classList.add("hidden");
            document.getElementById("form-nueva-clave").classList.remove("hidden");
        });
    }).catch(err => {
        loginError.textContent = `${err.message}. El ingreso no va a funcionar hasta que lo agregues.`;
    });

    document.getElementById("form-nueva-clave").addEventListener("submit", async (e) => {
        e.preventDefault();
        const c1 = document.getElementById("nueva-clave-1").value;
        const c2 = document.getElementById("nueva-clave-2").value;
        const err = document.getElementById("nueva-clave-error");
        if (c1.length < 8) { err.textContent = "Usá al menos 8 caracteres."; return; }
        if (c1 !== c2) { err.textContent = "Las contraseñas no coinciden."; return; }
        const A = await ordoAuthListo;
        const r = await A.cambiarClave(c1);
        if (!r.ok) { err.textContent = r.error; return; }
        const cuenta = await A.sesionActual();
        if (cuenta) { entrarConCuenta(cuenta); return; }
        await A.salir();
        alert("Listo, tu contraseña se cambió. Ya podés ingresar.");
        location.href = location.pathname;
    });
})();

async function recuperarClaveOrdo() {
    const mail = (document.getElementById("username").value || "").trim() || prompt("Escribí el mail de tu cuenta:");
    if (!mail) return;
    try {
        const A = await ordoAuthListo;
        if (!A.mailValido(mail)) { loginError.textContent = "Escribí tu mail en el campo de arriba y volvé a tocar «¿Olvidaste tu contraseña?»."; return; }
        const r = await A.recuperarClave(mail);
        loginError.textContent = r.ok ? "" : r.error;
        if (r.ok) alert(`Te mandamos un mail a ${mail} con un enlace para elegir una contraseña nueva (revisá también Spam).`);
    } catch (err) {
        loginError.textContent = err.message;
    }
}

// Ingreso automático si ya hay una sesión abierta.
// Si se llega desde la web con "?ingresar" (botón Ingresar), se muestra siempre la pantalla de ingreso.
window.addEventListener("DOMContentLoaded", async () => {
    const params = new URLSearchParams(location.search);
    const pidioIngresar = params.has("ingresar");
    const mailSugerido = params.get("mail") || "";
    if (pidioIngresar) {
        history.replaceState(null, "", location.pathname + location.hash);
        if (mailSugerido) document.getElementById("username").value = mailSugerido;
    }
    try {
        const A = await ordoAuthListo;
        const cuenta = await A.sesionActual();
        if (!cuenta || !appContainer.classList.contains("hidden")) return;
        if (!pidioIngresar) { entrarConCuenta(cuenta); return; }
        if (mailSugerido && mailSugerido.toLowerCase() !== String(cuenta.mail || "").toLowerCase()) {
            await A.salir(); // viene a ingresar con otra cuenta: se cierra la sesión anterior
            return;
        }
        mostrarSesionAbierta(cuenta);
    } catch (err) {
        console.error(err);
    }
});

function mostrarSesionAbierta(cuenta) {
    const nombre = [cuenta.nombre, cuenta.apellido].filter(Boolean).join(" ") || cuenta.mail;
    loginForm.insertAdjacentHTML("beforebegin", `
        <div id="sesion-abierta" class="sesion-abierta">
            <span><i class="fa-solid fa-circle-user"></i> Ya hay una sesión abierta como <strong>${escapeHtml(nombre)}</strong>.</span>
            <div class="sesion-abierta-acciones">
                <button type="button" class="btn-primary btn-xs" id="btn-seguir-sesion">Seguir como ${escapeHtml(cuenta.nombre || nombre)}</button>
                <button type="button" class="btn-outline-dark btn-xs" id="btn-otra-cuenta">Ingresar con otra cuenta</button>
            </div>
        </div>`);
    document.getElementById("btn-seguir-sesion").onclick = () => {
        document.getElementById("sesion-abierta")?.remove();
        entrarConCuenta(cuenta);
    };
    document.getElementById("btn-otra-cuenta").onclick = async () => {
        const A = await ordoAuthListo;
        await A.salir();
        document.getElementById("sesion-abierta")?.remove();
        document.getElementById("username").focus();
    };
}

loginForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const mail = document.getElementById("username").value.trim();
    const pass = document.getElementById("password").value;
    const btn = loginForm.querySelector('button[type="submit"]');
    loginError.textContent = "";
    if (btn) { btn.disabled = true; btn.textContent = "Ingresando..."; }
    try {
        const A = await ordoAuthListo;
        if (document.getElementById("sesion-abierta")) {
            await A.salir();
            document.getElementById("sesion-abierta").remove();
        }
        const r = await A.ingresar(mail, pass);
        if (r.ok) entrarConCuenta(r.cuenta);
        else loginError.textContent = r.error;
    } catch (err) {
        loginError.textContent = err.message || "No se pudo ingresar.";
    } finally {
        if (btn) { btn.disabled = false; btn.textContent = "Ingresar"; }
    }
});

document.getElementById("btn-logout").addEventListener("click", async () => {
    try { const A = await ordoAuthListo; await A.salir(); } catch (err) { console.error(err); }
    location.href = location.pathname;
});

// Estilos de la pantalla de ingreso con cuentas (en vez de styles.css)
(function agregarEstilosIngresoOrdo() {
    if (document.getElementById("estilos-ingreso-ordo")) return;
    const st = document.createElement("style");
    st.id = "estilos-ingreso-ordo";
    st.textContent = `
.login-extra { margin-top: 0.9rem; text-align: center; font-size: 0.84rem; color: var(--text-muted); display: grid; gap: 0.45rem; }
.login-extra a { color: var(--primary); font-weight: 600; }
.login-link { background: none; color: var(--primary); font-weight: 600; font-size: 0.82rem; padding: 0; justify-self: center; }
.login-link:hover { text-decoration: underline; }
.login-demo { background: #fef3c7; color: #92400e; border: 1px solid #fde68a; border-radius: 8px; padding: 0.5rem 0.65rem; font-size: 0.76rem; text-align: left; }
.login-info { font-size: 0.86rem; margin-bottom: 0.8rem; color: var(--text-main); }
#login-form button[disabled] { opacity: 0.7; cursor: wait; }
.sesion-abierta { background: #eff6ff; border: 1px solid #bfdbfe; color: #1e3a8a; border-radius: 9px; padding: 0.65rem 0.75rem; font-size: 0.84rem; margin-bottom: 1rem; display: grid; gap: 0.5rem; }
.sesion-abierta-acciones { display: flex; gap: 0.4rem; flex-wrap: wrap; }
html[data-theme="dark"] .sesion-abierta { background: #0f2238; color: #bcd7f5; border-color: #1d3a5c; }
.plan-actual-pill { margin-left: 0.35rem; background: rgba(255, 255, 255, 0.18); padding: 0.05rem 0.5rem; border-radius: 999px; font-size: 0.72rem; font-weight: 700; }
html[data-theme="dark"] .login-extra a, html[data-theme="dark"] .login-link { color: #8fbbef; }
html[data-theme="dark"] .login-demo { background: #272312; color: #f5bb97; border-color: #534a24; }
`;
    document.head.appendChild(st);
})();

// ==========================================
// 1B. LÍMITES DE CADA PLAN (Esencial / Profesional / Estudio)
//     Qué incluye cada plan está definido en ordo-auth.js (PLANES).
// ==========================================
const MEJORA_PLAN_TEXTOS = {
    importarExcel: "Importar la cartera desde el Excel de cada compañía",
    whatsapp: "Avisar la cobranza por WhatsApp",
    historialPremios: "Guardar el historial de premios y ver los aumentos",
    comisiones: "Llevar el control de comisiones y facturas",
    comercial: "Usar la sección Comercial (venta cruzada)",
    polizas: "Cargar más pólizas",
    companias: "Trabajar con más compañías"
};

function planActualOrdoc() {
    return (ORDO_CUENTA && ORDO_CUENTA.plan) || "ESENCIAL";
}
function planPermiteOrdoc(funcion) {
    return window.OrdoAuth ? OrdoAuth.planPermite(planActualOrdoc(), funcion) : true;
}
function limitePlanOrdoc(clave) {
    return window.OrdoAuth ? OrdoAuth.limitePlan(planActualOrdoc(), clave) : null;
}
function nombrePlanOrdoc(k) {
    return (window.OrdoAuth && OrdoAuth.PLANES[k]) ? OrdoAuth.PLANES[k].nombre : k;
}
// Pólizas que cuentan para el límite del plan: solo las vigentes (las anuladas y las vencidas no cuentan)
function polizasQueCuentanParaPlan() {
    return DB.getPolizas().filter(p => getPolizaVigenciaStatus(p) === "VIGENTE").length;
}
// Siguiente plan que levanta un límite o habilita una función
function planObjetivoPara(motivo) {
    if (!window.OrdoAuth) return "PROFESIONAL";
    if (motivo === "polizas" || motivo === "companias") {
        const actual = OrdoAuth.ORDEN_PLANES.indexOf(planActualOrdoc());
        const sig = OrdoAuth.ORDEN_PLANES.slice(actual + 1).find(k => {
            const lim = OrdoAuth.limitePlan(k, motivo);
            return lim === null || lim > (limitePlanOrdoc(motivo) || 0);
        });
        return sig || "ESTUDIO";
    }
    return OrdoAuth.planQueHabilita(motivo);
}

function mostrarMejoraPlan(motivo) {
    const objetivo = planObjetivoPara(motivo);
    const lim = limitePlanOrdoc(motivo);
    let detalle = MEJORA_PLAN_TEXTOS[motivo] || "Esta función";
    if (motivo === "polizas") detalle = `Tu plan ${nombrePlanOrdoc(planActualOrdoc())} permite hasta ${lim} pólizas vigentes (las anuladas y las vencidas no cuentan) y ya llegaste al máximo`;
    if (motivo === "companias") detalle = `Tu plan ${nombrePlanOrdoc(planActualOrdoc())} permite hasta ${lim} compañías y ya tenés ${DB.getCompanias().length}`;
    let modal = document.getElementById("modal-mejora-plan");
    if (!modal) {
        modal = document.createElement("div");
        modal.id = "modal-mejora-plan";
        modal.className = "modal modal-top hidden";
        modal.innerHTML = `
            <div class="modal-content" style="max-width:440px;">
                <div class="modal-header">
                    <h3 id="mejora-plan-titulo"></h3>
                    <span class="close-btn" onclick="closeModal('modal-mejora-plan')">×</span>
                </div>
                <div id="mejora-plan-body"></div>
                <div class="modal-footer">
                    <button type="button" class="btn-outline-dark btn-sm" onclick="closeModal('modal-mejora-plan')">Ahora no</button>
                    <button type="button" class="btn-primary btn-sm" id="mejora-plan-pedir"><i class="fa-solid fa-rocket"></i> Pedir el cambio de plan</button>
                </div>
            </div>`;
        document.body.appendChild(modal);
    }
    document.getElementById("mejora-plan-titulo").innerHTML = `<i class="fa-solid fa-lock"></i> Disponible en el plan ${escapeHtml(nombrePlanOrdoc(objetivo))}`;
    const incluye = (window.OrdoAuth && OrdoAuth.PLANES[objetivo]) ? OrdoAuth.PLANES[objetivo].incluye.filter(i => typeof i === "string").slice(0, 5) : [];
    document.getElementById("mejora-plan-body").innerHTML = `
        <p class="mejora-plan-motivo">${escapeHtml(detalle)}.</p>
        <p class="muted-text" style="margin:0.6rem 0 0.35rem;">El plan <strong>${escapeHtml(nombrePlanOrdoc(objetivo))}</strong> incluye:</p>
        <ul class="mejora-plan-lista">${incluye.map(i => `<li><i class="fa-solid fa-check"></i> ${escapeHtml(i)}</li>`).join("")}</ul>`;
    document.getElementById("mejora-plan-pedir").onclick = () => irAPedirPlan(objetivo, MEJORA_PLAN_TEXTOS[motivo] || motivo);
    openModal("modal-mejora-plan");
}

function irAPedirPlan(planKey, motivoTxt) {
    closeModal("modal-mejora-plan");
    switchMainTab("soporte");
    nuevoTicketSoporte();
    setSoporteCategoria("PLAN");
    const txt = document.getElementById("sop-mensaje");
    if (txt) {
        txt.value = `Quiero pasar al plan ${nombrePlanOrdoc(planKey)}.${motivoTxt ? ` Lo necesito para: ${motivoTxt.toLowerCase()}.` : ""}`;
        txt.focus();
    }
}

// Candados en el menú y en los botones de lo que el plan no incluye, uso del plan y aviso de prueba
function aplicarPlanEnInterfaz() {
    [["comisiones", "comisiones"], ["comercial", "comercial"]].forEach(([tab, funcion]) => {
        const btn = document.querySelector(`.nav-tab[data-tab="${tab}"]`);
        if (!btn) return;
        btn.querySelector(".nav-lock")?.remove();
        if (!planPermiteOrdoc(funcion)) {
            btn.insertAdjacentHTML("beforeend", `<i class="fa-solid fa-lock nav-lock" title="Disponible en el plan ${escapeAttr(nombrePlanOrdoc(planObjetivoPara(funcion)))}"></i>`);
        }
    });
    document.querySelectorAll('[onclick*="modal-masiva"]').forEach(btn => {
        btn.classList.toggle("plan-bloqueado", !planPermiteOrdoc("importarExcel"));
        if (!planPermiteOrdoc("importarExcel")) btn.title = "Importar desde Excel: disponible en el plan Profesional";
    });
    actualizarUsoPlan();
    renderAvisoPrueba();
}

function actualizarUsoPlan() {
    const grupo = document.querySelector(".polizas-title-group");
    if (!grupo) return;
    let pill = document.getElementById("plan-uso-pill");
    const lim = limitePlanOrdoc("polizas");
    if (lim === null) { pill?.remove(); return; }
    if (!pill) {
        pill = document.createElement("span");
        pill.id = "plan-uso-pill";
        grupo.appendChild(pill);
    }
    const usadas = polizasQueCuentanParaPlan();
    const pct = usadas / lim;
    pill.className = "plan-uso-pill" + (pct >= 1 ? " lleno" : pct >= 0.9 ? " casi" : "");
    pill.title = `Plan ${nombrePlanOrdoc(planActualOrdoc())}: hasta ${lim} pólizas vigentes (las anuladas y las vencidas no cuentan)`;
    pill.textContent = `${usadas} de ${lim} pólizas del plan`;
}

function renderAvisoPrueba() {
    document.getElementById("aviso-prueba-ordoc")?.remove();
    if (!ORDO_CUENTA || !ORDO_CUENTA.prueba_hasta || !window.OrdoAuth) return;
    const dias = OrdoAuth.diasDePruebaRestantes(ORDO_CUENTA);
    if (dias === null || dias < 0) return;
    const inicio = document.getElementById("view-inicio");
    if (!inicio) return;
    inicio.insertAdjacentHTML("afterbegin", `
        <div id="aviso-prueba-ordoc" class="aviso-prueba">
            <span><i class="fa-solid fa-hourglass-half"></i> ${dias <= 0 ? "<strong>Hoy termina tu prueba gratis.</strong>" : `Te ${dias === 1 ? "queda <strong>1 día</strong>" : `quedan <strong>${dias} días</strong>`} de prueba gratis del plan ${escapeHtml(nombrePlanOrdoc(planActualOrdoc()))}.`} Contratalo para seguir usando Ordoc sin cortes.</span>
            <button type="button" class="btn-primary btn-xs" onclick="irAPedirPlan('${planActualOrdoc()}', 'Contratar el plan después de la prueba')">Contratar</button>
        </div>`);
}

(function agregarEstilosPlanesOrdoc() {
    if (document.getElementById("estilos-planes-ordoc")) return;
    const st = document.createElement("style");
    st.id = "estilos-planes-ordoc";
    st.textContent = `
.nav-lock { margin-left: auto; font-size: 0.72rem; color: #94a3b8; }
.nav-tab .nav-badge + .nav-lock { margin-left: 0.35rem; }
.plan-bloqueado { position: relative; opacity: 0.6; }
.plan-bloqueado::after { content: "\\f023"; font-family: "Font Awesome 6 Free"; font-weight: 900; position: absolute; top: -6px; right: -6px; font-size: 0.6rem; background: #0b1f3a; color: #fff; border-radius: 50%; width: 16px; height: 16px; display: flex; align-items: center; justify-content: center; }
.plan-uso-pill { background: #e0f2fe; color: #0369a1; font-size: 0.74rem; font-weight: 700; padding: 0.2rem 0.6rem; border-radius: 999px; }
.plan-uso-pill.casi { background: #fef3c7; color: #92400e; }
.plan-uso-pill.lleno { background: #fee2e2; color: #b91c1c; }
.mejora-plan-motivo { font-size: 0.92rem; }
.mejora-plan-lista { list-style: none; display: grid; gap: 0.35rem; font-size: 0.86rem; }
.mejora-plan-lista i { color: var(--secondary); margin-right: 0.35rem; }
.aviso-prueba { display: flex; justify-content: space-between; align-items: center; gap: 0.75rem; flex-wrap: wrap; background: #eff6ff; border: 1px solid #bfdbfe; color: #1e3a8a; border-radius: var(--radius); padding: 0.65rem 0.9rem; margin-bottom: 1rem; font-size: 0.86rem; }
.premio-plan-nota { margin-top: 0.45rem; font-size: 0.76rem; color: var(--text-muted); }
.premio-plan-nota a { color: var(--primary); font-weight: 600; cursor: pointer; }
html[data-theme="dark"] .plan-uso-pill { background: #14222c; color: #94d3f6; }
html[data-theme="dark"] .plan-uso-pill.casi { background: #352f18; color: #f5bb97; }
html[data-theme="dark"] .plan-uso-pill.lleno { background: #3b1518; color: #fca5a5; }
html[data-theme="dark"] .aviso-prueba { background: #0f2238; color: #bcd7f5; border-color: #1d3a5c; }
`;
    document.head.appendChild(st);
})();

document.addEventListener("click", () => {
    const dd = document.getElementById("notif-dropdown");
    if (dd && !dd.classList.contains("hidden")) {
        dd.classList.add("hidden");
    }
});

function showApp() {
    loginScreen.classList.add("hidden");
    appContainer.classList.remove("hidden");
    initApp();
}

function toggleSidebarMobile() {
    const sb = document.getElementById("main-sidebar");
    const bd = document.getElementById("sidebar-backdrop");
    if (!sb || !bd) return;
    sb.classList.toggle("open");
    bd.classList.toggle("open");
    bd.classList.toggle("hidden", !sb.classList.contains("open"));
}

function closeSidebarMobile() {
    const sb = document.getElementById("main-sidebar");
    const bd = document.getElementById("sidebar-backdrop");
    if (!sb || !bd) return;
    sb.classList.remove("open");
    bd.classList.remove("open");
    bd.classList.add("hidden");
}

// ==========================================
// 2. UTILIDADES DE TEXTO Y BASE DE DATOS
// ==========================================
let idCounter = 0;
function nextUid(prefix) {
    idCounter += 1;
    return `${prefix}-${Date.now()}-${idCounter}-${Math.floor(Math.random() * 10000)}`;
}

function normalizeSearchText(str) {
    return String(str || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .trim();
}

function tokenizeSearch(str) {
    const stopWords = new Set(["el", "la", "los", "las", "un", "una", "unos", "unas", "de", "del", "al", "y", "o", "en", "por", "para", "con", "que", "me", "mi", "mis", "su", "sus", "ver", "buscar", "buscame", "decime", "dame", "cual", "cuales", "hay", "tenes", "tenés"]);
    return normalizeSearchText(str)
        .replace(/[^a-z0-9\s]/g, " ")
        .split(/\s+/)
        .filter(tok => tok.length >= 2 && !stopWords.has(tok));
}

function getTodayIsoLocal() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const d = String(now.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
}

function addMonthsToIsoDate(isoDateStr, monthsToAdd = 1) {
    const base = isoDateStr && /^\d{4}-\d{2}-\d{2}$/.test(String(isoDateStr).trim())
        ? String(isoDateStr).trim()
        : getTodayIsoLocal();
    const [y, m, d] = base.split("-").map(Number);
    const targetMonthIndex = (m - 1) + monthsToAdd;
    const targetYear = y + Math.floor(targetMonthIndex / 12);
    const normalizedMonth = ((targetMonthIndex % 12) + 12) % 12;
    const lastDayOfTargetMonth = new Date(targetYear, normalizedMonth + 1, 0).getDate();
    const clampedDay = Math.min(d, lastDayOfTargetMonth);
    return `${targetYear}-${String(normalizedMonth + 1).padStart(2, "0")}-${String(clampedDay).padStart(2, "0")}`;
}

// Catálogo precargado de compañías (nombre, CUIT, web principal)
const CATALOGO_COMPANIAS = [
    { nombre: "Allianz Argentina", cuit: "30-50003721-7", web: "https://www.allianz.com.ar/" },
    { nombre: "Asociart ART", cuit: "30-68627333-0", web: "https://www.asociart.com.ar/" },
    { nombre: "ATM Seguros", cuit: "30-69940815-4", web: "https://atmseguros.com.ar/" },
    { nombre: "BBVA Seguros Argentina S.A.", cuit: "30-50006423-0", web: "https://www.bbvaseguros.com.ar/" },
    { nombre: "Berkley International Seguros", cuit: "30-50003578-8", web: "https://www.berkley.com.ar/" },
    { nombre: "Cooperación Seguros", cuit: "30-50004717-4", web: "https://www.cooperacionseguros.com.ar/" },
    { nombre: "Experta Seguros", cuit: "30-68715616-8", web: "https://www.experta.com.ar/" },
    { nombre: "Federación Patronal Seguros", cuit: "33-70736658-9", web: "https://www.fedpat.com.ar/" },
    { nombre: "Galicia Seguros", cuit: "30-68714552-2", web: "https://www.galiciaseguros.com.ar/" },
    { nombre: "Integrity Seguros", cuit: "30-70496198-3", web: "https://integrityseguros.com.ar/" },
    { nombre: "La Holando Sudamericana", cuit: "33-50003806-9", web: "https://www.laholando.com/" },
    { nombre: "La Mercantil Andina", cuit: "30-50003691-1", web: "https://mercantilandina.com.ar/" },
    { nombre: "Life Seguros", cuit: "30-50005154-6", web: "https://www.lifeseguros.com.ar/" },
    { nombre: "Mapfre Argentina", cuit: "30-50000753-9", web: "https://www.mapfre.com.ar/" },
    { nombre: "Nación Seguros", cuit: "30-67856116-5", web: "https://www.nacion-seguros.com.ar/" },
    { nombre: "Paraná Seguros", cuit: "30-50005710-2", web: "https://www.paranaseguros.com.ar/" },
    { nombre: "Premiar Seguros", cuit: "30-71652979-3", web: "https://premiar.com.ar/" },
    { nombre: "Prevención ART", cuit: "30-68436191-7", web: "https://prevencionart.com.ar/" },
    { nombre: "Prevención Salud", cuit: "30-71304500-0", web: "https://www.prevencionsalud.com.ar/" },
    { nombre: "Previnca Seguros", cuit: "30-50006614-4", web: "https://www.previncaseguros.com.ar/" },
    { nombre: "Providencia Seguros", cuit: "30-67729047-8", web: "https://www.providencia.com.ar/" },
    { nombre: "Provincia Seguros", cuit: "30-52750816-5", web: "https://www.provinciaseguros.com.ar/" },
    { nombre: "Río Uruguay Seguros", cuit: "30-50006171-1", web: "https://www.rus.com.ar/" },
    { nombre: "San Cristóbal Seguros", cuit: "34-50004533-9", web: "https://www.sancristobal.com.ar/" },
    { nombre: "Sancor Seguros", cuit: "30-50004946-0", web: "https://www.sancorseguros.com.ar/" },
    { nombre: "Segurometal Cooperativa de Seguros Ltda.", cuit: "30-50005536-3", web: "https://segurometal.com/" },
    { nombre: "Triunfo Seguros", cuit: "30-50006577-6", web: "https://triunfoseguros.com/" },
    { nombre: "Zurich Argentina", cuit: "30-50004977-0", web: "https://www.zurich.com.ar/" }
];

function defaultCompanyMeta(name) {
    return {
        name,
        cuit: "",
        web: "",
        codigoPas: "",
        cbuTransferencia: "",
        bancoTransferencia: "",
        telAtencion: "",
        telSiniestros: "",
        telGrua: "",
        portalUsuario: "",
        portalPassword: "",
        portalLink: "",
        linksInteres: [],
        notasRankeadas: [],
        contactos: [],
        materiales: []
    };
}

function defaultPasProfile() {
    return {
        matricula: "",
        mail: "",
        cbus: [{ id: nextUid("CBU"), banco: "", cbu: "" }],
        carpeta: []
    };
}

const DB = {
    getClientes() {
        try {
            const list = JSON.parse(localStorage.getItem("mp_clientes")) || [];
            return list.filter(c => c && typeof c === "object").map((c, i) => {
                const nombreFallback = c.nombre
                    || c.razonSocial
                    || [c.apellido, c.primerNombre].filter(Boolean).join(", ")
                    || "Asegurado sin nombre";
                return {
                    ...c,
                    id: (c.id !== undefined && c.id !== null && String(c.id) !== "") ? String(c.id) : `CLI-LEGACY-${i}`,
                    nombre: String(nombreFallback),
                    dni: (c.dni === undefined || c.dni === null) ? "" : String(c.dni),
                    etiquetas: Array.isArray(c.etiquetas) ? c.etiquetas.map(t => String(t).trim()).filter(Boolean) : []
                };
            });
        } catch {
            return [];
        }
    },
    saveAllClientes(clientes) {
        localStorage.setItem("mp_clientes", JSON.stringify(clientes));
    },
    upsertCliente(cliente) {
        const clientes = this.getClientes();
        const idx = clientes.findIndex(c => c.id === cliente.id);
        if (idx >= 0) clientes[idx] = cliente;
        else clientes.push(cliente);
        this.saveAllClientes(clientes);
    },
    deleteClientesByIds(ids) {
        const idSet = new Set(ids);
        const remainingClientes = this.getClientes().filter(c => !idSet.has(c.id));
        const remainingPolizas = this.getPolizas().filter(p => !idSet.has(p.clienteId));
        this.saveAllClientes(remainingClientes);
        this.saveAllPolizas(remainingPolizas);
    },
    getPolizas() {
        try {
            const list = JSON.parse(localStorage.getItem("mp_polizas")) || [];
            return list.filter(p => p && typeof p === "object").map(p => ({
                ...p,
                clienteId: (p.clienteId === undefined || p.clienteId === null) ? "" : String(p.clienteId),
                historialPagos: Array.isArray(p.historialPagos) ? p.historialPagos : []
            }));
        } catch {
            return [];
        }
    },
    saveAllPolizas(polizas) {
        localStorage.setItem("mp_polizas", JSON.stringify(polizas));
    },
    upsertPoliza(poliza) {
        const polizas = this.getPolizas();
        const idx = polizas.findIndex(p => p.id === poliza.id);
        if (idx >= 0) polizas[idx] = poliza;
        else polizas.push(poliza);
        this.saveAllPolizas(polizas);
    },
    deletePoliza(id) {
        const polizas = this.getPolizas().filter(p => p.id !== id);
        this.saveAllPolizas(polizas);
    },
    deletePolizasByIds(ids) {
        const idSet = new Set(ids);
        const remaining = this.getPolizas().filter(p => !idSet.has(p.id));
        this.saveAllPolizas(remaining);
    },
    getCompanias() {
        try {
            // Sin compañías precargadas: solo las que agregue el productor.
            const raw = localStorage.getItem("mp_companias");
            let list = [];
            if (raw) {
                const parsed = JSON.parse(raw);
                if (Array.isArray(parsed)) list = parsed;
            } else {
                // Cuentas que nunca guardaron su lista: se conservan las compañías que ya usan sus pólizas
                list = [...new Set(this.getPolizas().map(p => String(p.compania || "").trim()).filter(Boolean))];
            }
            return [...list].sort((a, b) => String(a).localeCompare(String(b), "es", { sensitivity: "base" }));
        } catch {
            return [];
        }
    },
    saveAllCompanias(companias) {
        const sorted = [...companias].sort((a, b) => String(a).localeCompare(String(b), "es", { sensitivity: "base" }));
        localStorage.setItem("mp_companias", JSON.stringify(sorted));
    },
    getCompaniasMetaMap() {
        const names = this.getCompanias();
        let stored = {};
        try {
            stored = JSON.parse(localStorage.getItem("mp_companias_meta")) || {};
        } catch {
            stored = {};
        }
        const map = {};
        names.forEach(name => {
            const base = defaultCompanyMeta(name);
            const item = stored[name] || {};
            map[name] = {
                ...base,
                ...item,
                name,
                linksInteres: Array.isArray(item.linksInteres) ? item.linksInteres : [],
                notasRankeadas: Array.isArray(item.notasRankeadas) ? item.notasRankeadas : [],
                contactos: Array.isArray(item.contactos) ? item.contactos : [],
                materiales: Array.isArray(item.materiales) ? item.materiales : []
            };
        });
        return map;
    },
    saveCompaniaMeta(name, metaObj) {
        let stored = {};
        try {
            stored = JSON.parse(localStorage.getItem("mp_companias_meta")) || {};
        } catch {
            stored = {};
        }
        stored[name] = {
            ...defaultCompanyMeta(name),
            ...metaObj,
            name
        };
        localStorage.setItem("mp_companias_meta", JSON.stringify(stored));
    },
    removeCompaniaMeta(name) {
        let stored = {};
        try {
            stored = JSON.parse(localStorage.getItem("mp_companias_meta")) || {};
        } catch {
            stored = {};
        }
        delete stored[name];
        localStorage.setItem("mp_companias_meta", JSON.stringify(stored));
    },
    getComisiones() {
        try {
            return JSON.parse(localStorage.getItem("mp_comisiones")) || {};
        } catch {
            return {};
        }
    },
    saveAllComisiones(data) {
        localStorage.setItem("mp_comisiones", JSON.stringify(data));
    },
    getSiniestros() {
        try {
            const list = JSON.parse(localStorage.getItem("mp_siniestros")) || [];
            return list.filter(s => s && typeof s === "object").map(s => ({
                ...s,
                clienteId: (s.clienteId === undefined || s.clienteId === null) ? "" : String(s.clienteId),
                gestiones: Array.isArray(s.gestiones) ? s.gestiones : [],
                tramitador: s.tramitador && typeof s.tramitador === "object"
                    ? {
                        nombre: s.tramitador.nombre || "",
                        telefono: s.tramitador.telefono || "",
                        mail: s.tramitador.mail || ""
                    }
                    : {
                        nombre: s.tramitadorNombre || "",
                        telefono: s.tramitadorTelefono || "",
                        mail: s.tramitadorMail || ""
                    }
            }));
        } catch {
            return [];
        }
    },
    saveAllSiniestros(siniestros) {
        localStorage.setItem("mp_siniestros", JSON.stringify(siniestros));
    },
    upsertSiniestro(siniestro) {
        const list = this.getSiniestros();
        const idx = list.findIndex(s => s.id === siniestro.id);
        if (idx >= 0) list[idx] = siniestro;
        else list.push(siniestro);
        this.saveAllSiniestros(list);
    },
    deleteSiniestro(id) {
        const list = this.getSiniestros().filter(s => s.id !== id);
        this.saveAllSiniestros(list);
    },
    getAgendaEventos() {
        try {
            const list = JSON.parse(localStorage.getItem("mp_agenda_eventos")) || [];
            return Array.isArray(list) ? list : [];
        } catch {
            return [];
        }
    },
    saveAllAgendaEventos(list) {
        localStorage.setItem("mp_agenda_eventos", JSON.stringify(list));
    },
    upsertAgendaEvento(ev) {
        const list = this.getAgendaEventos();
        const idx = list.findIndex(item => item.id === ev.id);
        if (idx >= 0) list[idx] = ev;
        else list.push(ev);
        this.saveAllAgendaEventos(list);
    },
    deleteAgendaEvento(id) {
        const list = this.getAgendaEventos().filter(item => item.id !== id);
        this.saveAllAgendaEventos(list);
    },
    getNotificaciones() {
        try {
            return JSON.parse(localStorage.getItem("mp_notificaciones")) || [];
        } catch {
            return [];
        }
    },
    saveAllNotificaciones(notifs) {
        localStorage.setItem("mp_notificaciones", JSON.stringify(notifs));
    },
    getPasProfile() {
        try {
            const raw = JSON.parse(localStorage.getItem("mp_pas_profile"));
            if (!raw) return defaultPasProfile();
            return {
                ...defaultPasProfile(),
                ...raw,
                cbus: Array.isArray(raw.cbus) && raw.cbus.length > 0 ? raw.cbus : [{ id: nextUid("CBU"), banco: "", cbu: "" }],
                carpeta: Array.isArray(raw.carpeta) ? raw.carpeta : []
            };
        } catch {
            return defaultPasProfile();
        }
    },
    savePasProfile(profile) {
        localStorage.setItem("mp_pas_profile", JSON.stringify(profile));
    },
    getHomeNotes() {
        try {
            const raw = JSON.parse(localStorage.getItem("mp_home_notes"));
            if (!raw) return { recordatorios: [], pedidosCompanias: [] };
            return {
                recordatorios: Array.isArray(raw.recordatorios) ? raw.recordatorios : [],
                pedidosCompanias: Array.isArray(raw.pedidosCompanias) ? raw.pedidosCompanias : []
            };
        } catch {
            return { recordatorios: [], pedidosCompanias: [] };
        }
    },
    saveHomeNotes(notes) {
        localStorage.setItem("mp_home_notes", JSON.stringify(notes));
    },
    getDismissedInicioNotices() {
        try {
            return JSON.parse(sessionStorage.getItem("mp_dismissed_inicio_notices")) || [];
        } catch {
            return [];
        }
    },
    saveDismissedInicioNotices(list) {
        sessionStorage.setItem("mp_dismissed_inicio_notices", JSON.stringify(list));
    }
};

// ==========================================
// 3. NAVEGACIÓN, COMPAÑÍAS Y MODALES
// ==========================================
let currentCompanyFilter = "TODAS";
let currentQuickFilter = "TODAS";
let currentSiniestroStatusFilter = "TODOS";
let selectedCompaniaView = null;

let polizasCurrentPage = 1;
let clientesCurrentPage = 1;
let siniestrosCurrentPage = 1;

let expandedClientePolizasIds = new Set();
let expandedClienteHistorialIds = new Set();
let expandedSiniestroGestionesIds = new Set();
let expandedSiniestroRelatoIds = new Set();
let selectedPolizaIds = new Set();
let selectedClienteIds = new Set();

let tempPolizaAdjuntos = [];
let tempSiniestroDocs = [];
let tempSiniestroGestiones = [];
let tempClienteEtiquetas = [];
let draftCbusPerfil = [];
let draftExtraLinksCompania = [];

// ---- Cambios sin guardar en los datos de una compañía ----
let compDirty = false;
let compDirtyName = null;
let compSalidaContinuar = null;

function isCompanyDataFieldId(id) {
    if (!id) return false;
    if (id.startsWith("extra-link-")) return true;
    return id.startsWith("comp-") && id.endsWith("-input") && id !== "comp-nueva-nota-input";
}

document.addEventListener("input", (e) => {
    const t = e.target;
    if (!t || !isCompanyDataFieldId(t.id) || !t.closest("#view-companias")) return;
    compDirty = true;
    compDirtyName = selectedCompaniaView;
});

window.addEventListener("beforeunload", (e) => {
    if (compDirty) {
        e.preventDefault();
        e.returnValue = "";
    }
});

// Si hay cambios sin guardar pregunta qué hacer; si no, sigue directamente.
function confirmarSalidaCompania(continuar) {
    if (!compDirty) { continuar(); return; }
    compSalidaContinuar = continuar;
    const nombre = document.getElementById("modal-cambios-comp-nombre");
    if (nombre) nombre.textContent = compDirtyName || "la compañía";
    openModal("modal-cambios-compania");
}

function resolverSalidaCompania(accion) {
    const continuar = compSalidaContinuar;
    closeModal("modal-cambios-compania");
    if (accion === "seguir") { compSalidaContinuar = null; return; }
    if (accion === "guardar" && compDirtyName) {
        // Si algo está mal (por ejemplo, el CBU), no se sale: queda abierta para corregirlo
        if (guardarDatosCompania(compDirtyName, true) === false) { compSalidaContinuar = null; return; }
    }
    compDirty = false;
    compDirtyName = null;
    draftExtraLinksCompania = [];
    compSalidaContinuar = null;
    if (continuar) continuar();
}
let draggedStickyNoteId = null;

let agendaCurrentYear = new Date().getFullYear();
let agendaCurrentMonth = new Date().getMonth();
let agendaSelectedDate = getTodayIsoLocal();

function getPageSizeValue(selectId) {
    const sel = document.getElementById(selectId);
    const num = sel ? parseInt(sel.value, 10) : 10;
    return [10, 50, 100].includes(num) ? num : 10;
}

function paginateItems(items, page, pageSize) {
    const totalItems = items.length;
    const totalPages = Math.max(1, Math.ceil(totalItems / pageSize));
    const safePage = Math.min(Math.max(1, page), totalPages);
    const startIdx = (safePage - 1) * pageSize;
    const endIdx = Math.min(totalItems, startIdx + pageSize);
    return {
        pageItems: items.slice(startIdx, endIdx),
        totalItems,
        totalPages,
        currentPage: safePage,
        startIdx,
        endIdx
    };
}

function renderPaginationBar(containerId, paginationInfo, onPageChangeFnName) {
    const bar = document.getElementById(containerId);
    if (!bar) return;

    const { totalItems, totalPages, currentPage, startIdx, endIdx } = paginationInfo;
    if (totalItems === 0) {
        bar.innerHTML = `<span class="muted-text">0 registro(s)</span>`;
        return;
    }

    const pagesToShow = [];
    for (let i = 1; i <= totalPages; i++) {
        if (i === 1 || i === totalPages || (i >= currentPage - 2 && i <= currentPage + 2)) {
            pagesToShow.push(i);
        } else if (pagesToShow[pagesToShow.length - 1] !== "...") {
            pagesToShow.push("...");
        }
    }

    const buttonsHtml = pagesToShow.map(p => {
        if (p === "...") {
            return `<span class="muted-text" style="padding:0 0.25rem;">...</span>`;
        }
        return `<button type="button" class="pagination-page-btn ${p === currentPage ? "active" : ""}" onclick="${onPageChangeFnName}(${p})">${p}</button>`;
    }).join("");

    bar.innerHTML = `
        <span class="muted-text">Mostrando <strong>${startIdx + 1}–${endIdx}</strong> de <strong>${totalItems}</strong></span>
        <div class="pagination-controls">
            <button type="button" class="pagination-page-btn" ${currentPage <= 1 ? "disabled" : ""} onclick="${onPageChangeFnName}(${currentPage - 1})">
                <i class="fa-solid fa-chevron-left"></i> Anterior
            </button>
            ${buttonsHtml}
            <button type="button" class="pagination-page-btn" ${currentPage >= totalPages ? "disabled" : ""} onclick="${onPageChangeFnName}(${currentPage + 1})">
                Siguiente <i class="fa-solid fa-chevron-right"></i>
            </button>
        </div>
    `;
}

function setPolizasPage(page) {
    polizasCurrentPage = page;
    renderPolizas();
}

function setClientesPage(page) {
    clientesCurrentPage = page;
    renderClientesPage();
}

function setSiniestrosPage(page) {
    siniestrosCurrentPage = page;
    renderSiniestros();
}

function onPolizaFilterChange() {
    polizasCurrentPage = 1;
    renderPolizas();
}

function onPolizaPageSizeChange() {
    polizasCurrentPage = 1;
    renderPolizas();
}

function onClienteFilterChange() {
    clientesCurrentPage = 1;
    renderClientesPage();
}

function onClientePageSizeChange() {
    clientesCurrentPage = 1;
    renderClientesPage();
}

function onSiniestroFilterChange() {
    siniestrosCurrentPage = 1;
    renderSiniestros();
}

function onSiniestroPageSizeChange() {
    siniestrosCurrentPage = 1;
    renderSiniestros();
}

function switchMainTab(tab) {
    if ((tab === "comisiones" || tab === "comercial") && !planPermiteOrdoc(tab)) {
        mostrarMejoraPlan(tab);
        return;
    }
    const viewComp = document.getElementById("view-companias");
    if (compDirty && tab !== "companias" && viewComp && !viewComp.classList.contains("hidden")) {
        confirmarSalidaCompania(() => switchMainTab(tab));
        return;
    }
    document.querySelectorAll(".nav-tab").forEach(btn => {
        btn.classList.toggle("active", btn.dataset.tab === tab);
    });
    document.getElementById("view-inicio").classList.toggle("hidden", tab !== "inicio");
    document.getElementById("view-polizas").classList.toggle("hidden", tab !== "polizas");
    document.getElementById("view-clientes").classList.toggle("hidden", tab !== "clientes");
    document.getElementById("view-companias").classList.toggle("hidden", tab !== "companias");
    document.getElementById("view-comisiones").classList.toggle("hidden", tab !== "comisiones");
    document.getElementById("view-siniestros").classList.toggle("hidden", tab !== "siniestros");
    document.getElementById("view-agenda").classList.toggle("hidden", tab !== "agenda");
    document.getElementById("view-perfil").classList.toggle("hidden", tab !== "perfil");
    document.getElementById("view-reportes").classList.toggle("hidden", tab !== "reportes");
    document.getElementById("view-comercial")?.classList.toggle("hidden", tab !== "comercial");
    document.getElementById("view-soporte")?.classList.toggle("hidden", tab !== "soporte");

    closeSidebarMobile();

    if (tab === "inicio") {
        renderHomeNotes();
        renderInicioClosableNotices();
    } else if (tab === "siniestros") {
        siniestrosCurrentPage = 1;
        populateSiniestroCompanyFilter();
        renderSiniestros();
    } else if (tab === "agenda") {
        renderAgendaView();
    } else if (tab === "clientes") {
        clientesCurrentPage = 1;
        populateClienteEtiquetasFilter();
        renderClientesPage();
    } else if (tab === "companias") {
        draftExtraLinksCompania = [];
        renderCompaniasWorkspace();
    } else if (tab === "comisiones") {
        populateComisionesSelectors();
        renderComisionesView();
    } else if (tab === "perfil") {
        renderPerfilView();
    } else if (tab === "reportes") {
        renderReportesView();
    } else if (tab === "soporte") {
        renderSoporteView();
    } else if (tab === "comercial") {
        comercialCurrentPage = 1;
        renderComercialView();
    } else {
        polizasCurrentPage = 1;
        renderPolizas();
    }
}

function initApp() {
    const comps = DB.getCompanias();
    if (!selectedCompaniaView || !comps.includes(selectedCompaniaView)) {
        selectedCompaniaView = comps[0] || null;
    }
    draftCbusPerfil = DB.getPasProfile().cbus.map(c => ({ ...c }));
    renderCompanyFiltersAndSelects();
    populateClientesSelect();
    populateRamoSelect();
    populateClienteEtiquetasFilter();
    renderPolizas();
    renderHomeNotes();
    renderClientesPage();
    renderCompaniasWorkspace();
    populateComisionesSelectors();
    renderComisionesView();
    renderSiniestros();
    renderAgendaView();
    renderPerfilView();
    syncSystemNotifications();
    renderInicioClosableNotices();
    actualizarBadgeComercial();
}

function openModal(id) {
    if (id === "modal-masiva" && !planPermiteOrdoc("importarExcel")) {
        mostrarMejoraPlan("importarExcel");
        return;
    }
    if (id === "modal-masiva") {
        renderCompanyFiltersAndSelects();
    }
    document.getElementById(id).classList.remove("hidden");
}

function closeModal(id) {
    document.getElementById(id).classList.add("hidden");
}

function openFilePreview(titulo, dataUrl, tipo, nombre) {
    if (!dataUrl) {
        alert("Este archivo no tiene vista previa almacenada.");
        return;
    }
    const titleEl = document.getElementById("preview-archivo-titulo");
    const bodyEl = document.getElementById("preview-archivo-body");
    const dlEl = document.getElementById("preview-archivo-download");

    if (titleEl) titleEl.innerHTML = `<i class="fa-solid fa-eye"></i> ${escapeHtml(titulo || nombre)}`;
    if (dlEl) {
        dlEl.href = dataUrl;
        dlEl.download = nombre || "archivo";
    }

    const lowerTipo = String(tipo || "").toLowerCase();
    const lowerName = String(nombre || "").toLowerCase();
    const isImage = lowerTipo.startsWith("image/") || dataUrl.startsWith("data:image/") || /\.(png|jpe?g|gif|webp|bmp)$/i.test(lowerName);
    const isPdf = lowerTipo.includes("pdf") || dataUrl.startsWith("data:application/pdf") || /\.pdf$/i.test(lowerName);

    if (isImage) {
        bodyEl.innerHTML = `<img src="${dataUrl}" alt="${escapeAttr(nombre)}">`;
    } else if (isPdf) {
        bodyEl.innerHTML = `<iframe src="${dataUrl}" title="${escapeAttr(nombre)}"></iframe>`;
    } else {
        bodyEl.innerHTML = `<div style="text-align:center;"><p class="muted-text">Vista previa directa disponible para imágenes y PDF. Podés descargar el archivo con el botón inferior.</p></div>`;
    }

    openModal("modal-preview-archivo");
}

// ==========================================
// 3A. EXPORTACIÓN A EXCEL
// ==========================================
function downloadWorkbookRows(rows, sheetName, fileNamePrefix) {
    if (typeof XLSX === "undefined") {
        alert("No se pudo cargar la librería de Excel.");
        return;
    }
    if (!Array.isArray(rows) || rows.length === 0) {
        alert("No hay datos disponibles para exportar a Excel.");
        return;
    }
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
    const dateStamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `${fileNamePrefix}_${dateStamp}.xlsx`);
}

function splitClienteNombreParaExcel(cliente) {
    if (cliente && cliente.tipoCliente === "EMPRESA") {
        return { nombre: "", apellido: cliente.razonSocial || cliente.nombre || "" };
    }
    const raw = String((cliente && cliente.nombre) || "").trim();
    if (cliente && (cliente.apellido || cliente.primerNombre)) {
        return {
            nombre: cliente.primerNombre || "",
            apellido: cliente.apellido || ""
        };
    }
    if (raw.includes(",")) {
        const parts = raw.split(",");
        return {
            apellido: parts[0].trim(),
            nombre: parts.slice(1).join(",").trim()
        };
    }
    const parts = raw.split(/\s+/).filter(Boolean);
    if (parts.length <= 1) {
        return { nombre: parts[0] || "", apellido: "" };
    }
    return {
        apellido: parts[0],
        nombre: parts.slice(1).join(" ")
    };
}

function exportPolizasExcel() {
    const allPolizas = DB.getPolizas();
    const polizas = currentCompanyFilter === "TODAS"
        ? allPolizas
        : allPolizas.filter(p => p.compania === currentCompanyFilter);

    if (polizas.length === 0) {
        alert(currentCompanyFilter === "TODAS"
            ? "No hay pólizas en la cartera para exportar."
            : `No hay pólizas cargadas para la compañía "${currentCompanyFilter}".`);
        return;
    }

    const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));

    const rows = polizas.map(p => {
        const b = p.bien || {};
        const cli = clientesById.get(p.clienteId) || {
            nombre: p.clienteNombre || "",
            dni: p.clienteDni || "",
            domicilio: p.clienteDomicilio || "",
            telefono: p.clienteTelefono || "",
            mail: p.clienteMail || ""
        };
        const { nombre, apellido } = splitClienteNombreParaExcel(cli);

        return {
            "Nombre": nombre,
            "Apellido": apellido,
            "DNI": p.clienteDni || cli.dni || "",
            "Póliza": p.numero || "",
            "Domicilio": p.clienteDomicilio || cli.domicilio || "",
            "Teléfono": p.clienteTelefono || cli.telefono || "",
            "Correo electrónico": p.clienteMail || cli.mail || "",
            "Ramo": p.ramo || b.tipo || "",
            "Marca": b.marca || "",
            "Modelo": b.modelo || "",
            "Año": b.anio || "",
            "Patente": b.patente || "",
            "Motor": b.motor || "",
            "Chasis": b.chasis || "",
            "Cobertura": b.cobertura || b.rubro || b.detalle || "",
            "Compañía": p.compania || "",
            "Inicio Vigencia": formatDate(p.inicioVigencia),
            "Fin Vigencia": formatDate(p.finVigencia),
            "Forma de Pago": p.pago || "",
            "Estado": getPolizaVigenciaStatus(p),
            "Premio actual": (getPremioResumen(p) || {}).actual ? getPremioResumen(p).actual.monto : "",
            "Premio desde": (getPremioResumen(p) || {}).actual ? formatDate(getPremioResumen(p).actual.fecha) : "",
            "Aumento acumulado %": (getPremioResumen(p) || {}).totalPct != null ? Math.round(getPremioResumen(p).totalPct * 10) / 10 : "",
            "Etiquetas": getEtiquetasPoliza(p).join(", "),
            "Nota": p.nota || ""
        };
    });

    const slugComp = currentCompanyFilter === "TODAS"
        ? "Toda_Cartera"
        : currentCompanyFilter.replace(/[^a-zA-Z0-9]+/g, "_");
    downloadWorkbookRows(rows, "Polizas", `Ordoc_Polizas_${slugComp}`);
}

function exportClientesExcel() {
    const clientes = DB.getClientes();
    const polizas = DB.getPolizas();
    const rows = clientes.map(c => {
        const cliPolizas = polizas.filter(p => p.clienteId === c.id);
        const vigentes = cliPolizas.filter(p => getPolizaVigenciaStatus(p) === "VIGENTE").map(p => `#${p.numero} (${p.compania})`).join(" | ");
        return {
            "Tipo": c.tipoCliente || "PERSONA",
            "Asegurado": c.nombre || "",
            "DNI / CUIT": c.dni || "",
            "Etiquetas": (c.etiquetas || []).join(", "),
            "Domicilio": c.domicilio || "",
            "Teléfono": c.telefono || "",
            "Email": c.mail || "",
            "Estado Datos": getFaltantesCliente(c).length > 0 ? "Incompleto" : "Completo",
            "Datos Faltantes": getFaltantesCliente(c).join(", ") || "Ninguno",
            "Cantidad Pólizas": cliPolizas.length,
            "Pólizas Vigentes": vigentes,
            "Nota": c.nota || ""
        };
    });
    downloadWorkbookRows(rows, "Asegurados", "Ordoc_Asegurados");
}

function exportSiniestrosExcel() {
    const list = getFilteredSiniestrosList();
    if (list.length === 0) {
        alert("No hay siniestros para exportar con los filtros actuales.");
        return;
    }

    const rows = list.map(s => {
        const stInfo = SINIESTRO_ESTADOS[s.estado] || { label: s.estado, closed: false };
        const tram = s.tramitador || {};
        const dias = getDaysElapsedFromDate(s.fecha);
        const gestResumen = (s.gestiones || []).map(g => `[${g.fechaHora}] ${g.texto}`).join(" | ");
        return {
            "N° Siniestro": s.numero || "",
            "Fecha Siniestro": formatDate(s.fecha),
            "Días Transcurridos": dias !== null ? dias : "",
            "Asegurado / Cliente": s.clienteNombre || "",
            "DNI / CUIT": s.clienteDni || "",
            "Compañía": s.compania || "",
            "N° Póliza": s.polizaNumero || "",
            "Estado": stInfo.label,
            "Fecha de cierre": s.fechaCierre ? formatDate(s.fechaCierre) : "",
            "Días en resolverse": s.fechaCierre ? getDiasResolucionSiniestro(s.fecha, s.fechaCierre) : "",
            "Tramitador": tram.nombre || "",
            "Tel. Tramitador": tram.telefono || "",
            "Mail Tramitador": tram.mail || "",
            "Detalle": s.detalle || "",
            "Cantidad Gestiones": (s.gestiones || []).length,
            "Gestiones": gestResumen,
            "Aviso": s.avisoTexto || "",
            "Fecha Aviso": s.avisoFecha ? formatDate(s.avisoFecha) : ""
        };
    });

    downloadWorkbookRows(rows, "Siniestros", "Ordoc_Siniestros");
}

function exportComisionesExcel() {
    const allComs = DB.getComisiones();
    const metaMap = DB.getCompaniasMetaMap();
    const compSel = document.getElementById("comision-compania-select")?.value || DB.getCompanias()[0] || "";
    const yearSel = document.getElementById("comision-anio-select")?.value || "2026";

    if (!compSel) {
        alert("Seleccione una compañía para descargar su Excel de comisiones.");
        return;
    }

    const cuit = (metaMap[compSel] && metaMap[compSel].cuit) || "";
    const yearsObj = allComs[compSel] || {};
    const rows = [];

    const yearsToExport = Object.keys(yearsObj).length > 0 ? Object.keys(yearsObj).sort() : [yearSel];
    yearsToExport.forEach(yr => {
        const monthsObj = yearsObj[yr] || {};
        for (let m = 0; m < 12; m++) {
            const entry = monthsObj[m] || {};
            rows.push({
                "Compañía": compSel,
                "CUIT Compañía": cuit,
                "Año": yr,
                "Mes": MESES_NOMBRE[m],
                "Estado Factura": entry.enviada ? "Enviada" : "Pendiente",
                "Fecha y Hora Envío": entry.fechaEnvio || "",
                "Monto Facturado ($)": entry.monto !== "" && entry.monto !== undefined && entry.monto !== null ? Number(entry.monto) : 0,
                "Nota": entry.nota || ""
            });
        }
    });

    const slugComp = compSel.replace(/[^a-zA-Z0-9]+/g, "_");
    downloadWorkbookRows(rows, `Comisiones_${compSel}`, `Ordoc_Comisiones_${slugComp}`);
}

// ==========================================
// 3B. SISTEMA DE NOTIFICACIONES
// ==========================================
const NOTIF_MAX_REGISTROS = 600;

function pushNotification({ eventKey, tipo, mensaje, fechaHora = null, actividad = false, categoria = "" }) {
    const list = DB.getNotificaciones();
    if (eventKey && list.some(n => n.eventKey === eventKey)) {
        return;
    }
    const nowStr = fechaHora || formatNowDateTime();
    list.unshift({
        id: nextUid("NOTIF"),
        eventKey: eventKey || nextUid("EV"),
        tipo: tipo || "Aviso",
        mensaje,
        fechaHora: nowStr,
        actividad: !!actividad,
        categoria: categoria || "",
        // Lo que hace el propio usuario queda registrado, pero no suma al contador de avisos sin leer
        leida: !!actividad
    });
    DB.saveAllNotificaciones(list.slice(0, NOTIF_MAX_REGISTROS));
}

// ---- Registro de actividad: todo lo que se carga, modifica o elimina queda en la campanita ----
const ACTIVIDAD_CATEGORIAS = {
    ASEGURADO: { label: "Asegurado", icon: "fa-user" },
    POLIZA: { label: "Póliza", icon: "fa-file-shield" },
    PREMIO: { label: "Premio", icon: "fa-money-bill-trend-up" },
    SINIESTRO: { label: "Siniestro", icon: "fa-car-burst" },
    IMPORTACION: { label: "Importación", icon: "fa-file-excel" },
    COMPANIA: { label: "Compañía", icon: "fa-building" },
    AGENDA: { label: "Agenda", icon: "fa-calendar-days" },
    COMISION: { label: "Comisión", icon: "fa-coins" },
    SOPORTE: { label: "Soporte", icon: "fa-headset" },
    PERFIL: { label: "Perfil", icon: "fa-id-card" }
};

function registrarActividad(categoria, mensaje) {
    const cat = ACTIVIDAD_CATEGORIAS[categoria] || { label: "Actividad" };
    try {
        pushNotification({
            tipo: cat.label,
            mensaje,
            actividad: true,
            categoria
        });
        renderNotificationBell();
        const modalNotif = document.getElementById("modal-notificaciones");
        if (modalNotif && !modalNotif.classList.contains("hidden")) renderAllNotificationsModal();
    } catch (err) {
        console.error("No se pudo registrar la actividad", err);
    }
}

let notifFiltroActual = "TODAS"; // TODAS | AVISOS | ACTIVIDAD

function setNotifFiltro(filtro) {
    notifFiltroActual = filtro;
    document.querySelectorAll("[data-notif-filtro]").forEach(btn => {
        btn.classList.toggle("active", btn.dataset.notifFiltro === filtro);
    });
    renderNotificationBell();
    renderAllNotificationsModal();
}

function filtrarNotificaciones(list) {
    if (notifFiltroActual === "AVISOS") return list.filter(n => !n.actividad);
    if (notifFiltroActual === "ACTIVIDAD") return list.filter(n => n.actividad);
    return list;
}

function notifIconHtml(n) {
    if (n.actividad) {
        const cat = ACTIVIDAD_CATEGORIAS[n.categoria];
        return `<i class="fa-solid ${cat ? cat.icon : "fa-clock-rotate-left"}"></i>`;
    }
    return `<i class="fa-solid fa-bell"></i>`;
}

function formatNowDateTime() {
    const d = new Date();
    const dd = String(d.getDate()).padStart(2, "0");
    const mm = String(d.getMonth() + 1).padStart(2, "0");
    const yyyy = d.getFullYear();
    const hh = String(d.getHours()).padStart(2, "0");
    const min = String(d.getMinutes()).padStart(2, "0");
    return `${dd}/${mm}/${yyyy} ${hh}:${min}`;
}

function formatDateTimeInputValue(dateObj = new Date()) {
    const yyyy = dateObj.getFullYear();
    const mm = String(dateObj.getMonth() + 1).padStart(2, "0");
    const dd = String(dateObj.getDate()).padStart(2, "0");
    const hh = String(dateObj.getHours()).padStart(2, "0");
    const min = String(dateObj.getMinutes()).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}T${hh}:${min}`;
}

function formatDateTimeFromInput(isoLocal) {
    if (!isoLocal) return formatNowDateTime();
    const [datePart, timePart] = String(isoLocal).split("T");
    if (!datePart) return formatNowDateTime();
    const [y, m, d] = datePart.split("-");
    const hm = (timePart || "00:00").slice(0, 5);
    if (!y || !m || !d) return formatNowDateTime();
    return `${d}/${m}/${y} ${hm}`;
}

function getAgendaEventosForDate(isoDateStr) {
    if (!isoDateStr) return [];
    return DB.getAgendaEventos()
        .filter(ev => ev.fecha === isoDateStr)
        .sort((a, b) => String(a.hora || "99:99").localeCompare(String(b.hora || "99:99")));
}

function syncSystemNotifications() {
    const todayKey = getTodayIsoLocal();

    DB.getPolizas().forEach(p => {
        if (isCobranzaVenceHoy(p)) {
            pushNotification({
                eventKey: `COB_HOY_${todayKey}_${p.id}_${getEffectiveCobranzaDate(p)}`,
                tipo: "Cobranza Efectivo",
                mensaje: `Póliza #${p.numero} de ${p.clienteNombre} (${p.compania}) en efectivo — Vence hoy.`
            });
        }
    });

    DB.getSiniestros().forEach(s => {
        const stInfo = SINIESTRO_ESTADOS[s.estado] || { closed: false };
        if (!stInfo.closed && s.avisoTexto && !s.avisoResuelto) {
            const avisoKey = s.avisoFecha || todayKey;
            pushNotification({
                eventKey: `SIN_AVISO_${s.id}_${avisoKey}_${s.avisoTexto}`,
                tipo: "Siniestro / Reclamo",
                mensaje: `Sin. #${s.numero} (${s.clienteNombre}): ${s.avisoTexto}${s.avisoFecha ? ` (Fecha: ${formatDate(s.avisoFecha)})` : ""}.`
            });
        }
    });

    DB.getPolizas().forEach(p => {
        if (p.estado === "ANULADA" || !p.noRenovacionAuto || !p.finVigencia) return;
        const days = getDaysUntilDate(p.finVigencia);
        if (days !== null && days >= 0 && days <= 15) {
            pushNotification({
                eventKey: `REN_${todayKey}_${p.id}_${days}`,
                tipo: "Renovación",
                mensaje: `Póliza #${p.numero} de ${p.clienteNombre} (${p.compania}) vence en ${days} día(s) (${formatDate(p.finVigencia)}).`
            });
        }
    });

    const agendaHoy = getAgendaEventosForDate(todayKey);
    agendaHoy.forEach(ev => {
        pushNotification({
            eventKey: `AG_HOY_${todayKey}_${ev.id}`,
            tipo: "Agenda Hoy",
            mensaje: `Hoy (${formatDate(todayKey)})${ev.hora ? ` ${ev.hora}` : ""}: ${ev.titulo} [${ev.tipo || "Evento"}].`
        });
    });

    const agendaBadge = document.getElementById("agenda-today-badge");
    if (agendaBadge) {
        if (agendaHoy.length > 0) {
            agendaBadge.textContent = agendaHoy.length;
            agendaBadge.classList.remove("hidden");
        } else {
            agendaBadge.classList.add("hidden");
        }
    }

    const incompletos = DB.getClientes().filter(isClienteIncompleto);
    const navBadge = document.getElementById("clientes-incomplete-badge");
    if (navBadge) {
        if (incompletos.length > 0) {
            navBadge.textContent = incompletos.length;
            navBadge.classList.remove("hidden");
        } else {
            navBadge.classList.add("hidden");
        }
    }

    renderNotificationBell();
}

function dismissInicioNotice(noticeKey) {
    const dismissed = new Set(DB.getDismissedInicioNotices());
    dismissed.add(noticeKey);
    DB.saveDismissedInicioNotices(Array.from(dismissed));
    renderInicioClosableNotices();
}

function renderInicioClosableNotices() {
    const container = document.getElementById("inicio-closable-notices");
    if (!container) return;

    const dismissed = new Set(DB.getDismissedInicioNotices());
    const todayKey = getTodayIsoLocal();
    const agendaHoy = getAgendaEventosForDate(todayKey);
    const polizas = DB.getPolizas();
    const siniestros = DB.getSiniestros();
    const incompletos = DB.getClientes().filter(isClienteIncompleto);

    const cobranzas = polizas.filter(p => {
        if (getPolizaVigenciaStatus(p) !== "VIGENTE") return false;
        if (!normalizeSearchText(p.pago).includes("efectivo")) return false;
        if (p.avisoCobranzaActivo === false) return false;
        const days = getDaysUntilDate(getEffectiveCobranzaDate(p));
        return days !== null && days >= -2 && days <= 5;
    });

    const sinAvisos = siniestros.filter(s =>
        !(SINIESTRO_ESTADOS[s.estado]?.closed) && s.avisoTexto && !s.avisoResuelto
    );

    const renovaciones = polizas.filter(p => {
        if (p.estado === "ANULADA" || !p.noRenovacionAuto || !p.finVigencia) return false;
        const days = getDaysUntilDate(p.finVigencia);
        return days !== null && days <= 15 && days >= -5;
    });

    const cards = [];

    if (agendaHoy.length > 0 && !dismissed.has(`agenda_hoy_${todayKey}`)) {
        cards.push(`
            <div class="closable-notice-card notice-agenda">
                <div>
                    <div class="closable-notice-title" style="color:#0369a1;">
                        <i class="fa-solid fa-calendar-day"></i> Eventos programados para hoy (${formatDate(todayKey)}): ${agendaHoy.length}
                    </div>
                    <div class="closable-notice-items">
                        ${agendaHoy.map(ev => {
                            const href = normalizeUrl(ev.link);
                            const linkPart = href ? ` <a href="${escapeAttr(href)}" target="_blank" rel="noopener noreferrer" class="agenda-meeting-link"><i class="fa-solid fa-video"></i> Abrir enlace</a>` : "";
                            return `• ${ev.hora ? `<strong>${escapeHtml(ev.hora)}</strong> — ` : ""}<strong>${escapeHtml(ev.titulo)}</strong> <span class="muted-text">(${escapeHtml(ev.tipo || "Evento")})</span>${linkPart}${ev.notas ? ` — ${escapeHtml(ev.notas)}` : ""}`;
                        }).join("<br>")}
                    </div>
                </div>
                <div class="actions-cell">
                    <button type="button" class="btn-primary btn-xs" onclick="switchMainTab('agenda')">Ver Agenda</button>
                    <button type="button" class="btn-outline-dark btn-xs" onclick="dismissInicioNotice('agenda_hoy_${todayKey}')" title="Cerrar aviso">
                        <i class="fa-solid fa-xmark"></i> Cerrar
                    </button>
                </div>
            </div>
        `);
    }

    if (incompletos.length > 0 && !dismissed.has("incomplete_clients")) {
        cards.push(`
            <div class="closable-notice-card notice-info">
                <div>
                    <div class="closable-notice-title" style="color:#1d4ed8;">
                        <i class="fa-solid fa-user-pen"></i> Asegurados incompletos / con datos faltantes (${incompletos.length})
                    </div>
                    <div class="closable-notice-items">
                        Hay asegurados con datos incompletos (falta domicilio, teléfono o correo electrónico). Podés cerrar este aviso y consultarlo en la campanita.
                    </div>
                </div>
                <div class="actions-cell">
                    <button type="button" class="btn-warning btn-xs" onclick="switchMainTab('clientes'); setClientIncompleteFilter(true);">
                        Revisar
                    </button>
                    <button type="button" class="btn-outline-dark btn-xs" onclick="dismissInicioNotice('incomplete_clients')" title="Cerrar aviso">
                        <i class="fa-solid fa-xmark"></i> Cerrar
                    </button>
                </div>
            </div>
        `);
    }

    if (cobranzas.length > 0 && !dismissed.has("cobranza_efectivo")) {
        cards.push(`
            <div class="closable-notice-card notice-cobranza">
                <div>
                    <div class="closable-notice-title" style="color:#047857;">
                        <i class="fa-solid fa-money-bill-transfer"></i> Avisos de Cobranza en Efectivo (${cobranzas.length})
                    </div>
                    <div class="closable-notice-items">
                        ${cobranzas.map(p => `
                            <div style="display:flex; justify-content:space-between; align-items:center; gap:0.5rem; flex-wrap:wrap; margin-bottom:0.25rem;">
                                <span>• <strong>${escapeHtml(p.clienteNombre)}</strong> — Póliza #${escapeHtml(p.numero)} (${escapeHtml(p.compania)}) • Vto: <strong>${formatDate(getEffectiveCobranzaDate(p))}</strong></span>
                                ${renderPagoButtonHtml(p)}
                            </div>
                        `).join("")}
                    </div>
                </div>
                <div class="actions-cell">
                    <button type="button" class="btn-secondary btn-xs" onclick="goToCobranzaEfectivo()">Ver en Pólizas</button>
                    <button type="button" class="btn-outline-dark btn-xs" onclick="dismissInicioNotice('cobranza_efectivo')" title="Cerrar aviso">
                        <i class="fa-solid fa-xmark"></i> Cerrar
                    </button>
                </div>
            </div>
        `);
    }

    if (sinAvisos.length > 0 && !dismissed.has("siniestros_avisos")) {
        cards.push(`
            <div class="closable-notice-card notice-siniestro">
                <div>
                    <div class="closable-notice-title" style="color:#b91c1c;">
                        <i class="fa-solid fa-clipboard-list"></i> Recordatorios de Siniestros (${sinAvisos.length})
                    </div>
                    <div class="closable-notice-items">
                        ${sinAvisos.map(s => `• <strong>Sin. #${escapeHtml(s.numero)}</strong> (${escapeHtml(s.clienteNombre)}): ${escapeHtml(s.avisoTexto)}`).join("<br>")}
                    </div>
                </div>
                <div class="actions-cell">
                    <button type="button" class="btn-danger btn-xs" onclick="switchMainTab('siniestros')">Ir a Siniestros</button>
                    <button type="button" class="btn-outline-dark btn-xs" onclick="dismissInicioNotice('siniestros_avisos')" title="Cerrar aviso">
                        <i class="fa-solid fa-xmark"></i> Cerrar
                    </button>
                </div>
            </div>
        `);
    }

    if (renovaciones.length > 0 && !dismissed.has("renovaciones_15d")) {
        cards.push(`
            <div class="closable-notice-card">
                <div>
                    <div class="closable-notice-title" style="color:#b45309;">
                        <i class="fa-solid fa-bell"></i> Renovaciones próximas (15 días - No automáticas: ${renovaciones.length})
                    </div>
                    <div class="closable-notice-items">
                        ${renovaciones.map(p => `• <strong>${escapeHtml(p.clienteNombre)}</strong> — Póliza #${escapeHtml(p.numero)} (${escapeHtml(p.compania)}) vence el ${formatDate(p.finVigencia)}`).join("<br>")}
                    </div>
                </div>
                <div class="actions-cell">
                    <button type="button" class="btn-primary btn-xs" onclick="switchMainTab('polizas')">Ver Pólizas</button>
                    <button type="button" class="btn-outline-dark btn-xs" onclick="dismissInicioNotice('renovaciones_15d')" title="Cerrar aviso">
                        <i class="fa-solid fa-xmark"></i> Cerrar
                    </button>
                </div>
            </div>
        `);
    }

    container.innerHTML = cards.join("");
}

function renderNotificationBell() {
    const list = DB.getNotificaciones();
    const unread = list.filter(n => !n.leida);
    const badge = document.getElementById("notif-unread-badge");
    const ddList = document.getElementById("notif-dropdown-list");

    if (badge) {
        if (unread.length > 0) {
            badge.textContent = unread.length > 99 ? "99+" : unread.length;
            badge.classList.remove("hidden");
        } else {
            badge.classList.add("hidden");
        }
    }

    if (ddList) {
        const visibles = filtrarNotificaciones(list);
        if (visibles.length === 0) {
            ddList.innerHTML = `<div class="notif-dropdown-item"><span class="muted-text">${notifFiltroActual === "ACTIVIDAD" ? "Todavía no hay actividad registrada." : "No hay notificaciones registradas todavía."}</span></div>`;
        } else {
            ddList.innerHTML = visibles.slice(0, 12).map(n => `
                <div class="notif-dropdown-item ${n.leida ? "" : "unread"} ${n.actividad ? "is-actividad" : ""}" onclick="markSingleNotifRead('${n.id}')">
                    <div style="display:flex; justify-content:space-between; gap:0.4rem;">
                        <strong><span class="notif-item-icon">${notifIconHtml(n)}</span> ${escapeHtml(n.tipo)}</strong>
                        <span class="muted-text" style="font-size:0.7rem;">${escapeHtml(n.fechaHora)}</span>
                    </div>
                    <div>${escapeHtml(n.mensaje)}</div>
                </div>
            `).join("");
        }
    }
}

function toggleNotifDropdown(ev) {
    ev.stopPropagation();
    const dd = document.getElementById("notif-dropdown");
    if (!dd) return;
    renderNotificationBell();
    dd.classList.toggle("hidden");
}

function markSingleNotifRead(id) {
    const list = DB.getNotificaciones().map(n => n.id === id ? { ...n, leida: true } : n);
    DB.saveAllNotificaciones(list);
    renderNotificationBell();
    renderAllNotificationsModal();
}

function markAllNotifRead() {
    const list = DB.getNotificaciones().map(n => ({ ...n, leida: true }));
    DB.saveAllNotificaciones(list);
    renderNotificationBell();
    renderAllNotificationsModal();
}

function clearNotifHistory() {
    if (!confirm("¿Desea borrar todo el historial de notificaciones?")) return;
    DB.saveAllNotificaciones([]);
    renderNotificationBell();
    renderAllNotificationsModal();
}

function openAllNotificationsModal() {
    const dd = document.getElementById("notif-dropdown");
    if (dd) dd.classList.add("hidden");
    renderAllNotificationsModal();
    openModal("modal-notificaciones");
}

function renderAllNotificationsModal() {
    const tbody = document.getElementById("all-notifications-tbody");
    const counter = document.getElementById("notif-total-counter");
    if (!tbody) return;

    const all = DB.getNotificaciones();
    const term = normalizeSearchText(document.getElementById("notif-search")?.value || "");
    let list = filtrarNotificaciones(all);
    if (term) list = list.filter(n => normalizeSearchText(`${n.tipo} ${n.mensaje} ${n.fechaHora}`).includes(term));
    if (counter) {
        const nAct = all.filter(n => n.actividad).length;
        counter.textContent = `${list.length} de ${all.length} registro(s) · ${all.length - nAct} aviso(s) · ${nAct} de actividad`;
    }

    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="5" style="text-align:center; padding:1.5rem; color:#6b7280;">No hay registros para mostrar.</td></tr>`;
        return;
    }

    tbody.innerHTML = list.map(n => `
        <tr class="${n.leida ? "" : "notif-row-unread"}">
            <td><strong>${escapeHtml(n.fechaHora)}</strong></td>
            <td><span class="badge ${n.actividad ? "badge-actividad" : "badge-info"}">${notifIconHtml(n)} ${escapeHtml(n.tipo)}</span></td>
            <td>${escapeHtml(n.mensaje)}</td>
            <td>${n.actividad ? `<span class="badge badge-rejected">Registro</span>` : (n.leida ? `<span class="badge badge-rejected">Leída</span>` : `<span class="badge badge-warn">Nueva</span>`)}</td>
            <td>
                ${n.leida
                    ? `<span class="muted-text">—</span>`
                    : `<button type="button" class="btn-outline-dark btn-xs" onclick="markSingleNotifRead('${n.id}')">Marcar leída</button>`}
            </td>
        </tr>
    `).join("");
}

function renderCompanyFiltersAndSelects() {
    const companias = DB.getCompanias();
    if (currentCompanyFilter !== "TODAS" && !companias.includes(currentCompanyFilter)) {
        currentCompanyFilter = "TODAS";
    }

    const filterSelect = document.getElementById("filter-pol-compania");
    if (filterSelect) {
        filterSelect.innerHTML = `<option value="TODAS">Todas</option>`;
        companias.forEach(comp => {
            const opt = document.createElement("option");
            opt.value = comp;
            opt.textContent = comp;
            if (currentCompanyFilter === comp) opt.selected = true;
            filterSelect.appendChild(opt);
        });
    }

    const ramoSelect = document.getElementById("filter-pol-ramo");
    if (ramoSelect) {
        const prevRamo = ramoSelect.value || "TODOS";
        const polizasRamos = DB.getPolizas().map(p => (p.ramo || (p.bien && p.bien.tipo) || "").trim()).filter(Boolean);
        const allRamos = Array.from(new Set([...RAMOS_LISTA, ...polizasRamos])).sort((a, b) => a.localeCompare(b, "es"));
        ramoSelect.innerHTML = `<option value="TODOS">Todos</option>`;
        allRamos.forEach(r => {
            const opt = document.createElement("option");
            opt.value = r;
            opt.textContent = r;
            if (r === prevRamo) opt.selected = true;
            ramoSelect.appendChild(opt);
        });
    }

    fillCompanySelect("pol-compania", companias);
    fillCompanySelect("masiva-compania", companias);
    populateSiniestroCompanyFilter();
    populateComisionesSelectors();
}

function onSelectFilterCompania() {
    const sel = document.getElementById("filter-pol-compania");
    currentCompanyFilter = sel ? sel.value : "TODAS";
    polizasCurrentPage = 1;
    renderPolizas();
}

function selectCompanyFilter(company) {
    editingContactoId = null;
    currentCompanyFilter = company;
    polizasCurrentPage = 1;
    const sel = document.getElementById("filter-pol-compania");
    if (sel) sel.value = company;
    renderPolizas();
}

function fillCompanySelect(selectId, companias, selectedVal = "") {
    const sel = document.getElementById(selectId);
    if (!sel) return;
    const prev = selectedVal || sel.value;
    sel.innerHTML = "";
    if (companias.length === 0) {
        const opt = document.createElement("option");
        opt.value = "";
        opt.textContent = "Sin compañías (agregue una)";
        sel.appendChild(opt);
        return;
    }
    companias.forEach(c => {
        const opt = document.createElement("option");
        opt.value = c;
        opt.textContent = c;
        if (c === prev) opt.selected = true;
        sel.appendChild(opt);
    });
}

// ==========================================
// 3C. COMPAÑÍAS
// ==========================================
let companiaSuggestionsActive = [];

function onNuevaCompaniaInput() {
    const inp = document.getElementById("nueva-compania-nombre");
    const box = document.getElementById("nueva-compania-suggestions");
    if (!inp || !box) return;
    box.dataset.mode = "filter";
    box.classList.remove("is-all");

    const q = normalizeSearchText(inp.value);
    if (!q) {
        box.classList.add("hidden");
        box.innerHTML = "";
        return;
    }

    const yaAgregadas = new Set(DB.getCompanias().map(normalizeSearchText));
    companiaSuggestionsActive = CATALOGO_COMPANIAS.filter(c =>
        !yaAgregadas.has(normalizeSearchText(c.nombre)) &&
        (normalizeSearchText(c.nombre).includes(q) || normalizeSearchText(c.cuit).includes(q))
    ).slice(0, 8);

    if (companiaSuggestionsActive.length === 0) {
        box.classList.add("hidden");
        box.innerHTML = "";
        return;
    }

    box.innerHTML = companiaSuggestionsActive.map((c, idx) => `
        <button type="button" class="compania-suggestion-btn" onmousedown="event.preventDefault(); pickSuggestedCompania(${idx})">
            <div>
                <strong>${escapeHtml(c.nombre)}</strong>
                <div class="muted-text" style="font-size:0.7rem;">CUIT: ${escapeHtml(c.cuit)}</div>
            </div>
            <a href="${escapeAttr(c.web)}" target="_blank" rel="noopener noreferrer" onmousedown="event.stopPropagation();" onclick="event.stopPropagation();" class="link-web-icono" title="Abrir la web de la compañía" aria-label="Abrir la web de la compañía"><i class="fa-solid fa-globe"></i></a>
        </button>
    `).join("");
    box.classList.remove("hidden");
}

function hideCompaniaSuggestions() {
    const box = document.getElementById("nueva-compania-suggestions");
    if (box) {
        box.classList.add("hidden");
        box.classList.remove("is-all");
        box.dataset.mode = "";
        box.innerHTML = "";
    }
}

// "Ver todas": muestra el catálogo completo de compañías (las que ya están agregadas figuran como tales)
function toggleTodasCompanias() {
    const box = document.getElementById("nueva-compania-suggestions");
    if (!box) return;
    if (!box.classList.contains("hidden") && box.dataset.mode === "all") {
        hideCompaniaSuggestions();
        return;
    }
    const yaAgregadas = new Set(DB.getCompanias().map(normalizeSearchText));
    companiaSuggestionsActive = [...CATALOGO_COMPANIAS].sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    const disponibles = companiaSuggestionsActive.filter(c => !yaAgregadas.has(normalizeSearchText(c.nombre))).length;
    box.innerHTML = `<div class="compania-suggestions-head">Catálogo completo: ${companiaSuggestionsActive.length} compañías (${disponibles} sin agregar)</div>` +
        companiaSuggestionsActive.map((c, idx) => {
            const agregada = yaAgregadas.has(normalizeSearchText(c.nombre));
            return agregada
                ? `<div class="compania-suggestion-btn is-added">
                        <div><strong>${escapeHtml(c.nombre)}</strong><div class="muted-text" style="font-size:0.7rem;">CUIT: ${escapeHtml(c.cuit)}</div></div>
                        <span class="muted-text" style="font-size:0.72rem;"><i class="fa-solid fa-check"></i> Ya agregada</span>
                   </div>`
                : `<button type="button" class="compania-suggestion-btn" onmousedown="event.preventDefault(); pickSuggestedCompania(${idx})">
                        <div><strong>${escapeHtml(c.nombre)}</strong><div class="muted-text" style="font-size:0.7rem;">CUIT: ${escapeHtml(c.cuit)}</div></div>
                        <a href="${escapeAttr(c.web)}" target="_blank" rel="noopener noreferrer" onmousedown="event.stopPropagation();" onclick="event.stopPropagation();" class="link-web-icono" title="Abrir la web de la compañía" aria-label="Abrir la web de la compañía"><i class="fa-solid fa-globe"></i></a>
                   </button>`;
        }).join("");
    box.dataset.mode = "all";
    box.classList.add("is-all");
    box.classList.remove("hidden");
}

document.addEventListener("click", (e) => {
    const box = document.getElementById("nueva-compania-suggestions");
    if (!box || box.classList.contains("hidden") || box.dataset.mode !== "all") return;
    if (e.target.closest(".nueva-compania-input-wrap") || e.target.closest("#btn-ver-todas-companias")) return;
    hideCompaniaSuggestions();
});

function pickSuggestedCompania(idx) {
    const c = companiaSuggestionsActive[idx];
    if (!c) return;
    document.getElementById("nueva-compania-nombre").value = c.nombre;
    document.getElementById("nueva-compania-cuit").value = c.cuit;
    document.getElementById("nueva-compania-web").value = c.web;
    hideCompaniaSuggestions();
}

document.getElementById("form-nueva-compania").addEventListener("submit", (e) => {
    e.preventDefault();
    if (compDirty) {
        confirmarSalidaCompania(() => document.getElementById("form-nueva-compania").requestSubmit());
        return;
    }
    const inputNombre = document.getElementById("nueva-compania-nombre");
    const inputCuit = document.getElementById("nueva-compania-cuit");
    const inputWeb = document.getElementById("nueva-compania-web");
    const inputCodigo = document.getElementById("nueva-compania-codigo");

    const nombre = inputNombre.value.trim();
    const cuit = inputCuit.value.trim();
    const web = (inputWeb.value || "").trim();
    const codigoPas = inputCodigo.value.trim();
    if (!nombre) return;

    const catMatch = CATALOGO_COMPANIAS.find(c => normalizeSearchText(c.nombre) === normalizeSearchText(nombre));
    const finalCuit = cuit || (catMatch ? catMatch.cuit : "");
    const finalWeb = web || (catMatch ? catMatch.web : "");

    const companias = DB.getCompanias();
    if (companias.some(c => normalizeSearchText(c) === normalizeSearchText(nombre))) {
        alert("Esa compañía ya existe.");
        return;
    }
    const maxComp = limitePlanOrdoc("companias");
    if (maxComp !== null && companias.length >= maxComp) {
        mostrarMejoraPlan("companias");
        return;
    }

    companias.push(nombre);
    DB.saveAllCompanias(companias);
    DB.saveCompaniaMeta(nombre, {
        ...defaultCompanyMeta(nombre),
        cuit: finalCuit,
        web: finalWeb,
        codigoPas
    });
    registrarActividad("COMPANIA", `Se agregó la compañía ${nombre}.`);

    selectedCompaniaView = nombre;
    draftExtraLinksCompania = [];
    inputNombre.value = "";
    inputCuit.value = "";
    inputWeb.value = "";
    inputCodigo.value = "";
    hideCompaniaSuggestions();
    renderCompanyFiltersAndSelects();
    renderCompaniasWorkspace();
});

// Ventana de confirmación propia (reemplaza al confirm() del navegador)
function ordoConfirm({ titulo, mensaje, confirmarTxt = "Confirmar", cancelarTxt = "Cancelar", peligro = false }) {
    return new Promise(resolve => {
        const modal = document.getElementById("modal-confirmar");
        if (!modal) { resolve(confirm(mensaje.replace(/<[^>]+>/g, ""))); return; }
        document.getElementById("modal-confirmar-titulo").innerHTML =
            `<i class="fa-solid ${peligro ? "fa-triangle-exclamation" : "fa-circle-question"}"></i> ${escapeHtml(titulo)}`;
        document.getElementById("modal-confirmar-mensaje").innerHTML = mensaje;
        const btnOk = document.getElementById("modal-confirmar-ok");
        const btnCancel = document.getElementById("modal-confirmar-cancelar");
        const btnX = document.getElementById("modal-confirmar-x");
        btnOk.className = `${peligro ? "btn-danger" : "btn-primary"} btn-sm`;
        btnOk.innerHTML = escapeHtml(confirmarTxt);
        btnCancel.textContent = cancelarTxt;
        const cerrar = (val) => {
            modal.classList.add("hidden");
            btnOk.onclick = btnCancel.onclick = btnX.onclick = null;
            resolve(val);
        };
        btnOk.onclick = () => cerrar(true);
        btnCancel.onclick = () => cerrar(false);
        btnX.onclick = () => cerrar(false);
        modal.classList.remove("hidden");
        btnCancel.focus();
    });
}

// ¿Qué datos tiene cargados una compañía? (para avisar antes de borrarla)
function getDatosCompania(nombre) {
    const polizas = DB.getPolizas().filter(p => p.compania === nombre);
    const siniestros = DB.getSiniestros().filter(si => si.compania === nombre);
    const comYears = DB.getComisiones()[nombre] || {};
    let mesesComision = 0;
    Object.values(comYears).forEach(meses => Object.values(meses || {}).forEach(e => {
        if (e && (e.enviada || (e.monto !== "" && e.monto !== undefined && e.monto !== null && Number(e.monto) !== 0) || e.nota || (Array.isArray(e.facturas) && e.facturas.length))) mesesComision++;
    }));
    const meta = DB.getCompaniasMetaMap()[nombre] || {};
    const metaCampos = ["cbuTransferencia", "telAtencion", "telSiniestros", "telGrua", "portalUsuario", "portalPassword", "portalLink"]
        .some(k => String(meta[k] || "").trim());
    const metaListas = ["linksInteres", "notasRankeadas", "contactos", "materiales"].some(k => Array.isArray(meta[k]) && meta[k].length);
    return {
        polizas: polizas.length,
        polizasVigentes: polizas.filter(p => getPolizaVigenciaStatus(p) === "VIGENTE").length,
        siniestros: siniestros.length,
        siniestrosActivos: siniestros.filter(si => !(SINIESTRO_ESTADOS[si.estado] || {}).closed).length,
        mesesComision,
        tieneFicha: metaCampos || metaListas
    };
}

async function eliminarCompania(nombre) {
    const d = getDatosCompania(nombre);
    const tieneDatos = d.polizas > 0 || d.siniestros > 0 || d.mesesComision > 0 || d.tieneFicha;
    const nom = escapeHtml(nombre);

    if (!tieneDatos) {
        const ok = await ordoConfirm({
            titulo: "Eliminar compañía",
            mensaje: `<p>¿Querés eliminar <strong>${nom}</strong>? No tiene pólizas, siniestros ni comisiones cargadas.</p>`,
            confirmarTxt: "Eliminar",
            peligro: true
        });
        if (!ok) return;
    } else {
        const items = [];
        if (d.polizas) items.push(`<li><strong>${d.polizas}</strong> póliza(s)${d.polizasVigentes ? `, ${d.polizasVigentes} vigente(s)` : ""}</li>`);
        if (d.siniestros) items.push(`<li><strong>${d.siniestros}</strong> siniestro(s)${d.siniestrosActivos ? `, ${d.siniestrosActivos} en gestión` : ""}</li>`);
        if (d.mesesComision) items.push(`<li><strong>${d.mesesComision}</strong> mes(es) de comisiones con datos</li>`);
        if (d.tieneFicha) items.push(`<li>Datos de la ficha (portal, teléfonos, contactos, links, notas o material)</li>`);
        const ok1 = await ordoConfirm({
            titulo: "Eliminar compañía y sus datos",
            mensaje: `<p><strong>${nom}</strong> tiene información cargada:</p><ul class="confirm-list">${items.join("")}</ul><p>¿Realmente querés eliminar la compañía y <strong>todos sus datos</strong>?</p>`,
            confirmarTxt: "Sí, eliminar",
            peligro: true
        });
        if (!ok1) return;
        const ok2 = await ordoConfirm({
            titulo: "Esta acción no se puede deshacer",
            mensaje: `<p>Se van a eliminar <strong>definitivamente</strong> todos los datos, pólizas y siniestros de <strong>${nom}</strong>, junto con sus comisiones.</p><p>Esta acción <strong>no podrá deshacerse</strong>. Los asegurados se conservan.</p><p>¿Confirmás que querés eliminar todo?</p>`,
            confirmarTxt: "Eliminar todo definitivamente",
            cancelarTxt: "No, conservar",
            peligro: true
        });
        if (!ok2) return;

        const polIds = new Set(DB.getPolizas().filter(p => p.compania === nombre).map(p => p.id));
        DB.saveAllPolizas(DB.getPolizas().filter(p => p.compania !== nombre));
        DB.saveAllSiniestros(DB.getSiniestros().filter(si => si.compania !== nombre && !polIds.has(si.polizaId)));
        const coms = DB.getComisiones();
        delete coms[nombre];
        DB.saveAllComisiones(coms);
        polIds.forEach(id => selectedPolizaIds.delete(id));
    }

    const updated = DB.getCompanias().filter(c => c !== nombre);
    DB.saveAllCompanias(updated);
    DB.removeCompaniaMeta(nombre);
    registrarActividad("COMPANIA", `Se eliminó la compañía ${nombre}${tieneDatos ? " junto con sus pólizas, siniestros y comisiones" : ""}.`);
    if (compDirtyName === nombre) { compDirty = false; compDirtyName = null; }
    if (currentCompanyFilter === nombre) currentCompanyFilter = "TODAS";
    if (selectedCompaniaView === nombre) selectedCompaniaView = updated[0] || null;
    draftExtraLinksCompania = [];
    renderCompanyFiltersAndSelects();
    renderCompaniasWorkspace();
    renderPolizas();
    renderClientesPage();
    renderSiniestros();
    populateComisionesSelectors();
    renderComisionesView();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

function getPolizaVigenciaStatus(p) {
    if (p.estado === "ANULADA") return "ANULADA";
    const days = getDaysUntilDate(p.finVigencia);
    if (days !== null && days < 0) return "VENCIDA";
    return "VIGENTE";
}

function getCompaniaStats(companiaName) {
    const polizas = DB.getPolizas().filter(p => p.compania === companiaName);
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);
    const hace30Dias = new Date(hoy);
    hace30Dias.setDate(hace30Dias.getDate() - 30);

    let vigentes = 0;
    let anuladasUltimos30 = 0;
    let anuladasTotal = 0;

    polizas.forEach(p => {
        const st = getPolizaVigenciaStatus(p);
        if (st === "ANULADA") {
            anuladasTotal++;
            const fAnul = p.fechaAnulacion || p.finVigencia || "";
            if (fAnul) {
                const parts = fAnul.split("-").map(Number);
                if (parts.length === 3) {
                    const dAnul = new Date(parts[0], parts[1] - 1, parts[2]);
                    if (dAnul >= hace30Dias && dAnul <= new Date(hoy.getTime() + 86400000)) {
                        anuladasUltimos30++;
                    }
                }
            }
        } else if (st === "VIGENTE") {
            vigentes++;
        }
    });

    return { vigentes, anuladasUltimos30, anuladasTotal, totalCargadas: polizas.length };
}

function toggleSecretInputVisibility(inputId, btnEl) {
    const inp = document.getElementById(inputId);
    if (!inp) return;
    const show = inp.type === "password";
    inp.type = show ? "text" : "password";
    if (btnEl) {
        btnEl.innerHTML = show ? `<i class="fa-solid fa-eye-slash"></i>` : `<i class="fa-solid fa-eye"></i>`;
    }
}

function normalizeUrl(url) {
    const u = String(url || "").trim();
    if (!u) return "";
    if (/^https?:\/\//i.test(u)) return u;
    return `https://${u}`;
}

function onStickyDragStart(ev, noteId) {
    draggedStickyNoteId = noteId;
    if (ev.dataTransfer) {
        ev.dataTransfer.effectAllowed = "move";
        ev.dataTransfer.setData("text/plain", noteId);
    }
    ev.currentTarget.classList.add("dragging");
}

function onStickyDragOver(ev) {
    ev.preventDefault();
    if (ev.dataTransfer) ev.dataTransfer.dropEffect = "move";
    ev.currentTarget.classList.add("drag-over");
}

function onStickyDragLeave(ev) {
    ev.currentTarget.classList.remove("drag-over");
}

function onStickyDrop(ev, compName, targetNoteId) {
    ev.preventDefault();
    ev.currentTarget.classList.remove("drag-over");
    const sourceId = draggedStickyNoteId || (ev.dataTransfer && ev.dataTransfer.getData("text/plain"));
    draggedStickyNoteId = null;
    if (!sourceId || sourceId === targetNoteId) return;

    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    const notas = [...meta.notasRankeadas];
    const fromIdx = notas.findIndex(n => n.id === sourceId);
    const toIdx = notas.findIndex(n => n.id === targetNoteId);
    if (fromIdx === -1 || toIdx === -1) return;

    const temp = notas[fromIdx];
    notas[fromIdx] = notas[toIdx];
    notas[toIdx] = temp;

    meta.notasRankeadas = notas;
    DB.saveCompaniaMeta(compName, meta);
    renderCompaniasWorkspace();
}

function onStickyDragEnd(ev) {
    draggedStickyNoteId = null;
    ev.currentTarget.classList.remove("dragging");
    document.querySelectorAll(".sticky-note-card.drag-over").forEach(el => el.classList.remove("drag-over"));
}

function renderCompaniasWorkspace() {
    // Si hay datos sin guardar, se conservan lo escrito al volver a dibujar el panel
    const snapshot = {};
    if (compDirty && compDirtyName && compDirtyName === selectedCompaniaView) {
        document.querySelectorAll("#view-companias input").forEach(el => {
            if (isCompanyDataFieldId(el.id)) snapshot[el.id] = el.value;
        });
    }
    renderCompaniasWorkspaceBase();
    Object.entries(snapshot).forEach(([id, val]) => {
        const el = document.getElementById(id);
        if (el) el.value = val;
    });
}

function renderCompaniasWorkspaceBase() {
    const listEl = document.getElementById("companias-cards-list");
    const panelEl = document.getElementById("compania-detail-panel");
    if (!listEl || !panelEl) return;

    const companias = DB.getCompanias();
    const metaMap = DB.getCompaniasMetaMap();

    if (!selectedCompaniaView || !companias.includes(selectedCompaniaView)) {
        selectedCompaniaView = companias[0] || null;
    }

    listEl.innerHTML = "";
    if (companias.length === 0) {
        listEl.innerHTML = `<p class="muted-text">No hay compañías registradas.</p>`;
        panelEl.innerHTML = `<p class="muted-text">Agregá una compañía para comenzar.</p>`;
        return;
    }

    companias.forEach(comp => {
        const stats = getCompaniaStats(comp);
        const meta = metaMap[comp];
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = `compania-card-btn ${selectedCompaniaView === comp ? "active" : ""}`;
        btn.onclick = () => {
            if (comp === selectedCompaniaView) return;
            confirmarSalidaCompania(() => {
                selectedCompaniaView = comp;
                draftExtraLinksCompania = [];
                editingContactoId = null;
                renderCompaniasWorkspace();
            });
        };
        btn.innerHTML = `
            <div>
                <div style="font-weight:700; font-size:0.86rem;">${escapeHtml(comp)}</div>
                <div class="muted-text" style="font-size:0.72rem;">
                    CUIT: ${meta.cuit ? `<strong>${escapeHtml(meta.cuit)}</strong>` : "Sin CUIT"} • PAS: ${meta.codigoPas ? `<strong>${escapeHtml(meta.codigoPas)}</strong>` : "S/C"}
                </div>
            </div>
            <span class="badge badge-auto">${stats.vigentes} vig.</span>
        `;
        listEl.appendChild(btn);
    });

    const activeComp = selectedCompaniaView;
    const meta = metaMap[activeComp];
    const stats = getCompaniaStats(activeComp);
    const catComp = CATALOGO_COMPANIAS.find(c => normalizeSearchText(c.nombre) === normalizeSearchText(activeComp));
    const portalHref = normalizeUrl(meta.portalLink);
    const webHref = normalizeUrl(meta.web) || (catComp ? normalizeUrl(catComp.web) : null);

    const savedLinksHtml = meta.linksInteres.length > 0
        ? meta.linksInteres.map(l => {
            const href = normalizeUrl(l.url);
            return `
                <div class="link-item-row">
                    <div>
                        <strong><i class="fa-solid fa-link"></i> ${escapeHtml(l.titulo)}</strong>
                        <div class="muted-text" style="font-size:0.72rem; word-break:break-all;">${escapeHtml(href)}</div>
                    </div>
                    <div class="actions-cell">
                        <a href="${escapeAttr(href)}" target="_blank" rel="noopener noreferrer" class="btn-primary btn-xs" style="text-decoration:none;">
                            <i class="fa-solid fa-arrow-up-right-from-square"></i> Abrir
                        </a>
                        <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarLinkInteres('${escapeAttr(activeComp)}', '${l.id}')">
                            <i class="fa-solid fa-trash"></i>
                        </button>
                    </div>
                </div>
            `;
        }).join("")
        : `<p class="muted-text">No hay links adicionales guardados todavía.</p>`;

    const extraDraftHtml = draftExtraLinksCompania.map((item, idx) => `
        <div class="inline-form" style="margin-bottom:0.45rem;">
            <input type="text" id="extra-link-url-${idx}" value="${escapeAttr(item.url)}" placeholder="Pegar link aquí (https://...)" oninput="syncDraftExtraLink(${idx})">
            <input type="text" id="extra-link-ref-${idx}" value="${escapeAttr(item.titulo)}" placeholder="Referencia (Ej: Cobranzas, mesa de ayuda, etc.)" oninput="syncDraftExtraLink(${idx})">
            <button type="button" class="btn-secondary btn-xs" onclick="guardarDraftExtraLink('${escapeAttr(activeComp)}', ${idx})">
                <i class="fa-solid fa-check"></i> Guardar link
            </button>
            <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="quitarDraftExtraLink(${idx})">
                <i class="fa-solid fa-xmark"></i>
            </button>
        </div>
    `).join("");

    const notasHtml = meta.notasRankeadas.length > 0
        ? `<div class="sticky-notes-grid">${meta.notasRankeadas.map((n, idx) => {
            const cIdx = typeof n.colorIdx === "number" ? (n.colorIdx % 5) : (idx % 5);
            return `
                <div class="sticky-note-card sticky-color-${cIdx}"
                     draggable="true"
                     ondragstart="onStickyDragStart(event, '${n.id}')"
                     ondragover="onStickyDragOver(event)"
                     ondragleave="onStickyDragLeave(event)"
                     ondrop="onStickyDrop(event, '${escapeAttr(activeComp)}', '${n.id}')"
                     ondragend="onStickyDragEnd(event)"
                     title="Arrastrá para cambiar de lugar">
                    <i class="fa-solid fa-grip-vertical sticky-drag-grip"></i>
                    <span class="sticky-note-text">${escapeHtml(n.texto)}</span>
                    <button type="button" class="sticky-close-x" onclick="event.stopPropagation(); eliminarNotaRank('${escapeAttr(activeComp)}', '${n.id}')" title="Eliminar">×</button>
                </div>
            `;
        }).join("")}</div>`
        : `<p class="muted-text">Todavía no hay notitas en esta compañía.</p>`;

    const contactos = Array.isArray(meta.contactos) ? meta.contactos : [];
    const editC = editingContactoId ? contactos.find(c => c.id === editingContactoId) : null;
    const contactosHtml = contactos.length > 0
        ? `<div class="contactos-list">${contactos.slice(0, CONTACTOS_VISIBLES).map(c => contactoCompaniaRowHtml(activeComp, c)).join("")}</div>
           ${contactos.length > CONTACTOS_VISIBLES ? `<button type="button" class="link-ver-todos" onclick="verTodosContactosCompania('${escapeAttr(activeComp)}')">Ver todos (${contactos.length})</button>` : ""}`
        : `<p class="muted-text">Todavía no cargaste contactos de esta compañía.</p>`;

    const materialesHtml = meta.materiales.length > 0
        ? meta.materiales.map(m => `
            <div class="material-item">
                <div>
                    <strong><i class="fa-regular fa-file-lines"></i> ${escapeHtml(m.etiqueta || m.nombre)}</strong>
                    <div class="muted-text" style="font-size:0.72rem;">${m.etiqueta ? `Archivo: ${escapeHtml(m.nombre)} • ` : ""}Subido: ${formatDate(m.fecha)} ${m.tamano ? `• ${escapeHtml(m.tamano)}` : ""}</div>
                </div>
                <div class="actions-cell">
                    ${m.dataUrl ? `
                        <button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(m.etiqueta || m.nombre)}', '${escapeAttr(m.dataUrl)}', '${escapeAttr(m.tipo || "")}', '${escapeAttr(nombreDescargaArchivo(m))}')">
                            <i class="fa-solid fa-eye"></i> Ver
                        </button>
                        <a class="btn-primary btn-xs" style="text-decoration:none;" href="${m.dataUrl}" download="${escapeAttr(nombreDescargaArchivo(m))}">
                            <i class="fa-solid fa-download"></i> Bajar
                        </a>
                    ` : ""}
                    <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarMaterialCompania('${escapeAttr(activeComp)}', '${m.id}')">
                        <i class="fa-solid fa-trash"></i>
                    </button>
                </div>
            </div>
        `).join("")
        : `<p class="muted-text">No hay formularios o manuales de suscripción subidos para esta compañía.</p>`;

    panelEl.innerHTML = `
        <div style="display:flex; justify-content:space-between; align-items:center; gap:0.5rem; flex-wrap:wrap;">
            <div>
                <h3 style="font-size:1.1rem; color:var(--primary);">${escapeHtml(activeComp)}</h3>
                <span class="muted-text">
                    CUIT para facturar: <strong>${meta.cuit ? escapeHtml(meta.cuit) : "No cargado"}</strong> • Código PAS: <strong>${meta.codigoPas ? escapeHtml(meta.codigoPas) : "No cargado"}</strong>
                </span>
            </div>
            <div class="actions-cell">
                ${webHref ? `<a href="${escapeAttr(webHref)}" target="_blank" rel="noopener noreferrer" class="link-web-icono" title="Abrir la web de la compañía" aria-label="Abrir la web de la compañía"><i class="fa-solid fa-globe"></i></a>` : ""}
                <button type="button" class="pol-acc comp-acc" onclick="openComisionesForCompany('${escapeAttr(activeComp)}')" title="Comisiones de la compañía" aria-label="Comisiones de la compañía"><i class="fa-solid fa-coins"></i></button>
                <button type="button" class="pol-acc comp-acc" onclick="selectCompanyFilter('${escapeAttr(activeComp)}'); switchMainTab('polizas');" title="Ver las pólizas de la compañía" aria-label="Ver las pólizas de la compañía"><i class="fa-solid fa-filter"></i></button>
                <button type="button" class="pol-acc pol-acc-danger comp-acc" onclick="eliminarCompania('${escapeAttr(activeComp)}')" title="Eliminar compañía" aria-label="Eliminar compañía"><i class="fa-solid fa-trash"></i></button>
            </div>
        </div>

        <div class="stats-row">
            <div class="stat-box">
                <div class="stat-num">${stats.vigentes}</div>
                <div class="stat-label">Pólizas vigentes en la compañía</div>
            </div>
            <div class="stat-box stat-danger">
                <div class="stat-num">${stats.anuladasUltimos30}</div>
                <div class="stat-label">Anuladas en los últimos 30 días</div>
            </div>
            <div class="stat-box">
                <div class="stat-num">${stats.anuladasTotal}</div>
                <div class="stat-label">Anuladas históricas registradas</div>
            </div>
        </div>

        <div class="comp-section-block" style="margin-top:0.4rem; padding-top:0.6rem; background:#f0fdf4; border:1px solid #bbf7d0; border-radius:8px; padding:0.75rem 0.9rem;">
            <h4 style="color:#166534; margin-bottom:0.45rem;"><i class="fa-solid fa-landmark"></i> Datos Bancarios para Transferencias de Clientes</h4>
            <div class="form-grid">
                <div class="input-group" style="margin-bottom:0;">
                    <label>Banco / Titular / Alias de referencia</label>
                    <input type="text" id="comp-banco-transf-input" value="${escapeAttr(meta.bancoTransferencia || "")}" placeholder="Ej: Banco Nación / Cta. Recaudadora">
                </div>
                <div class="input-group" style="margin-bottom:0;">
                    <label for="comp-cbu-transf-input">CBU para transferir (22 números)</label>
                    <div class="secret-field-row">
                        <input type="text" id="comp-cbu-transf-input" value="${escapeAttr(meta.cbuTransferencia || "")}" placeholder="CBU donde transfieren los clientes" inputmode="numeric" maxlength="22" aria-describedby="comp-cbu-transf-hint" oninput="onInputCbu(this, 'comp-cbu-transf-hint')">
                        <button type="button" class="btn-outline-dark btn-xs" onclick="copyTextValue(document.getElementById('comp-cbu-transf-input')?.value || '', this)" title="Copiar CBU">
                            <i class="fa-regular fa-copy"></i> Copiar
                        </button>
                    </div>
                    <small id="comp-cbu-transf-hint" class="numero-hint hidden"></small>
                </div>
            </div>
        </div>

        <div class="comp-section-block" style="margin-top:0.75rem; padding-top:0.75rem;">
            <h4><i class="fa-solid fa-phone-volume"></i> Teléfonos 0800 de la Compañía</h4>
            <div class="form-grid" style="grid-template-columns: repeat(3, 1fr);">
                <div class="input-group">
                    <label>0800 Atención al Asegurado</label>
                    <input type="text" id="comp-0800-atencion-input" value="${escapeAttr(meta.telAtencion || "")}" placeholder="Ej: 0800-...">
                </div>
                <div class="input-group">
                    <label>0800 Siniestros</label>
                    <input type="text" id="comp-0800-siniestros-input" value="${escapeAttr(meta.telSiniestros || "")}" placeholder="Ej: 0800-...">
                </div>
                <div class="input-group">
                    <label>0800 Grúa</label>
                    <input type="text" id="comp-0800-grua-input" value="${escapeAttr(meta.telGrua || "")}" placeholder="Ej: 0800-...">
                </div>
            </div>
        </div>

        <div class="comp-section-block">
            <h4><i class="fa-solid fa-key"></i> Datos de Facturación y Credenciales del Portal PAS</h4>
            <div class="form-grid">
                <div class="input-group">
                    <label>CUIT de la Compañía (para facturar)</label>
                    <input type="text" id="comp-cuit-input" value="${escapeAttr(meta.cuit || (catComp ? catComp.cuit : "") || "")}" placeholder="Ej: 30-50000000-7">
                </div>
                <div class="input-group">
                    <label>Código de PAS</label>
                    <input type="text" id="comp-codigo-pas-input" value="${escapeAttr(meta.codigoPas || "")}" placeholder="Código de productor / organizador">
                </div>
                <div class="input-group">
                    <label>Usuario del Portal PAS</label>
                    <div class="secret-field-row">
                        <input type="password" id="comp-portal-user-input" value="${escapeAttr(meta.portalUsuario || "")}" placeholder="Usuario del portal">
                        <button type="button" class="eye-btn" onclick="toggleSecretInputVisibility('comp-portal-user-input', this)" title="Mostrar / ocultar usuario">
                            <i class="fa-solid fa-eye"></i>
                        </button>
                    </div>
                </div>
                <div class="input-group">
                    <label>Contraseña del Portal PAS</label>
                    <div class="secret-field-row">
                        <input type="password" id="comp-portal-pass-input" value="${escapeAttr(meta.portalPassword || "")}" placeholder="Contraseña del portal">
                        <button type="button" class="eye-btn" onclick="toggleSecretInputVisibility('comp-portal-pass-input', this)" title="Mostrar / ocultar contraseña">
                            <i class="fa-solid fa-eye"></i>
                        </button>
                    </div>
                </div>
                <div class="input-group full-col">
                    <label>Web principal de la compañía</label>
                    <div class="inline-form">
                        <input type="text" id="comp-web-input" value="${escapeAttr(meta.web || (catComp ? catComp.web : "") || "")}" placeholder="https://www.compania.com.ar">
                        ${webHref ? `<a href="${escapeAttr(webHref)}" target="_blank" rel="noopener noreferrer" class="link-web-icono" title="Abrir la web de la compañía" aria-label="Abrir la web de la compañía"><i class="fa-solid fa-globe"></i></a>` : ""}
                    </div>
                </div>
                <div class="input-group full-col">
                    <label>Link de acceso directo al Portal de Productores</label>
                    <div class="inline-form">
                        <input type="text" id="comp-portal-link-input" value="${escapeAttr(meta.portalLink || "")}" placeholder="https://portalproductores.compania.com">
                        ${portalHref ? `<a href="${escapeAttr(portalHref)}" target="_blank" rel="noopener noreferrer" class="btn-secondary btn-xs" style="text-decoration:none; align-items:center;">
                            <i class="fa-solid fa-arrow-up-right-from-square"></i> Ir al Portal
                        </a>` : ""}
                    </div>
                    <div style="margin-top:0.45rem;">
                        <button type="button" class="btn-outline-dark btn-xs" onclick="agregarSlotLinkCompania()">
                            <i class="fa-solid fa-plus"></i> Agregar otro link
                        </button>
                    </div>
                </div>
            </div>

            ${extraDraftHtml ? `<div style="margin-top:0.5rem;">${extraDraftHtml}</div>` : ""}

            <div style="margin-top:0.6rem;">
                <button type="button" class="btn-primary btn-xs" onclick="guardarDatosCompania('${escapeAttr(activeComp)}')">
                    <i class="fa-solid fa-floppy-disk"></i> Guardar Datos de Compañía
                </button>
            </div>
        </div>

        <div class="comp-section-block">
            <h4><i class="fa-solid fa-link"></i> Accesos y Referencias Guardadas</h4>
            <div>${savedLinksHtml}</div>
        </div>

        <div class="comp-section-block">
            <h4><i class="fa-solid fa-address-book"></i> Agenda de contactos <span class="muted-text" style="font-weight:400;">(ejecutivo comercial, siniestros, etc.)</span></h4>
            <div class="inline-form contacto-form" style="margin-bottom:0.65rem;">
                <input type="text" id="comp-ct-nombre" placeholder="Nombre" value="${escapeAttr(editC ? editC.nombre : "")}" onkeydown="if(event.key==='Enter'){event.preventDefault(); guardarContactoCompania('${escapeAttr(activeComp)}');}">
                <input type="text" id="comp-ct-area" placeholder="Cargo / área (ej: Ejecutivo comercial, Siniestros)" value="${escapeAttr(editC ? editC.area : "")}" onkeydown="if(event.key==='Enter'){event.preventDefault(); guardarContactoCompania('${escapeAttr(activeComp)}');}">
                <input type="text" id="comp-ct-tel" placeholder="Teléfono" value="${escapeAttr(editC ? editC.telefono : "")}" onkeydown="if(event.key==='Enter'){event.preventDefault(); guardarContactoCompania('${escapeAttr(activeComp)}');}">
                <input type="email" id="comp-ct-mail" placeholder="Mail" value="${escapeAttr(editC ? editC.mail : "")}" onkeydown="if(event.key==='Enter'){event.preventDefault(); guardarContactoCompania('${escapeAttr(activeComp)}');}">
                <button type="button" class="btn-secondary btn-xs" onclick="guardarContactoCompania('${escapeAttr(activeComp)}')">
                    <i class="fa-solid ${editC ? "fa-floppy-disk" : "fa-plus"}"></i> ${editC ? "Guardar cambios" : "Agregar contacto"}
                </button>
                ${editC ? `<button type="button" class="btn-outline-dark btn-xs" onclick="cancelarEdicionContactoCompania()">Cancelar</button>` : ""}
            </div>
            <div>${contactosHtml}</div>
        </div>

        <div class="comp-section-block">
            <h4><i class="fa-solid fa-note-sticky"></i> Notitas <span class="muted-text" style="font-weight:400;">(se pueden arrastrar para cambiar de lugar)</span></h4>
            <div class="inline-form" style="margin-bottom:0.65rem;">
                <input type="text" id="comp-nueva-nota-input" placeholder='Escribí una notita: ej. "Toma Uber" o "Mejor costo en autos"...' onkeydown="if(event.key==='Enter'){event.preventDefault(); agregarNotaRank('${escapeAttr(activeComp)}');}">
                <button type="button" class="btn-secondary btn-xs" onclick="agregarNotaRank('${escapeAttr(activeComp)}')">
                    <i class="fa-solid fa-plus"></i> Agregar
                </button>
            </div>
            <div>${notasHtml}</div>
        </div>

        <div class="comp-section-block">
            <h4><i class="fa-solid fa-folder-open"></i> Material de la Compañía (Formularios, Manuales de Suscripción, etc.)</h4>
            <div class="inline-form" style="margin-bottom:0.6rem;">
                <input type="text" id="comp-material-nombre" placeholder="Nombre (ej: Formulario de denuncia)" style="max-width:260px;">
                <input type="file" id="comp-material-file" style="font-size:0.78rem;">
                <button type="button" class="btn-primary btn-xs" onclick="subirMaterialCompania('${escapeAttr(activeComp)}')">
                    <i class="fa-solid fa-upload"></i> Subir Material
                </button>
            </div>
            <div>${materialesHtml}</div>
        </div>
    `;
}

function agregarSlotLinkCompania() {
    draftExtraLinksCompania.push({ id: nextUid("DLK"), titulo: "", url: "" });
    renderCompaniasWorkspace();
}

function syncDraftExtraLink(idx) {
    if (!draftExtraLinksCompania[idx]) return;
    draftExtraLinksCompania[idx].url = document.getElementById(`extra-link-url-${idx}`)?.value || "";
    draftExtraLinksCompania[idx].titulo = document.getElementById(`extra-link-ref-${idx}`)?.value || "";
}

function quitarDraftExtraLink(idx) {
    draftExtraLinksCompania.splice(idx, 1);
    renderCompaniasWorkspace();
}

function guardarDraftExtraLink(compName, idx) {
    syncDraftExtraLink(idx);
    const item = draftExtraLinksCompania[idx];
    if (!item || !item.url.trim()) {
        alert("Pegá un link antes de guardar.");
        return;
    }
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    meta.linksInteres.push({
        id: nextUid("LINK"),
        titulo: item.titulo.trim() || "Acceso directo",
        url: normalizeUrl(item.url.trim())
    });
    DB.saveCompaniaMeta(compName, meta);
    draftExtraLinksCompania.splice(idx, 1);
    renderCompaniasWorkspace();
}

function guardarDatosCompania(compName, silent = false) {
    // El CBU es opcional, pero si se carga tiene que tener sí o sí 22 números
    const cbuInp = document.getElementById("comp-cbu-transf-input");
    const cbuDigitos = (cbuInp?.value || "").replace(/\D/g, "");
    if (cbuInp && cbuDigitos) {
        const r = validarOrdoc("cbu", cbuDigitos);
        if (!r.ok) {
            setHintCampo("comp-cbu-transf-hint", r.msg, "error");
            cbuInp.classList.add("input-campo-error");
            cbuInp.focus();
            alert(`No se guardaron los datos de ${compName}: ${r.msg}`);
            return false;
        }
    }
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    meta.cuit = document.getElementById("comp-cuit-input")?.value.trim() || "";
    meta.web = document.getElementById("comp-web-input")?.value.trim() || "";
    meta.codigoPas = document.getElementById("comp-codigo-pas-input")?.value.trim() || "";
    meta.bancoTransferencia = document.getElementById("comp-banco-transf-input")?.value.trim() || "";
    meta.cbuTransferencia = cbuDigitos;
    meta.telAtencion = document.getElementById("comp-0800-atencion-input")?.value.trim() || "";
    meta.telSiniestros = document.getElementById("comp-0800-siniestros-input")?.value.trim() || "";
    meta.telGrua = document.getElementById("comp-0800-grua-input")?.value.trim() || "";
    meta.portalUsuario = document.getElementById("comp-portal-user-input")?.value || "";
    meta.portalPassword = document.getElementById("comp-portal-pass-input")?.value || "";
    meta.portalLink = document.getElementById("comp-portal-link-input")?.value.trim() || "";

    draftExtraLinksCompania.forEach((d, idx) => {
        const u = (document.getElementById(`extra-link-url-${idx}`)?.value || d.url || "").trim();
        const r = (document.getElementById(`extra-link-ref-${idx}`)?.value || d.titulo || "").trim();
        if (u) {
            meta.linksInteres.push({
                id: nextUid("LINK"),
                titulo: r || "Acceso directo",
                url: normalizeUrl(u)
            });
        }
    });
    draftExtraLinksCompania = [];

    DB.saveCompaniaMeta(compName, meta);
    compDirty = false;
    compDirtyName = null;
    renderCompaniasWorkspace();
    renderComisionesView();
    if (!silent) alert("Datos de la compañía guardados.");
}

function eliminarLinkInteres(compName, linkId) {
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    meta.linksInteres = meta.linksInteres.filter(l => l.id !== linkId);
    DB.saveCompaniaMeta(compName, meta);
    renderCompaniasWorkspace();
}

let editingContactoId = null;

function guardarContactoCompania(compName) {
    const nombre = (document.getElementById("comp-ct-nombre")?.value || "").trim();
    const area = (document.getElementById("comp-ct-area")?.value || "").trim();
    const telefono = (document.getElementById("comp-ct-tel")?.value || "").trim();
    const mail = (document.getElementById("comp-ct-mail")?.value || "").trim();
    if (!nombre) {
        alert("Ingresá al menos el nombre del contacto.");
        document.getElementById("comp-ct-nombre")?.focus();
        return;
    }
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    const contactos = Array.isArray(meta.contactos) ? [...meta.contactos] : [];
    const idx = editingContactoId ? contactos.findIndex(c => c.id === editingContactoId) : -1;
    if (idx >= 0) {
        contactos[idx] = { ...contactos[idx], nombre, area, telefono, mail };
    } else {
        contactos.push({ id: nextUid("CT"), nombre, area, telefono, mail });
    }
    meta.contactos = contactos;
    DB.saveCompaniaMeta(compName, meta);
    editingContactoId = null;
    renderCompaniasWorkspace();
    document.getElementById("comp-ct-nombre")?.focus();
}

function editarContactoCompania(compName, contactoId) {
    editingContactoId = contactoId;
    renderCompaniasWorkspace();
    const inp = document.getElementById("comp-ct-nombre");
    if (inp) { inp.focus(); inp.scrollIntoView({ behavior: "smooth", block: "center" }); }
}

function cancelarEdicionContactoCompania() {
    editingContactoId = null;
    renderCompaniasWorkspace();
}

// ---- Agenda de contactos: se muestran 3 y el resto en una ventanita ----
const CONTACTOS_VISIBLES = 3;

function contactoCompaniaRowHtml(compName, c) {
    return `
            <div class="contacto-row">
                <div class="contacto-main">
                    <span class="contacto-nombre">${escapeHtml(c.nombre)}</span>
                    ${c.area ? `<span class="contacto-area">${escapeHtml(c.area)}</span>` : ""}
                </div>
                <div class="contacto-datos">
                    ${c.telefono ? `<a href="tel:${escapeAttr(String(c.telefono).replace(/[^\d+]/g, ""))}"><i class="fa-solid fa-phone"></i> ${escapeHtml(c.telefono)}</a>` : ""}
                    ${c.mail ? `<a href="mailto:${escapeAttr(c.mail)}"><i class="fa-solid fa-envelope"></i> ${escapeHtml(c.mail)}</a>` : ""}
                </div>
                <div class="contacto-actions">
                    <button type="button" class="pol-acc" onclick="closeModal('modal-lista-generica'); editarContactoCompania('${escapeAttr(compName)}', '${c.id}')" title="Editar contacto" aria-label="Editar contacto"><i class="fa-solid fa-pen"></i></button>
                    <button type="button" class="pol-acc pol-acc-danger" onclick="eliminarContactoCompania('${escapeAttr(compName)}', '${c.id}')" title="Eliminar contacto" aria-label="Eliminar contacto"><i class="fa-solid fa-trash"></i></button>
                </div>
            </div>`;
}

function verTodosContactosCompania(compName) {
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    const contactos = Array.isArray(meta.contactos) ? meta.contactos : [];
    const modalAbierto = !document.getElementById("modal-lista-generica")?.classList.contains("hidden");
    const busq = modalAbierto ? (document.getElementById("modal-lista-buscar")?.value || "") : "";
    const q = normalizeSearchText(busq);
    abrirModalLista(
        `<i class="fa-solid fa-address-book"></i> Contactos de ${escapeHtml(compName)} (${contactos.length})`,
        `<input type="text" id="modal-lista-buscar" class="modal-lista-buscar" placeholder="Buscar por nombre, área, teléfono o mail" value="${escapeAttr(busq)}" oninput="verTodosContactosCompania('${escapeAttr(compName)}')">
         <div class="contactos-list">${contactos
            .filter(c => !q || normalizeSearchText([c.nombre, c.area, c.telefono, c.mail].join(" ")).includes(q))
            .map(c => contactoCompaniaRowHtml(compName, c)).join("") || `<p class="muted-text">No hay contactos que coincidan.</p>`}</div>`
    );
    const inp = document.getElementById("modal-lista-buscar");
    if (inp && busq) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
}

// Nombre con el que se identifica un archivo subido (obligatorio)
function leerNombreArchivo(inputId, ejemplo) {
    const inp = document.getElementById(inputId);
    const val = (inp?.value || "").trim();
    if (!val) {
        alert(`Poné un nombre para identificar el archivo después (por ejemplo: ${ejemplo}).`);
        inp?.focus();
        return null;
    }
    return val.slice(0, 120);
}

// Nombre de descarga: el nombre elegido + la extensión del archivo original
function nombreDescargaArchivo(item) {
    const original = item.nombre || "archivo";
    const ext = (original.match(/\.[a-z0-9]{1,6}$/i) || [""])[0];
    const base = item.etiqueta || original;
    return /\.[a-z0-9]{1,6}$/i.test(base) ? base : base + ext;
}

// Ventanita genérica para listas largas
function abrirModalLista(tituloHtml, cuerpoHtml) {
    const t = document.getElementById("modal-lista-titulo");
    const b = document.getElementById("modal-lista-body");
    if (!t || !b) return;
    t.innerHTML = tituloHtml;
    b.innerHTML = cuerpoHtml;
    openModal("modal-lista-generica");
}

function eliminarContactoCompania(compName, contactoId) {
    if (!confirm("¿Eliminar este contacto de la agenda de la compañía?")) return;
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    meta.contactos = (meta.contactos || []).filter(c => c.id !== contactoId);
    DB.saveCompaniaMeta(compName, meta);
    if (editingContactoId === contactoId) editingContactoId = null;
    renderCompaniasWorkspace();
    // Si se borró desde "Ver todos", la ventanita se actualiza (o se cierra si ya no hace falta)
    const modal = document.getElementById("modal-lista-generica");
    if (modal && !modal.classList.contains("hidden")) {
        if ((meta.contactos || []).length > CONTACTOS_VISIBLES) verTodosContactosCompania(compName);
        else closeModal("modal-lista-generica");
    }
}

function agregarNotaRank(compName) {
    const input = document.getElementById("comp-nueva-nota-input");
    if (!input) return;
    const texto = input.value.trim();
    if (!texto) return;
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    const colorIdx = meta.notasRankeadas.length % 5;
    meta.notasRankeadas.push({
        id: nextUid("NOTE"),
        texto,
        colorIdx
    });
    DB.saveCompaniaMeta(compName, meta);
    renderCompaniasWorkspace();
}

function eliminarNotaRank(compName, noteId) {
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    meta.notasRankeadas = meta.notasRankeadas.filter(n => n.id !== noteId);
    DB.saveCompaniaMeta(compName, meta);
    renderCompaniasWorkspace();
}

function subirMaterialCompania(compName) {
    const fileInput = document.getElementById("comp-material-file");
    if (!fileInput || !fileInput.files.length) {
        alert("Seleccioná un archivo (formulario, manual de suscripción, PDF, Excel, etc.).");
        return;
    }
    const etiqueta = leerNombreArchivo("comp-material-nombre", "Formulario de denuncia, Manual de suscripción autos");
    if (!etiqueta) return;
    const file = fileInput.files[0];
    const maxBytes = 2.5 * 1024 * 1024;
    const todayStr = getTodayIsoLocal();
    const sizeLabel = file.size < 1024 * 1024
        ? `${Math.max(1, Math.round(file.size / 1024))} KB`
        : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);

    if (file.size <= maxBytes) {
        const reader = new FileReader();
        reader.onload = function (evt) {
            meta.materiales.unshift({
                id: nextUid("MAT"),
                etiqueta,
                nombre: file.name,
                tipo: file.type || "archivo",
                tamano: sizeLabel,
                fecha: todayStr,
                dataUrl: evt.target.result
            });
            DB.saveCompaniaMeta(compName, meta);
            renderCompaniasWorkspace();
        };
        reader.readAsDataURL(file);
    } else {
        meta.materiales.unshift({
            id: nextUid("MAT"),
            etiqueta,
            nombre: file.name,
            tipo: file.type || "archivo",
            tamano: `${sizeLabel} (referencia)`,
            fecha: todayStr,
            dataUrl: ""
        });
        DB.saveCompaniaMeta(compName, meta);
        alert("El archivo supera 2.5 MB para almacenamiento local directo; se guardó el registro de referencia en la compañía.");
        renderCompaniasWorkspace();
    }
}

function eliminarMaterialCompania(compName, matId) {
    const meta = DB.getCompaniasMetaMap()[compName] || defaultCompanyMeta(compName);
    meta.materiales = meta.materiales.filter(m => m.id !== matId);
    DB.saveCompaniaMeta(compName, meta);
    renderCompaniasWorkspace();
}

// ==========================================
// 3D. COMISIONES MENSUALES
// ==========================================
function openComisionesForCompany(compName) {
    switchMainTab("comisiones");
    const sel = document.getElementById("comision-compania-select");
    if (sel && compName) {
        sel.value = compName;
        renderComisionesView();
    }
}

function populateComisionesSelectors() {
    const compSel = document.getElementById("comision-compania-select");
    const yearSel = document.getElementById("comision-anio-select");
    if (!compSel || !yearSel) return;

    const comps = DB.getCompanias();
    const prevComp = compSel.value;
    compSel.innerHTML = "";
    comps.forEach(c => {
        const opt = document.createElement("option");
        opt.value = c;
        opt.textContent = c;
        if (c === prevComp) opt.selected = true;
        compSel.appendChild(opt);
    });

    const maxYear = Math.max(2027, new Date().getFullYear());
    const years = [];
    for (let y = 2026; y <= maxYear; y++) {
        years.push(y);
    }

    const prevYear = yearSel.value;
    yearSel.innerHTML = "";
    years.forEach(y => {
        const opt = document.createElement("option");
        opt.value = String(y);
        opt.textContent = String(y);
        if (String(y) === prevYear) opt.selected = true;
        yearSel.appendChild(opt);
    });
    if (!yearSel.value && years.length > 0) {
        yearSel.value = String(years[0]);
    }
}

function formatMoneyARS(val) {
    const num = Number(val);
    if (!Number.isFinite(num) || (num === 0 && (val === "" || val === null || val === undefined))) return "-";
    return num.toLocaleString("es-AR", { style: "currency", currency: "ARS", maximumFractionDigits: 2 });
}

function renderComisionesView() {
    const tbody = document.getElementById("comisiones-tbody");
    const compSel = document.getElementById("comision-compania-select");
    const yearSel = document.getElementById("comision-anio-select");
    const banner = document.getElementById("comision-cuit-banner");
    const summaryRow = document.getElementById("comisiones-summary-row");
    if (!tbody || !compSel || !yearSel) return;

    const comp = compSel.value || DB.getCompanias()[0] || "";
    const year = yearSel.value || "2026";
    if (!comp) {
        if (banner) banner.innerHTML = "";
        if (summaryRow) summaryRow.innerHTML = "";
        tbody.innerHTML = `<tr><td colspan="7" class="muted-text" style="text-align:center; padding:1.2rem;">Todavía no hay compañías. Agregá una en <strong>Compañías</strong> para llevar el control de comisiones.</td></tr>`;
        return;
    }
    const meta = DB.getCompaniasMetaMap()[comp];
    const catCompCom = CATALOGO_COMPANIAS.find(c => normalizeSearchText(c.nombre) === normalizeSearchText(comp));
    const cuitDisp = (meta && meta.cuit) || (catCompCom ? catCompCom.cuit : "");

    if (banner) {
        banner.innerHTML = cuitDisp
            ? `Facturar a <strong>${escapeHtml(comp)}</strong> — CUIT: <strong>${escapeHtml(cuitDisp)}</strong>`
            : `Compañía: <strong>${escapeHtml(comp)}</strong> — <span style="color:#d97706;">Sin CUIT cargado</span>`;
    }

    const allComs = DB.getComisiones();
    if (!allComs[comp]) allComs[comp] = {};
    if (!allComs[comp][year]) allComs[comp][year] = {};
    const yearData = allComs[comp][year];

    let totalAnual = 0;
    let mesesEnviados = 0;

    for (let m = 0; m < 12; m++) {
        const entry = yearData[m] || {};
        const monto = parseFloat(entry.monto);
        if (Number.isFinite(monto) && monto > 0) {
            totalAnual += monto;
        }
        if (entry.enviada) mesesEnviados++;
    }

    if (summaryRow) {
        summaryRow.innerHTML = `
            <div class="stat-box">
                <div class="stat-num">${mesesEnviados} / 12</div>
                <div class="stat-label">Meses marcados como "Enviada" en ${year}</div>
            </div>
            <div class="stat-box">
                <div class="stat-num" style="font-size:1.15rem;">${formatMoneyARS(totalAnual)}</div>
                <div class="stat-label">Total facturado acumulado en ${year}</div>
            </div>
            <div class="stat-box">
                <div class="stat-num" style="font-size:1.05rem;">${cuitDisp ? escapeHtml(cuitDisp) : "Sin CUIT"}</div>
                <div class="stat-label">CUIT de facturación (${escapeHtml(comp)})</div>
            </div>
        `;
    }

    tbody.innerHTML = "";
    for (let m = 0; m < 12; m++) {
        const entry = yearData[m] || { enviada: false, fechaEnvio: "", monto: "", nota: "" };
        const nFact = Array.isArray(entry.facturas) ? entry.facturas.length : 0;
        const montoActual = entry.monto !== "" && entry.monto !== undefined ? parseFloat(entry.monto) : null;

        let prevEntry = null;
        if (m > 0) {
            prevEntry = (yearData[m - 1]) || null;
        } else {
            const prevYear = String(Number(year) - 1);
            prevEntry = (allComs[comp] && allComs[comp][prevYear] && allComs[comp][prevYear][11]) || null;
        }
        const montoPrev = prevEntry && prevEntry.monto !== "" && prevEntry.monto !== undefined ? parseFloat(prevEntry.monto) : null;

        let compHtml = `<span class="muted-text">Sin dato anterior</span>`;
        if (montoActual !== null && Number.isFinite(montoActual) && montoPrev !== null && Number.isFinite(montoPrev) && montoPrev > 0) {
            const diff = montoActual - montoPrev;
            const pct = ((diff / montoPrev) * 100).toFixed(1);
            if (diff >= 0) {
                compHtml = `<span class="badge badge-auto"><i class="fa-solid fa-arrow-trend-up"></i> +${formatMoneyARS(diff)} (+${pct}%)</span>`;
            } else {
                compHtml = `<span class="badge badge-manual"><i class="fa-solid fa-arrow-trend-down"></i> ${formatMoneyARS(diff)} (${pct}%)</span>`;
            }
        } else if (montoActual !== null && Number.isFinite(montoActual)) {
            compHtml = `<span class="muted-text">Primer registro</span>`;
        }

        const estadoBtnHtml = entry.enviada
            ? `
                <button type="button" class="btn-secondary btn-xs" onclick="cancelarEnvioComision('${escapeAttr(comp)}', '${year}', ${m})" title="Hacé clic y cancelá el envío">
                    <i class="fa-solid fa-check"></i> Enviada
                </button>
            `
            : `
                <button type="button" class="btn-neutral-send btn-xs" onclick="marcarEnviadaComision('${escapeAttr(comp)}', '${year}', ${m})">
                    <i class="fa-solid fa-paper-plane"></i> Enviar
                </button>
            `;

        const tr = document.createElement("tr");
        tr.innerHTML = `
            <td><strong>${MESES_NOMBRE[m]} ${year}</strong></td>
            <td>
                ${entry.enviada
                    ? `<span class="badge badge-auto"><i class="fa-solid fa-check"></i> Enviada</span>`
                    : `<span class="badge badge-warn">Pendiente</span>`}
            </td>
            <td>${entry.fechaEnvio ? `<strong>${escapeHtml(entry.fechaEnvio)}</strong>` : `<span class="muted-text">-</span>`}</td>
            <td>
                <input type="number" step="0.01" min="0" id="com-monto-${m}" value="${escapeAttr(entry.monto ?? "")}" placeholder="0.00" style="width:125px; padding:0.35rem 0.5rem; border:1px solid #cbd5e1; border-radius:6px; font-size:0.8rem;">
            </td>
            <td>${compHtml}</td>
            <td>
                <input type="text" id="com-nota-${m}" value="${escapeAttr(entry.nota || "")}" placeholder="Nota / N° factura..." style="width:150px; padding:0.35rem 0.5rem; border:1px solid #cbd5e1; border-radius:6px; font-size:0.8rem;">
            </td>
            <td>
                <div class="actions-cell">
                    ${estadoBtnHtml}
                    <button type="button" class="btn-outline-dark btn-xs" onclick="openFacturasComision('${escapeAttr(comp)}', '${year}', ${m})" title="Facturas adjuntas del período">
                        <i class="fa-solid fa-paperclip"></i>${nFact > 0 ? ` ${nFact}` : ""}
                    </button>
                    <button type="button" class="btn-outline-dark btn-xs" onclick="guardarFilaComision('${escapeAttr(comp)}', '${year}', ${m})" title="Guardar">
                        <i class="fa-solid fa-floppy-disk"></i>
                    </button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    }
}

function guardarFilaComision(comp, year, monthIdx, forceEnviada = null) {
    const montoVal = document.getElementById(`com-monto-${monthIdx}`)?.value ?? "";
    const notaVal = document.getElementById(`com-nota-${monthIdx}`)?.value.trim() ?? "";

    const allComs = DB.getComisiones();
    if (!allComs[comp]) allComs[comp] = {};
    if (!allComs[comp][year]) allComs[comp][year] = {};

    const prev = allComs[comp][year][monthIdx] || {};
    const enviada = forceEnviada !== null ? forceEnviada : !!prev.enviada;
    let fechaEnvio = prev.fechaEnvio || "";
    if (forceEnviada === true) {
        fechaEnvio = formatNowDateTime();
    } else if (forceEnviada === false) {
        fechaEnvio = "";
    }

    allComs[comp][year][monthIdx] = {
        enviada,
        fechaEnvio,
        monto: montoVal,
        nota: notaVal,
        facturas: Array.isArray(prev.facturas) ? prev.facturas : []
    };

    DB.saveAllComisiones(allComs);
    if (forceEnviada === null && String(prev.monto ?? "") !== String(montoVal) && montoVal !== "") {
        registrarActividad("COMISION", `Se cargó ${formatMoneyARS(montoVal)} de comisión de ${comp} (${MESES_NOMBRE[monthIdx]} ${year}).`);
    }
    renderComisionesView();
}

function marcarEnviadaComision(comp, year, monthIdx) {
    guardarFilaComision(comp, year, monthIdx, true);
    registrarActividad("COMISION", `Se marcó como "Enviada" la factura de comisión de ${comp} (${MESES_NOMBRE[monthIdx]} ${year}).`);
}

function cancelarEnvioComision(comp, year, monthIdx) {
    guardarFilaComision(comp, year, monthIdx, false);
    registrarActividad("COMISION", `Se canceló el envío de la factura de comisión de ${comp} (${MESES_NOMBRE[monthIdx]} ${year}).`);
}

// --- Facturas adjuntas por período de comisión ---
let comisionFacturasTarget = null;

function getComisionEntryFacturas(comp, year, monthIdx) {
    const allComs = DB.getComisiones();
    const entry = allComs[comp] && allComs[comp][year] && allComs[comp][year][monthIdx];
    return Array.isArray(entry && entry.facturas) ? entry.facturas : [];
}

function openFacturasComision(comp, year, monthIdx) {
    comisionFacturasTarget = { comp, year, monthIdx };
    const titulo = document.getElementById("facturas-comision-titulo");
    if (titulo) titulo.textContent = `Facturas — ${comp} (${MESES_NOMBRE[monthIdx]} ${year})`;
    renderFacturasComision();
    openModal("modal-facturas-comision");
}

function renderFacturasComision() {
    const listEl = document.getElementById("facturas-comision-list");
    if (!listEl || !comisionFacturasTarget) return;
    const facturas = getComisionEntryFacturas(comisionFacturasTarget.comp, comisionFacturasTarget.year, comisionFacturasTarget.monthIdx);

    if (facturas.length === 0) {
        listEl.innerHTML = `<p class="muted-text">Todavía no hay facturas adjuntas para este período.</p>`;
        return;
    }

    listEl.innerHTML = facturas.map(f => `
        <div class="material-item">
            <div>
                <strong><i class="fa-regular fa-file-lines"></i> ${escapeHtml(f.nombre)}</strong>
                <div class="muted-text" style="font-size:0.72rem;">Adjuntada: ${formatDate(f.fecha)} ${f.tamano ? `• ${escapeHtml(f.tamano)}` : ""}</div>
            </div>
            <div class="actions-cell">
                ${f.dataUrl ? `
                    <button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(f.nombre)}', '${escapeAttr(f.dataUrl)}', '${escapeAttr(f.tipo || "")}', '${escapeAttr(f.nombre)}')">
                        <i class="fa-solid fa-eye"></i> Ver
                    </button>
                    <a href="${f.dataUrl}" download="${escapeAttr(f.nombre)}" class="btn-primary btn-xs" style="text-decoration:none;">
                        <i class="fa-solid fa-download"></i> Bajar
                    </a>
                ` : `<span class="muted-text">Sin archivo</span>`}
                <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarFacturaComision('${f.id}')">
                    <i class="fa-solid fa-trash"></i>
                </button>
            </div>
        </div>
    `).join("");
}

function subirFacturaComision() {
    const fileInp = document.getElementById("factura-comision-file");
    if (!fileInp || !fileInp.files.length || !comisionFacturasTarget) {
        alert("Seleccioná una factura para adjuntar (imagen o PDF).");
        return;
    }

    const file = fileInp.files[0];
    const maxBytes = 2.5 * 1024 * 1024;
    const todayStr = getTodayIsoLocal();
    const sizeLabel = file.size < 1024 * 1024
        ? `${Math.max(1, Math.round(file.size / 1024))} KB`
        : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

    const { comp, year, monthIdx } = comisionFacturasTarget;
    const allComs = DB.getComisiones();
    if (!allComs[comp]) allComs[comp] = {};
    if (!allComs[comp][year]) allComs[comp][year] = {};
    if (!allComs[comp][year][monthIdx]) allComs[comp][year][monthIdx] = { enviada: false, fechaEnvio: "", monto: "", nota: "" };
    if (!Array.isArray(allComs[comp][year][monthIdx].facturas)) allComs[comp][year][monthIdx].facturas = [];

    const finish = (dataUrl) => {
        allComs[comp][year][monthIdx].facturas.unshift({
            id: nextUid("FACT"),
            nombre: file.name,
            tipo: file.type || "archivo",
            tamano: sizeLabel,
            fecha: todayStr,
            dataUrl
        });
        DB.saveAllComisiones(allComs);
        fileInp.value = "";
        renderFacturasComision();
        renderComisionesView();
    };

    if (file.size <= maxBytes) {
        const reader = new FileReader();
        reader.onload = function (evt) { finish(evt.target.result); };
        reader.readAsDataURL(file);
    } else {
        finish("");
        alert("La factura supera 2.5 MB; se guardó solo la referencia (nombre y fecha).");
    }
}

function eliminarFacturaComision(facturaId) {
    if (!comisionFacturasTarget) return;
    const { comp, year, monthIdx } = comisionFacturasTarget;
    const allComs = DB.getComisiones();
    const entry = allComs[comp] && allComs[comp][year] && allComs[comp][year][monthIdx];
    if (entry && Array.isArray(entry.facturas)) {
        entry.facturas = entry.facturas.filter(f => f.id !== facturaId);
        DB.saveAllComisiones(allComs);
    }
    renderFacturasComision();
    renderComisionesView();
}

// ==========================================
// 3E. AGENDA (CALENDARIO GRANDE + EVENTOS + HIPERVÍNCULOS)
// ==========================================
function agendaPrevMonth() {
    agendaCurrentMonth -= 1;
    if (agendaCurrentMonth < 0) {
        agendaCurrentMonth = 11;
        agendaCurrentYear -= 1;
    }
    renderAgendaView();
}

function agendaNextMonth() {
    agendaCurrentMonth += 1;
    if (agendaCurrentMonth > 11) {
        agendaCurrentMonth = 0;
        agendaCurrentYear += 1;
    }
    renderAgendaView();
}

function agendaGoToday() {
    const now = new Date();
    agendaCurrentYear = now.getFullYear();
    agendaCurrentMonth = now.getMonth();
    agendaSelectedDate = getTodayIsoLocal();
    renderAgendaView();
}

function selectAgendaDate(isoDateStr) {
    agendaSelectedDate = isoDateStr;
    renderAgendaView();
}

function openAgendaEventModal(prefillDate = null, eventId = null) {
    const form = document.getElementById("form-agenda-evento");
    if (!form) return;
    form.reset();
    document.getElementById("ag-ev-id").value = "";
    document.getElementById("ag-ev-link").value = "";

    if (eventId) {
        const ev = DB.getAgendaEventos().find(item => item.id === eventId);
        if (ev) {
            document.getElementById("modal-agenda-title").innerHTML = `<i class="fa-solid fa-pen"></i> Editar Evento de Agenda`;
            document.getElementById("ag-ev-id").value = ev.id;
            document.getElementById("ag-ev-fecha").value = ev.fecha || getTodayIsoLocal();
            document.getElementById("ag-ev-hora").value = ev.hora || "";
            document.getElementById("ag-ev-tipo").value = ev.tipo || "Reunión";
            document.getElementById("ag-ev-titulo").value = ev.titulo || "";
            document.getElementById("ag-ev-link").value = ev.link || "";
            document.getElementById("ag-ev-notas").value = ev.notas || "";
        }
    } else {
        document.getElementById("modal-agenda-title").innerHTML = `<i class="fa-solid fa-calendar-plus"></i> Nuevo Evento en Agenda`;
        document.getElementById("ag-ev-fecha").value = prefillDate || agendaSelectedDate || getTodayIsoLocal();
        document.getElementById("ag-ev-tipo").value = "Reunión";
    }

    openModal("modal-agenda-evento");
}

document.getElementById("form-agenda-evento").addEventListener("submit", (e) => {
    e.preventDefault();
    const existingId = document.getElementById("ag-ev-id").value;
    const fecha = document.getElementById("ag-ev-fecha").value;
    const hora = document.getElementById("ag-ev-hora").value;
    const tipo = document.getElementById("ag-ev-tipo").value || "Reunión";
    const titulo = document.getElementById("ag-ev-titulo").value.trim();
    const rawLink = document.getElementById("ag-ev-link").value.trim();
    const link = rawLink ? normalizeUrl(rawLink) : "";
    const notas = document.getElementById("ag-ev-notas").value.trim();

    if (!fecha || !titulo) {
        alert("Completá la fecha y el título del evento.");
        return;
    }

    const evObj = {
        id: existingId || nextUid("AGE"),
        fecha,
        hora,
        tipo,
        titulo,
        link,
        notas
    };

    DB.upsertAgendaEvento(evObj);
    registrarActividad("AGENDA", `${existingId ? "Se modificó" : "Se agendó"} el evento "${titulo}" para el ${formatDate(fecha)}${hora ? ` a las ${hora}` : ""}.`);
    agendaSelectedDate = fecha;

    const parts = fecha.split("-").map(Number);
    if (parts.length === 3) {
        agendaCurrentYear = parts[0];
        agendaCurrentMonth = parts[1] - 1;
    }

    const dismissed = new Set(DB.getDismissedInicioNotices());
    dismissed.delete(`agenda_hoy_${getTodayIsoLocal()}`);
    DB.saveDismissedInicioNotices(Array.from(dismissed));

    closeModal("modal-agenda-evento");
    renderAgendaView();
    syncSystemNotifications();
    renderInicioClosableNotices();
});

function eliminarAgendaEvento(id) {
    if (!confirm("¿Desea eliminar este evento de la agenda?")) return;
    const evBorrado = DB.getAgendaEventos().find(ev => ev.id === id);
    DB.deleteAgendaEvento(id);
    if (evBorrado) registrarActividad("AGENDA", `Se eliminó el evento "${evBorrado.titulo}" del ${formatDate(evBorrado.fecha)}.`);
    renderAgendaView();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

function getAgendaPillClass(tipo) {
    const t = normalizeSearchText(tipo);
    if (t.includes("reunion")) return "tipo-reunion";
    if (t.includes("fecha") || t.includes("importante") || t.includes("vencimiento")) return "tipo-fecha";
    return "";
}

function renderAgendaLinkBadge(link) {
    const href = normalizeUrl(link);
    if (!href) return "";
    return `
        <div class="agenda-link-row">
            <a href="${escapeAttr(href)}" target="_blank" rel="noopener noreferrer" class="agenda-meeting-link" onclick="event.stopPropagation()">
                <i class="fa-solid fa-arrow-up-right-from-square"></i> ${escapeHtml(href)}
            </a>
        </div>
    `;
}

function renderAgendaView() {
    const gridEl = document.getElementById("agenda-calendar-grid");
    const monthTitleEl = document.getElementById("agenda-month-title");
    const todayPillEl = document.getElementById("agenda-today-summary-pill");
    const selLabelEl = document.getElementById("agenda-selected-date-label");
    const selEventsEl = document.getElementById("agenda-selected-day-events");
    const upcomingEl = document.getElementById("agenda-upcoming-events");
    if (!gridEl || !monthTitleEl) return;

    const todayKey = getTodayIsoLocal();
    const allEvents = DB.getAgendaEventos();
    const eventsByDate = new Map();
    allEvents.forEach(ev => {
        if (!ev.fecha) return;
        if (!eventsByDate.has(ev.fecha)) eventsByDate.set(ev.fecha, []);
        eventsByDate.get(ev.fecha).push(ev);
    });

    const hoyEvents = eventsByDate.get(todayKey) || [];
    if (todayPillEl) {
        todayPillEl.textContent = `${hoyEvents.length} evento(s) hoy`;
    }

    monthTitleEl.textContent = `${MESES_NOMBRE[agendaCurrentMonth]} ${agendaCurrentYear}`;

    const firstDayOfMonth = new Date(agendaCurrentYear, agendaCurrentMonth, 1);
    const jsDay = firstDayOfMonth.getDay();
    const mondayOffset = jsDay === 0 ? 6 : jsDay - 1;
    const startCalendarDate = new Date(agendaCurrentYear, agendaCurrentMonth, 1 - mondayOffset);

    let cellsHtml = "";
    for (let i = 0; i < 42; i++) {
        const d = new Date(startCalendarDate.getFullYear(), startCalendarDate.getMonth(), startCalendarDate.getDate() + i);
        const y = d.getFullYear();
        const m = String(d.getMonth() + 1).padStart(2, "0");
        const dayNum = String(d.getDate()).padStart(2, "0");
        const isoDate = `${y}-${m}-${dayNum}`;

        const isOtherMonth = d.getMonth() !== agendaCurrentMonth;
        const isToday = isoDate === todayKey;
        const isSelected = isoDate === agendaSelectedDate;
        const dayEvs = (eventsByDate.get(isoDate) || []).sort((a, b) =>
            String(a.hora || "99:99").localeCompare(String(b.hora || "99:99"))
        );

        const pillsHtml = dayEvs.slice(0, 3).map(ev => `
            <div class="agenda-event-pill ${getAgendaPillClass(ev.tipo)}" title="${escapeAttr(`${ev.hora ? ev.hora + " - " : ""}${ev.titulo}${ev.link ? " (" + ev.link + ")" : ""}`)}">
                ${ev.hora ? `${escapeHtml(ev.hora)} ` : ""}${ev.link ? `<i class="fa-solid fa-link"></i> ` : ""}${escapeHtml(ev.titulo)}
            </div>
        `).join("");

        const moreHtml = dayEvs.length > 3
            ? `<div class="muted-text" style="font-size:0.66rem; font-weight:700;">+${dayEvs.length - 3} más</div>`
            : "";

        cellsHtml += `
            <div class="agenda-day-cell ${isOtherMonth ? "other-month" : ""} ${isToday ? "is-today" : ""} ${isSelected ? "is-selected" : ""}"
                 onclick="selectAgendaDate('${isoDate}')">
                <div class="agenda-day-top">
                    <div style="display:flex; align-items:center; gap:0.25rem;">
                        <span class="agenda-day-num">${d.getDate()}</span>
                        ${isToday ? `<span class="agenda-today-tag">Hoy</span>` : ""}
                    </div>
                    <button type="button" class="agenda-day-add-mini" onclick="event.stopPropagation(); openAgendaEventModal('${isoDate}')" title="Agregar evento el ${formatDate(isoDate)}">
                        <i class="fa-solid fa-plus"></i>
                    </button>
                </div>
                <div class="agenda-day-events-stack">
                    ${pillsHtml}
                    ${moreHtml}
                </div>
            </div>
        `;
    }
    gridEl.innerHTML = cellsHtml;

    if (selLabelEl) {
        selLabelEl.textContent = formatDate(agendaSelectedDate) + (agendaSelectedDate === todayKey ? " (Hoy)" : "");
    }

    if (selEventsEl) {
        const dayEvs = (eventsByDate.get(agendaSelectedDate) || []).sort((a, b) =>
            String(a.hora || "99:99").localeCompare(String(b.hora || "99:99"))
        );
        if (dayEvs.length === 0) {
            selEventsEl.innerHTML = `<p class="muted-text">No hay eventos cargados para este día. Hacé clic en <strong>+ Agregar</strong> para cargar reuniones o fechas importantes.</p>`;
        } else {
            selEventsEl.innerHTML = dayEvs.map(ev => `
                <div class="agenda-event-card">
                    <div style="display:flex; justify-content:space-between; align-items:center; gap:0.4rem;">
                        <span class="badge badge-info">${escapeHtml(ev.tipo || "Evento")}</span>
                        <span class="muted-text" style="font-weight:700;">${ev.hora ? escapeHtml(ev.hora) : "Todo el día"}</span>
                    </div>
                    <div class="agenda-event-card-title">${escapeHtml(ev.titulo)}</div>
                    ${renderAgendaLinkBadge(ev.link)}
                    ${ev.notas ? `<div class="agenda-event-card-notes">${escapeHtml(ev.notas)}</div>` : ""}
                    <div class="actions-cell" style="margin-top:0.45rem;">
                        <button type="button" class="btn-outline-dark btn-xs" onclick="openAgendaEventModal(null, '${ev.id}')">
                            <i class="fa-solid fa-pen"></i> Editar
                        </button>
                        <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarAgendaEvento('${ev.id}')">
                            <i class="fa-solid fa-trash"></i> Eliminar
                        </button>
                    </div>
                </div>
            `).join("");
        }
    }

    if (upcomingEl) {
        const futureOrToday = allEvents
            .filter(ev => ev.fecha >= todayKey)
            .sort((a, b) => `${a.fecha} ${a.hora || "99:99"}`.localeCompare(`${b.fecha} ${b.hora || "99:99"}`))
            .slice(0, 6);

        if (futureOrToday.length === 0) {
            upcomingEl.innerHTML = `<p class="muted-text">No hay eventos próximos programados.</p>`;
        } else {
            upcomingEl.innerHTML = futureOrToday.map(ev => {
                const esHoy = ev.fecha === todayKey;
                return `
                    <div class="agenda-event-card" style="${esHoy ? "border-color:#38bdf8; background:#f0f9ff;" : ""}">
                        <div style="display:flex; justify-content:space-between; align-items:center; gap:0.4rem;">
                            <strong>${formatDate(ev.fecha)} ${ev.hora ? `• ${escapeHtml(ev.hora)}` : ""}</strong>
                            ${esHoy ? `<span class="badge badge-auto">Hoy</span>` : `<span class="badge badge-info">${escapeHtml(ev.tipo || "Evento")}</span>`}
                        </div>
                        <div class="agenda-event-card-title">${escapeHtml(ev.titulo)}</div>
                        ${renderAgendaLinkBadge(ev.link)}
                    </div>
                `;
            }).join("");
        }
    }
}

// ==========================================
// 4. GESTIÓN DE ASEGURADOS (ETIQUETAS + FILTRO + SELECTOR COMPARTIDO)
// ==========================================
// El CUIT de una empresa debe tener exactamente 11 dígitos (se aceptan guiones o puntos al escribirlo)
function cuitTiene11Digitos(valor) {
    return String(valor || "").replace(/\D/g, "").length === 11;
}

// Validaciones compartidas con la web (ordo-auth.js): DNI 8 dígitos, teléfono 10 dígitos, mail y CBU 22 dígitos
function validarOrdoc(tipo, valor) {
    const V = window.OrdoAuth && OrdoAuth.validar;
    if (V && V[tipo]) return V[tipo](valor);
    return { ok: true, msg: "" }; // sin ordo-auth.js no se bloquea la carga
}

// Mensaje debajo de un campo: "ok" (verde), "error" (rojo) o "ayuda" (gris). Texto vacío lo esconde.
function setHintCampo(hintId, texto, tipo = "ayuda") {
    const hint = document.getElementById(hintId);
    if (!hint) return;
    if (!texto) { hint.className = "numero-hint hidden"; hint.textContent = ""; return; }
    hint.className = "numero-hint " + (tipo === "ok" ? "ok" : tipo === "error" ? "is-error" : "is-ayuda");
    hint.textContent = texto;
}

const AYUDA_TELEFONO = "Código de área + número, sin el 0 y sin el 15 (10 números).";

// ¿Ya hay otro asegurado con el mismo DNI / CUIT? (para no duplicar). Compara solo los números;
// entre personas, un CUIT viejo cargado como "DNI / CUIT" se compara por su parte de DNI.
function buscarClienteMismoDocumento(dni, tipoCliente, exceptoId = "") {
    const dig = v => String(v ?? "").replace(/\D/g, "");
    const partePersona = d => (d.length === 11 ? d.slice(2, 10) : d).replace(/^0+/, "");
    const nuevo = dig(dni);
    if (!nuevo) return null;
    return DB.getClientes().find(c => {
        if (c.id === exceptoId) return false;
        const otro = dig(c.dni);
        if (!otro) return false;
        if (otro === nuevo) return true;
        const ambasPersonas = tipoCliente !== "EMPRESA" && c.tipoCliente !== "EMPRESA";
        return ambasPersonas && partePersona(otro) === partePersona(nuevo);
    }) || null;
}

function mensajeDocumentoRepetido(dupe, tipoCliente) {
    return `Ya hay un asegurado con ese ${tipoCliente === "EMPRESA" ? "CUIT" : "DNI"}: ${dupe.nombre}.`;
}

// mostrarError=false mientras escribe (guía en gris); true al salir del campo o al guardar (rojo)
function revisarCampoCliente(campo, mostrarError) {
    const ids = { dni: "cli-dni", telefono: "cli-telefono", mail: "cli-mail" };
    const inp = document.getElementById(ids[campo]);
    if (!inp) return { ok: true, msg: "" };
    const v = inp.value.trim();
    const hintId = ids[campo] + "-hint";
    // Teléfono y mail son opcionales: vacíos no son error
    if (!v && campo !== "dni") {
        inp.classList.remove("input-campo-error");
        setHintCampo(hintId, campo === "telefono" ? AYUDA_TELEFONO : "", "ayuda");
        return { ok: true, msg: "" };
    }
    let r = validarOrdoc(campo, v);
    // DNI completo: además, que no esté cargado en otro asegurado
    if (campo === "dni" && r.ok) {
        const dupe = buscarClienteMismoDocumento(v, "PERSONA", document.getElementById("cli-id")?.value || "");
        if (dupe) {
            r = { ok: false, msg: mensajeDocumentoRepetido(dupe, "PERSONA"), dupe };
            inp.classList.add("input-campo-error");
            setHintCampo(hintId, r.msg, "error");
            return r;
        }
    }
    inp.classList.toggle("input-campo-error", !r.ok && mostrarError);
    if (r.ok) setHintCampo(hintId, campo === "mail" ? "" : r.msg, "ok");
    else if (!v) setHintCampo(hintId, mostrarError ? r.msg : "", mostrarError ? "error" : "ayuda");
    else setHintCampo(hintId, (campo === "mail" && !mostrarError) ? "" : r.msg, mostrarError ? "error" : "ayuda");
    return r;
}

// Campos de CBU: solo números, máximo 22, con aviso de cuántos faltan
function onInputCbu(inp, hintId) {
    const limpio = inp.value.replace(/\D/g, "").slice(0, 22);
    if (inp.value !== limpio) inp.value = limpio;
    inp.classList.remove("input-campo-error");
    if (!limpio) { setHintCampo(hintId, ""); return limpio; }
    const r = validarOrdoc("cbu", limpio);
    setHintCampo(hintId, r.ok ? "CBU completo (22 números)." : r.msg, r.ok ? "ok" : "ayuda");
    return limpio;
}

// Cliente con más de tres pólizas anuladas por falta de pago
function clienteTieneVariasAnuladasPorFaltaDePago(clienteId) {
    const n = DB.getPolizas().filter(p =>
        p.clienteId === clienteId && p.estado === "ANULADA" &&
        normalizeSearchText(p.motivoAnulacion).includes("falta de pago")
    ).length;
    return n > 3;
}

const ETIQUETA_VARIAS_ANULADAS_HTML = `<span class="etiqueta-chip etiqueta-alerta" title="Tiene más de tres pólizas anuladas por falta de pago"><i class="fa-solid fa-ban"></i> Varias pólizas anuladas por falta de pago</span>`;

function isClienteIncompleto(c) {
    return getFaltantesCliente(c).length > 0;
}

function getFaltantesCliente(c) {
    const faltan = [];
    if (c.tipoCliente === "EMPRESA" && !cuitTiene11Digitos(c.dni)) faltan.push("CUIT válido (11 dígitos)");
    if (!c.domicilio || !c.domicilio.trim()) faltan.push("Domicilio");
    if (!c.telefono || !c.telefono.trim()) faltan.push("Teléfono");
    if (!c.mail || !c.mail.trim()) faltan.push("Email");
    return faltan;
}

function getAllClienteEtiquetas() {
    const set = new Map();
    // Sin etiquetas por defecto: cada productor crea las suyas
    DB.getClientes().forEach(c => {
        (c.etiquetas || []).forEach(tag => {
            const clean = String(tag || "").trim();
            if (!clean) return;
            const key = normalizeSearchText(clean);
            if (!set.has(key)) set.set(key, clean);
        });
    });
    return Array.from(set.values()).sort((a, b) => a.localeCompare(b, "es", { sensitivity: "base" }));
}

function populateClienteEtiquetasFilter() {
    const sel = document.getElementById("filter-cliente-etiqueta");
    if (!sel) return;
    const prev = sel.value || "TODAS";
    const allTags = getAllClienteEtiquetas();
    sel.innerHTML = `<option value="TODAS">Todas las etiquetas</option>`;
    allTags.forEach(tag => {
        const opt = document.createElement("option");
        opt.value = tag;
        opt.textContent = tag;
        if (normalizeSearchText(tag) === normalizeSearchText(prev)) opt.selected = true;
        sel.appendChild(opt);
    });
}

function renderClienteEtiquetasModal() {
    const selectedWrap = document.getElementById("cli-etiquetas-seleccionadas");
    const suggestedBar = document.getElementById("cli-etiquetas-existentes-bar");
    if (!selectedWrap || !suggestedBar) return;

    if (tempClienteEtiquetas.length === 0) {
        selectedWrap.innerHTML = `<span class="muted-text" style="font-size:0.74rem;">Sin etiquetas asignadas a este asegurado.</span>`;
    } else {
        selectedWrap.innerHTML = tempClienteEtiquetas.map((tag, idx) => {
            const isAlert = normalizeSearchText(tag).includes("no paga") || normalizeSearchText(tag).includes("moros");
            return `
                <span class="etiqueta-chip ${isAlert ? "etiqueta-alerta" : ""}">
                    <i class="fa-solid fa-tag"></i> ${escapeHtml(tag)}
                    <button type="button" class="etiqueta-chip-remove" onclick="quitarEtiquetaClienteModal(${idx})" title="Quitar etiqueta">×</button>
                </span>
            `;
        }).join("");
    }

    const existingTags = getAllClienteEtiquetas().filter(tag =>
        !tempClienteEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(tag))
    );

    if (existingTags.length === 0) {
        suggestedBar.innerHTML = "";
    } else {
        suggestedBar.innerHTML = `<span class="muted-text" style="font-size:0.71rem;">Disponibles:</span>` + existingTags.map(tag => `
            <button type="button" class="etiqueta-preset-btn" onclick="agregarEtiquetaRapidaClienteModal('${escapeAttr(tag)}')">
                + ${escapeHtml(tag)}
            </button>
        `).join("");
    }
}

function agregarEtiquetaClienteModal() {
    const inp = document.getElementById("cli-nueva-etiqueta");
    if (!inp) return;
    const raw = inp.value.trim();
    if (!raw) return;
    agregarEtiquetaRapidaClienteModal(raw);
    inp.value = "";
    inp.focus();
}

function agregarEtiquetaRapidaClienteModal(tagName) {
    const clean = String(tagName || "").trim();
    if (!clean) return;
    const exists = tempClienteEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(clean));
    if (!exists) {
        tempClienteEtiquetas.push(clean);
        renderClienteEtiquetasModal();
    }
}

function quitarEtiquetaClienteModal(idx) {
    tempClienteEtiquetas.splice(idx, 1);
    renderClienteEtiquetasModal();
}

function setClientIncompleteFilter(checked) {
    const cb = document.getElementById("filter-only-incomplete-page");
    if (cb) {
        cb.checked = checked;
        clientesCurrentPage = 1;
        renderClientesPage();
    }
}

const searchClientesPageEl = document.getElementById("search-clientes-page");
if (searchClientesPageEl) {
    searchClientesPageEl.addEventListener("input", () => {
        clientesCurrentPage = 1;
        renderClientesPage();
    });
}

function getFilteredClientesPage() {
    const onlyIncomplete = document.getElementById("filter-only-incomplete-page")?.checked || false;
    const selectedTag = document.getElementById("filter-cliente-etiqueta")?.value || "TODAS";
    const term = normalizeSearchText(document.getElementById("search-clientes-page")?.value || "");

    let clientes = DB.getClientes().sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    if (onlyIncomplete) clientes = clientes.filter(isClienteIncompleto);
    if (selectedTag !== "TODAS") {
        const tagNorm = normalizeSearchText(selectedTag);
        clientes = clientes.filter(c => (c.etiquetas || []).some(t => normalizeSearchText(t) === tagNorm));
    }
    if (term) {
        // Solo: nombre, apellido, DNI/CUIT, patente y número de póliza
        const polizasPorCliente = new Map();
        DB.getPolizas().forEach(p => {
            if (!polizasPorCliente.has(p.clienteId)) polizasPorCliente.set(p.clienteId, []);
            polizasPorCliente.get(p.clienteId).push(p);
        });
        clientes = clientes.filter(c =>
            normalizeSearchText([c.nombre, c.razonSocial, c.apellido, c.dni].join(" ")).includes(term) ||
            (polizasPorCliente.get(c.id) || []).some(p =>
                normalizeSearchText(p.numero).includes(term) ||
                normalizeSearchText((p.bien && p.bien.patente) || "").includes(term))
        );
    }
    return clientes;
}

function toggleClienteVigentes(clienteId) {
    if (expandedClientePolizasIds.has(clienteId)) {
        expandedClientePolizasIds.delete(clienteId);
    } else {
        expandedClientePolizasIds.add(clienteId);
    }
    renderClientesPage();
}

function toggleClienteHistorial(clienteId) {
    if (expandedClienteHistorialIds.has(clienteId)) {
        expandedClienteHistorialIds.delete(clienteId);
    } else {
        expandedClienteHistorialIds.add(clienteId);
    }
    renderClientesPage();
}

function getClienteVigentesYHistorialHtml(clienteId) {
    const polizas = DB.getPolizas().filter(p => p.clienteId === clienteId);
    if (polizas.length === 0) {
        return `<span class="muted-text">Sin pólizas cargadas</span>`;
    }

    const vigentes = polizas.filter(p => getPolizaVigenciaStatus(p) === "VIGENTE");
    const historial = polizas.filter(p => getPolizaVigenciaStatus(p) !== "VIGENTE");

    const isVigentesOpen = expandedClientePolizasIds.has(clienteId);
    let vigentesSectionHtml = "";
    if (vigentes.length > 0) {
        const listHtml = isVigentesOpen
            ? `<div class="client-status-group">${vigentes.map(p => {
                const ramoLabel = p.ramo || (p.bien && p.bien.tipo) || "Riesgo";
                const extraRiesgo = p.bien && p.bien.patente ? ` (${p.bien.patente})` : "";
                return `
                    <div class="client-poliza-pill">
                        <span>
                            <span class="badge badge-auto">Vigente</span>
                            <strong>#${escapeHtml(p.numero)}</strong> • ${escapeHtml(p.compania)} • ${escapeHtml(ramoLabel)}${escapeHtml(extraRiesgo)}
                            <small class="muted-text">(${formatDate(p.inicioVigencia)} → ${formatDate(p.finVigencia)})</small>
                        </span>
                        <button type="button" class="btn-primary btn-mini-action" onclick="verDetalle('${p.id}')" title="Ver detalle de la póliza"><i class="fa-solid fa-eye"></i></button>
                    </div>
                `;
            }).join("")}</div>`
            : "";

        vigentesSectionHtml = `
            <div>
                <span class="badge badge-auto"><i class="fa-solid fa-shield-check"></i> Tiene ${vigentes.length} póliza(s) vigente(s)</span>
                <button type="button" class="btn-outline-dark btn-mini-action" style="margin-left:0.35rem;" onclick="toggleClienteVigentes('${clienteId}')" title="${isVigentesOpen ? "Ocultar pólizas vigentes" : "Ver pólizas vigentes"}">
                    <i class="fa-solid fa-eye"></i>
                </button>
                ${listHtml}
            </div>
        `;
    } else {
        vigentesSectionHtml = `<div class="muted-text" style="font-size:0.75rem;">Sin pólizas vigentes actualmente.</div>`;
    }

    const isHistOpen = expandedClienteHistorialIds.has(clienteId);
    const historialBtnHtml = historial.length > 0
        ? `<div style="margin-top:0.3rem;">
            <button type="button" class="btn-outline-dark btn-mini-action" onclick="toggleClienteHistorial('${clienteId}')">
                <i class="fa-solid fa-clock-rotate-left"></i> ${isHistOpen ? "Ocultar historial" : `Historial (${historial.length})`}
            </button>
           </div>`
        : "";

    let historialDetalleHtml = "";
    if (isHistOpen && historial.length > 0) {
        historialDetalleHtml = `
            <div class="client-status-group">
                <div class="client-status-title">
                    <span>Historial (Vencidas y Anuladas)</span>
                    <span class="badge badge-vencida">${historial.length}</span>
                </div>
                ${historial.map(p => {
                    const st = getPolizaVigenciaStatus(p);
                    const ramoLabel = p.ramo || (p.bien && p.bien.tipo) || "Riesgo";
                    const stBadge = st === "ANULADA"
                        ? `<span class="badge badge-anulada">Anulada${p.motivoAnulacion ? `: ${escapeHtml(p.motivoAnulacion)}` : ""}</span>`
                        : `<span class="badge badge-vencida">Vencida</span>`;
                    return `
                        <div class="client-poliza-pill">
                            <span>
                                ${stBadge}
                                <strong>#${escapeHtml(p.numero)}</strong> • ${escapeHtml(p.compania)} • ${escapeHtml(ramoLabel)}
                                <small class="muted-text">(${formatDate(p.inicioVigencia)} → ${formatDate(p.finVigencia)})</small>
                            </span>
                            <button type="button" class="btn-outline-dark btn-mini-action" onclick="verDetalle('${p.id}')" title="Ver detalle de la póliza"><i class="fa-solid fa-eye"></i></button>
                        </div>
                    `;
                }).join("")}
            </div>
        `;
    }

    return `${vigentesSectionHtml}${historialBtnHtml}${historialDetalleHtml}`;
}

// Abre el asegurado y lleva directo a su lista de pólizas
function verPolizasDeCliente(clienteId) {
    openClienteModal(clienteId);
    setTimeout(() => document.getElementById("cliente-polizas-section")?.scrollIntoView({ behavior: "smooth", block: "start" }), 60);
}

// Lista de pólizas dentro de la ventana del asegurado: vigentes primero, cada una con su ojito
function getClientePolizasListaHtml(clienteId) {
    const orden = { VIGENTE: 0, VENCIDA: 1, ANULADA: 2 };
    const polizas = DB.getPolizas()
        .filter(p => p.clienteId === clienteId)
        .map(p => ({ p, st: getPolizaVigenciaStatus(p) }))
        .sort((a, b) => (orden[a.st] ?? 9) - (orden[b.st] ?? 9) || String(b.p.finVigencia || "").localeCompare(String(a.p.finVigencia || "")));
    if (!polizas.length) return `<p class="muted-text">Todavía no tiene pólizas cargadas.</p>`;
    return `<div class="cli-pol-lista">${polizas.map(({ p, st }) => {
        const ramo = p.ramo || (p.bien && p.bien.tipo) || "Riesgo";
        const extra = p.bien && p.bien.patente ? ` · ${p.bien.patente}` : "";
        const estado = st === "VIGENTE"
            ? `<span class="sin-estado is-cerrado">Vigente</span>`
            : st === "ANULADA"
                ? `<span class="sin-estado is-anulada" title="${escapeAttr(p.motivoAnulacion || "")}">Anulada</span>`
                : `<span class="sin-estado is-rechazado">Vencida</span>`;
        return `
            <div class="cli-pol-row ${st !== "VIGENTE" ? "pol-row-inactiva" : ""}">
                <div class="cli-pol-main">
                    <button type="button" class="pol-num-link" onclick="verDetalle('${p.id}')">${escapeHtml(p.numero)}</button>
                    <span class="pol-sub">${escapeHtml(p.compania)} · ${escapeHtml(ramo)}${escapeHtml(extra)}</span>
                </div>
                <span class="pol-sub">Vence ${formatDate(p.finVigencia)}</span>
                ${estado}
                <button type="button" class="pol-acc" onclick="verDetalle('${p.id}')" title="Ver la póliza" aria-label="Ver la póliza"><i class="fa-solid fa-eye"></i></button>
            </div>`;
    }).join("")}</div>`;
}

function updateClientesSelectedCount() {
    const el = document.getElementById("clientes-selected-count");
    if (el) el.textContent = `${selectedClienteIds.size} asegurado(s) seleccionado(s)`;
}

function toggleClienteSelection(id, checked) {
    if (checked) selectedClienteIds.add(id);
    else selectedClienteIds.delete(id);
    updateClientesSelectedCount();
    syncSelectAllClientesPageCheckbox();
}

function toggleSelectAllClientesPage(checked) {
    const allFiltered = getFilteredClientesPage();
    const pageSize = getPageSizeValue("page-size-clientes");
    const { pageItems } = paginateItems(allFiltered, clientesCurrentPage, pageSize);
    pageItems.forEach(c => {
        if (checked) selectedClienteIds.add(c.id);
        else selectedClienteIds.delete(c.id);
    });
    updateClientesSelectedCount();
    renderClientesPage();
}

function seleccionarClientesConFaltantes() {
    const incompletos = DB.getClientes().filter(isClienteIncompleto);
    if (incompletos.length === 0) {
        alert("No hay asegurados con datos faltantes.");
        return;
    }
    incompletos.forEach(c => selectedClienteIds.add(c.id));
    updateClientesSelectedCount();
    renderClientesPage();
}

function syncSelectAllClientesPageCheckbox() {
    const cb = document.getElementById("select-all-clientes-page");
    if (!cb) return;
    const allFiltered = getFilteredClientesPage();
    const pageSize = getPageSizeValue("page-size-clientes");
    const { pageItems } = paginateItems(allFiltered, clientesCurrentPage, pageSize);
    cb.checked = pageItems.length > 0 && pageItems.every(c => selectedClienteIds.has(c.id));
}

function eliminarClientesSeleccionados() {
    if (selectedClienteIds.size === 0) {
        alert("Seleccione al menos un asegurado para eliminar.");
        return;
    }
    const count = selectedClienteIds.size;
    if (!confirm(`¿Seguro que desea eliminar ${count} asegurado(s) seleccionado(s)? También se eliminarán sus pólizas asociadas.`)) {
        return;
    }

    const nombresBorrados = DB.getClientes().filter(c => selectedClienteIds.has(c.id)).map(c => c.nombre);
    DB.deleteClientesByIds(Array.from(selectedClienteIds));
    registrarActividad("ASEGURADO", count === 1
        ? `Se eliminó el asegurado ${nombresBorrados[0] || ""} y sus pólizas.`
        : `Se eliminaron ${count} asegurados y sus pólizas (${nombresBorrados.slice(0, 5).join("; ")}${nombresBorrados.length > 5 ? "…" : ""}).`);
    selectedClienteIds.clear();
    updateClientesSelectedCount();
    populateClientesSelect();
    populateClienteEtiquetasFilter();
    renderClientesPage();
    renderPolizas();
    renderSiniestros();
    renderCompaniasWorkspace();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

function renderClientesPage() {
    populateClienteEtiquetasFilter();
    const tbody = document.getElementById("clientes-page-tbody");
    if (!tbody) return;
    const allClientes = getFilteredClientesPage();
    const pageSize = getPageSizeValue("page-size-clientes");
    const pagination = paginateItems(allClientes, clientesCurrentPage, pageSize);
    clientesCurrentPage = pagination.currentPage;
    const clientes = pagination.pageItems;

    tbody.innerHTML = "";
    if (clientes.length === 0) {
        tbody.innerHTML = `<tr><td colspan="5" class="tabla-vacia">No hay asegurados con este filtro.</td></tr>`;
        syncSelectAllClientesPageCheckbox();
        renderPaginationBar("clientes-pagination-bar", pagination, "setClientesPage");
        return;
    }

    // Resumen de pólizas por asegurado (una sola pasada)
    const resumenPol = new Map();
    DB.getPolizas().forEach(p => {
        if (!p.clienteId) return;
        const r = resumenPol.get(p.clienteId) || { VIGENTE: 0, VENCIDA: 0, ANULADA: 0, proxVto: "" };
        const st = getPolizaVigenciaStatus(p);
        r[st] = (r[st] || 0) + 1;
        if (st === "VIGENTE" && p.finVigencia && (!r.proxVto || p.finVigencia < r.proxVto)) r.proxVto = p.finVigencia;
        resumenPol.set(p.clienteId, r);
    });

    clientes.forEach(c => {
        const faltantes = getFaltantesCliente(c);
        const variasAnuladas = clienteTieneVariasAnuladasPorFaltaDePago(c.id);
        const tags = Array.isArray(c.etiquetas) ? c.etiquetas : [];
        const tagsAlerta = tags.filter(t => { const n = normalizeSearchText(t); return n.includes("no paga") || n.includes("moros"); });
        if (variasAnuladas) tagsAlerta.push("Varias pólizas anuladas por falta de pago");
        const otrasTags = tags.filter(t => !tagsAlerta.includes(t));

        const iconos = [];
        if (faltantes.length) {
            const tip = `Faltan datos: ${faltantes.join(", ")}`;
            iconos.push(`<span class="pol-ico pol-ico-aviso" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-triangle-exclamation"></i></span>`);
        }
        if (tagsAlerta.length) {
            const tip = tagsAlerta.join(" · ");
            iconos.push(`<span class="pol-ico pol-ico-alerta" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-circle-exclamation"></i></span>`);
        }
        if (otrasTags.length) {
            const tip = `Etiquetas: ${otrasTags.join(", ")}`;
            iconos.push(`<span class="pol-ico pol-ico-etq" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-tag"></i></span>`);
        }
        if (c.nota) {
            iconos.push(`<span class="pol-ico" title="${escapeAttr(`Nota: ${c.nota}`)}" aria-label="${escapeAttr(`Nota: ${c.nota}`)}"><i class="fa-regular fa-note-sticky"></i></span>`);
        }

        const r = resumenPol.get(c.id);
        let polHtml = `<span class="pol-sub">Sin pólizas</span>`;
        if (r) {
            const partes = [];
            if (r.VIGENTE) partes.push(`${r.VIGENTE} vigente${r.VIGENTE === 1 ? "" : "s"}`);
            if (r.VENCIDA) partes.push(`${r.VENCIDA} vencida${r.VENCIDA === 1 ? "" : "s"}`);
            if (r.ANULADA) partes.push(`${r.ANULADA} anulada${r.ANULADA === 1 ? "" : "s"}`);
            const dias = r.proxVto ? getDaysUntilDate(r.proxVto) : null;
            const proxCls = dias !== null && dias >= 0 && dias <= 15 ? " pol-sub-aviso" : "";
            polHtml = `
                <button type="button" class="pol-num-link" onclick="verPolizasDeCliente('${c.id}')" title="Ver las pólizas de este asegurado">${partes.join(" · ")}</button>
                ${r.proxVto ? `<div class="pol-sub${proxCls}">Próximo vencimiento ${formatDate(r.proxVto)}</div>` : ""}`;
        }

        const checked = selectedClienteIds.has(c.id) ? "checked" : "";
        const tr = document.createElement("tr");
        tr.innerHTML = `
            <td class="col-check">
                <input type="checkbox" ${checked} onchange="toggleClienteSelection('${c.id}', this.checked)" aria-label="Seleccionar ${escapeAttr(c.nombre)}">
            </td>
            <td class="pol-col-aseg">
                <div class="pol-num-line"><span class="pol-main">${escapeHtml(c.nombre)}</span>${iconos.length ? `<span class="pol-iconos">${iconos.join("")}</span>` : ""}</div>
                <div class="pol-sub">${c.tipoCliente === "EMPRESA" ? "Empresa · CUIT " : ""}${escapeHtml(c.dni || "")}</div>
            </td>
            <td title="${escapeAttr(c.domicilio ? `Domicilio: ${c.domicilio}` : "Sin domicilio cargado")}">
                <div class="pol-main">${c.telefono ? escapeHtml(c.telefono) : `<span class="pol-sub">Sin teléfono</span>`}</div>
                <div class="pol-sub pol-trunc-largo">${c.mail ? escapeHtml(c.mail) : (c.domicilio ? escapeHtml(c.domicilio) : "")}</div>
            </td>
            <td>${polHtml}</td>
            <td class="col-acciones">
                <div class="pol-acciones">
                    <button type="button" class="pol-acc" onclick="openClienteModal('${c.id}')" title="Editar asegurado" aria-label="Editar asegurado"><i class="fa-solid fa-pen"></i></button>
                    <button type="button" class="pol-acc pol-acc-ok" onclick="openPolizaModal(null, '${c.id}')" title="Agregar póliza" aria-label="Agregar póliza"><i class="fa-solid fa-plus"></i></button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });

    syncSelectAllClientesPageCheckbox();
    renderPaginationBar("clientes-pagination-bar", pagination, "setClientesPage");
}

function toggleClienteTipoFields() {
    const tipo = document.getElementById("cli-tipo")?.value || "PERSONA";
    const isEmpresa = tipo === "EMPRESA";
    document.getElementById("cli-persona-fields").classList.toggle("hidden", isEmpresa);
    document.getElementById("cli-empresa-fields").classList.toggle("hidden", !isEmpresa);
}

function openClienteModal(clienteId = null) {
    const form = document.getElementById("form-cliente");
    form.reset();
    document.getElementById("cli-id").value = "";
    const nuevaEtiquetaInp = document.getElementById("cli-nueva-etiqueta");
    if (nuevaEtiquetaInp) nuevaEtiquetaInp.value = "";
    tempClienteEtiquetas = [];
    const polSection = document.getElementById("cliente-polizas-section");
    const polList = document.getElementById("cliente-polizas-list");

    if (clienteId) {
        const c = DB.getClientes().find(item => item.id === clienteId);
        if (c) {
            document.getElementById("modal-cliente-title").innerHTML = `<i class="fa-solid fa-user-pen"></i> Editar Asegurado`;
            document.getElementById("cli-id").value = c.id;
            const tipo = c.tipoCliente === "EMPRESA" ? "EMPRESA" : "PERSONA";
            document.getElementById("cli-tipo").value = tipo;
            toggleClienteTipoFields();

            if (tipo === "EMPRESA") {
                document.getElementById("cli-razon-social").value = c.razonSocial || c.nombre || "";
                document.getElementById("cli-cuit").value = c.dni || "";
            } else {
                let ape = c.apellido || "";
                let nom = c.primerNombre || "";
                if (!ape && !nom && c.nombre) {
                    if (c.nombre.includes(",")) {
                        const parts = c.nombre.split(",");
                        ape = parts[0].trim();
                        nom = parts.slice(1).join(",").trim();
                    } else {
                        const parts = c.nombre.trim().split(/\s+/);
                        ape = parts[0] || "";
                        nom = parts.slice(1).join(" ") || "";
                    }
                }
                document.getElementById("cli-apellido").value = ape;
                document.getElementById("cli-primer-nombre").value = nom;
                document.getElementById("cli-dni").value = c.dni || "";
            }

            document.getElementById("cli-domicilio").value = c.domicilio || "";
            document.getElementById("cli-telefono").value = c.telefono || "";
            document.getElementById("cli-mail").value = c.mail || "";
            document.getElementById("cli-nota").value = c.nota || "";
            tempClienteEtiquetas = Array.isArray(c.etiquetas) ? [...c.etiquetas] : [];

            polSection.classList.remove("hidden");
            polList.innerHTML = getClientePolizasListaHtml(c.id);
            const btnNewPol = document.getElementById("btn-nueva-poliza-cliente");
            if (btnNewPol) {
                btnNewPol.onclick = () => {
                    closeModal("modal-cliente");
                    openPolizaModal(null, c.id);
                };
            }
        }
    } else {
        document.getElementById("modal-cliente-title").innerHTML = `<i class="fa-solid fa-user-plus"></i> Nuevo Asegurado`;
        document.getElementById("cli-tipo").value = "PERSONA";
        toggleClienteTipoFields();
        polSection.classList.add("hidden");
        polList.innerHTML = "";
    }

    renderClienteEtiquetasModal();
    document.querySelectorAll("#form-cliente .input-campo-error").forEach(i => i.classList.remove("input-campo-error"));
    ["dni", "telefono", "mail"].forEach(c => revisarCampoCliente(c, false));
    updateClienteCuitHint();
    openModal("modal-cliente");
}

function updateClienteCuitHint() {
    const inp = document.getElementById("cli-cuit");
    const hint = document.getElementById("cli-cuit-hint");
    if (!inp || !hint) return;
    inp.classList.remove("input-campo-error");
    const digits = inp.value.replace(/\D/g, "").length;
    if (!inp.value.trim()) { hint.className = "numero-hint hidden"; hint.textContent = ""; return; }
    if (digits === 11) {
        const dupe = buscarClienteMismoDocumento(inp.value, "EMPRESA", document.getElementById("cli-id")?.value || "");
        if (dupe) { hint.className = "numero-hint is-error"; hint.textContent = mensajeDocumentoRepetido(dupe, "EMPRESA"); inp.classList.add("input-campo-error"); }
        else { hint.className = "numero-hint ok"; hint.textContent = "CUIT con 11 dígitos."; }
    }
    else { hint.className = "numero-hint"; hint.textContent = `El CUIT debe tener 11 dígitos (ahora tiene ${digits}).`; }
}

document.getElementById("form-cliente").addEventListener("submit", (e) => {
    e.preventDefault();
    const existingId = document.getElementById("cli-id").value;
    const tipoCliente = document.getElementById("cli-tipo")?.value || "PERSONA";

    let nombre = "";
    let dni = "";
    let apellido = "";
    let primerNombre = "";
    let razonSocial = "";

    if (tipoCliente === "EMPRESA") {
        razonSocial = document.getElementById("cli-razon-social").value.trim().toUpperCase();
        dni = document.getElementById("cli-cuit").value.trim();
        if (!razonSocial || !dni) {
            alert("Completá la Razón Social y el CUIT de la empresa.");
            return;
        }
        if (!cuitTiene11Digitos(dni)) {
            alert("El CUIT de la empresa debe tener 11 dígitos.");
            document.getElementById("cli-cuit").focus();
            return;
        }
        nombre = razonSocial;
    } else {
        apellido = document.getElementById("cli-apellido").value.trim().toUpperCase();
        primerNombre = document.getElementById("cli-primer-nombre").value.trim().toUpperCase();
        dni = document.getElementById("cli-dni").value.trim();
        if (!apellido || !primerNombre || !dni) {
            alert("Completá Apellido, Nombre y DNI del asegurado.");
            return;
        }
        const rDni = revisarCampoCliente("dni", true);
        if (!rDni.ok && !rDni.dupe) { // si está repetido, se avisa más abajo (con la opción de abrir su ficha)
            alert(rDni.msg);
            document.getElementById("cli-dni").focus();
            return;
        }
        dni = dni.replace(/\D/g, "");
        nombre = `${apellido}, ${primerNombre}`;
    }

    // No se puede repetir el DNI / CUIT de otro asegurado
    const dupe = buscarClienteMismoDocumento(dni, tipoCliente, existingId);
    if (dupe) {
        const campoDoc = tipoCliente === "EMPRESA" ? "cli-cuit" : "cli-dni";
        document.getElementById(campoDoc)?.classList.add("input-campo-error");
        if (confirm(`${mensajeDocumentoRepetido(dupe, tipoCliente)}\nNo se puede cargar dos veces el mismo asegurado.\n\n¿Querés abrir su ficha?`)) {
            openClienteModal(dupe.id);
        } else {
            document.getElementById(campoDoc)?.focus();
        }
        return;
    }

    // Teléfono y mail son opcionales, pero si se cargan tienen que estar bien (mismas reglas que el registro de la web)
    for (const campo of ["telefono", "mail"]) {
        const r = revisarCampoCliente(campo, true);
        if (!r.ok) {
            alert(campo === "telefono" ? `Teléfono: ${r.msg}` : r.msg);
            document.getElementById(`cli-${campo}`).focus();
            return;
        }
    }

    const domicilio = document.getElementById("cli-domicilio").value.trim();
    const telefono = document.getElementById("cli-telefono").value.replace(/\D/g, "");
    const mail = document.getElementById("cli-mail").value.trim();
    const nota = document.getElementById("cli-nota").value.trim();

    const pendingTagInput = document.getElementById("cli-nueva-etiqueta")?.value.trim();
    if (pendingTagInput && !tempClienteEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(pendingTagInput))) {
        tempClienteEtiquetas.push(pendingTagInput);
    }

    const clienteObj = {
        id: existingId || nextUid("CLI"),
        tipoCliente,
        nombre,
        apellido,
        primerNombre,
        razonSocial,
        dni,
        domicilio,
        telefono,
        mail,
        nota,
        etiquetas: [...tempClienteEtiquetas]
    };

    DB.upsertCliente(clienteObj);
    registrarActividad("ASEGURADO", existingId
        ? `Se modificaron los datos del asegurado ${clienteObj.nombre} (DNI/CUIT ${clienteObj.dni}).`
        : `Se cargó el asegurado ${clienteObj.nombre} (DNI/CUIT ${clienteObj.dni}).`);

    const allPolizas = DB.getPolizas().map(p => {
        if (p.clienteId === clienteObj.id) {
            return {
                ...p,
                clienteNombre: clienteObj.nombre,
                clienteDni: clienteObj.dni,
                clienteDomicilio: clienteObj.domicilio,
                clienteTelefono: clienteObj.telefono,
                clienteMail: clienteObj.mail
            };
        }
        return p;
    });
    DB.saveAllPolizas(allPolizas);

    closeModal("modal-cliente");
    populateClientesSelect(clienteObj.id);
    populateClienteEtiquetasFilter();
    renderClientesPage();
    renderPolizas();
    renderSiniestros();
    syncSystemNotifications();
    renderInicioClosableNotices();
});

// Selector compartido de asegurado para modales de Póliza, Siniestro y Comercial.
// Al escribir se muestra la lista de coincidencias; el asegurado queda elegido recién al hacer clic
// (o Enter) sobre él. Ahí la lista se cierra y el elegido queda marcado en el mismo buscador.
function createClientePicker(cfg) {
    const getAll = () => DB.getClientes().slice().sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    const etiqueta = c => `${c.nombre} — DNI/CUIT: ${c.dni}`;
    const MAX_FILAS = 6;
    let elegidoId = "";

    const getSel = () => document.getElementById(cfg.selectId);
    const getSearch = () => document.getElementById(cfg.searchId);

    function setHint(text) {
        const hint = document.getElementById(cfg.hintId);
        if (hint) hint.textContent = text;
    }

    function ocultarLista() {
        const sel = getSel();
        if (!sel) return;
        sel.innerHTML = "";
        sel.classList.add("hidden");
    }

    function marcarBuscador(elegido) {
        const searchInp = getSearch();
        if (searchInp) searchInp.classList.toggle("cliente-elegido", elegido);
    }

    // Si había un asegurado elegido y el usuario cambia el texto, deja de estar elegido
    function soltarElegido() {
        marcarBuscador(false);
        if (!elegidoId) return;
        elegidoId = "";
        cfg.onSelect("");
    }

    function mostrarLista(clientes) {
        const sel = getSel();
        if (!sel) return;
        sel.innerHTML = "";
        if (clientes.length === 0) {
            sel.classList.add("hidden");
            setHint("No se encontraron asegurados con ese nombre o DNI/CUIT.");
            return;
        }
        clientes.forEach(c => {
            const opt = document.createElement("option");
            opt.value = c.id;
            opt.textContent = etiqueta(c);
            sel.appendChild(opt);
        });
        sel.size = Math.max(2, Math.min(MAX_FILAS, clientes.length));
        sel.selectedIndex = -1; // nada elegido hasta que haga clic
        sel.classList.remove("hidden");
        setHint(clientes.length === 1
            ? "1 coincidencia. Hacé clic en el asegurado para elegirlo."
            : `${clientes.length} coincidencias. Hacé clic en el asegurado para elegirlo.`);
    }

    // Deja elegido un asegurado: se cierra la lista y el buscador lo muestra marcado (sin textos extra)
    function elegir(id, avisar = true) {
        const found = getAll().find(c => c.id === id);
        if (!found) return;
        elegidoId = found.id;
        const searchInp = getSearch();
        if (searchInp) searchInp.value = etiqueta(found);
        marcarBuscador(true);
        ocultarLista();
        setHint("");
        if (avisar) cfg.onSelect(found.id);
    }

    function populate(selectedId = "") {
        elegidoId = "";
        marcarBuscador(false);
        if (selectedId && getAll().some(c => c.id === selectedId)) {
            elegir(selectedId);
            return;
        }
        const searchInp = getSearch();
        if (searchInp) searchInp.value = "";
        ocultarLista();
        setHint("Escriba nombre o DNI/CUIT para mostrar coincidencias.");
    }

    // Con un asegurado elegido, al tocar el buscador se selecciona el texto: lo que escriba lo reemplaza
    getSearch()?.addEventListener("focus", (ev) => {
        if (elegidoId) setTimeout(() => ev.target.select(), 0);
    });

    function filter() {
        soltarElegido();
        const q = normalizeSearchText(getSearch()?.value || "");
        if (!q) {
            ocultarLista();
            setHint("Escriba nombre o DNI/CUIT para mostrar coincidencias.");
            return;
        }
        const matches = getAll().filter(c =>
            normalizeSearchText(c.nombre).includes(q) || normalizeSearchText(c.dni).includes(q)
        );
        mostrarLista(matches);
    }

    // onchange del select (clic o flechas): con el mouse elige; con flechas solo recorre la lista
    let porTeclado = false;
    function onSelect() {
        const sel = getSel();
        const id = sel ? sel.value : "";
        if (!id || id === elegidoId) return;
        if (porTeclado) return; // con flechas se recorre; Enter confirma
        elegir(id);
    }

    function confirmarActual() {
        const sel = getSel();
        if (sel && sel.value && sel.value !== elegidoId) elegir(sel.value);
    }

    // Enter en el buscador: si hay una sola coincidencia la elige; si hay varias, pasa a la lista
    const searchEl = getSearch();
    if (searchEl) {
        searchEl.addEventListener("keydown", (ev) => {
            // Con uno elegido, escribir o borrar reemplaza todo el texto (empieza una búsqueda nueva)
            if (elegidoId && (ev.key.length === 1 || ev.key === "Backspace" || ev.key === "Delete") && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {
                searchEl.select();
            }
            const sel = getSel();
            const visibles = sel && !sel.classList.contains("hidden") ? sel.options.length : 0;
            if (ev.key === "Enter") {
                ev.preventDefault();
                if (visibles === 1) elegir(sel.options[0].value);
                else if (visibles > 1) { porTeclado = true; sel.selectedIndex = 0; sel.focus(); }
            } else if (ev.key === "ArrowDown" && visibles > 0) {
                ev.preventDefault();
                porTeclado = true;
                sel.selectedIndex = 0;
                sel.focus();
            }
        });
    }
    const selEl = getSel();
    if (selEl) {
        selEl.addEventListener("mousedown", () => { porTeclado = false; });
        // Clic sobre una opción (aunque ya estuviera marcada) la confirma
        selEl.addEventListener("click", () => { if (!porTeclado) confirmarActual(); });
        selEl.addEventListener("keydown", (ev) => {
            if (ev.key === "Enter") { ev.preventDefault(); porTeclado = false; confirmarActual(); }
            else if (ev.key === "Escape") { ev.preventDefault(); getSearch()?.focus(); }
            else porTeclado = true;
        });
        selEl.addEventListener("blur", () => { porTeclado = false; });
    }

    // El valor del select solo cuenta si el asegurado fue elegido (no alcanza con tenerlo marcado en la lista)
    function getElegido() { return elegidoId; }

    return { populate, filter, onSelect, getElegido };
}

const polizaClientePicker = createClientePicker({
    selectId: "pol-cliente",
    searchId: "pol-cliente-search",
    hintId: "pol-cliente-hint",
    onSelect: (id) => populateRenuevaDeSelect(id, document.getElementById("pol-id")?.value || "")
});

const populateClientesSelect = (id = "") => polizaClientePicker.populate(id);
const filterPolizaClienteOptions = () => polizaClientePicker.filter();
const onSelectPolizaCliente = () => polizaClientePicker.onSelect();

// ==========================================
// 5. GESTIÓN DE PÓLIZAS + COBRANZA EN EFECTIVO ("PAGÓ" + MES SIGUIENTE + HISTORIAL)
// ==========================================
function populateRamoSelect(selectedRamo = "Automotor") {
    const sel = document.getElementById("pol-ramo");
    if (!sel) return;
    sel.innerHTML = "";
    const extra = selectedRamo && !RAMOS_LISTA.includes(selectedRamo) ? [selectedRamo] : [];
    [...RAMOS_LISTA, ...extra].forEach(r => {
        const opt = document.createElement("option");
        opt.value = r;
        opt.textContent = r;
        if (r === selectedRamo) opt.selected = true;
        sel.appendChild(opt);
    });
}

function populateRenuevaDeSelect(clienteId, currentPolizaId = "", selectedRenuevaId = "") {
    const sel = document.getElementById("pol-renueva-de");
    if (!sel) return;
    sel.innerHTML = `<option value="">No (Póliza nueva / sin hilo)</option>`;
    if (!clienteId) return;

    const candidates = DB.getPolizas().filter(p => p.clienteId === clienteId && p.id !== currentPolizaId);
    candidates.forEach(p => {
        const opt = document.createElement("option");
        opt.value = p.id;
        const st = getPolizaVigenciaStatus(p);
        opt.textContent = `#${p.numero} — ${p.compania} (${p.ramo || "Riesgo"}) [${st}]`;
        if (p.id === selectedRenuevaId) opt.selected = true;
        sel.appendChild(opt);
    });
}

function isVehiculoRamo(ramo) {
    const r = normalizeSearchText(ramo);
    return r.includes("automotor") || r.includes("moto") || r.includes("flota") || r.includes("auto");
}

function isInmuebleRamo(ramo) {
    const r = normalizeSearchText(ramo);
    return r.includes("hogar") || r.includes("combinado") || r.includes("comercio") ||
           r.includes("incendio") || r.includes("consorcio") || r.includes("robo");
}

function onRamoChange() {
    const ramo = document.getElementById("pol-ramo").value;
    document.getElementById("fields-vehiculo").classList.toggle("hidden", !isVehiculoRamo(ramo));
    document.getElementById("fields-inmueble").classList.toggle("hidden", !isInmuebleRamo(ramo));
    document.getElementById("fields-otro-ramo").classList.toggle("hidden", isVehiculoRamo(ramo) || isInmuebleRamo(ramo));
}

function toggleAnulacionFields() {
    const estado = document.getElementById("pol-estado").value;
    const isAnulada = estado === "ANULADA";
    document.getElementById("anulacion-motivo-group").classList.toggle("hidden", !isAnulada);
    document.getElementById("pol-fecha-anulacion").classList.toggle("hidden", !isAnulada);
    if (isAnulada && !document.getElementById("pol-fecha-anulacion").value) {
        document.getElementById("pol-fecha-anulacion").value = getTodayIsoLocal();
    }
}

function toggleEfectivoCobranzaBox() {
    const pago = document.getElementById("pol-pago")?.value || "";
    const box = document.getElementById("box-efectivo-cobranza");
    if (!box) return;
    const isEfectivo = normalizeSearchText(pago).includes("efectivo");
    box.classList.toggle("hidden", !isEfectivo);
}

function renderPolizaAdjuntosTemp() {
    const listEl = document.getElementById("pol-adjuntos-list");
    if (!listEl) return;
    if (tempPolizaAdjuntos.length === 0) {
        listEl.innerHTML = `<span class="muted-text">Sin adjuntos en esta póliza.</span>`;
        return;
    }
    listEl.innerHTML = tempPolizaAdjuntos.map((att, idx) => {
        const isImg = (att.tipo || "").startsWith("image/") || (att.dataUrl || "").startsWith("data:image/");
        return `
            <div class="attachment-row">
                <div style="display:flex; align-items:center; gap:0.5rem;">
                    ${isImg && att.dataUrl ? `<img src="${att.dataUrl}" class="attachment-thumb" alt="${escapeAttr(att.nombre)}">` : `<i class="fa-regular fa-file"></i>`}
                    <div>
                        <strong>${escapeHtml(att.nombre)}</strong>
                        <div class="muted-text" style="font-size:0.7rem;">${escapeHtml(att.tamano || "")}</div>
                    </div>
                </div>
                <div class="actions-cell">
                    ${att.dataUrl ? `<button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(att.nombre)}', '${escapeAttr(att.dataUrl)}', '${escapeAttr(att.tipo || "")}', '${escapeAttr(att.nombre)}')">Ver</button>` : ""}
                    <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="quitarAdjuntoPolizaTemp(${idx})">×</button>
                </div>
            </div>
        `;
    }).join("");
}

function quitarAdjuntoPolizaTemp(idx) {
    tempPolizaAdjuntos.splice(idx, 1);
    renderPolizaAdjuntosTemp();
}

function agregarAdjuntosPolizaTemp() {
    const inp = document.getElementById("pol-adjuntos-input");
    if (!inp || !inp.files.length) {
        alert("Seleccioná uno o más archivos para adjuntar.");
        return;
    }
    const files = Array.from(inp.files);
    const maxBytes = 2.5 * 1024 * 1024;

    files.forEach(file => {
        const sizeLabel = file.size < 1024 * 1024
            ? `${Math.max(1, Math.round(file.size / 1024))} KB`
            : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

        if (file.size <= maxBytes) {
            const reader = new FileReader();
            reader.onload = function (evt) {
                tempPolizaAdjuntos.push({
                    id: nextUid("PATT"),
                    nombre: file.name,
                    tipo: file.type || "archivo",
                    tamano: sizeLabel,
                    dataUrl: evt.target.result
                });
                renderPolizaAdjuntosTemp();
            };
            reader.readAsDataURL(file);
        } else {
            tempPolizaAdjuntos.push({
                id: nextUid("PATT"),
                nombre: file.name,
                tipo: file.type || "archivo",
                tamano: `${sizeLabel} (sin vista previa)`,
                dataUrl: ""
            });
            renderPolizaAdjuntosTemp();
        }
    });

    inp.value = "";
}

// ==========================================
// 5A. PREMIO MENSUAL (HISTORIAL DE AUMENTOS) Y ETIQUETAS DE PÓLIZA
// ==========================================
let tempPolizaPremios = [];
let tempPolizaEtiquetas = [];
let polizaEtiquetasSugeridas = [];

const POLIZA_ETIQUETAS_PRESET = ["Recotizar", "Para ver", "Revisar cobertura"];

// Acepta "35.000", "35000", "$ 35.000,50", "35000.5"
function parseMontoAR(raw) {
    let txt = String(raw ?? "").replace(/[$\s]/g, "").trim();
    if (!txt) return null;
    if (txt.includes(",") && txt.includes(".")) {
        txt = txt.replace(/\./g, "").replace(",", ".");
    } else if (txt.includes(",")) {
        txt = txt.replace(",", ".");
    } else if (/^\d{1,3}(\.\d{3})+$/.test(txt)) {
        txt = txt.replace(/\./g, "");
    }
    const num = Number(txt);
    if (!Number.isFinite(num) || num <= 0) return null;
    return Math.round(num * 100) / 100;
}

function formatPctAbsAR(pct) {
    if (pct === null || pct === undefined || !Number.isFinite(pct)) return "";
    return `${Math.abs(pct).toLocaleString("es-AR", { maximumFractionDigits: 1 })}%`;
}

function formatPctAR(pct) {
    if (pct === null || pct === undefined || !Number.isFinite(pct)) return "";
    return `${pct > 0 ? "+" : ""}${pct.toLocaleString("es-AR", { maximumFractionDigits: 1 })}%`;
}

function ordenarPremios(list) {
    return (Array.isArray(list) ? list : [])
        .filter(pr => pr && pr.fecha && Number.isFinite(Number(pr.monto)))
        .map(pr => ({ id: pr.id || nextUid("PRM"), fecha: pr.fecha, monto: Number(pr.monto) }))
        .sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
}

function getPremiosPoliza(p) {
    return ordenarPremios(p && p.premios);
}

// Devuelve los premios en orden cronológico con la variación contra el anterior
function premiosConVariacion(premios) {
    const ordenados = ordenarPremios(premios);
    return ordenados.map((pr, i) => {
        const prev = i > 0 ? ordenados[i - 1] : null;
        const diff = prev ? pr.monto - prev.monto : null;
        const pct = prev && prev.monto > 0 ? (diff / prev.monto) * 100 : null;
        return { ...pr, anterior: prev, diff, pct };
    });
}

function getPremioResumen(p) {
    const lista = premiosConVariacion(getPremiosPoliza(p));
    if (lista.length === 0) return null;
    const actual = lista[lista.length - 1];
    const primero = lista[0];
    const totalPct = lista.length > 1 && primero.monto > 0 ? ((actual.monto - primero.monto) / primero.monto) * 100 : null;
    return { actual, primero, cantidad: lista.length, ultimaPct: actual.pct, ultimaDiff: actual.diff, totalPct };
}

function variacionBadgeHtml(diff, pct) {
    if (diff === null || diff === undefined) return `<span class="premio-var premio-var-base">Inicial</span>`;
    if (diff === 0) return `<span class="premio-var premio-var-igual">= Sin cambio</span>`;
    const sube = diff > 0;
    return `<span class="premio-var ${sube ? "premio-var-sube" : "premio-var-baja"}" title="${sube ? "Aumento" : "Baja"} de ${escapeAttr(formatMoneyARS(Math.abs(diff)))}">
        <i class="fa-solid ${sube ? "fa-arrow-trend-up" : "fa-arrow-trend-down"}"></i> ${sube ? "Aumento" : "Baja"} ${sube ? "+" : "−"}${escapeHtml(formatPctAbsAR(pct))} (${sube ? "+" : "−"}${escapeHtml(formatMoneyARS(Math.abs(diff)))})
    </span>`;
}

// Lista de premios (más reciente arriba). removeFn recibe el id del premio.
function renderPremiosListHtml(premios, removeFnBuilder = null) {
    const lista = premiosConVariacion(premios);
    if (lista.length === 0) {
        return `<p class="muted-text">Todavía no hay premios cargados. Cargá la fecha y el monto de cada cuota para seguir los aumentos.</p>`;
    }
    const resumenTotal = lista.length > 1 && lista[0].monto > 0
        ? ((lista[lista.length - 1].monto - lista[0].monto) / lista[0].monto) * 100
        : null;
    const filas = [...lista].reverse().map((pr, i) => `
        <div class="premio-row ${i === 0 ? "is-actual" : ""}">
            <span class="premio-fecha">${formatDate(pr.fecha)}</span>
            <span class="premio-monto">${escapeHtml(formatMoneyARS(pr.monto))}</span>
            ${variacionBadgeHtml(pr.diff, pr.pct)}
            ${i === 0 ? `<span class="premio-actual-tag">Actual</span>` : ""}
            ${removeFnBuilder ? `<button type="button" class="premio-remove" onclick="${removeFnBuilder(pr.id)}" title="Quitar este premio" aria-label="Quitar este premio"><i class="fa-solid fa-xmark"></i></button>` : ""}
        </div>
    `).join("");
    const resumen = resumenTotal !== null
        ? `<div class="premio-resumen"><i class="fa-solid fa-chart-line"></i> Desde ${formatDate(lista[0].fecha)} el premio pasó de <strong>${escapeHtml(formatMoneyARS(lista[0].monto))}</strong> a <strong>${escapeHtml(formatMoneyARS(lista[lista.length - 1].monto))}</strong> (${escapeHtml(formatPctAR(resumenTotal))} acumulado).</div>`
        : "";
    return `${resumen}<div class="premios-list">${filas}</div>`;
}

function notaPremiosPlanHtml() {
    if (planPermiteOrdoc("historialPremios")) return "";
    return `<p class="premio-plan-nota"><i class="fa-solid fa-lock"></i> En tu plan se guarda solo el premio actual. Para ver el historial de aumentos mes a mes, <a onclick="closeModal('modal-poliza'); closeModal('modal-detalle'); mostrarMejoraPlan('historialPremios')">pasate a Profesional</a>.</p>`;
}

function renderPolizaPremiosTemp() {
    const cont = document.getElementById("pol-premios-list");
    if (!cont) return;
    cont.innerHTML = renderPremiosListHtml(tempPolizaPremios, id => `quitarPremioPolizaTemp('${id}')`) + notaPremiosPlanHtml();
}

function agregarPremioPolizaTemp() {
    const fechaInp = document.getElementById("pol-premio-fecha");
    const montoInp = document.getElementById("pol-premio-monto");
    const fecha = fechaInp?.value || "";
    const monto = parseMontoAR(montoInp?.value);
    if (!fecha) { alert("Elegí la fecha del premio."); fechaInp?.focus(); return; }
    if (monto === null) { alert("Escribí un monto válido. Ej: 35.000"); montoInp?.focus(); return; }
    if (!planPermiteOrdoc("historialPremios")) {
        tempPolizaPremios = [{ id: nextUid("PRM"), fecha, monto }]; // en Esencial se guarda solo el premio actual
    } else {
    const existente = tempPolizaPremios.find(pr => pr.fecha === fecha);
    if (existente) {
        if (!confirm(`Ya hay un premio cargado el ${formatDate(fecha)} (${formatMoneyARS(existente.monto)}). ¿Reemplazarlo por ${formatMoneyARS(monto)}?`)) return;
        existente.monto = monto;
    } else {
        tempPolizaPremios.push({ id: nextUid("PRM"), fecha, monto });
    }
    }
    tempPolizaPremios = ordenarPremios(tempPolizaPremios);
    if (montoInp) montoInp.value = "";
    if (fechaInp) fechaInp.value = addMonthsToIsoDate(fecha, 1);
    renderPolizaPremiosTemp();
    montoInp?.focus();
}

function quitarPremioPolizaTemp(id) {
    tempPolizaPremios = tempPolizaPremios.filter(pr => pr.id !== id);
    renderPolizaPremiosTemp();
}

// Carga rápida desde el detalle de la póliza (se guarda al instante)
function agregarPremioDesdeDetalle(polizaId) {
    const fecha = document.getElementById("det-premio-fecha")?.value || "";
    const monto = parseMontoAR(document.getElementById("det-premio-monto")?.value);
    if (!fecha) { alert("Elegí la fecha del premio."); return; }
    if (monto === null) { alert("Escribí un monto válido. Ej: 35.000"); return; }
    const polizas = DB.getPolizas();
    const idx = polizas.findIndex(p => p.id === polizaId);
    if (idx === -1) return;
    const prev = polizas[idx];
    let premios = getPremiosPoliza(prev);
    const existente = premios.find(pr => pr.fecha === fecha);
    if (!planPermiteOrdoc("historialPremios")) {
        premios = [{ id: nextUid("PRM"), fecha, monto }]; // en Esencial se guarda solo el premio actual
    } else if (existente) {
        if (!confirm(`Ya hay un premio cargado el ${formatDate(fecha)} (${formatMoneyARS(existente.monto)}). ¿Reemplazarlo por ${formatMoneyARS(monto)}?`)) return;
        existente.monto = monto;
    } else {
        premios.push({ id: nextUid("PRM"), fecha, monto });
    }
    const updated = { ...prev, premios: ordenarPremios(premios) };
    polizas[idx] = updated;
    DB.saveAllPolizas(polizas);
    registrarCambiosPolizaEnActividad(prev, updated);
    renderPolizas();
    verDetalle(polizaId);
}

function quitarPremioDesdeDetalle(polizaId, premioId) {
    const polizas = DB.getPolizas();
    const idx = polizas.findIndex(p => p.id === polizaId);
    if (idx === -1) return;
    const prev = polizas[idx];
    const pr = getPremiosPoliza(prev).find(x => x.id === premioId);
    if (!pr || !confirm(`¿Quitar el premio del ${formatDate(pr.fecha)} (${formatMoneyARS(pr.monto)})?`)) return;
    polizas[idx] = { ...prev, premios: getPremiosPoliza(prev).filter(x => x.id !== premioId) };
    DB.saveAllPolizas(polizas);
    registrarActividad("PREMIO", `Se quitó el premio del ${formatDate(pr.fecha)} (${formatMoneyARS(pr.monto)}) de la póliza #${prev.numero} de ${prev.clienteNombre}.`);
    renderPolizas();
    verDetalle(polizaId);
}

// ---- Etiquetas de póliza (Recotizar, Para ver, etc.) ----
function getEtiquetasPoliza(p) {
    return Array.isArray(p && p.etiquetas) ? p.etiquetas.map(t => String(t).trim()).filter(Boolean) : [];
}

function getAllPolizaEtiquetas() {
    const map = new Map();
    POLIZA_ETIQUETAS_PRESET.forEach(t => map.set(normalizeSearchText(t), t));
    DB.getPolizas().forEach(p => getEtiquetasPoliza(p).forEach(t => {
        const k = normalizeSearchText(t);
        if (!map.has(k)) map.set(k, t);
    }));
    return [...map.values()];
}

function etiquetaPolizaClase(tag) {
    const k = normalizeSearchText(tag);
    if (k.includes("recotiz")) return "etq-pol-recotizar";
    if (k === "ver" || k.includes("para ver") || k.includes("revisar")) return "etq-pol-ver";
    return "";
}

function etiquetaPolizaChipHtml(tag, removeOnclick = "") {
    return `<span class="etiqueta-chip etiqueta-poliza ${etiquetaPolizaClase(tag)}"><i class="fa-solid fa-bookmark"></i> ${escapeHtml(tag)}${removeOnclick ? ` <button type="button" class="etiqueta-chip-remove" onclick="${removeOnclick}" title="Quitar etiqueta">×</button>` : ""}</span>`;
}

function renderPolizaEtiquetasModal() {
    const wrap = document.getElementById("pol-etiquetas-seleccionadas");
    const bar = document.getElementById("pol-etiquetas-existentes-bar");
    if (!wrap || !bar) return;
    wrap.innerHTML = tempPolizaEtiquetas.length === 0
        ? `<span class="muted-text" style="font-size:0.74rem;">Sin etiquetas. Usalas para marcar pólizas para recotizar o revisar.</span>`
        : tempPolizaEtiquetas.map((tag, idx) => etiquetaPolizaChipHtml(tag, `quitarEtiquetaPolizaModal(${idx})`)).join("");
    polizaEtiquetasSugeridas = getAllPolizaEtiquetas().filter(tag =>
        !tempPolizaEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(tag)));
    bar.innerHTML = polizaEtiquetasSugeridas.length === 0 ? "" :
        `<span class="muted-text" style="font-size:0.71rem;">Rápidas:</span>` + polizaEtiquetasSugeridas.map((tag, i) =>
            `<button type="button" class="etiqueta-preset-btn" onclick="agregarEtiquetaRapidaPolizaModal(${i})">+ ${escapeHtml(tag)}</button>`).join("");
}

function agregarEtiquetaPolizaModal() {
    const inp = document.getElementById("pol-nueva-etiqueta");
    const val = (inp?.value || "").trim();
    if (!val) return;
    if (!tempPolizaEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(val))) tempPolizaEtiquetas.push(val);
    inp.value = "";
    renderPolizaEtiquetasModal();
}

function agregarEtiquetaRapidaPolizaModal(i) {
    const tag = polizaEtiquetasSugeridas[i];
    if (!tag) return;
    if (!tempPolizaEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(tag))) tempPolizaEtiquetas.push(tag);
    renderPolizaEtiquetasModal();
}

function quitarEtiquetaPolizaModal(idx) {
    tempPolizaEtiquetas.splice(idx, 1);
    renderPolizaEtiquetasModal();
}

// Poner / sacar una etiqueta con un clic (desde el detalle)
function toggleEtiquetaPoliza(polizaId, tagIdx) {
    const tag = POLIZA_ETIQUETAS_PRESET[tagIdx];
    const polizas = DB.getPolizas();
    const idx = polizas.findIndex(p => p.id === polizaId);
    if (idx === -1 || !tag) return;
    const prev = polizas[idx];
    const etqs = getEtiquetasPoliza(prev);
    const tiene = etqs.some(t => normalizeSearchText(t) === normalizeSearchText(tag));
    const nuevas = tiene ? etqs.filter(t => normalizeSearchText(t) !== normalizeSearchText(tag)) : [...etqs, tag];
    const updated = { ...prev, etiquetas: nuevas };
    polizas[idx] = updated;
    DB.saveAllPolizas(polizas);
    registrarCambiosPolizaEnActividad(prev, updated);
    populatePolizaEtiquetasFilter();
    renderPolizas();
    verDetalle(polizaId);
}

function populatePolizaEtiquetasFilter() {
    const sel = document.getElementById("filter-pol-etiqueta");
    if (!sel) return;
    const actual = sel.value || "TODAS";
    const usadas = new Map();
    DB.getPolizas().forEach(p => getEtiquetasPoliza(p).forEach(t => {
        const k = normalizeSearchText(t);
        usadas.set(k, { label: usadas.get(k)?.label || t, count: (usadas.get(k)?.count || 0) + 1 });
    }));
    const opciones = [...usadas.entries()].sort((a, b) => a[1].label.localeCompare(b[1].label, "es"));
    sel.innerHTML = `<option value="TODAS">Todas</option><option value="CON_ETIQUETA">Con alguna etiqueta</option>` +
        opciones.map(([k, v]) => `<option value="${escapeAttr(k)}">${escapeHtml(v.label)} (${v.count})</option>`).join("");
    sel.value = [...sel.options].some(o => o.value === actual) ? actual : "TODAS";
}

// ---- Registro en la campanita de lo que cambió en una póliza ----
function registrarCambiosPolizaEnActividad(prev, next) {
    const ref = `#${next.numero} de ${next.clienteNombre}`;
    if (!prev) {
        registrarActividad("POLIZA", `Se cargó la póliza ${ref} (${next.compania}, ${next.ramo || (next.bien && next.bien.tipo) || "-"}).`);
    } else {
        const cambios = [];
        const campos = [
            ["compania", "compañía"], ["numero", "número"], ["ramo", "ramo"], ["pago", "forma de pago"],
            ["inicioVigencia", "inicio de vigencia", formatDate], ["finVigencia", "fin de vigencia", formatDate],
            ["estado", "estado"], ["nota", "nota"]
        ];
        campos.forEach(([k, label, fmt]) => {
            const a = prev[k] || "", b = next[k] || "";
            if (String(a) !== String(b)) cambios.push(fmt ? `${label}: ${fmt(a) || "-"} → ${fmt(b) || "-"}` : (k === "nota" ? label : `${label}: ${a || "-"} → ${b || "-"}`));
        });
        if (JSON.stringify(prev.bien || {}) !== JSON.stringify(next.bien || {})) cambios.push("datos del riesgo");
        if ((prev.adjuntos || []).length !== (next.adjuntos || []).length) cambios.push("adjuntos");
        const etqPrev = getEtiquetasPoliza(prev), etqNext = getEtiquetasPoliza(next);
        const agregadas = etqNext.filter(t => !etqPrev.some(x => normalizeSearchText(x) === normalizeSearchText(t)));
        const quitadas = etqPrev.filter(t => !etqNext.some(x => normalizeSearchText(x) === normalizeSearchText(t)));
        if (agregadas.length) cambios.push(`etiqueta(s) agregada(s): ${agregadas.join(", ")}`);
        if (quitadas.length) cambios.push(`etiqueta(s) quitada(s): ${quitadas.join(", ")}`);
        if (cambios.length) registrarActividad("POLIZA", `Se modificó la póliza ${ref} (${cambios.join("; ")}).`);
    }

    // Premios nuevos o modificados: cada uno queda registrado con su aumento
    const prevPremios = new Map(getPremiosPoliza(prev).map(pr => [pr.fecha, pr.monto]));
    premiosConVariacion(getPremiosPoliza(next)).forEach(pr => {
        if (prevPremios.get(pr.fecha) === pr.monto) return;
        const varTxt = pr.diff === null
            ? ""
            : pr.diff === 0 ? " (sin cambio)" : ` (${pr.diff > 0 ? "aumento" : "baja"} del ${formatPctAbsAR(pr.pct)} vs ${formatMoneyARS(pr.anterior.monto)})`;
        registrarActividad("PREMIO", `Póliza ${ref}: premio de ${formatMoneyARS(pr.monto)} desde el ${formatDate(pr.fecha)}${varTxt}.`);
    });
}

function openPolizaModal(polizaId = null, preselectedClienteId = null) {
    if (!polizaId) {
        const maxPol = limitePlanOrdoc("polizas");
        if (maxPol !== null && polizasQueCuentanParaPlan() >= maxPol) { mostrarMejoraPlan("polizas"); return; }
    }
    const form = document.getElementById("form-poliza");
    form.reset();
    document.getElementById("pol-id").value = "";
    renderCompanyFiltersAndSelects();
    tempPolizaAdjuntos = [];
    tempPolizaPremios = [];
    tempPolizaEtiquetas = [];

    if (polizaId) {
        const p = DB.getPolizas().find(item => item.id === polizaId);
        if (p) {
            tempPolizaPremios = getPremiosPoliza(p).map(pr => ({ ...pr }));
            tempPolizaEtiquetas = getEtiquetasPoliza(p);
            document.getElementById("modal-poliza-title").innerHTML = `<i class="fa-solid fa-pen"></i> Editar Póliza #${escapeHtml(p.numero)}`;
            document.getElementById("pol-id").value = p.id;
            populateClientesSelect(p.clienteId);
            document.getElementById("pol-compania").value = p.compania;
            document.getElementById("pol-numero").value = p.numero;
            const ramoVal = p.ramo || (p.bien && p.bien.tipo) || "Automotor";
            populateRamoSelect(ramoVal);
            populateRenuevaDeSelect(p.clienteId, p.id, p.renuevaDeId || "");
            document.getElementById("pol-pago").value = p.pago || "Efectivo";
            document.getElementById("pol-nota").value = p.nota || "";
            document.getElementById("pol-inicio").value = p.inicioVigencia || "";
            document.getElementById("pol-fin").value = p.finVigencia || "";
            document.getElementById("pol-vencimiento-efectivo").value = p.vencimientoEfectivo || "";
            document.getElementById("pol-aviso-efectivo").checked = p.avisoCobranzaActivo !== false;
            document.getElementById("pol-nota-cobranza").value = p.notaCobranza || "";
            document.getElementById("pol-no-auto").checked = !!p.noRenovacionAuto;

            const estadoVal = p.estado === "ANULADA" ? "ANULADA" : "VIGENTE";
            document.getElementById("pol-estado").value = estadoVal;
            document.getElementById("pol-motivo-anulacion").value = p.motivoAnulacion || "Falta de pago";
            document.getElementById("pol-fecha-anulacion").value = p.fechaAnulacion || "";
            toggleAnulacionFields();

            const b = p.bien || {};
            document.getElementById("auto-marca").value = b.marca || "";
            document.getElementById("auto-modelo").value = b.modelo || "";
            document.getElementById("auto-anio").value = b.anio || "";
            document.getElementById("auto-patente").value = b.patente || "";
            document.getElementById("auto-motor").value = b.motor || "";
            document.getElementById("auto-chasis").value = b.chasis || "";
            document.getElementById("auto-cobertura").value = b.cobertura || "";
            document.getElementById("inm-rubro").value = b.rubro || "";
            document.getElementById("inm-domicilio").value = b.domicilio || "";
            document.getElementById("otro-ramo-detalle").value = b.detalle || "";
            tempPolizaAdjuntos = Array.isArray(p.adjuntos) ? [...p.adjuntos] : [];
        }
    } else {
        document.getElementById("modal-poliza-title").innerHTML = `<i class="fa-solid fa-file-shield"></i> Cargar Nueva Póliza`;
        populateClientesSelect(preselectedClienteId || "");
        populateRamoSelect("Automotor");
        populateRenuevaDeSelect(preselectedClienteId || "", "", "");
        document.getElementById("pol-pago").value = "Efectivo";
        document.getElementById("pol-aviso-efectivo").checked = true;
        document.getElementById("pol-estado").value = "VIGENTE";
        toggleAnulacionFields();
    }

    onRamoChange();
    toggleEfectivoCobranzaBox();
    renderPolizaAdjuntosTemp();
    const premioFechaInp = document.getElementById("pol-premio-fecha");
    if (premioFechaInp) premioFechaInp.value = getTodayIsoLocal();
    renderPolizaPremiosTemp();
    renderPolizaEtiquetasModal();
    openModal("modal-poliza");
    updatePolizaNumeroHint();
}

document.getElementById("form-poliza").addEventListener("submit", (e) => {
    e.preventDefault();
    const existingId = document.getElementById("pol-id").value;
    const existingPoliza = existingId ? DB.getPolizas().find(item => item.id === existingId) : null;

    if (!existingPoliza) {
        const maxPol = limitePlanOrdoc("polizas");
        if (maxPol !== null && polizasQueCuentanParaPlan() >= maxPol) { closeModal("modal-poliza"); mostrarMejoraPlan("polizas"); return; }
    }

    const clienteId = polizaClientePicker.getElegido();
    const cliente = DB.getClientes().find(c => c.id === clienteId);
    if (!cliente) {
        alert("Elegí el asegurado: buscalo y hacé clic en su nombre en la lista.");
        return;
    }

    const compania = document.getElementById("pol-compania").value;
    const numero = document.getElementById("pol-numero").value.trim();
    const ramo = document.getElementById("pol-ramo").value;
    const renuevaDeId = document.getElementById("pol-renueva-de").value || "";
    const pago = document.getElementById("pol-pago").value;
    const nota = document.getElementById("pol-nota").value.trim();
    const inicioVigencia = document.getElementById("pol-inicio").value;
    const finVigencia = document.getElementById("pol-fin").value;
    const isEfectivo = normalizeSearchText(pago).includes("efectivo");
    const vencimientoEfectivo = isEfectivo
        ? (document.getElementById("pol-vencimiento-efectivo").value || finVigencia)
        : "";
    const avisoCobranzaActivo = isEfectivo
        ? !!document.getElementById("pol-aviso-efectivo").checked
        : false;
    const notaCobranza = isEfectivo
        ? document.getElementById("pol-nota-cobranza").value.trim()
        : "";
    const noRenovacionAuto = document.getElementById("pol-no-auto").checked;

    const estado = document.getElementById("pol-estado").value;
    const motivoAnulacion = estado === "ANULADA" ? document.getElementById("pol-motivo-anulacion").value : "";
    const fechaAnulacion = estado === "ANULADA"
        ? (document.getElementById("pol-fecha-anulacion").value || getTodayIsoLocal())
        : "";

    let bien = { tipo: ramo };
    if (isVehiculoRamo(ramo)) {
        bien = {
            tipo: ramo,
            marca: document.getElementById("auto-marca").value.trim(),
            modelo: document.getElementById("auto-modelo").value.trim(),
            anio: document.getElementById("auto-anio").value.trim(),
            patente: document.getElementById("auto-patente").value.trim().toUpperCase(),
            motor: document.getElementById("auto-motor").value.trim(),
            chasis: document.getElementById("auto-chasis").value.trim(),
            cobertura: document.getElementById("auto-cobertura").value.trim()
        };
    } else if (isInmuebleRamo(ramo)) {
        bien = {
            tipo: ramo,
            rubro: document.getElementById("inm-rubro").value.trim(),
            domicilio: document.getElementById("inm-domicilio").value.trim()
        };
    } else {
        bien = {
            tipo: ramo,
            detalle: document.getElementById("otro-ramo-detalle").value.trim()
        };
    }

    const polizaObj = {
        id: existingId || nextUid("POL"),
        clienteId: cliente.id,
        clienteNombre: cliente.nombre,
        clienteDni: cliente.dni,
        clienteDomicilio: cliente.domicilio || "",
        clienteTelefono: cliente.telefono || "",
        clienteMail: cliente.mail || "",
        compania,
        numero,
        ramo,
        renuevaDeId,
        pago,
        nota,
        inicioVigencia,
        finVigencia,
        vencimientoEfectivo,
        avisoCobranzaActivo,
        notaCobranza,
        noRenovacionAuto,
        estado,
        motivoAnulacion,
        fechaAnulacion,
        origen: existingPoliza ? existingPoliza.origen : "MANUAL",
        bien,
        adjuntos: [...tempPolizaAdjuntos],
        historialPagos: existingPoliza && Array.isArray(existingPoliza.historialPagos)
            ? [...existingPoliza.historialPagos]
            : []
    };

    // Premio escrito pero sin tocar "Agregar": se suma igual
    const premioMontoPend = parseMontoAR(document.getElementById("pol-premio-monto")?.value);
    const premioFechaPend = document.getElementById("pol-premio-fecha")?.value || "";
    if (premioMontoPend !== null && premioFechaPend) {
        const nuevoPremio = { id: nextUid("PRM"), fecha: premioFechaPend, monto: premioMontoPend };
        if (planPermiteOrdoc("historialPremios")) tempPolizaPremios.push(nuevoPremio);
        else tempPolizaPremios = [nuevoPremio];
    }
    const etiquetaPend = document.getElementById("pol-nueva-etiqueta")?.value.trim();
    if (etiquetaPend && !tempPolizaEtiquetas.some(t => normalizeSearchText(t) === normalizeSearchText(etiquetaPend))) {
        tempPolizaEtiquetas.push(etiquetaPend);
    }
    polizaObj.premios = ordenarPremios(tempPolizaPremios);
    polizaObj.etiquetas = [...tempPolizaEtiquetas];

    DB.upsertPoliza(polizaObj);
    registrarCambiosPolizaEnActividad(existingPoliza, polizaObj);
    closeModal("modal-poliza");
    renderPolizas();
    renderClientesPage();
    renderCompaniasWorkspace();
    syncSystemNotifications();
    renderInicioClosableNotices();

    const numIssue = getPolizaNumeroIssue(polizaObj);
    if (numIssue) {
        alert(`La póliza #${polizaObj.numero} se guardó, pero está mal cargada.\n${numIssue}\nQueda marcada como "N° mal cargado" hasta que la corrijas.`);
    }
});

document.getElementById("cli-cuit").addEventListener("input", updateClienteCuitHint);
// Si cambia la fecha del siniestro, se actualiza el mínimo de la fecha de cierre
document.getElementById("sin-fecha")?.addEventListener("change", toggleSiniestroCierreField);
// DNI, teléfono y mail del asegurado: guía mientras escribe y error al salir del campo
[["dni", /[^\d.\s]/], ["telefono", /[^\d\s-]/], ["mail", null]].forEach(([campo, noPermitido]) => {
    const inp = document.getElementById(`cli-${campo}`);
    if (!inp) return;
    if (noPermitido) inp.addEventListener("beforeinput", e => { if (e.data && noPermitido.test(e.data)) e.preventDefault(); });
    inp.addEventListener("input", () => revisarCampoCliente(campo, inp.classList.contains("input-campo-error")));
    inp.addEventListener("blur", () => { if (inp.value.trim()) revisarCampoCliente(campo, true); });
});
document.getElementById("pol-numero").addEventListener("input", updatePolizaNumeroHint);
document.getElementById("pol-compania").addEventListener("change", updatePolizaNumeroHint);
document.getElementById("pol-ramo").addEventListener("change", updatePolizaNumeroHint);

function anularPagoEfectivo(polizaId, pagoId) {
    const polizas = DB.getPolizas();
    const idx = polizas.findIndex(p => p.id === polizaId);
    if (idx === -1) return;
    const p = polizas[idx];
    const hist = Array.isArray(p.historialPagos) ? p.historialPagos : [];
    const hIdx = hist.findIndex(h => h.id === pagoId);
    if (hIdx === -1) return;
    const reg = hist[hIdx];
    const esUltimo = hIdx === 0;

    const msg = esUltimo
        ? `¿Anular el pago del vencimiento ${formatDate(reg.fechaVencimientoPagada)}?\nEl Cobro/Vto volverá a ${formatDate(reg.fechaVencimientoPagada)}.`
        : `¿Anular este pago registrado (vencimiento ${formatDate(reg.fechaVencimientoPagada)})?\nEs un pago anterior: no se modifica el Cobro/Vto actual.`;
    if (!confirm(msg)) return;

    const nuevoHist = hist.filter(h => h.id !== pagoId);
    const updated = { ...p, historialPagos: nuevoHist };
    if (esUltimo) {
        updated.vencimientoEfectivo = reg.fechaVencimientoPagada || p.vencimientoEfectivo;
        updated.avisoCobranzaActivo = true;
    }
    polizas[idx] = updated;
    DB.saveAllPolizas(polizas);

    pushNotification({
        eventKey: `COB_ANUL_${p.id}_${pagoId}_${Date.now()}`,
        tipo: "Cobranza Efectivo",
        mensaje: `Se anuló un pago en Póliza #${p.numero} de ${p.clienteNombre}.${esUltimo ? ` Cobro/Vto restablecido al ${formatDate(updated.vencimientoEfectivo)}.` : ""}`
    });

    renderPolizas();
    renderClientesPage();
    renderInicioClosableNotices();
    syncSystemNotifications();

    const modalDetalle = document.getElementById("modal-detalle");
    if (modalDetalle && !modalDetalle.classList.contains("hidden")) {
        verDetalle(p.id);
    }
}

function marcarCobranzaEfectivoPagada(polizaId) {
    const polizas = DB.getPolizas();
    const idx = polizas.findIndex(p => p.id === polizaId);
    if (idx === -1) return;

    const p = polizas[idx];
    const fechaPagada = getEffectiveCobranzaDate(p) || getTodayIsoLocal();
    const proximaFecha = addMonthsToIsoDate(fechaPagada, 1);
    const registradoEn = formatNowDateTime();
    const notaPago = p.notaCobranza || p.nota || "";

    const registro = {
        id: nextUid("PAG"),
        fechaPagoRegistrado: registradoEn,
        fechaVencimientoPagada: fechaPagada,
        proximoVencimientoProgramado: proximaFecha,
        nota: notaPago
    };

    const updated = {
        ...p,
        pago: "Efectivo",
        vencimientoEfectivo: proximaFecha,
        avisoCobranzaActivo: true,
        historialPagos: [registro, ...(Array.isArray(p.historialPagos) ? p.historialPagos : [])]
    };

    polizas[idx] = updated;
    DB.saveAllPolizas(polizas);

    pushNotification({
        eventKey: `COB_PAG_${p.id}_${fechaPagada}_${Date.now()}`,
        tipo: "Cobranza Efectivo",
        mensaje: `Pago registrado en Póliza #${p.numero} de ${p.clienteNombre} (${formatDate(fechaPagada)}). Próximo aviso programado para el ${formatDate(proximaFecha)}.`
    });

    const dismissed = new Set(DB.getDismissedInicioNotices());
    dismissed.delete("cobranza_efectivo");
    DB.saveDismissedInicioNotices(Array.from(dismissed));

    renderPolizas();
    renderClientesPage();
    renderInicioClosableNotices();
    syncSystemNotifications();

    const modalDetalle = document.getElementById("modal-detalle");
    if (modalDetalle && !modalDetalle.classList.contains("hidden")) {
        verDetalle(p.id);
    }
}

function reactivarPoliza(polizaId) {
    if (!confirm("¿Desea volver a marcar esta póliza como Vigente?")) return;
    const polizas = DB.getPolizas().map(p => {
        if (p.id === polizaId) {
            return { ...p, estado: "VIGENTE", motivoAnulacion: "", fechaAnulacion: "" };
        }
        return p;
    });
    DB.saveAllPolizas(polizas);
    const pReact = polizas.find(p => p.id === polizaId);
    if (pReact) registrarActividad("POLIZA", `Se reactivó la póliza #${pReact.numero} de ${pReact.clienteNombre} (${pReact.compania}).`);
    renderPolizas();
    renderClientesPage();
    renderCompaniasWorkspace();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

function openAnularPolizaModal(polizaId) {
    const p = DB.getPolizas().find(item => item.id === polizaId);
    if (!p) return;
    document.getElementById("anular-pol-id").value = p.id;
    document.getElementById("anular-pol-resumen").innerHTML =
        `Póliza <strong>#${escapeHtml(p.numero)}</strong> de <strong>${escapeHtml(p.clienteNombre)}</strong> (${escapeHtml(p.compania)})`;
    document.getElementById("anular-motivo").value = p.motivoAnulacion || "Falta de pago";
    document.getElementById("anular-fecha").value = p.fechaAnulacion || getTodayIsoLocal();
    openModal("modal-anular-poliza");
}

document.getElementById("form-anular-poliza").addEventListener("submit", (e) => {
    e.preventDefault();
    const id = document.getElementById("anular-pol-id").value;
    const motivo = document.getElementById("anular-motivo").value;
    const fecha = document.getElementById("anular-fecha").value || getTodayIsoLocal();

    const polizas = DB.getPolizas().map(p => {
        if (p.id === id) {
            return { ...p, estado: "ANULADA", motivoAnulacion: motivo, fechaAnulacion: fecha };
        }
        return p;
    });

    DB.saveAllPolizas(polizas);
    const pAnul = polizas.find(p => p.id === id);
    if (pAnul) registrarActividad("POLIZA", `Se anuló la póliza #${pAnul.numero} de ${pAnul.clienteNombre} (${pAnul.compania}) — ${motivo}, ${formatDate(fecha)}.`);
    closeModal("modal-anular-poliza");
    closeModal("modal-detalle");
    renderPolizas();
    renderClientesPage();
    renderCompaniasWorkspace();
    syncSystemNotifications();
    renderInicioClosableNotices();
});

function eliminarPoliza(id) {
    if (!confirm("¿Seguro que desea eliminar esta póliza?")) return;
    const pBorr = DB.getPolizas().find(p => p.id === id);
    DB.deletePoliza(id);
    if (pBorr) registrarActividad("POLIZA", `Se eliminó la póliza #${pBorr.numero} de ${pBorr.clienteNombre} (${pBorr.compania}).`);
    selectedPolizaIds.delete(id);
    updatePolizasBulkBar();
    renderPolizas();
    renderClientesPage();
    renderCompaniasWorkspace();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

function togglePolizaSelection(id, checked) {
    if (checked) selectedPolizaIds.add(id);
    else selectedPolizaIds.delete(id);
    updatePolizasBulkBar();
    syncSelectAllPolizasCheckbox();
}

function toggleSelectAllPolizas(checked) {
    const allFiltered = getFilteredPolizasList();
    const pageSize = getPageSizeValue("page-size-polizas");
    const { pageItems } = paginateItems(allFiltered, polizasCurrentPage, pageSize);
    pageItems.forEach(p => {
        if (checked) selectedPolizaIds.add(p.id);
        else selectedPolizaIds.delete(p.id);
    });
    updatePolizasBulkBar();
    renderPolizas();
}

function syncSelectAllPolizasCheckbox() {
    const cb = document.getElementById("select-all-polizas");
    if (!cb) return;
    const allFiltered = getFilteredPolizasList();
    const pageSize = getPageSizeValue("page-size-polizas");
    const { pageItems } = paginateItems(allFiltered, polizasCurrentPage, pageSize);
    cb.checked = pageItems.length > 0 && pageItems.every(p => selectedPolizaIds.has(p.id));
}

function updatePolizasBulkBar() {
    const bar = document.getElementById("polizas-bulk-bar");
    const countEl = document.getElementById("polizas-selected-count");
    if (!bar || !countEl) return;
    countEl.textContent = selectedPolizaIds.size;
    bar.classList.toggle("hidden", selectedPolizaIds.size === 0);
}

function eliminarPolizasSeleccionadas() {
    if (selectedPolizaIds.size === 0) return;
    if (!confirm(`¿Seguro que desea eliminar ${selectedPolizaIds.size} póliza(s) seleccionada(s)?`)) return;
    const numsBorr = DB.getPolizas().filter(p => selectedPolizaIds.has(p.id)).map(p => `#${p.numero}`);
    DB.deletePolizasByIds(Array.from(selectedPolizaIds));
    registrarActividad("POLIZA", `Se eliminaron ${numsBorr.length} póliza(s): ${numsBorr.slice(0, 8).join(", ")}${numsBorr.length > 8 ? "…" : ""}.`);
    selectedPolizaIds.clear();
    updatePolizasBulkBar();
    renderPolizas();
    renderClientesPage();
    renderCompaniasWorkspace();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

function clearPolizasSearch() {
    const inp = document.getElementById("search-input");
    if (inp) inp.value = "";
    document.getElementById("btn-clear-search")?.classList.add("hidden");
    polizasCurrentPage = 1;
    renderPolizas();
}

function limpiarTodosFiltrosPolizas() {
    currentCompanyFilter = "TODAS";
    currentQuickFilter = "TODAS";
    const compSel = document.getElementById("filter-pol-compania");
    if (compSel) compSel.value = "TODAS";
    const ramoSel = document.getElementById("filter-pol-ramo");
    if (ramoSel) ramoSel.value = "TODOS";
    const estSel = document.getElementById("filter-pol-estado");
    if (estSel) estSel.value = "TODOS";
    const efChk = document.getElementById("filter-pol-efectivo");
    if (efChk) efChk.checked = false;
    const etqSel = document.getElementById("filter-pol-etiqueta");
    if (etqSel) etqSel.value = "TODAS";
    const searchInp = document.getElementById("search-input");
    if (searchInp) searchInp.value = "";
    document.getElementById("btn-clear-search")?.classList.add("hidden");
    polizasCurrentPage = 1;
    renderPolizas();
}

function applyEstadoQuickFilter(estado) {
    const estSel = document.getElementById("filter-pol-estado");
    const yaActivo = currentQuickFilter === "TODAS" && estSel && estSel.value === estado;
    currentQuickFilter = "TODAS";
    if (estSel) estSel.value = yaActivo ? "TODOS" : estado;
    polizasCurrentPage = 1;
    renderPolizas();
}

function applyQuickFilterFromPanel(quickType) {
    if (quickType === "EFECTIVO") {
        const efChk = document.getElementById("filter-pol-efectivo");
        if (efChk) efChk.checked = true;
        currentQuickFilter = "TODAS";
    } else {
        currentQuickFilter = quickType;
    }
    polizasCurrentPage = 1;
    renderPolizas();
}

function setQuickFilter(filterType, btnElement) {
    // "Todas" limpia también el estado elegido; un atajo de gestión (próximas, impagas...) mira las vigentes
    const estSel = document.getElementById("filter-pol-estado");
    if (filterType === "TODAS") {
        if (estSel) estSel.value = "TODOS";
    } else if (estSel && estSel.value !== "TODOS" && estSel.value !== "VIGENTE") {
        estSel.value = "TODOS";
    }
    // Tocar de nuevo el atajo activo lo apaga
    currentQuickFilter = (currentQuickFilter === filterType) ? "TODAS" : filterType;
    polizasCurrentPage = 1;
    renderPolizas();
}

// ---- Panel de filtros plegable y filtros activos ----
function togglePolizasFiltrosPanel(forzar) {
    const panel = document.getElementById("polizas-filtros-panel");
    const btn = document.getElementById("btn-pol-filtros");
    if (!panel) return;
    const abrir = typeof forzar === "boolean" ? forzar : panel.classList.contains("hidden");
    panel.classList.toggle("hidden", !abrir);
    btn?.setAttribute("aria-expanded", abrir ? "true" : "false");
    btn?.classList.toggle("is-open", abrir);
}

function quitarFiltroPoliza(tipo) {
    const set = (id, v) => { const el = document.getElementById(id); if (el) el.value = v; };
    if (tipo === "compania") { currentCompanyFilter = "TODAS"; set("filter-pol-compania", "TODAS"); }
    else if (tipo === "ramo") set("filter-pol-ramo", "TODOS");
    else if (tipo === "estado") set("filter-pol-estado", "TODOS");
    else if (tipo === "etiqueta") set("filter-pol-etiqueta", "TODAS");
    else if (tipo === "efectivo") { const c = document.getElementById("filter-pol-efectivo"); if (c) c.checked = false; }
    polizasCurrentPage = 1;
    renderPolizas();
}

function syncPolizasFiltrosUI() {
    const val = id => document.getElementById(id)?.value;
    const estado = val("filter-pol-estado") || "TODOS";
    const comp = val("filter-pol-compania") || "TODAS";
    const ramo = val("filter-pol-ramo") || "TODOS";
    const etqSel = document.getElementById("filter-pol-etiqueta");
    const etq = etqSel?.value || "TODAS";
    const soloEf = !!document.getElementById("filter-pol-efectivo")?.checked;

    // Atajo activo: el de gestión si hay uno; si no, el de estado; si no, "Todas"
    document.querySelectorAll("#view-polizas .chip-btn").forEach(b => {
        let on;
        if (b.dataset.quick === "TODAS") on = currentQuickFilter === "TODAS" && estado === "TODOS";
        else if (b.dataset.quick) on = currentQuickFilter === b.dataset.quick;
        else on = currentQuickFilter === "TODAS" && estado === b.dataset.estado;
        b.classList.toggle("active", on);
        b.setAttribute("aria-pressed", on ? "true" : "false");
    });

    // Etiquetas de los filtros del panel que están aplicados
    const activos = [];
    if (comp !== "TODAS") activos.push(["compania", `Compañía: ${comp}`]);
    if (ramo !== "TODOS") activos.push(["ramo", `Ramo: ${ramo}`]);
    if (soloEf) activos.push(["efectivo", "Solo efectivo"]);
    if (etq !== "TODAS") activos.push(["etiqueta", `Etiqueta: ${etqSel?.selectedOptions[0]?.textContent.replace(/\s*\(\d+\)$/, "") || etq}`]);
    // El estado se muestra como etiqueta solo si no lo representa un atajo activo
    if (estado !== "TODOS" && currentQuickFilter !== "TODAS") activos.push(["estado", `Estado: ${estado.charAt(0) + estado.slice(1).toLowerCase()}`]);

    const wrap = document.getElementById("pol-filtros-activos");
    if (wrap) {
        wrap.innerHTML = activos.map(([k, txt]) =>
            `<span class="filtro-activo">${escapeHtml(txt)}<button type="button" onclick="quitarFiltroPoliza('${k}')" title="Quitar este filtro" aria-label="Quitar filtro ${escapeAttr(txt)}"><i class="fa-solid fa-xmark"></i></button></span>`
        ).join("") + (activos.length > 1 ? `<button type="button" class="filtros-activos-limpiar" onclick="limpiarTodosFiltrosPolizas()">Quitar todos</button>` : "");
        wrap.classList.toggle("hidden", !activos.length);
    }
    const cnt = document.getElementById("pol-filtros-count");
    const nPanel = activos.filter(([k]) => k !== "estado").length + (estado !== "TODOS" ? 1 : 0);
    if (cnt) { cnt.textContent = nPanel; cnt.classList.toggle("hidden", !nPanel); }
}

function goToCobranzaEfectivo() {
    switchMainTab("polizas");
    const efChk = document.getElementById("filter-pol-efectivo");
    if (efChk) efChk.checked = true;
    polizasCurrentPage = 1;
    renderPolizas();
}

document.getElementById("search-input").addEventListener("input", (e) => {
    const hasVal = !!e.target.value.trim();
    document.getElementById("btn-clear-search")?.classList.toggle("hidden", !hasVal);
    polizasCurrentPage = 1;
    renderPolizas();
});

function getEffectiveCobranzaDate(p) {
    if (p.vencimientoEfectivo) return p.vencimientoEfectivo;
    return p.finVigencia || "";
}

// Fecha de vencimiento "relevante" para avisos: en efectivo con aviso activo manda el Cobro/Vto vigente
function getFechaProximoVencimiento(p) {
    const esEfectivo = normalizeSearchText(p.pago).includes("efectivo");
    if (esEfectivo && p.avisoCobranzaActivo !== false && p.vencimientoEfectivo) {
        return p.vencimientoEfectivo;
    }
    return p.finVigencia;
}

// ¿Ya se registró el pago de este ciclo? (el Cobro/Vto vigente es el que quedó programado tras el último "Pagó")
function isCobranzaEfectivoAlDia(p) {
    const hist = Array.isArray(p.historialPagos) ? p.historialPagos : [];
    if (!hist.length || !p.vencimientoEfectivo) return false;
    return hist[0].proximoVencimientoProgramado === p.vencimientoEfectivo;
}

// Formato del número de póliza según la compañía. Para sumar otra compañía, agregar un item acá.
//   companiaKey: texto (sin tildes, minúsculas) que debe contener el nombre de la compañía
//   ramos: null = todos los ramos; o lista de textos que debe contener el ramo (sin tildes, minúsculas)
//   regex: formato válido (X = dígito)   ejemplo: cómo se muestra en el aviso
const POLIZA_FORMATOS = [
    { companiaKey: "cristobal", companiaLabel: "San Cristóbal", ramos: null, regex: /^\d{2}-\d{2}-\d{2}-\d{8}$/, ejemplo: "XX-XX-XX-XXXXXXXX", detalle: "" },
    { companiaKey: "sancor", companiaLabel: "Sancor", ramos: ["automotor", "moto"], regex: /^\d{8}$/, ejemplo: "XXXXXXXX", detalle: " (autos y motos)" }
];

function getFormatoPolizaRule(compania, ramo) {
    const c = normalizeSearchText(compania);
    const r = normalizeSearchText(ramo);
    return POLIZA_FORMATOS.find(f => c.includes(f.companiaKey) && (!f.ramos || f.ramos.some(k => r.includes(k)))) || null;
}

// Devuelve null si el número está bien (o la compañía no tiene formato definido); si no, un texto explicando el error
function getPolizaNumeroIssueFor(compania, ramo, numero) {
    const rule = getFormatoPolizaRule(compania, ramo);
    if (!rule) return null;
    const n = String(numero || "").trim();
    if (rule.regex.test(n)) return null;
    return `El número ${n ? `"${n}" ` : ""}no respeta el formato de ${rule.companiaLabel}${rule.detalle}: ${rule.ejemplo}.`;
}

function getPolizaNumeroIssue(p) {
    return getPolizaNumeroIssueFor(p.compania, p.ramo || (p.bien && p.bien.tipo) || "", p.numero);
}

function updatePolizaNumeroHint() {
    const inp = document.getElementById("pol-numero");
    const hint = document.getElementById("pol-numero-hint");
    if (!inp || !hint) return;
    const comp = document.getElementById("pol-compania")?.value || "";
    const ramo = document.getElementById("pol-ramo")?.value || "";
    const rule = getFormatoPolizaRule(comp, ramo);
    inp.placeholder = rule ? `Formato: ${rule.ejemplo}` : "Número de póliza";
    const val = inp.value.trim();
    if (!rule || !val) { hint.className = "numero-hint hidden"; hint.textContent = ""; return; }
    const issue = getPolizaNumeroIssueFor(comp, ramo, val);
    hint.className = issue ? "numero-hint" : "numero-hint ok";
    hint.textContent = issue ? `${issue} Se puede guardar igual, pero va a quedar marcada como "N° mal cargado".` : "Formato correcto.";
}

// Ventanas de aviso (en días)
const PROXIMAS_DIAS = 7;          // "Próximas a vencer": los próximos 7 días, sin importar el medio de pago
const PAGO_VERDE_DIAS_ANTES = 15; // el botón "Pagó" vuelve a quedar sin relleno 15 días antes del próximo vencimiento

function isPolizaEfectivo(p) {
    return normalizeSearchText(p.pago).includes("efectivo");
}

// "Próximas a vencer": pólizas vigentes que vencen en los próximos 7 días (cualquier medio de pago).
// En efectivo también cuenta el Cobro/Vto programado dentro de esos 7 días. El filtro "Efectivo" se puede combinar.
function isPolizaProximaAVencer(p) {
    if (getPolizaVigenciaStatus(p) !== "VIGENTE") return false;
    const dFin = getDaysUntilDate(p.finVigencia);
    if (dFin !== null && dFin >= 0 && dFin <= PROXIMAS_DIAS) return true;
    if (isPolizaEfectivo(p) && p.avisoCobranzaActivo !== false && p.vencimientoEfectivo) {
        const dCobro = getDaysUntilDate(p.vencimientoEfectivo);
        if (dCobro !== null && dCobro >= 0 && dCobro <= PROXIMAS_DIAS) return true;
    }
    return false;
}

// Efectivo + vencida + sin pago informado: el Cobro/Vto ya pasó y nadie marcó "Pagó".
// Sirve para saber qué clientes no pagaron o qué pagos quedaron sin informar.
function isCobranzaEfectivoImpaga(p) {
    if (p.estado === "ANULADA") return false;
    if (!isPolizaEfectivo(p)) return false;
    if (p.avisoCobranzaActivo === false) return false;
    const due = getEffectiveCobranzaDate(p);
    if (!due) return false;
    // Si el ciclo programado ya cae después del fin de la póliza, no queda cobro pendiente
    if (p.vencimientoEfectivo && p.finVigencia && due > p.finVigencia) return false;
    const d = getDaysUntilDate(due);
    return d !== null && d < 0;
}

// Estado visual del botón "Pagó":
//  - sin relleno: todavía no se marcó el pago de este ciclo (o ya falta poco para el próximo vencimiento)
//  - verde: pago marcado y faltan más de 15 días para el próximo vencimiento
function getPagoButtonState(p) {
    const overdue = isCobranzaEfectivoImpaga(p);
    if (!isCobranzaEfectivoAlDia(p)) return { paid: false, overdue, days: getDaysUntilDate(getEffectiveCobranzaDate(p)) };
    const d = getDaysUntilDate(p.vencimientoEfectivo);
    return { paid: d !== null && d > PAGO_VERDE_DIAS_ANTES, overdue, days: d };
}

function renderPagoButtonHtml(p, sizeClass = "btn-mini-action") {
    const st = getPagoButtonState(p);
    let cls = "btn-pago";
    let title;
    if (st.paid) {
        cls += " is-paid";
        title = "Pago registrado. Tocá para anularlo si fue un error.";
    } else if (st.overdue) {
        cls += " is-overdue";
        title = "Cobro vencido sin pago informado. Tocá cuando el cliente pague.";
    } else if (isCobranzaEfectivoAlDia(p)) {
        cls += " is-due-soon";
        title = "Se acerca el próximo vencimiento: tocá cuando el cliente vuelva a pagar.";
    } else {
        title = "Tocá cuando el cliente pague (programa el aviso del mes siguiente).";
    }
    return `<button type="button" class="${cls} ${sizeClass}" onclick="onPagoButtonClick('${p.id}')" title="${escapeAttr(title)}" aria-pressed="${st.paid ? "true" : "false"}">
        <i class="fa-solid fa-check"></i> Pagó
    </button>`;
}

function onPagoButtonClick(polizaId) {
    const p = DB.getPolizas().find(item => item.id === polizaId);
    if (!p) return;
    const st = getPagoButtonState(p);
    if (st.paid) {
        const hist = Array.isArray(p.historialPagos) ? p.historialPagos : [];
        if (hist[0]) anularPagoEfectivo(p.id, hist[0].id);
        return;
    }
    marcarCobranzaEfectivoPagada(polizaId);
}

function isCobranzaVenceHoy(p) {
    if (getPolizaVigenciaStatus(p) !== "VIGENTE") return false;
    if (!normalizeSearchText(p.pago).includes("efectivo")) return false;
    if (p.avisoCobranzaActivo === false) return false;
    const effDate = getEffectiveCobranzaDate(p);
    if (!effDate) return false;
    return getDaysUntilDate(effDate) === 0;
}

// ---------- Aviso de cobranza por WhatsApp ----------
// El ícono aparece en pólizas en efectivo (vigentes, con aviso activo) cuyo Cobro/Vto
// cae dentro de los próximos PROXIMAS_DIAS días, vence hoy o ya venció sin pago informado.
function debeMostrarWhatsAppCobranza(p) {
    if (getPolizaVigenciaStatus(p) !== "VIGENTE") return false;
    if (!isPolizaEfectivo(p) || p.avisoCobranzaActivo === false) return false;
    if (isCobranzaEfectivoImpaga(p)) return true;
    const d = getDaysUntilDate(getEffectiveCobranzaDate(p));
    return d !== null && d >= 0 && d <= PROXIMAS_DIAS;
}

// Teléfono argentino → formato internacional de WhatsApp (549 + área + número, sin 0 ni 15).
// Acepta "3464 15 123456", "0341-155551234", "+54 9 11 2345-6789", etc.
// Devuelve "" si no se puede armar un número completo (por ejemplo, si falta el código de área).
function normalizarTelefonoWhatsApp(raw) {
    const txt = String(raw || "").trim();
    let d = txt.replace(/\D/g, "");
    if (!d) return "";
    if (d.startsWith("00")) d = d.slice(2);
    if (d.startsWith("54")) {
        d = d.slice(2);
        if (d.startsWith("9")) d = d.slice(1);
    } else if (txt.startsWith("+")) {
        return d.length >= 8 ? d : ""; // número de otro país, ya con su prefijo
    }
    d = d.replace(/^0/, "");
    if (d.length === 12) {
        // Área de 2, 3 o 4 dígitos seguida del "15" del celular
        for (const n of [2, 3, 4]) {
            if (d.substr(n, 2) === "15") { d = d.slice(0, n) + d.slice(n + 2); break; }
        }
    }
    return d.length === 10 ? `549${d}` : "";
}

function primerNombreParaSaludo(p, cli) {
    if (cli && cli.tipoCliente === "EMPRESA") return "";
    let nombre = (cli && cli.primerNombre) || "";
    if (!nombre) {
        const full = String((cli && cli.nombre) || p.clienteNombre || "");
        nombre = full.includes(",") ? full.split(",")[1] : "";
    }
    nombre = nombre.trim().split(/\s+/)[0] || "";
    return nombre ? nombre.charAt(0).toUpperCase() + nombre.slice(1).toLowerCase() : "";
}

function armarMensajeCobranzaWhatsApp(p, cli) {
    const nombre = primerNombreParaSaludo(p, cli);
    const fecha = getEffectiveCobranzaDate(p);
    const d = getDaysUntilDate(fecha);
    const b = p.bien || {};
    const ramo = p.ramo || b.tipo || "";
    const bien = isVehiculoRamo(ramo)
        ? [b.marca, b.modelo, b.patente ? `patente ${b.patente}` : ""].filter(Boolean).join(" ")
        : "";
    const seguro = `tu seguro${ramo ? ` de ${ramo.toLowerCase()}` : ""}${bien ? ` ${bien}` : ""}`;
    let cuando;
    if (d === 0) cuando = `hoy vence la cuota de ${seguro}`;
    else if (d !== null && d < 0) cuando = `el ${formatDate(fecha)} venció la cuota de ${seguro} y todavía no tengo registrado el pago`;
    else cuando = `el ${formatDate(fecha)} vence la cuota de ${seguro}`;
    return `Hola${nombre ? ` ${nombre}` : ""}! Te recuerdo que ${cuando} ` +
        `(póliza N° ${p.numero} de ${p.compania}). Avisame cuándo te queda cómodo abonarla. ¡Gracias!`;
}

function renderWhatsAppCobranzaHtml(p, cli) {
    if (!planPermiteOrdoc("whatsapp")) return "";
    if (!debeMostrarWhatsAppCobranza(p)) return "";
    const telRaw = (cli && cli.telefono) || p.clienteTelefono || "";
    const tel = normalizarTelefonoWhatsApp(telRaw);
    if (!tel) {
        const motivo = telRaw
            ? `El teléfono "${telRaw}" está incompleto (falta el código de área). Tocá para corregirlo.`
            : "El asegurado no tiene teléfono cargado. Tocá para agregarlo.";
        const onclick = p.clienteId ? ` onclick="openClienteModal('${escapeAttr(p.clienteId)}')"` : "";
        return `<button type="button" class="btn-whatsapp is-disabled btn-mini-action"${onclick} title="${escapeAttr(motivo)}" aria-label="${escapeAttr(motivo)}">
            <i class="fa-brands fa-whatsapp"></i>
        </button>`;
    }
    const url = `https://web.whatsapp.com/send?phone=${tel}&text=${encodeURIComponent(armarMensajeCobranzaWhatsApp(p, cli))}`;
    const tip = `Avisarle por WhatsApp a ${p.clienteNombre || "el asegurado"} (${telRaw})`;
    return `<a class="btn-whatsapp btn-mini-action" href="${escapeAttr(url)}" target="ordo-whatsapp" rel="noopener" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}">
        <i class="fa-brands fa-whatsapp"></i>
    </a>`;
}

// Estilos del botón de WhatsApp (se cargan desde acá para no tener que tocar styles.css;
// si en algún momento se prefiere, este bloque se puede pasar tal cual a styles.css).
(function agregarEstilosWhatsAppCobranza() {
    if (document.getElementById("estilos-whatsapp-cobranza")) return;
    const st = document.createElement("style");
    st.id = "estilos-whatsapp-cobranza";
    st.textContent = `
/* ---------- Aviso de cobranza por WhatsApp (pólizas en efectivo por vencer) ---------- */
.cobranza-actions-row {
    display: flex;
    align-items: center;
    gap: 0.3rem;
    margin-top: 0.3rem;
}
.btn-whatsapp {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    min-width: 1.6rem;
    background: transparent;
    color: #128c4a;
    border: 1.5px solid #25d366;
    border-radius: 5px;
    font-size: 0.85rem;
    text-decoration: none;
    cursor: pointer;
    transition: background-color 0.15s, color 0.15s;
}
.btn-whatsapp:hover {
    background: #25d366;
    color: #ffffff;
}
.btn-whatsapp.is-disabled {
    color: #94a3b8;
    border-color: #cbd5e1;
    border-style: dashed;
}
.btn-whatsapp.is-disabled:hover {
    background: #f1f5f9;
    color: #64748b;
}
html[data-theme="dark"] .btn-whatsapp { color: #4ade80; border-color: #16a34a; }
html[data-theme="dark"] .btn-whatsapp:hover { background: #16a34a; color: #ffffff; }
html[data-theme="dark"] .btn-whatsapp.is-disabled { color: #64748b; border-color: #334155; }
html[data-theme="dark"] .btn-whatsapp.is-disabled:hover { background: #131c26; color: #94a3b8; }
`;
    document.head.appendChild(st);
})();

let distribucionCompaniasExpandida = false;

// ---- Ranking de compañías por pólizas vigentes (resumen de Pólizas) ----
const RANKING_VISIBLES = 5;
let rankingCompaniasDatos = [];

function renderRankingCompanias() {
    const list = document.getElementById("pol-ranking-list");
    const verTodas = document.getElementById("pol-ranking-ver-todas");
    if (!list) return;
    const conVigentes = rankingCompaniasDatos.filter(r => r.vigentes > 0);
    if (!conVigentes.length) {
        list.innerHTML = `<li class="pol-ranking-vacio">Todavía no hay pólizas vigentes.</li>`;
    } else {
        const max = conVigentes[0].vigentes;
        list.innerHTML = conVigentes.slice(0, RANKING_VISIBLES).map((r, i) => `
            <li>
                <button type="button" class="pol-ranking-item" onclick="filtrarRankingCompania(${i})" title="Ver las pólizas vigentes de ${escapeAttr(r.compania)}">
                    <span class="pol-ranking-pos">${i + 1}</span>
                    <span class="co-dot ${getCompanyBadgeClass(r.compania)}"></span>
                    <span class="pol-ranking-nombre">${escapeHtml(r.compania)}</span>
                    <span class="pol-ranking-barra"><span style="width:${Math.max(6, Math.round((r.vigentes / max) * 100))}%"></span></span>
                    <b>${r.vigentes}</b>
                </button>
            </li>`).join("");
    }
    if (verTodas) {
        const hayMas = rankingCompaniasDatos.filter(r => r.emitidas > 0).length > RANKING_VISIBLES;
        verTodas.classList.toggle("hidden", !hayMas);
        verTodas.textContent = `Ver todas (${rankingCompaniasDatos.filter(r => r.emitidas > 0).length})`;
    }
}

// Las compañías con pólizas quedan al principio del ranking, así que la posición sirve en la lista y en "Ver todas"
function filtrarRankingCompania(idx) {
    const r = rankingCompaniasDatos[idx];
    if (r) filtrarPolizasPorCompaniaRanking(r.compania);
}

function filtrarPolizasPorCompaniaRanking(compania) {
    closeModal("modal-lista-generica");
    currentQuickFilter = "TODAS";
    currentCompanyFilter = compania;
    const sel = document.getElementById("filter-pol-compania");
    if (sel) sel.value = compania;
    const est = document.getElementById("filter-pol-estado");
    if (est) est.value = "VIGENTE";
    polizasCurrentPage = 1;
    renderPolizas();
}

// "Ver todas": todas las compañías con sus pólizas vigentes y el total emitido en cada una
function verRankingCompaniasCompleto() {
    const filas = rankingCompaniasDatos.filter(r => r.emitidas > 0);
    const totalVig = filas.reduce((a, r) => a + r.vigentes, 0);
    const totalEmi = filas.reduce((a, r) => a + r.emitidas, 0);
    abrirModalLista(
        `<i class="fa-solid fa-ranking-star"></i> Pólizas por compañía`,
        `<div class="table-responsive"><table class="policies-table pol-ranking-tabla">
            <thead><tr><th>#</th><th>Compañía</th><th class="num">Vigentes</th><th class="num">Emitidas</th></tr></thead>
            <tbody>${filas.map((r, i) => `
                <tr class="fila-clic" onclick="filtrarRankingCompania(${i})" title="Ver las pólizas vigentes de ${escapeAttr(r.compania)}">
                    <td class="muted-text">${i + 1}</td>
                    <td><span class="pol-comp"><span class="co-dot ${getCompanyBadgeClass(r.compania)}"></span>${escapeHtml(r.compania)}</span></td>
                    <td class="num"><b>${r.vigentes}</b></td>
                    <td class="num">${r.emitidas}</td>
                </tr>`).join("")}
            </tbody>
            <tfoot><tr><td></td><td><b>Total</b></td><td class="num"><b>${totalVig}</b></td><td class="num"><b>${totalEmi}</b></td></tr></tfoot>
        </table></div>
        <p class="muted-text" style="margin-top:0.5rem;">Emitidas: todas las pólizas cargadas de la compañía (vigentes, vencidas y anuladas). Tocá una compañía para ver sus pólizas vigentes.</p>`
    );
}
const DISTRIBUCION_VISIBLES = 3;

function toggleDistribucionCompanias() {
    distribucionCompaniasExpandida = !distribucionCompaniasExpandida;
    renderPolizas();
}

function renderPolizasKpisYDistribucion(allPolizas) {
    const pill = document.getElementById("polizas-cartera-pill");
    if (pill) pill.textContent = `${allPolizas.length} en cartera`;

    let vigentesCount = 0;
    let proximasCount = 0;
    let efectivoCount = 0;
    let cobranzasHoyCount = 0;
    let impagasCount = 0;
    let numErrCount = 0;
    let anuladasCount = 0;
    let vencidasCount = 0;

    const countsByComp = new Map();
    const vigentesByComp = new Map();
    DB.getCompanias().forEach(c => { countsByComp.set(c, 0); vigentesByComp.set(c, 0); });

    allPolizas.forEach(p => {
        countsByComp.set(p.compania, (countsByComp.get(p.compania) || 0) + 1);
        const st = getPolizaVigenciaStatus(p);
        if (st === "VIGENTE") {
            vigentesCount++;
            vigentesByComp.set(p.compania, (vigentesByComp.get(p.compania) || 0) + 1);
            if (isPolizaProximaAVencer(p)) proximasCount++;
        } else if (st === "ANULADA") {
            anuladasCount++;
        } else if (st === "VENCIDA") {
            vencidasCount++;
        }

        if (normalizeSearchText(p.pago).includes("efectivo")) {
            efectivoCount++;
        }
        if (isCobranzaVenceHoy(p)) {
            cobranzasHoyCount++;
        }
        if (isCobranzaEfectivoImpaga(p)) {
            impagasCount++;
        }
        if (getPolizaNumeroIssue(p)) {
            numErrCount++;
        }
    });

    const setText = (id, txt) => {
        const el = document.getElementById(id);
        if (el) el.textContent = txt;
    };

    setText("kpi-todas-count", allPolizas.length);
    setText("kpi-vigentes-count", vigentesCount);
    setText("kpi-proximas-count", proximasCount);
    setText("kpi-efectivo-count", `(${efectivoCount})`);
    setText("kpi-cobranzas-hoy-count", cobranzasHoyCount);
    setText("kpi-impagas-count", impagasCount);
    setText("chip-numero-error-count", numErrCount);
    setText("kpi-anuladas-count", anuladasCount);
    setText("kpi-vencidas-count", vencidasCount);

    // Resumen de arriba: vigentes, próximas a vencer, impagas y ranking de compañías
    setText("resumen-vigentes-num", vigentesCount);
    setText("resumen-proximas-num", `${proximasCount} ›`);
    setText("resumen-impagas-num", `${impagasCount} ›`);
    document.getElementById("resumen-impagas-num")?.closest(".pol-resumen-stat")?.classList.toggle("is-cero", !impagasCount);
    rankingCompaniasDatos = Array.from(countsByComp.entries())
        .map(([compania, emitidas]) => ({ compania, emitidas, vigentes: vigentesByComp.get(compania) || 0 }))
        .sort((a, b) => b.vigentes - a.vigentes || b.emitidas - a.emitidas || a.compania.localeCompare(b.compania, "es"));
    renderRankingCompanias();

    // Los atajos que piden acción se apagan cuando no hay nada; "Revisar número" solo aparece si hace falta
    const marcarCero = (quick, n) => {
        const b = document.querySelector(`#view-polizas .chip-btn[data-quick="${quick}"]`);
        if (b) b.classList.toggle("is-zero", !n);
    };
    marcarCero("PROXIMAS", proximasCount);
    marcarCero("COBRANZAS_HOY", cobranzasHoyCount);
    marcarCero("IMPAGAS", impagasCount);
    const chipNum = document.querySelector('#view-polizas .chip-btn[data-quick="NUMERO_ERROR"]');
    if (chipNum) chipNum.classList.toggle("hidden", !numErrCount && currentQuickFilter !== "NUMERO_ERROR");

    const distList = document.getElementById("distribucion-companias-list");
    const distTotal = document.getElementById("distribucion-total-label");
    if (distTotal) distTotal.textContent = `${allPolizas.length} pólizas en total`;

    if (distList) {
        const sortedEntries = Array.from(countsByComp.entries())
            .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], "es"));
        const maxVal = Math.max(1, ...sortedEntries.map(([, c]) => c));

        const visibles = distribucionCompaniasExpandida ? sortedEntries : sortedEntries.slice(0, DISTRIBUCION_VISIBLES);
        distList.innerHTML = visibles.map(([compName, count]) => {
            const pct = count > 0 ? Math.max(4, Math.round((count / maxVal) * 100)) : 0;
            return `
                <div class="distribucion-item">
                    <span class="distribucion-name" title="${escapeAttr(compName)}">${escapeHtml(compName)}</span>
                    <div class="distribucion-track">
                        <div class="distribucion-fill" style="width:${pct}%;"></div>
                    </div>
                    <span class="distribucion-count">${count}</span>
                </div>
            `;
        }).join("") + (sortedEntries.length > DISTRIBUCION_VISIBLES
            ? `<button type="button" class="distribucion-toggle" onclick="toggleDistribucionCompanias()">
                   <i class="fa-solid ${distribucionCompaniasExpandida ? "fa-chevron-up" : "fa-chevron-down"}"></i>
                   ${distribucionCompaniasExpandida ? "Ver menos" : `Ver todas (${sortedEntries.length})`}
               </button>`
            : "");
    }
}

function getFilteredPolizasList() {
    const allPolizas = DB.getPolizas();
    const term = normalizeSearchText(document.getElementById("search-input")?.value || "");
    const selComp = document.getElementById("filter-pol-compania")?.value || currentCompanyFilter || "TODAS";
    const selRamo = document.getElementById("filter-pol-ramo")?.value || "TODOS";
    const selEstado = document.getElementById("filter-pol-estado")?.value || "TODOS";
    const onlyEfectivo = !!document.getElementById("filter-pol-efectivo")?.checked;
    const selEtiqueta = document.getElementById("filter-pol-etiqueta")?.value || "TODAS";
    const sortBy = document.getElementById("sort-polizas")?.value || "DEFAULT";

    let list = [...allPolizas];

    if (selComp !== "TODAS") {
        list = list.filter(p => p.compania === selComp);
    }

    if (selRamo !== "TODOS") {
        list = list.filter(p => {
            const pRamo = (p.ramo || (p.bien && p.bien.tipo) || "").trim();
            return normalizeSearchText(pRamo) === normalizeSearchText(selRamo);
        });
    }

    if (selEstado !== "TODOS") {
        list = list.filter(p => getPolizaVigenciaStatus(p) === selEstado);
    }

    if (onlyEfectivo) {
        list = list.filter(p => normalizeSearchText(p.pago).includes("efectivo"));
    }

    if (selEtiqueta === "CON_ETIQUETA") {
        list = list.filter(p => getEtiquetasPoliza(p).length > 0);
    } else if (selEtiqueta !== "TODAS") {
        list = list.filter(p => getEtiquetasPoliza(p).some(t => normalizeSearchText(t) === selEtiqueta));
    }

    if (currentQuickFilter === "PROXIMAS") {
        list = list.filter(p => isPolizaProximaAVencer(p));
    } else if (currentQuickFilter === "COBRANZAS_HOY") {
        list = list.filter(p => isCobranzaVenceHoy(p));
    } else if (currentQuickFilter === "IMPAGAS") {
        list = list.filter(p => isCobranzaEfectivoImpaga(p));
    } else if (currentQuickFilter === "NUMERO_ERROR") {
        list = list.filter(p => !!getPolizaNumeroIssue(p));
    }

    if (term) {
        list = list.filter(p => {
            const b = p.bien || {};
            // Solo: nombre, apellido, DNI/CUIT, patente y número de póliza
            const hay = [p.clienteNombre, p.clienteDni, p.numero, b.patente, ...getEtiquetasPoliza(p)].map(normalizeSearchText).join(" ");
            return hay.includes(term);
        });
    }

    if (currentQuickFilter === "IMPAGAS" && sortBy === "DEFAULT") {
        list.sort((a, b) => (getEffectiveCobranzaDate(a) || "").localeCompare(getEffectiveCobranzaDate(b) || ""));
    } else if (sortBy === "ALFABETICO_ASC") {
        list.sort((a, b) => a.clienteNombre.localeCompare(b.clienteNombre, "es"));
    } else if (sortBy === "ALFABETICO_DESC") {
        list.sort((a, b) => b.clienteNombre.localeCompare(a.clienteNombre, "es"));
    } else if (sortBy === "VENCIMIENTO_ASC") {
        list.sort((a, b) => {
            const da = getDaysUntilDate(a.finVigencia);
            const db = getDaysUntilDate(b.finVigencia);
            return (da === null ? 999999 : da) - (db === null ? 999999 : db);
        });
    }

    return list;
}

function renderPolizas() {
    const allPolizas = DB.getPolizas();
    renderPolizasKpisYDistribucion(allPolizas);
    populatePolizaEtiquetasFilter();
    actualizarUsoPlan();

    const tbody = document.getElementById("policies-tbody");
    const allFiltered = getFilteredPolizasList();
    syncPolizasFiltrosUI();
    const pageSize = getPageSizeValue("page-size-polizas");
    const pagination = paginateItems(allFiltered, polizasCurrentPage, pageSize);
    polizasCurrentPage = pagination.currentPage;
    const list = pagination.pageItems;

    tbody.innerHTML = "";
    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="8" class="tabla-vacia">No hay pólizas con estos filtros. <button type="button" class="pol-num-link" onclick="limpiarTodosFiltrosPolizas()">Quitar filtros</button></td></tr>`;
        syncSelectAllPolizasCheckbox();
        renderPaginationBar("polizas-pagination-bar", pagination, "setPolizasPage");
        return;
    }

    const polizasById = new Map(allPolizas.map(item => [item.id, item]));
    const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
    const siniestrosByPoliza = new Map();
    DB.getSiniestros().forEach(sin => {
        if (!sin.polizaId) return;
        if (!siniestrosByPoliza.has(sin.polizaId)) siniestrosByPoliza.set(sin.polizaId, []);
        siniestrosByPoliza.get(sin.polizaId).push(sin);
    });

    const unaSolaCompania = (document.getElementById("filter-pol-compania")?.value || "TODAS") !== "TODAS";

    list.forEach(p => {
        const stVigencia = getPolizaVigenciaStatus(p);
        const daysFin = getDaysUntilDate(p.finVigencia);
        const isEfectivo = normalizeSearchText(p.pago).includes("efectivo");
        const venceHoy = isCobranzaVenceHoy(p);
        const impaga = isCobranzaEfectivoImpaga(p);
        const diasImpaga = impaga ? Math.abs(getDaysUntilDate(getEffectiveCobranzaDate(p))) : 0;
        const cliObj = clientesById.get(p.clienteId);
        const siniestrosPoliza = siniestrosByPoliza.get(p.id) || [];
        const b = p.bien || {};
        const ramoText = p.ramo || b.tipo || "Riesgo";

        // ---- Póliza: número + íconos chicos (el detalle va en el globito al pasar el mouse) ----
        const iconos = [];
        const numIssue = getPolizaNumeroIssue(p);
        if (numIssue) {
            const numRule = getFormatoPolizaRule(p.compania, ramoText);
            const tip = `No respeta formato de póliza${numRule ? ` (formato: ${numRule.ejemplo})` : ""}`;
            iconos.push(`<span class="pol-ico pol-ico-aviso" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-triangle-exclamation"></i></span>`);
        }
        if (siniestrosPoliza.length) {
            const tip = siniestrosPoliza.length === 1 ? "Tiene un siniestro cargado. Tocá para verlo." : `Tiene ${siniestrosPoliza.length} siniestros cargados. Tocá para verlos.`;
            iconos.push(`<button type="button" class="pol-ico pol-ico-alerta" onclick="irASiniestroDePoliza('${p.id}')" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-car-burst"></i></button>`);
        }
        const etqPol = getEtiquetasPoliza(p);
        if (etqPol.length) {
            const tip = `Etiquetas: ${etqPol.join(", ")}`;
            iconos.push(`<span class="pol-ico pol-ico-etq ${etiquetaPolizaClase(etqPol[0])}" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-bookmark"></i></span>`);
        }
        const renuevaParent = p.renuevaDeId ? polizasById.get(p.renuevaDeId) : null;
        if (renuevaParent) {
            const tip = `Renueva la póliza #${renuevaParent.numero}`;
            iconos.push(`<span class="pol-ico" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-link"></i></span>`);
        }
        if (p.nota) {
            iconos.push(`<span class="pol-ico" title="${escapeAttr(`Nota: ${p.nota}`)}" aria-label="${escapeAttr(`Nota: ${p.nota}`)}"><i class="fa-regular fa-note-sticky"></i></span>`);
        }

        // ---- Asegurado: nombre y DNI; las etiquetas de alerta quedan como un ícono ----
        const variasAnuladasPol = !!cliObj && clienteTieneVariasAnuladasPorFaltaDePago(cliObj.id);
        const cliTags = (cliObj && Array.isArray(cliObj.etiquetas)) ? cliObj.etiquetas : [];
        const tagsAlerta = cliTags.filter(tag => { const t = normalizeSearchText(tag); return t.includes("no paga") || t.includes("moros"); });
        if (variasAnuladasPol) tagsAlerta.push("Varias pólizas anuladas por falta de pago");
        const cliAlertaHtml = tagsAlerta.length
            ? ` <span class="pol-ico pol-ico-alerta pol-ico-inline" title="${escapeAttr(tagsAlerta.join(" · "))}" aria-label="${escapeAttr(tagsAlerta.join(" · "))}"><i class="fa-solid fa-circle-exclamation"></i></span>`
            : "";
        const otrasTags = cliTags.filter(t => !tagsAlerta.includes(t));
        const cliTitle = otrasTags.length ? ` title="${escapeAttr(`Etiquetas: ${otrasTags.join(", ")}`)}"` : "";

        // ---- Riesgo: ramo + bien en una sola línea gris ----
        let bienResumen = "";
        if (isVehiculoRamo(ramoText)) {
            bienResumen = [b.marca, b.modelo, b.anio, b.patente].filter(Boolean).join(" · ");
        } else if (isInmuebleRamo(ramoText)) {
            bienResumen = [b.rubro, b.domicilio].filter(Boolean).join(" · ");
        } else {
            bienResumen = b.detalle || "";
        }
        const bienTitle = isVehiculoRamo(ramoText) && b.cobertura ? `${bienResumen} · Cobertura: ${b.cobertura}` : bienResumen;

        // ---- Compañía: punto de color + nombre (sin punto si ya filtraste una sola) ----
        const compHtml = unaSolaCompania
            ? `<span class="pol-comp">${escapeHtml(p.compania)}</span>`
            : `<span class="pol-comp"><span class="co-dot ${getCompanyBadgeClass(p.compania)}" aria-hidden="true"></span>${escapeHtml(p.compania)}</span>`;

        // ---- Vence: fecha + estado solo cuando importa ----
        let venceSub = "";
        let venceCls = "";
        if (stVigencia === "ANULADA") {
            venceSub = `<div class="pol-sub pol-sub-anulada" title="${escapeAttr(p.fechaAnulacion ? `Anulada el ${formatDate(p.fechaAnulacion)}` : "Anulada")}">Anulada${p.motivoAnulacion ? ` · ${escapeHtml(p.motivoAnulacion)}` : ""}</div>`;
            venceCls = "pol-fecha-apagada";
        } else if (stVigencia === "VENCIDA") {
            venceSub = `<div class="pol-sub">Vencida</div>`;
            venceCls = "pol-fecha-apagada";
        } else if (daysFin !== null && daysFin >= 0 && daysFin <= 15) {
            venceSub = `<div class="pol-sub pol-sub-aviso">${daysFin === 0 ? "Vence hoy" : daysFin === 1 ? "Vence mañana" : `En ${daysFin} días`}</div>`;
        }

        // ---- Pago: forma de pago corta; en efectivo, el estado del cobro y los botones ----
        const pagoCorto = (() => {
            const t = normalizeSearchText(p.pago);
            if (t.includes("efectivo")) return "Efectivo";
            if (t.includes("debito") || t.includes("cbu")) return "Débito";
            if (t.includes("tarjeta")) return "Tarjeta";
            if (t.includes("confirmar")) return "A confirmar";
            return p.pago || "-";
        })();
        const premioRes = getPremioResumen(p);
        const premioTxt = premioRes ? `Premio ${formatMoneyARS(premioRes.actual.monto)}${premioRes.ultimaDiff ? ` (${premioRes.ultimaDiff > 0 ? "+" : "−"}${formatPctAbsAR(premioRes.ultimaPct)})` : ""}` : "";
        let pagoSub = "";
        if (isEfectivo && stVigencia === "VIGENTE") {
            if (impaga) pagoSub = `<div class="pol-sub pol-sub-alerta">Impaga hace ${diasImpaga} día${diasImpaga === 1 ? "" : "s"}</div>`;
            else if (venceHoy) pagoSub = `<div class="pol-sub pol-sub-aviso">Cobra hoy</div>`;
            else if (p.vencimientoEfectivo) pagoSub = `<div class="pol-sub">Cobro ${formatDate(p.vencimientoEfectivo)}</div>`;
        } else if (premioRes) {
            pagoSub = `<div class="pol-sub">${escapeHtml(premioTxt)}</div>`;
        }
        const pagoAcciones = (isEfectivo && p.avisoCobranzaActivo !== false && stVigencia === "VIGENTE")
            ? `<span class="pol-pago-acciones">${renderPagoButtonHtml(p)}${renderWhatsAppCobranzaHtml(p, cliObj)}</span>`
            : "";
        const pagoTitle = [p.pago, isEfectivo ? premioTxt : ""].filter(Boolean).join(" · ");

        const checked = selectedPolizaIds.has(p.id) ? "checked" : "";
        const tr = document.createElement("tr");
        if (stVigencia !== "VIGENTE") tr.className = "pol-row-inactiva";
        tr.innerHTML = `
            <td class="col-check">
                <input type="checkbox" ${checked} onchange="togglePolizaSelection('${p.id}', this.checked)" aria-label="Seleccionar póliza ${escapeAttr(p.numero)}">
            </td>
            <td class="pol-col-num">
                <div class="pol-num-line"><button type="button" class="pol-num-link" onclick="verDetalle('${p.id}')" title="Ver detalle">${escapeHtml(p.numero)}</button>${iconos.length ? `<span class="pol-iconos">${iconos.join("")}</span>` : ""}</div>
            </td>
            <td class="pol-col-aseg">
                <div class="pol-main"${cliTitle}>${escapeHtml(p.clienteNombre)}${cliAlertaHtml}</div>
                <div class="pol-sub">${escapeHtml(p.clienteDni || "")}</div>
            </td>
            <td class="pol-col-riesgo">
                <div class="pol-main">${escapeHtml(ramoText)}</div>
                ${bienResumen ? `<div class="pol-sub pol-trunc" title="${escapeAttr(bienTitle)}">${escapeHtml(bienResumen)}</div>` : ""}
            </td>
            <td>${compHtml}</td>
            <td class="pol-col-vence">
                <div class="pol-main ${venceCls}">${formatDate(p.finVigencia)}</div>
                ${venceSub}
            </td>
            <td class="pol-col-pago" title="${escapeAttr(pagoTitle)}">
                <div class="pol-main pol-pago-line"><span>${escapeHtml(pagoCorto)}</span>${pagoAcciones}</div>
                ${pagoSub}
            </td>
            <td class="col-acciones">
                <div class="pol-acciones">
                    <button type="button" class="pol-acc" onclick="verDetalle('${p.id}')" title="Ver detalle" aria-label="Ver detalle"><i class="fa-solid fa-eye"></i></button>
                    <button type="button" class="pol-acc" onclick="openPolizaModal('${p.id}')" title="Editar" aria-label="Editar"><i class="fa-solid fa-pen"></i></button>
                    ${stVigencia !== "ANULADA"
                        ? `<button type="button" class="pol-acc pol-acc-warn" onclick="openAnularPolizaModal('${p.id}')" title="Anular póliza" aria-label="Anular póliza"><i class="fa-solid fa-ban"></i></button>`
                        : `<button type="button" class="pol-acc pol-acc-ok" onclick="reactivarPoliza('${p.id}')" title="Reactivar póliza" aria-label="Reactivar póliza"><i class="fa-solid fa-rotate-left"></i></button>`}
                    <button type="button" class="pol-acc pol-acc-danger" onclick="eliminarPoliza('${p.id}')" title="Eliminar" aria-label="Eliminar"><i class="fa-solid fa-trash"></i></button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });

    syncSelectAllPolizasCheckbox();
    renderPaginationBar("polizas-pagination-bar", pagination, "setPolizasPage");
}

function verDetalle(id) {
    const allPolizas = DB.getPolizas();
    const p = allPolizas.find(item => item.id === id);
    if (!p) return;

    const stVigencia = getPolizaVigenciaStatus(p);
    const b = p.bien || {};
    const ramoText = p.ramo || b.tipo || "Riesgo";
    const cliObj = DB.getClientes().find(c => c.id === p.clienteId);

    let bienHtml = "";
    if (isVehiculoRamo(ramoText)) {
        bienHtml = `
            <p><strong>Marca:</strong> ${escapeHtml(b.marca || "-")}</p>
            <p><strong>Modelo:</strong> ${escapeHtml(b.modelo || "-")}</p>
            <p><strong>Año:</strong> ${escapeHtml(b.anio || "-")}</p>
            <p><strong>Patente:</strong> ${escapeHtml(b.patente || "-")}</p>
            <p><strong>N° Motor:</strong> ${escapeHtml(b.motor || "-")}</p>
            <p><strong>N° Chasis:</strong> ${escapeHtml(b.chasis || "-")}</p>
            <p><strong>Cobertura:</strong> ${escapeHtml(b.cobertura || "-")}</p>
        `;
    } else if (isInmuebleRamo(ramoText)) {
        bienHtml = `
            <p><strong>Rubro / Uso:</strong> ${escapeHtml(b.rubro || "-")}</p>
            <p><strong>Domicilio del Riesgo:</strong> ${escapeHtml(b.domicilio || "-")}</p>
        `;
    } else {
        bienHtml = `<p><strong>Detalle del Riesgo:</strong> ${escapeHtml(b.detalle || "-")}</p>`;
    }

    const origenDetalleHtml = `<p><strong>Carga:</strong> ${p.origen === "EXCEL" ? "Por Excel" : "Manual"}</p>`;
    const anulacionHtml = (stVigencia === "ANULADA"
        ? `<p style="color:#b91c1c;"><strong>Anulada:</strong> ${escapeHtml(p.motivoAnulacion || "Sin motivo")} el ${formatDate(p.fechaAnulacion)}</p>`
        : `<p><strong>Estado de vigencia:</strong> ${stVigencia}</p>`) + origenDetalleHtml;

    const isEfectivo = normalizeSearchText(p.pago).includes("efectivo");
    const historialPagos = Array.isArray(p.historialPagos) ? p.historialPagos : [];
    const historialPagosHtml = `
        <hr>
        <div style="display:flex; justify-content:space-between; align-items:center; gap:0.5rem; flex-wrap:wrap; margin-bottom:0.45rem;">
            <h4 style="margin:0; color:#047857;"><i class="fa-solid fa-clock-rotate-left"></i> Historial de Pagos y Avisos en Efectivo (${historialPagos.length})</h4>
            ${(isEfectivo && stVigencia === "VIGENTE" && p.avisoCobranzaActivo !== false) ? `
                ${renderPagoButtonHtml(p, "btn-xs")}
            ` : ""}
        </div>
        ${historialPagos.length > 0 ? historialPagos.map(h => `
            <div class="gestion-item-row" style="background:#f0fdf4; border-color:#bbf7d0; display:flex; justify-content:space-between; align-items:flex-start; gap:0.6rem;">
                <div>
                    <div class="gestion-item-time" style="color:#047857;">Registrado: ${escapeHtml(h.fechaPagoRegistrado || "-")}</div>
                    <div class="gestion-item-text">
                        Cuota / Vto pagado: <strong>${formatDate(h.fechaVencimientoPagada)}</strong> → Próximo aviso programado: <strong>${formatDate(h.proximoVencimientoProgramado)}</strong>
                        ${h.nota ? `<div class="muted-text">Nota: ${escapeHtml(h.nota)}</div>` : ""}
                    </div>
                </div>
                <button type="button" class="btn-outline-xs" style="color:#b91c1c; border-color:#fecaca; white-space:nowrap;" onclick="anularPagoEfectivo('${p.id}', '${h.id}')" title="Anular este pago (por si se marcó Pagó por error)">
                    <i class="fa-solid fa-rotate-left"></i> Anular pago
                </button>
            </div>
        `).join("") : `<p class="muted-text">Aún no se registraron pagos en esta póliza.</p>`}
    `;

    const adjuntos = Array.isArray(p.adjuntos) ? p.adjuntos : [];
    const adjuntosHtml = adjuntos.length > 0
        ? `<hr><h4>Adjuntos de la póliza (${adjuntos.length})</h4>` + adjuntos.map(att => `
            <div class="attachment-row">
                <div><strong>${escapeHtml(att.nombre)}</strong> <span class="muted-text">${escapeHtml(att.tamano || "")}</span></div>
                <div class="actions-cell">
                    ${att.dataUrl ? `
                        <button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(att.nombre)}', '${escapeAttr(att.dataUrl)}', '${escapeAttr(att.tipo || "")}', '${escapeAttr(att.nombre)}')">Ver</button>
                        <a href="${att.dataUrl}" download="${escapeAttr(att.nombre)}" class="btn-primary btn-xs" style="text-decoration:none;">Bajar</a>
                    ` : ""}
                </div>
            </div>
        `).join("")
        : "";

    const etqDetalle = getEtiquetasPoliza(p);
    const etiquetasPolizaDetalleHtml = `
        <div class="detalle-etiquetas-pol">
            <strong><i class="fa-solid fa-bookmark"></i> Etiquetas de la póliza:</strong>
            ${POLIZA_ETIQUETAS_PRESET.map((t, i) => {
                const on = etqDetalle.some(x => normalizeSearchText(x) === normalizeSearchText(t));
                return `<button type="button" class="etiqueta-preset-btn ${on ? `is-on ${etiquetaPolizaClase(t)}` : ""}" onclick="toggleEtiquetaPoliza('${p.id}', ${i})" title="${on ? "Quitar" : "Marcar"} «${escapeAttr(t)}»">${on ? `<i class="fa-solid fa-bookmark"></i>` : "+"} ${escapeHtml(t)}</button>`;
            }).join("")}
            ${etqDetalle.filter(t => !POLIZA_ETIQUETAS_PRESET.some(x => normalizeSearchText(x) === normalizeSearchText(t))).map(t => etiquetaPolizaChipHtml(t)).join("")}
            <span class="muted-text" style="font-size:0.72rem;">(un clic marca o desmarca)</span>
        </div>`;

    const premiosDetalleHtml = `
        <hr>
        <h4 class="premios-title"><i class="fa-solid fa-money-bill-trend-up"></i> Premio mensual e historial de aumentos</h4>
        <div class="inline-form premio-add-row">
            <input type="date" id="det-premio-fecha" value="${getTodayIsoLocal()}" title="Fecha desde la que rige el premio">
            <input type="text" id="det-premio-monto" inputmode="decimal" placeholder="Monto (Ej: 35.000)" onkeydown="if(event.key==='Enter'){event.preventDefault(); agregarPremioDesdeDetalle('${p.id}');}">
            <button type="button" class="btn-primary btn-xs" onclick="agregarPremioDesdeDetalle('${p.id}')"><i class="fa-solid fa-plus"></i> Agregar premio</button>
        </div>
        ${renderPremiosListHtml(getPremiosPoliza(p), id => `quitarPremioDesdeDetalle('${p.id}', '${id}')`)}
        ${notaPremiosPlanHtml()}
    `;

    const cliTagsDetalle = (cliObj && Array.isArray(cliObj.etiquetas) && cliObj.etiquetas.length > 0)
        ? `<p><strong>Etiquetas del asegurado:</strong> ${cliObj.etiquetas.map(t => `<span class="etiqueta-chip"><i class="fa-solid fa-tag"></i> ${escapeHtml(t)}</span>`).join(" ")}</p>`
        : "";

    document.getElementById("detalle-body").innerHTML = `
        <p><strong>Compañía:</strong> ${escapeHtml(p.compania)} | <strong>Póliza N°:</strong> #${escapeHtml(p.numero)}</p>
        <p><strong>Asegurado:</strong> ${escapeHtml(p.clienteNombre)} (DNI/CUIT: ${escapeHtml(p.clienteDni)})</p>
        <p><strong>Contacto:</strong> ${escapeHtml(p.clienteTelefono || "-")} • ${escapeHtml(p.clienteMail || "-")} • ${escapeHtml(p.clienteDomicilio || "-")}</p>
        ${cliTagsDetalle}
        ${etiquetasPolizaDetalleHtml}
        ${anulacionHtml}
        <hr>
        <p><strong>Ramo:</strong> ${escapeHtml(ramoText)}</p>
        ${bienHtml}
        <hr>
        <p><strong>Inicio Vigencia:</strong> ${formatDate(p.inicioVigencia)} | <strong>Fin Vigencia:</strong> ${formatDate(p.finVigencia)}</p>
        <p><strong>Forma de Pago:</strong> ${escapeHtml(p.pago)}</p>
        ${isEfectivo ? `<p><strong>Vencimiento / Aviso Efectivo:</strong> ${formatDate(getEffectiveCobranzaDate(p))} (${p.avisoCobranzaActivo !== false ? "Aviso activo" : "Aviso desactivado"}) ${p.notaCobranza ? `— <em>${escapeHtml(p.notaCobranza)}</em>` : ""}</p>` : ""}
        <p><strong>Renovación Automática:</strong> ${p.noRenovacionAuto ? "NO (Aviso 15 días antes)" : "Sí"}</p>
        ${getPolizaNumeroIssue(p) ? `<p class="numero-alerta numero-alerta-block"><i class="fa-solid fa-triangle-exclamation"></i> Póliza mal cargada: ${escapeHtml(getPolizaNumeroIssue(p))}</p>` : ""}
        ${p.nota ? `<p><strong>Nota de la póliza:</strong> ${escapeHtml(p.nota)}</p>` : ""}
        ${(() => {
            const sins = DB.getSiniestros().filter(sin => sin.polizaId === p.id);
            if (!sins.length) return "";
            return `<p><button type="button" class="badge-siniestro-link" onclick="irASiniestroDePoliza('${p.id}')"><i class="fa-solid fa-car-burst"></i> ${sins.length === 1 ? "Esta póliza tiene un siniestro cargado (#" + escapeHtml(sins[0].numero) + ")" : "Esta póliza tiene " + sins.length + " siniestros cargados"} — ver</button></p>`;
        })()}
        ${premiosDetalleHtml}
        ${historialPagosHtml}
        ${adjuntosHtml}
    `;

    document.getElementById("btn-detalle-editar").onclick = () => {
        closeModal("modal-detalle");
        openPolizaModal(p.id);
    };

    const btnAnular = document.getElementById("btn-detalle-anular");
    btnAnular.classList.toggle("hidden", stVigencia === "ANULADA");
    btnAnular.onclick = () => openAnularPolizaModal(p.id);

    document.getElementById("btn-detalle-siniestro").onclick = () => {
        closeModal("modal-detalle");
        openSiniestroModal(null, p.clienteId, p.id);
    };

    openModal("modal-detalle");
}

// ==========================================
// 6. CARGA MASIVA DESDE EXCEL (.XLSX / .XLS)
// ==========================================
const SPREADSHEET_TEMPLATE_COLUMNS = [
    "Nombre",
    "Apellido",
    "DNI",
    "Póliza",
    "Domicilio",
    "Teléfono",
    "Correo electrónico",
    "Ramo",
    "Marca",
    "Modelo",
    "Año",
    "Patente",
    "Motor",
    "Chasis",
    "Cobertura"
];

document.getElementById("form-masiva").addEventListener("submit", (e) => {
    e.preventDefault();
    if (!planPermiteOrdoc("importarExcel")) { closeModal("modal-masiva"); mostrarMejoraPlan("importarExcel"); return; }
    const compania = document.getElementById("masiva-compania").value;
    const pagoDefault = document.getElementById("masiva-pago").value;
    const fileInput = document.getElementById("masiva-file");

    if (typeof XLSX === "undefined") {
        alert("La librería de Excel (XLSX) no se cargó. Verificá tu conexión a internet o si el bloqueador la detuvo.");
        return;
    }
    if (!compania) {
        alert("Seleccione una compañía aseguradora.");
        return;
    }
    if (!fileInput.files.length) {
        alert("Seleccione un archivo Excel.");
        return;
    }

    const file = fileInput.files[0];
    const reader = new FileReader();

    reader.onload = function (evt) {
        try {
            const data = new Uint8Array(evt.target.result);
            // Los .csv (ej. cartera de BBVA) se leen con un lector propio: separador ";" o ",",
            // acentos de Windows y fechas día/mes que no deben convertirse.
            const workbook = esArchivoCsv(file, data)
                ? leerCsvComoWorkbook(data)
                : XLSX.read(data, { type: "array", cellDates: false });

            let rawRows = [];
            for (const sheetName of workbook.SheetNames) {
                const worksheet = workbook.Sheets[sheetName];
                const extracted = extractSheetRowsAutoHeader(worksheet);
                if (extracted.length > 0) {
                    rawRows = extracted;
                    break;
                }
            }

            if (!rawRows.length) {
                alert("El archivo Excel está vacío o no tiene filas de datos.");
                return;
            }

            // Formatos con lector específico que se reconocen por sus columnas (se prueban en este orden)
            const FORMATOS_CARTERA = [
                { nombre: "La Holando", clave: "holando", detecta: r => esFormatoCarteraHolando(r, compania), leer: r => parseCarteraHolando(r, compania, pagoDefault), agrupa: "endoso" },
                { nombre: "Mapfre", clave: "mapfre", detecta: esFormatoCarteraMapfre, leer: r => r.map(x => normalizeMapfreRow(x, compania, pagoDefault)),
                  aviso: "las pólizas se cargaron sin fechas de vigencia (el archivo solo trae el próximo vencimiento). Completalas desde Editar." },
                { nombre: "Segurometal", clave: "segurometal", detecta: esFormatoCarteraSegurometal, leer: r => parseCarteraSegurometal(r, compania, pagoDefault), agrupa: "suplemento" },
                { nombre: "BBVA Seguros", clave: "bbva", detecta: esFormatoCarteraBbva, leer: r => parseCarteraBbva(r, compania, pagoDefault), agrupa: "suplemento" },
                { nombre: "Río Uruguay", clave: "uruguay", detecta: esFormatoCarteraRioUruguay, leer: r => parseCarteraRioUruguay(r, compania, pagoDefault), agrupa: "endoso" },
                { nombre: "Allianz", clave: "allianz", detecta: esFormatoCarteraAllianz, leer: r => parseCarteraAllianz(r, compania, pagoDefault), agrupa: "endoso" },
                { nombre: "Providencia", clave: "providencia", detecta: esFormatoCarteraProvidencia, leer: r => parseCarteraProvidencia(r, compania, pagoDefault) },
                { nombre: "Previnca", clave: "previnca", detecta: esFormatoCarteraPrevinca, leer: r => parseCarteraPrevinca(r, compania, pagoDefault) },
                { nombre: "Zurich", clave: "zurich", detecta: esFormatoCarteraZurich, leer: r => parseCarteraZurich(r, compania, pagoDefault), agrupa: "endoso y vehículo" }
            ];
            const formatoDetectado = FORMATOS_CARTERA.find(f => f.detecta(rawRows)) || null;
            if (formatoDetectado && !normalizeSearchText(compania).includes(formatoDetectado.clave)) {
                const seguir = confirm(
                    `El archivo tiene el formato de cartera de ${formatoDetectado.nombre}, pero elegiste "${compania}" como compañía.\n\n` +
                    `¿Querés importarlo igual en ${compania}?`
                );
                if (!seguir) return;
            }
            const normalizedRows = formatoDetectado
                ? formatoDetectado.leer(rawRows)
                : rawRows.map(r => normalizeExcelRowToPolicySchema(r, compania, pagoDefault));
            const notaFormato = !formatoDetectado
                ? ""
                : formatoDetectado.aviso
                    ? `\n\nFormato ${formatoDetectado.nombre}: ${formatoDetectado.aviso}`
                    : formatoDetectado.agrupa && rawRows.length !== normalizedRows.length
                        ? `\n\nFormato ${formatoDetectado.nombre}: ${rawRows.length} fila(s) del archivo → ${normalizedRows.length} póliza(s) ` +
                          `(el archivo repite cada póliza por ${formatoDetectado.agrupa}).`
                        : "";
            const validRows = normalizedRows.filter(item => {
                const nom = normalizeSearchText(item.nombreAsegurado);
                const pol = normalizeSearchText(item.numeroPoliza);
                const isSummaryRow = /^(total|totales|subtotal|subtotales|cantidad|registros)\b/.test(nom) ||
                                     /^(total|totales|subtotal|subtotales)\b/.test(pol);
                return !isSummaryRow && item.nombreAsegurado && (item.numeroPoliza || item.dni);
            });

            if (validRows.length === 0) {
                alert("No se encontraron filas válidas con número de póliza, asegurado o DNI/CUIT en el Excel.");
                return;
            }

            let clientes = DB.getClientes();
            let polizas = DB.getPolizas();
            let clientesCreados = 0;
            let clientesActualizados = 0;
            let polizasCreadas = 0;
            let polizasActualizadas = 0;
            const polizasNumeroError = [];
            const numerosVistos = new Set();
            let filasRepetidas = 0;

            validRows.forEach((item, idx) => {
                // Un mismo número puede venir en varias filas (certificados): se carga una sola póliza
                const claveNum = String(item.numeroPoliza || "").trim().toLowerCase();
                if (claveNum) {
                    if (numerosVistos.has(claveNum)) { filasRepetidas++; return; }
                    numerosVistos.add(claveNum);
                }
                const dniClean = String(item.dni || "").trim();
                const nombreClean = String(item.nombreAsegurado || "").trim();

                const soloDig = (v) => String(v || "").replace(/\D/g, "");
                let cliente = clientes.find(c =>
                    (dniClean && (String(c.dni).trim().toLowerCase() === dniClean.toLowerCase() ||
                        (soloDig(dniClean).length >= 7 && soloDig(c.dni) === soloDig(dniClean)))) ||
                    (!dniClean && nombreClean && normalizeSearchText(c.nombre) === normalizeSearchText(nombreClean))
                );

                if (!cliente) {
                    cliente = {
                        id: nextUid(`CLI-XLS-${idx}`),
                        tipoCliente: item.tipoCliente || "PERSONA",
                        apellido: item.apellido || "",
                        primerNombre: item.primerNombre || "",
                        razonSocial: item.tipoCliente === "EMPRESA" ? (nombreClean || item.apellido || "") : "",
                        nombre: nombreClean || `Asegurado DNI ${dniClean || idx + 1}`,
                        dni: dniClean || `S/D-${idx + 1}`,
                        domicilio: item.domicilio || "",
                        telefono: item.telefono || "",
                        mail: item.mail || "",
                        nota: item.nota || "",
                        etiquetas: []
                    };
                    clientes.push(cliente);
                    clientesCreados++;
                } else {
                    let touched = false;
                    const nombreYaConComa = cliente.nombre && cliente.nombre.includes(",") && !nombreClean.includes(",");
                    if (nombreClean && !nombreYaConComa && (!cliente.nombre || cliente.nombre.startsWith("Asegurado DNI") || cliente.nombre !== nombreClean)) {
                        cliente.nombre = nombreClean;
                        touched = true;
                    }
                    if (item.apellido && !cliente.apellido) {
                        cliente.apellido = item.apellido;
                        touched = true;
                    }
                    if (item.primerNombre && !cliente.primerNombre) {
                        cliente.primerNombre = item.primerNombre;
                        touched = true;
                    }
                    // Datos de contacto: solo se completan si el asegurado no los tenía
                    if (item.domicilio && !cliente.domicilio) {
                        cliente.domicilio = item.domicilio;
                        touched = true;
                    }
                    if (item.telefono && !cliente.telefono) {
                        cliente.telefono = item.telefono;
                        touched = true;
                    }
                    if (item.mail && !cliente.mail) {
                        cliente.mail = item.mail;
                        touched = true;
                    }
                    if (touched) clientesActualizados++;
                }

                const numeroPol = String(item.numeroPoliza || `IMP-${idx + 1}`).trim();
                const bienObj = {
                    tipoKey: item.esVehiculo ? "auto" : (item.esInmueble ? "casa" : "otro"),
                    tipo: item.ramo || "Automotor",
                    marca: item.marca || "",
                    modelo: item.modelo || "",
                    anio: item.anio || "",
                    patente: String(item.patente || "").trim().toUpperCase(),
                    motor: String(item.motor || "").trim(),
                    chasis: String(item.chasis || "").trim(),
                    cobertura: item.cobertura || "",
                    rubro: item.rubro || "",
                    domicilio: item.domicilioRiesgo || item.domicilio || "",
                    detalle: item.detalleRiesgo || item.cobertura || ""
                };

                const existingPolIdx = polizas.findIndex(
                    p => String(p.numero).trim().toLowerCase() === numeroPol.toLowerCase() && p.compania === compania
                );

                const polizaObj = {
                    id: existingPolIdx >= 0 ? polizas[existingPolIdx].id : nextUid(`POL-XLS-${idx}`),
                    clienteId: cliente.id,
                    clienteNombre: cliente.nombre,
                    clienteDni: cliente.dni,
                    clienteTelefono: cliente.telefono,
                    clienteMail: cliente.mail,
                    clienteDomicilio: cliente.domicilio,
                    clienteNota: cliente.nota || "",
                    compania,
                    ramo: item.ramo || "Automotor",
                    renuevaDeId: existingPolIdx >= 0 ? (polizas[existingPolIdx].renuevaDeId || "") : "",
                    numero: numeroPol,
                    pago: item.pago || pagoDefault,
                    estado: item.anulada ? "ANULADA" : (existingPolIdx >= 0 ? (polizas[existingPolIdx].estado || "VIGENTE") : "VIGENTE"),
                    motivoAnulacion: item.anulada ? item.motivoAnulacion : (existingPolIdx >= 0 ? (polizas[existingPolIdx].motivoAnulacion || "") : ""),
                    fechaAnulacion: item.anulada ? (item.fechaAnulacion || getTodayIsoLocal()) : (existingPolIdx >= 0 ? (polizas[existingPolIdx].fechaAnulacion || "") : ""),
                    nota: item.nota || (existingPolIdx >= 0 ? polizas[existingPolIdx].nota || "" : ""),
                    // Archivos sin vigencia (Mapfre): no se inventan fechas; si la póliza ya existía, se conservan las suyas
                    inicioVigencia: item.sinVigencia
                        ? (existingPolIdx >= 0 ? (polizas[existingPolIdx].inicioVigencia || "") : "")
                        : (item.inicioVigencia || getTodayIsoLocal()),
                    finVigencia: item.sinVigencia
                        ? (existingPolIdx >= 0 ? (polizas[existingPolIdx].finVigencia || "") : "")
                        : (item.finVigencia || getTodayIsoLocal()),
                    bien: bienObj,
                    adjuntos: existingPolIdx >= 0 && Array.isArray(polizas[existingPolIdx].adjuntos) ? polizas[existingPolIdx].adjuntos : [],
                    noRenovacionAuto: existingPolIdx >= 0 ? Boolean(polizas[existingPolIdx].noRenovacionAuto) : false,
                    origen: existingPolIdx >= 0 ? (polizas[existingPolIdx].origen || "EXCEL") : "EXCEL",
                    historialPagos: existingPolIdx >= 0 && Array.isArray(polizas[existingPolIdx].historialPagos) ? polizas[existingPolIdx].historialPagos : []
                };

                const numIssueImp = getPolizaNumeroIssue(polizaObj);
                if (numIssueImp) polizasNumeroError.push(numeroPol);

                // Cobranza en efectivo (nuevo): conservar lo ya cargado o programar aviso al vencimiento
                const esEfectivoImp = normalizeSearchText(polizaObj.pago).includes("efectivo");
                if (existingPolIdx >= 0) {
                    const prev = polizas[existingPolIdx];
                    polizaObj.vencimientoEfectivo = esEfectivoImp ? (prev.vencimientoEfectivo || polizaObj.finVigencia) : "";
                    polizaObj.avisoCobranzaActivo = esEfectivoImp ? (prev.avisoCobranzaActivo !== false) : false;
                    polizaObj.notaCobranza = prev.notaCobranza || "";
                    // Lo cargado a mano en Ordoc no se pierde al reimportar la cartera
                    polizaObj.premios = Array.isArray(prev.premios) ? prev.premios : [];
                    polizaObj.etiquetas = Array.isArray(prev.etiquetas) ? prev.etiquetas : [];
                } else {
                    polizaObj.vencimientoEfectivo = esEfectivoImp ? polizaObj.finVigencia : "";
                    polizaObj.avisoCobranzaActivo = esEfectivoImp;
                    polizaObj.notaCobranza = "";
                }

                if (existingPolIdx >= 0) {
                    polizas[existingPolIdx] = polizaObj;
                    polizasActualizadas++;
                } else {
                    polizas.push(polizaObj);
                    polizasCreadas++;
                }
            });

            // Sincronizar datos del cliente en todas sus pólizas existentes por si una fila posterior completó datos
            const clientesMap = new Map(clientes.map(c => [c.id, c]));
            polizas = polizas.map(p => {
                const c = clientesMap.get(p.clienteId);
                if (!c) return p;
                return {
                    ...p,
                    clienteNombre: c.nombre,
                    clienteDni: c.dni,
                    clienteTelefono: c.telefono || p.clienteTelefono || "",
                    clienteMail: c.mail || p.clienteMail || "",
                    clienteDomicilio: c.domicilio || p.clienteDomicilio || "",
                    clienteNota: c.nota || p.clienteNota || ""
                };
            });

            DB.saveAllClientes(clientes);
            DB.saveAllPolizas(polizas);
            registrarActividad("IMPORTACION",
                `Se importó la cartera de ${compania}${file && file.name ? ` (archivo ${file.name})` : ""}: ` +
                `${polizasCreadas} póliza(s) nueva(s), ${polizasActualizadas} actualizada(s), ` +
                `${clientesCreados} asegurado(s) nuevo(s) y ${clientesActualizados} actualizado(s).`);

            closeModal("modal-masiva");
            document.getElementById("form-masiva").reset();
            populateClientesSelect();
            populateClienteEtiquetasFilter();
            renderCompanyFiltersAndSelects();
            renderPolizas();
            renderClientesPage();
            renderCompaniasWorkspace();
            syncSystemNotifications();
            renderInicioClosableNotices();

            alert(
                `Importación completada para ${compania}:\n` +
                `• Asegurados nuevos: ${clientesCreados} (${clientesActualizados} actualizados)\n` +
                `• Pólizas nuevas: ${polizasCreadas}\n` +
                `• Pólizas actualizadas: ${polizasActualizadas}` +
                notaFormato +
                (filasRepetidas > 0 ? `\n• Filas repetidas (certificados del mismo número) omitidas: ${filasRepetidas}` : "") +
                (polizasNumeroError.length > 0
                    ? `\n\n⚠ ${polizasNumeroError.length} póliza(s) con el número mal cargado. Se crearon igual con todos sus datos, pero quedaron marcadas como "N° mal cargado" en Pólizas:\n` +
                      polizasNumeroError.slice(0, 15).map(n => `   - ${n}`).join("\n") +
                      (polizasNumeroError.length > 15 ? `\n   …y ${polizasNumeroError.length - 15} más` : "")
                    : "")
            );
        } catch (err) {
            console.error(err);
            alert("No se pudo leer el archivo Excel. Verifique que sea un .xlsx o .xls válido.");
        }
    };

    reader.readAsArrayBuffer(file);
});

// Algunos portales (ej. San Cristóbal) exportan con la dimensión de la hoja mal declarada (A1:R4):
// la librería solo leería esas filas. Se recalcula el rango real a partir de las celdas existentes.
function fixWorksheetRange(worksheet) {
    try {
        let maxR = -1, maxC = -1, minR = Infinity, minC = Infinity;
        Object.keys(worksheet).forEach(key => {
            if (key[0] === "!") return;
            const addr = XLSX.utils.decode_cell(key);
            if (addr.r > maxR) maxR = addr.r;
            if (addr.c > maxC) maxC = addr.c;
            if (addr.r < minR) minR = addr.r;
            if (addr.c < minC) minC = addr.c;
        });
        if (maxR < 0) return;
        const declared = worksheet["!ref"] ? XLSX.utils.decode_range(worksheet["!ref"]) : null;
        const range = {
            s: { r: Math.min(0, minR), c: Math.min(0, minC) },
            e: { r: Math.max(maxR, declared ? declared.e.r : 0), c: Math.max(maxC, declared ? declared.e.c : 0) }
        };
        worksheet["!ref"] = XLSX.utils.encode_range(range);
    } catch (e) {
        console.warn("No se pudo recalcular el rango de la hoja", e);
    }
}

function extractSheetRowsAutoHeader(worksheet) {
    fixWorksheetRange(worksheet);
    const matrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });
    if (!Array.isArray(matrix) || matrix.length === 0) return [];

    const headerKeywords = [
        "nombre", "apellido", "dni", "cuit", "cuil", "documento",
        "poliza", "póliza", "nro poliza", "numero de poliza", "certificado",
        "domicilio", "direccion", "dirección", "telefono", "teléfono",
        "correo", "correo electronico", "correo electrónico", "mail", "email",
        "ramo", "riesgo", "marca", "modelo", "año", "anio", "ano",
        "patente", "dominio", "motor", "chasis", "cobertura",
        "asegurado", "cliente", "titular", "razon social", "vigencia", "vencimiento"
    ];

    let headerRowIndex = 0;
    let bestScore = -1;

    const scanLimit = Math.min(matrix.length, 15);
    for (let i = 0; i < scanLimit; i++) {
        const rowCells = matrix[i].map(c => normalizeSearchText(c)).filter(Boolean);
        if (rowCells.length === 0) continue;
        let score = 0;
        rowCells.forEach(cell => {
            if (headerKeywords.some(kw => cell === kw || cell.includes(kw))) {
                score++;
            }
        });
        if (score > bestScore) {
            bestScore = score;
            headerRowIndex = i;
        }
    }

    const rawHeaders = matrix[headerRowIndex].map((h, idx) => {
        const clean = String(h ?? "").trim();
        return clean || SPREADSHEET_TEMPLATE_COLUMNS[idx] || `Columna_${idx + 1}`;
    });

    const dataRows = [];
    for (let r = headerRowIndex + 1; r < matrix.length; r++) {
        const rowArr = matrix[r];
        const hasAnyValue = rowArr.some(v => String(v ?? "").trim() !== "");
        if (!hasAnyValue) continue;

        const obj = {};
        SPREADSHEET_TEMPLATE_COLUMNS.forEach(tplCol => {
            obj[tplCol] = "";
        });
        rawHeaders.forEach((h, idx) => {
            obj[h] = rowArr[idx] !== undefined ? rowArr[idx] : "";
        });
        // Columnas en su orden original (incluye encabezados repetidos, ej. Segurometal trae dos "Asegurado").
        // No enumerable: no cambia lo que ven los demás lectores.
        Object.defineProperty(obj, "__columnas", {
            value: rawHeaders.map((h, idx) => [h, rowArr[idx] !== undefined ? rowArr[idx] : ""]),
            enumerable: false
        });
        dataRows.push(obj);
    }

    return dataRows;
}

// Títulos que trae realmente el archivo (sin las columnas vacías que agrega la plantilla interna)
function encabezadosArchivo(row) {
    if (row && Array.isArray(row.__columnas)) return row.__columnas.map(([h]) => h);
    return Object.keys(row || {});
}

// ------------------------------------------------------------------
// FORMATO "PÓLIZAS EN CARTERA" DE LA HOLANDO SUDAMERICANA
// Columnas: Productor | Sección | Póliza | Endoso | Asegurado | Emisión |
//           Inicio Vigencia | Fin Vigencia | Estado | ... | Riesgo | Producto | Ubicación
// - Cada póliza aparece una vez por endoso/refacturación: se toma el último endoso.
// - Sección "3 - Automotores" → ramo sin el código.
// - Asegurado "5625514 - Barrilli Sociedad Anonima" → sin el número de cliente.
// - Riesgo "Volkswagen Volkswagen Amarok ..." → Marca "Volkswagen", Modelo "Amarok ...".
// ------------------------------------------------------------------
function holandoGet(row, header) {
    const target = normalizeSearchText(header);
    for (const [k, v] of Object.entries(row)) {
        if (normalizeSearchText(k) !== target) continue;
        const val = String(v ?? "").replace(/\s+/g, " ").trim();
        if (val) return val;
    }
    return "";
}

function esFormatoCarteraHolando(rows, compania) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(normalizeSearchText);
    const tiene = (k) => keys.includes(k);
    const base = tiene("poliza") && tiene("asegurado") && tiene("riesgo") &&
                 tiene("inicio vigencia") && tiene("fin vigencia");
    if (!base) return false;
    return (tiene("seccion") && tiene("endoso")) || normalizeSearchText(compania).includes("holando");
}

// "3 - Automotores" → "Automotores"; "5625514 - Barrilli S.A." → "Barrilli S.A."
function quitarCodigoInicial(txt) {
    return String(txt || "").replace(/^\s*\d+\s*-\s*/, "").replace(/\s+/g, " ").trim();
}

// Si la marca viene repetida ("Toyota Toyota Etios ...") se toma una sola vez.
// Contempla marcas de más de una palabra ("Mercedes Benz Mercedes Benz Sprinter").
function separarMarcaModeloHolando(riesgo) {
    const palabras = String(riesgo || "").replace(/\s+/g, " ").trim().split(" ").filter(Boolean);
    if (!palabras.length) return { marca: "", modelo: "" };
    const igual = (a, b) => normalizeSearchText(a) === normalizeSearchText(b);
    for (let k = Math.min(3, Math.floor(palabras.length / 2)); k >= 1; k--) {
        const primera = palabras.slice(0, k);
        const siguiente = palabras.slice(k, 2 * k);
        if (primera.every((w, i) => igual(w, siguiente[i]))) {
            return { marca: primera.join(" "), modelo: palabras.slice(2 * k).join(" ") };
        }
    }
    return { marca: palabras[0], modelo: palabras.slice(1).join(" ") };
}

function esNombreDeEmpresa(nombre) {
    const sueltos = normalizeSearchText(nombre).replace(/\./g, " ").split(/[\s,]+/).filter(Boolean);
    // Letras sueltas seguidas se juntan: "S A S" → "sas", "S R L" → "srl" ("MAC-CAM S. A. S.", "SANATORIO BRITANICO S A")
    const tokens = [];
    sueltos.forEach((t, i) => {
        if (t.length === 1 && i > 0 && sueltos[i - 1].length === 1 && tokens.length) tokens[tokens.length - 1] += t;
        else tokens.push(t);
    });
    normalizeSearchText(nombre).replace(/\./g, "").split(/[\s,]+/).filter(Boolean).forEach(t => tokens.push(t));
    const marcas = ["sa", "srl", "sas", "sca", "sh", "sociedad", "anonima", "cooperativa", "coop",
                    "asociacion", "consorcio", "fundacion", "grupo", "ltda", "cia", "compania",
                    "hnos", "hermanos", "secc"]; // "SCATOLARO HNOS. S.H.", "MAGNO LOG S. CAP I SECC IV"
    return tokens.some(t => marcas.includes(t));
}

function parseCarteraHolando(rows, compania, pagoDefault) {
    // 1) Quedarse con el último endoso de cada póliza
    const porPoliza = new Map();
    rows.forEach(row => {
        const numero = holandoGet(row, "Póliza");
        const asegurado = holandoGet(row, "Asegurado");
        if (!numero || !asegurado) return;
        const endoso = Number(holandoGet(row, "Endoso")) || 0;
        const inicio = parseExcelDateToIso(holandoGet(row, "Inicio Vigencia"));
        const prev = porPoliza.get(numero);
        if (!prev || endoso > prev.endoso || (endoso === prev.endoso && inicio > prev.inicio)) {
            porPoliza.set(numero, { row, endoso, inicio });
        }
    });

    // 2) Pasar cada póliza a la estructura estándar de importación
    return Array.from(porPoliza.entries()).map(([numero, { row }]) => {
        const nombreArchivo = quitarCodigoInicial(holandoGet(row, "Asegurado"));
        const tipoCliente = esNombreDeEmpresa(nombreArchivo) ? "EMPRESA" : "PERSONA";

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo.toUpperCase();
        if (tipoCliente === "PERSONA") {
            const partes = nombreArchivo.split(" ");
            apellido = partes[0].toUpperCase();
            primerNombre = partes.slice(1).join(" ").toUpperCase();
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const ramo = mapExcelRamo(quitarCodigoInicial(holandoGet(row, "Sección")), "", "", "", "");
        const esVehiculo = ["Automotor", "Motovehículo", "Flota"].includes(ramo);
        const esInmueble = ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo);

        const estadoRaw = normalizeSearchText(holandoGet(row, "Estado"));
        const anulada = /anul|cancel|baja/.test(estadoRaw);

        const riesgo = holandoGet(row, "Riesgo");
        const ubicacion = holandoGet(row, "Ubicación");
        const { marca, modelo } = esVehiculo ? separarMarcaModeloHolando(riesgo) : { marca: "", modelo: "" };

        return {
            compania,
            tipoCliente,
            apellido,
            primerNombre,
            dni: "",
            nombreAsegurado,
            mail: "",
            telefono: "",
            domicilio: "",
            numeroPoliza: numero,
            ramo,
            esVehiculo,
            esInmueble,
            marca,
            modelo,
            anio: "",
            patente: "",
            motor: "",
            chasis: "",
            cobertura: "",
            rubro: "",
            domicilioRiesgo: esVehiculo ? "" : (
                ubicacion && !normalizeSearchText(riesgo).includes(normalizeSearchText(ubicacion))
                    ? [riesgo, ubicacion].filter(Boolean).join(", ")
                    : riesgo
            ),
            detalleRiesgo: esVehiculo || esInmueble ? "" : riesgo,
            nota: "",
            pago: pagoDefault,
            inicioVigencia: parseExcelDateToIso(holandoGet(row, "Inicio Vigencia")) || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(holandoGet(row, "Fin Vigencia")) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${holandoGet(row, "Estado")} en La Holando` : "",
            fechaAnulacion: ""
        };
    });
}

// ------------------------------------------------------------------
// FORMATO "CARTERA VIGENTE" DE MAPFRE (cartera_vigente_al_DD_MM_AAAA_PAS_XXXXX.xlsx)
// Títulos arriba y encabezados en la fila 7: PRODUCTOR | SECCIÓN | PÓLIZA | TIPO FACT. | ... |
// FECHA VIG. | FORMA DE COBRO | ... | TOMADOR | DOMICILIO | LOCALIDAD | COD. POSTAL | TELÉFONO | ... | NRO. DOCUMENTO
// - SECCIÓN = ramo. FECHA VIG. es el próximo vencimiento: NO se carga vigencia.
// - FORMA DE COBRO: TC = Tarjeta de crédito, DD = Débito automático (CBU).
// - TOMADOR "GARCIA ANGEL RAUL" → "GARCIA, ANGEL RAUL". Domicilio = DOMICILIO + LOCALIDAD.
// ------------------------------------------------------------------
function mapfreClave(k) {
    return normalizeSearchText(k).replace(/[^a-z0-9]+/g, " ").trim();
}

// Devuelve el primer valor con dato (la plantilla interna agrega columnas vacías con nombres parecidos)
function mapfreGet(row, ...nombres) {
    const buscadas = nombres.map(mapfreClave);
    for (const [k, v] of Object.entries(row)) {
        if (!buscadas.includes(mapfreClave(k))) continue;
        const val = String(v ?? "").replace(/\s+/g, " ").trim();
        if (val && !/^(none|null|undefined)$/i.test(val)) return val;
    }
    return "";
}

function esFormatoCarteraMapfre(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return keys.includes("tomador") && keys.includes("forma de cobro") &&
           keys.includes("seccion") && keys.includes("poliza");
}

function mapFormaCobroMapfre(raw, pagoDefault) {
    const f = normalizeSearchText(raw).replace(/[^a-z]/g, "");
    if (f === "tc" || f.includes("tarjeta")) return "Tarjeta de crédito";
    if (f === "dd" || f.includes("debito") || f.includes("cbu")) return "Débito automático (CBU)";
    if (f === "ef" || f.includes("efectivo") || f.includes("cupon")) return "Efectivo";
    return pagoDefault;
}

function normalizeMapfreRow(row, compania, pagoDefault) {
    const tomador = mapfreGet(row, "tomador").toUpperCase();
    const { dni, esEmpresa: esCuitEmpresa } = interpretarDocumentoCliente(
        mapfreGet(row, "nro documento", "numero documento", "documento"), tomador
    );
    const esEmpresa = esCuitEmpresa || esNombreDeEmpresa(tomador);

    let apellido = "";
    let primerNombre = "";
    let nombreAsegurado = tomador;
    if (!esEmpresa && tomador) {
        const partes = tomador.split(" ");
        apellido = partes[0];
        primerNombre = partes.slice(1).join(" ");
        nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
    }

    const domicilio = [mapfreGet(row, "domicilio"), mapfreGet(row, "localidad")].filter(Boolean).join(", ");
    const ramo = mapExcelRamo(mapfreGet(row, "seccion"), "", "", "", "");

    return {
        compania,
        tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
        apellido,
        primerNombre,
        dni,
        nombreAsegurado,
        mail: "",
        telefono: mapfreGet(row, "telefono"),
        domicilio,
        numeroPoliza: mapfreGet(row, "poliza").replace(/\.0+$/, ""),
        ramo,
        esVehiculo: ["Automotor", "Motovehículo", "Flota"].includes(ramo),
        esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
        marca: "", modelo: "", anio: "", patente: "", motor: "", chasis: "",
        cobertura: "", rubro: "", domicilioRiesgo: "", detalleRiesgo: "",
        nota: "",
        pago: mapFormaCobroMapfre(mapfreGet(row, "forma de cobro"), pagoDefault),
        sinVigencia: true,
        inicioVigencia: "",
        finVigencia: ""
    };
}

// ------------------------------------------------------------------
// FORMATO "ExportWWPOLINDI" DE SEGUROMETAL (.xls)
// Columnas: Rama | Póliza | Supl. | Asegurado | Asegurado | F.Emisión | Vig. desde | Vig. hasta | Estado | ...
//           | Póliza Anterior | Póliza Posterior
// Se toman: Rama (ramo), Póliza, Asegurado, Vig. desde y Vig. hasta.
// "Asegurado" viene dos veces (número de cliente y nombre): se usa la que tiene el nombre.
// Si una póliza aparece varias veces (suplementos), se toma el último suplemento.
// ------------------------------------------------------------------
function segurometalValores(row, nombre) {
    const buscada = mapfreClave(nombre);
    const columnas = Array.isArray(row.__columnas) ? row.__columnas : Object.entries(row);
    return columnas
        .filter(([k]) => mapfreClave(k) === buscada)
        .map(([, v]) => String(v ?? "").replace(/\s+/g, " ").trim())
        .filter(v => v && !/^(none|null|undefined)$/i.test(v));
}

function esFormatoCarteraSegurometal(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return ["rama", "poliza", "asegurado", "vig desde", "vig hasta"].every(k => keys.includes(k));
}

function nombreAseguradoSegurometal(row) {
    const candidatos = segurometalValores(row, "asegurado")
        .map(v => quitarCodigoInicial(v))
        .filter(v => /[a-zñáéíóú]/i.test(v) && !/^[a-z]?\d[\d.\-\/ ]*$/i.test(v));
    return candidatos.sort((a, b) => b.length - a.length)[0] || "";
}

function ramoSegurometal(rawRama) {
    const sinCodigo = quitarCodigoInicial(rawRama);
    if (!sinCodigo) return "";
    if (/^\d+$/.test(sinCodigo)) return `Ramo ${sinCodigo}`;
    return mapExcelRamo(sinCodigo, "", "", "", "");
}

function parseCarteraSegurometal(rows, compania, pagoDefault) {
    // 1) Una póliza por número: la del último suplemento (o la de vigencia más nueva)
    const porPoliza = new Map();
    rows.forEach(row => {
        const numero = (segurometalValores(row, "poliza")[0] || "").replace(/\.0+$/, "");
        if (!numero || !nombreAseguradoSegurometal(row)) return;
        const supl = Number(segurometalValores(row, "supl")[0]) || 0;
        const desde = parseExcelDateToIso(segurometalValores(row, "vig desde")[0]);
        const prev = porPoliza.get(numero);
        if (!prev || supl > prev.supl || (supl === prev.supl && desde > prev.desde)) {
            porPoliza.set(numero, { row, supl, desde });
        }
    });

    // 2) Estructura estándar de importación
    return Array.from(porPoliza.entries()).map(([numero, { row }]) => {
        const nombreArchivo = nombreAseguradoSegurometal(row).toUpperCase();
        const esEmpresa = esNombreDeEmpresa(nombreArchivo);

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            if (nombreArchivo.includes(",")) {
                const i = nombreArchivo.indexOf(",");
                apellido = nombreArchivo.slice(0, i).trim();
                primerNombre = nombreArchivo.slice(i + 1).trim();
            } else {
                const partes = nombreArchivo.split(" ");
                apellido = partes[0];
                primerNombre = partes.slice(1).join(" ");
            }
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const ramo = ramoSegurometal(segurometalValores(row, "rama")[0]);
        const estadoTxt = segurometalValores(row, "estado")[0] || "";
        const anulada = /anul|cancel|baja/.test(normalizeSearchText(estadoTxt));

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni: "",
            nombreAsegurado,
            mail: "", telefono: "", domicilio: "",
            numeroPoliza: numero,
            ramo,
            esVehiculo: ["Automotor", "Motovehículo", "Flota"].includes(ramo),
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
            marca: "", modelo: "", anio: "", patente: "", motor: "", chasis: "",
            cobertura: "", rubro: "", domicilioRiesgo: "", detalleRiesgo: "",
            nota: "",
            pago: pagoDefault,
            inicioVigencia: parseExcelDateToIso(segurometalValores(row, "vig desde")[0]) || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(segurometalValores(row, "vig hasta")[0]) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${estadoTxt} en Segurometal` : "",
            fechaAnulacion: ""
        };
    });
}

// ------------------------------------------------------------------
// LECTURA DE ARCHIVOS .CSV EN LA CARGA MASIVA
// ------------------------------------------------------------------
// La carga masiva también acepta .csv (el HTML solo ofrecía .xlsx / .xls)
(function habilitarCsvEnCargaMasiva() {
    const inp = document.getElementById("masiva-file");
    // .agente / .txt: cartera de Allianz ("TXT.AGENTE")
    if (inp) inp.setAttribute("accept", ".xlsx, .xls, .csv, .txt, .agente");
})();

function esArchivoCsv(file, bytes) {
    if (/\.(csv|txt|agente)$/i.test(file && file.name ? file.name : "")) return true;
    // Sin extensión clara: si no es un .xlsx (ZIP "PK") ni un .xls (OLE D0 CF), se trata como texto
    if (!bytes || bytes.length < 4) return false;
    const esZip = bytes[0] === 0x50 && bytes[1] === 0x4B;
    const esOle = bytes[0] === 0xD0 && bytes[1] === 0xCF;
    const esHtml = /^\s*</.test(String.fromCharCode(...bytes.slice(0, 64)));
    return !esZip && !esOle && !esHtml;
}

function decodificarTextoArchivo(bytes) {
    try {
        return new TextDecoder("utf-8", { fatal: true }).decode(bytes).replace(/^﻿/, "");
    } catch {
        // Exportaciones de sistemas de compañías: acentos en codificación Windows (Latin-1)
        return new TextDecoder("windows-1252").decode(bytes);
    }
}

function parsearCsv(texto) {
    const lineas = texto.split(/\r\n|\n|\r/);
    // Separador: el que más aparece en las primeras líneas con contenido
    const muestra = lineas.filter(l => l.trim()).slice(0, 10).join("\n");
    const separador = [";", ",", "\t", "|"]
        .map(s => [s, muestra.split(s).length])
        .sort((a, b) => b[1] - a[1])[0][0];

    const filas = [];
    let fila = [];
    let campo = "";
    let entreComillas = false;
    for (let i = 0; i < texto.length; i++) {
        const ch = texto[i];
        if (entreComillas) {
            if (ch === '"' && texto[i + 1] === '"') { campo += '"'; i++; }
            else if (ch === '"') entreComillas = false;
            else campo += ch;
        } else if (ch === '"' && campo === "") {
            entreComillas = true;
        } else if (ch === separador) {
            fila.push(campo); campo = "";
        } else if (ch === "\n" || ch === "\r") {
            if (ch === "\r" && texto[i + 1] === "\n") i++;
            fila.push(campo); filas.push(fila); fila = []; campo = "";
        } else {
            campo += ch;
        }
    }
    if (campo !== "" || fila.length) { fila.push(campo); filas.push(fila); }
    return filas.map(f => f.map(c => c.trim()));
}

// Allianz (TXT.AGENTE): el encabezado trae "Doc del tomador" y "Nombre del tomador" pero los datos no,
// así que desde la 8.ª columna todo queda corrido. Si todas las filas tienen 2 columnas menos, se sacan esos títulos.
function corregirEncabezadoAllianz(matriz) {
    if (!Array.isArray(matriz) || matriz.length < 2) return matriz;
    const iHead = matriz.findIndex(f => f.some(c => /^doc del tomador$/i.test(c)) && f.some(c => /^nombre del tomador$/i.test(c)));
    if (iHead < 0) return matriz;
    const head = matriz[iHead];
    const datos = matriz.slice(iHead + 1).filter(f => f.some(c => c !== ""));
    if (!datos.length || !datos.every(f => f.length === head.length - 2)) return matriz;
    const nuevoHead = head.filter(c => !/^(doc|nombre) del tomador$/i.test(c));
    return [...matriz.slice(0, iHead), nuevoHead, ...matriz.slice(iHead + 1)];
}

// Arma un libro de Excel con todas las celdas como texto (así "05/06/2026" no se convierte en 6 de mayo)
function leerCsvComoWorkbook(bytes) {
    const matriz = corregirEncabezadoAllianz(parsearCsv(decodificarTextoArchivo(bytes)));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(matriz), "CSV");
    return wb;
}

// ------------------------------------------------------------------
// FORMATO "CARTERA COMPLETA" DE BBVA SEGUROS (.csv separado por ";")
// Se toman: Descripción Rama (ramo), Póliza, Inicio/Fin Vigencia, Nombre completo
// ("APELLIDO NOMBRE | CUIL20404023315"), CUIL (→ DNI: sin los dos primeros dígitos ni el último)
// y Medio de Pago (Banco Cuenta Corriente = CBU).
// ------------------------------------------------------------------
function esFormatoCarteraBbva(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return ["descripcion rama", "poliza", "nombre completo", "inicio vigencia", "fin vigencia"].every(k => keys.includes(k));
}

// Ramo de la descripción de BBVA: se usa el ramo del sistema si coincide; si no, la descripción tal cual
function ramoDesdeDescripcionBbva(desc) {
    const t = ` ${normalizeSearchText(desc).replace(/[^a-z0-9]+/g, " ")} `;
    if (!t.trim()) return "";
    if (/ moto/.test(t)) return "Motovehículo";
    if (/ (automotor|automotores|autos?|vehiculos?) /.test(t)) return "Automotor";
    if (/ (combinado|hogar|vivienda)/.test(t)) return "Combinado familiar";
    if (/ (integral de comercio|comercio) /.test(t)) return "Integral de comercio";
    if (/ incendio/.test(t)) return "Incendio";
    if (/ accidentes? personales /.test(t)) return "Accidentes personales";
    if (/ (vida obligatorio|seguro colectivo de vida obligatorio) /.test(t)) return "Vida Obligatorio";
    if (/ vida /.test(t)) return "Seguro de vida";
    if (/ robo /.test(t)) return "Robo";
    if (/ responsabilidad civil /.test(t)) return "Responsabilidad Civil";
    if (/ (tecnico|seguro tecnico) /.test(t)) return "Seguro técnico";
    // "RIESGOS VARIOS" → "Riesgos varios"
    const limpio = String(desc).replace(/\s+/g, " ").trim().toLowerCase();
    return limpio.charAt(0).toUpperCase() + limpio.slice(1);
}

function mapMedioPagoBbva(raw, pagoDefault) {
    const t = normalizeSearchText(raw);
    if (!t) return pagoDefault;
    if (t.includes("tarjeta") || /\b(visa|master|amex|naranja|cabal)\b/.test(t)) return "Tarjeta de crédito";
    if (t.includes("banco") || t.includes("cuenta") || t.includes("cbu") || t.includes("debito")) return "Débito automático (CBU)";
    if (t.includes("efectivo") || t.includes("cupon") || t.includes("pago facil") || t.includes("rapipago")) return "Efectivo";
    return pagoDefault;
}

function parseCarteraBbva(rows, compania, pagoDefault) {
    const get = (row, nombre) => segurometalValores(row, nombre)[0] || "";

    // 1) Una póliza por número: la del último suplemento (o la de vigencia más nueva)
    const porPoliza = new Map();
    rows.forEach(row => {
        const numero = get(row, "poliza").replace(/\.0+$/, "");
        if (!numero || !get(row, "nombre completo")) return;
        const supl = Number(get(row, "suplemento")) || 0;
        const inicio = parseExcelDateToIso(get(row, "inicio vigencia"));
        const prev = porPoliza.get(numero);
        if (!prev || supl > prev.supl || (supl === prev.supl && inicio > prev.inicio)) {
            porPoliza.set(numero, { row, supl, inicio });
        }
    });

    // 2) Estructura estándar de importación
    return Array.from(porPoliza.entries()).map(([numero, { row }]) => {
        // "CAPOZUCCA AGUSTIN IGNACIO | CUIL20404023315" → "CAPOZUCCA AGUSTIN IGNACIO"
        const nombreArchivo = get(row, "nombre completo").split("|")[0].replace(/\s+/g, " ").trim().toUpperCase();
        const tipoPersona = normalizeSearchText(get(row, "tipo persona"));
        const docRaw = get(row, "cuil") || get(row, "nro documento");
        const doc = interpretarDocumentoCliente(docRaw, nombreArchivo);
        const esEmpresa = tipoPersona.startsWith("jur") || (!tipoPersona.startsWith("fis") && (doc.esEmpresa || esNombreDeEmpresa(nombreArchivo)));
        // Persona: el CUIL de 11 dígitos queda como DNI (sin los 2 primeros ni el último). Empresa: CUIT con guiones.
        const digitos = String(docRaw).replace(/\D/g, "");
        const dni = esEmpresa
            ? (digitos.length === 11 ? `${digitos.slice(0, 2)}-${digitos.slice(2, 10)}-${digitos.slice(10)}` : digitos)
            : (digitos.length === 11 ? digitos.slice(2, 10).replace(/^0+/, "") : doc.dni);

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            if (nombreArchivo.includes(",")) {
                const i = nombreArchivo.indexOf(",");
                apellido = nombreArchivo.slice(0, i).trim();
                primerNombre = nombreArchivo.slice(i + 1).trim();
            } else {
                const partes = nombreArchivo.split(" ");
                apellido = partes[0];
                primerNombre = partes.slice(1).join(" ");
            }
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const ramo = ramoDesdeDescripcionBbva(get(row, "descripcion rama"));
        const estadoTxt = get(row, "descripcion");
        const anulada = /anul|cancel|baja/.test(normalizeSearchText(estadoTxt));
        const fechaAnul = parseExcelDateToIso(get(row, "inicio vigencia anulacion"));

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni,
            nombreAsegurado,
            mail: "", telefono: "", domicilio: "",
            numeroPoliza: numero,
            ramo,
            esVehiculo: ["Automotor", "Motovehículo", "Flota"].includes(ramo),
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
            marca: "", modelo: "", anio: "", patente: "", motor: "", chasis: "",
            cobertura: "", rubro: "", domicilioRiesgo: "",
            // Qué cubre (ej. "TECNOLOGIA PORTATIL"), para que se vea en el detalle del riesgo
            detalleRiesgo: get(row, "descripcion plan"),
            nota: "",
            pago: mapMedioPagoBbva(get(row, "medio de pago"), pagoDefault),
            inicioVigencia: parseExcelDateToIso(get(row, "inicio vigencia")) || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(get(row, "fin vigencia")) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${estadoTxt} en BBVA Seguros` : "",
            // BBVA usa 01/01/1000 cuando no hay anulación
            fechaAnulacion: anulada && fechaAnul && fechaAnul >= "1900" ? fechaAnul : ""
        };
    });
}

// ------------------------------------------------------------------
// FORMATO "reportConsultaPoliza" DE RÍO URUGUAY SEGUROS (.xls)
// Columnas: Póliza ("8-30476:0" = ramo-número:endoso) | Socio ("1341822 - CERCOS MARIANO") |
//           Productor / Operador | Estado | Inicio Vigencia | Fin Vigencia | Cuotas | Descripción
// Se toma solo el número de póliza (sin ramo ni endoso); el ramo sale del código antes del guion.
// ------------------------------------------------------------------
const RIO_URUGUAY_RAMOS = {
    "2": "Transporte",
    "4": "Automotor",
    "7": "Responsabilidad Civil",      // "RC Comprensiva"
    "8": "Casco - Embarcaciones",
    "12": "Accidentes personales",
    "18": "Vida Colectivo",            // "Convenio Mercantil - Muerte"
    "20": "Motovehículo",
    "21": "Caución",                   // "Garantía de adjudicación..."
    "26": "Seguro de vida"             // "Temporario a 1 año - Muerte"
};

function partirPolizaRioUruguay(raw) {
    const m = String(raw || "").replace(/\s+/g, "").match(/^(\d+)-(\d+)(?::(\d+))?$/);
    return m ? { ramoCod: m[1], numero: m[2], endoso: Number(m[3] || 0) } : null;
}

function esFormatoCarteraRioUruguay(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    if (!["poliza", "socio", "inicio vigencia", "fin vigencia"].every(k => keys.includes(k))) return false;
    // Confirmación: los números vienen como "ramo-número:endoso"
    return rows.slice(0, 5).some(r => segurometalValores(r, "poliza").some(v => partirPolizaRioUruguay(v)));
}

// "DAL MOLIN ETELVINA ROSA" → apellido "DAL MOLIN"; "CERCOS MARIANO" → apellido "CERCOS"
function separarApellidoNombre(nombreCompleto) {
    const partes = String(nombreCompleto || "").replace(/\s+/g, " ").trim().split(" ").filter(Boolean);
    const particulas = ["DE", "DEL", "DELLA", "DAL", "DALLA", "DA", "DI", "LA", "LAS", "LOS", "VAN", "VON", "MC", "MAC", "SAN"];
    let n = 1;
    while (n < partes.length - 1 && particulas.includes(partes[n - 1].toUpperCase())) n++;
    return { apellido: partes.slice(0, n).join(" "), nombre: partes.slice(n).join(" ") };
}

function parseCarteraRioUruguay(rows, compania, pagoDefault) {
    const get = (row, nombre) => segurometalValores(row, nombre)[0] || "";

    // 1) Una póliza por ramo + número: la del último endoso
    const porPoliza = new Map();
    rows.forEach(row => {
        const pol = partirPolizaRioUruguay(get(row, "poliza"));
        if (!pol || !get(row, "socio")) return;
        const clave = `${pol.ramoCod}-${pol.numero}`;
        const prev = porPoliza.get(clave);
        if (!prev || pol.endoso > prev.pol.endoso) porPoliza.set(clave, { row, pol });
    });

    // 2) Estructura estándar de importación
    return Array.from(porPoliza.values()).map(({ row, pol }) => {
        const nombreArchivo = quitarCodigoInicial(get(row, "socio")).toUpperCase();
        const esEmpresa = esNombreDeEmpresa(nombreArchivo);

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            const sep = separarApellidoNombre(nombreArchivo);
            apellido = sep.apellido;
            primerNombre = sep.nombre;
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const ramo = RIO_URUGUAY_RAMOS[pol.ramoCod] || `Ramo ${pol.ramoCod}`;
        const estadoTxt = get(row, "estado");
        const anulada = /anul|cancel|baja/.test(normalizeSearchText(estadoTxt));

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni: "",
            nombreAsegurado,
            mail: "", telefono: "", domicilio: "",
            numeroPoliza: pol.numero,
            ramo,
            esVehiculo: ["Automotor", "Motovehículo", "Flota"].includes(ramo),
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
            marca: "", modelo: "", anio: "", patente: "", motor: "", chasis: "",
            cobertura: "", rubro: "", domicilioRiesgo: "",
            // Descripción del bien/riesgo tal como la trae Río Uruguay (vehículo y patente, embarcación, etc.)
            detalleRiesgo: get(row, "descripcion"),
            nota: "",
            pago: pagoDefault,
            inicioVigencia: parseExcelDateToIso(get(row, "inicio vigencia")) || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(get(row, "fin vigencia")) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${estadoTxt} en Río Uruguay` : "",
            fechaAnulacion: ""
        };
    });
}

// ------------------------------------------------------------------
// FORMATO "TXT.AGENTE" DE ALLIANZ (texto separado por comas)
// Se toman: Seccion ("004  Automotores" → ramo), Poliza, Nombre del asegurado ("APELLIDO, NOMBRE"),
// Fecha desde vigencia (inicio), Fecha Vto Poliza (fin, vencimiento anual), Forma de Cobro
// (TC = tarjeta, CU = CBU) y Numero de documento (DNI).
// Cada póliza aparece una vez por endoso (refacturación mensual): datos del último endoso,
// inicio = el "Desde" más antiguo de la póliza (el del endoso 0).
// ------------------------------------------------------------------
function esFormatoCarteraAllianz(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return ["seccion", "poliza", "endoso", "nombre del asegurado", "fecha desde vigencia", "fecha vto poliza"]
        .every(k => keys.includes(k));
}

function mapFormaCobroAllianz(raw, pagoDefault) {
    const f = normalizeSearchText(raw).replace(/[^a-z]/g, "");
    if (f === "tc" || f.includes("tarjeta")) return "Tarjeta de crédito";
    if (f === "cu" || f.includes("cbu") || f.includes("debito")) return "Débito automático (CBU)";
    return pagoDefault;
}

function parseCarteraAllianz(rows, compania, pagoDefault) {
    const get = (row, nombre) => segurometalValores(row, nombre)[0] || "";

    // 1) Agrupar por póliza: último endoso para los datos, "Desde" más antiguo para el inicio
    const porPoliza = new Map();
    rows.forEach(row => {
        const numero = get(row, "poliza").replace(/\.0+$/, "");
        if (!numero || !get(row, "nombre del asegurado")) return;
        const endoso = Number(get(row, "endoso")) || 0;
        const desde = parseExcelDateToIso(get(row, "fecha desde vigencia"));
        const prev = porPoliza.get(numero);
        if (!prev) {
            porPoliza.set(numero, { row, endoso, desdeMin: desde });
            return;
        }
        if (desde && (!prev.desdeMin || desde < prev.desdeMin)) prev.desdeMin = desde;
        if (endoso > prev.endoso) { prev.row = row; prev.endoso = endoso; }
    });

    // 2) Estructura estándar de importación
    return Array.from(porPoliza.entries()).map(([numero, { row, desdeMin }]) => {
        const nombreArchivo = get(row, "nombre del asegurado").replace(/\s+/g, " ").toUpperCase();
        const docRaw = get(row, "numero de documento");
        const doc = interpretarDocumentoCliente(docRaw, nombreArchivo);
        const esEmpresa = doc.esEmpresa || esNombreDeEmpresa(nombreArchivo);

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            if (nombreArchivo.includes(",")) {
                const i = nombreArchivo.indexOf(",");
                apellido = nombreArchivo.slice(0, i).trim();
                primerNombre = nombreArchivo.slice(i + 1).trim();
            } else {
                const sep = separarApellidoNombre(nombreArchivo);
                apellido = sep.apellido;
                primerNombre = sep.nombre;
            }
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        // "004  Automotores" → "Automotores" → ramo del sistema
        const ramo = ramoDesdeDescripcionBbva(get(row, "seccion").replace(/^\s*\d+\s*-?\s*/, ""));
        const estadoTxt = get(row, "estado");
        const anulada = /anul|cancel|baja/.test(normalizeSearchText(estadoTxt));

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni: doc.dni,
            nombreAsegurado,
            mail: "", telefono: "", domicilio: "",
            numeroPoliza: numero,
            ramo,
            esVehiculo: ["Automotor", "Motovehículo", "Flota"].includes(ramo),
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
            marca: "", modelo: "", anio: "", patente: "", motor: "", chasis: "",
            cobertura: "", rubro: "", domicilioRiesgo: "", detalleRiesgo: "",
            nota: "",
            pago: mapFormaCobroAllianz(get(row, "forma de cobro"), pagoDefault),
            inicioVigencia: desdeMin || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(get(row, "fecha vto poliza")) ||
                         parseExcelDateToIso(get(row, "fecha hasta vigencia")) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${estadoTxt} en Allianz` : "",
            fechaAnulacion: ""
        };
    });
}

// ------------------------------------------------------------------
// FORMATO "Polizas_AAAA-MM-DD.xlsx" DE PREVINCA SEGUROS
// Columnas: Rama | Póliza ("P - 7700") | Tomador ("Palazon Carlos Alberto") | Vigencia desde | Vigencia hasta | Estado | Saldo
// Se toman: Rama (ramo), número de póliza (sin el prefijo "P - "), Tomador (APELLIDO, NOMBRE) y la vigencia.
// ------------------------------------------------------------------
function esFormatoCarteraPrevinca(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return ["rama", "poliza", "tomador", "vigencia desde", "vigencia hasta"].every(k => keys.includes(k));
}

function parseCarteraPrevinca(rows, compania, pagoDefault) {
    const get = (row, nombre) => segurometalValores(row, nombre)[0] || "";

    // Una póliza por número (si se repite, la de vigencia más nueva)
    const porPoliza = new Map();
    rows.forEach(row => {
        // "P - 7700" → "7700" (si no hay prefijo de letras, queda tal cual)
        const numero = get(row, "poliza").replace(/\.0+$/, "").replace(/^[A-Za-z]+\s*-\s*/, "").trim();
        if (!numero || !get(row, "tomador")) return;
        const desde = parseExcelDateToIso(get(row, "vigencia desde"));
        const prev = porPoliza.get(numero);
        if (!prev || desde > prev.desde) porPoliza.set(numero, { row, desde });
    });

    return Array.from(porPoliza.entries()).map(([numero, { row }]) => {
        const nombreArchivo = get(row, "tomador").replace(/\s+/g, " ").toUpperCase();
        const esEmpresa = esNombreDeEmpresa(nombreArchivo);

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            if (nombreArchivo.includes(",")) {
                const i = nombreArchivo.indexOf(",");
                apellido = nombreArchivo.slice(0, i).trim();
                primerNombre = nombreArchivo.slice(i + 1).trim();
            } else {
                const sep = separarApellidoNombre(nombreArchivo);
                apellido = sep.apellido;
                primerNombre = sep.nombre;
            }
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const ramo = ramoDesdeDescripcionBbva(get(row, "rama"));
        const estadoTxt = get(row, "estado");
        const anulada = /anul|cancel|baja/.test(normalizeSearchText(estadoTxt));

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni: "",
            nombreAsegurado,
            mail: "", telefono: "", domicilio: "",
            numeroPoliza: numero,
            ramo,
            esVehiculo: ["Automotor", "Motovehículo", "Flota"].includes(ramo),
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
            marca: "", modelo: "", anio: "", patente: "", motor: "", chasis: "",
            cobertura: "", rubro: "", domicilioRiesgo: "", detalleRiesgo: "",
            nota: "",
            pago: pagoDefault,
            inicioVigencia: parseExcelDateToIso(get(row, "vigencia desde")) || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(get(row, "vigencia hasta")) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${estadoTxt} en Previnca` : "",
            fechaAnulacion: ""
        };
    });
}

// ------------------------------------------------------------------
// FORMATO "Informe de Producción - Cartera Vigente" DE ZURICH (.txt separado por tabulaciones)
// Se toman: Producto (ramo), Poliza, Asegurado (APELLIDO, NOMBRE), Domicilio, Telefono,
// Fecha Desde / Fecha Hasta (vigencia), Marca, Modelo, Año, Patente, Motor, Chasis y Cobertura.
// Cada póliza aparece una vez por endoso (refacturación mensual) y, en flotas, una vez por vehículo (Item).
// ------------------------------------------------------------------
function esFormatoCarteraZurich(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return ["producto", "poliza", "asegurado", "fecha desde", "fecha hasta", "patente", "cobertura", "item"]
        .every(k => keys.includes(k));
}

// Producto "618 - COMB. FAMILIAR ESPECIAL" → ramo del sistema
function ramoZurich(producto, seccion, esFlota) {
    const sec = String(seccion || "").replace(/\D/g, "").replace(/^0+/, "");
    if (sec === "12") return "Granizo"; // productos agrícolas: "6% NO DED Tradicional", "GRANIZO FCIA 10%", "STD Standard"
    const desc = String(producto || "").replace(/^\s*\d+\s*-\s*/, "").trim();
    const t = ` ${normalizeSearchText(desc).replace(/[^a-z0-9]+/g, " ")} `;
    if (/ automotor/.test(t)) return esFlota ? "Flota" : "Automotor";
    if (/ (comb|combinado|hogar) /.test(t)) return "Combinado familiar";
    if (/ consorcio /.test(t)) return "Consorcio";
    if (/ (rc|responsabilidad civil) /.test(t)) return "Responsabilidad Civil";
    return ramoDesdeDescripcionBbva(desc);
}

function parseCarteraZurich(rows, compania, pagoDefault) {
    const get = (row, nombre) => segurometalValores(row, nombre)[0] || "";

    // 1) Agrupar por póliza: filas del último endoso (todos sus ítems) + rango total de vigencia
    const porPoliza = new Map();
    rows.forEach(row => {
        const numero = get(row, "poliza").replace(/\.0+$/, "");
        if (!numero || !get(row, "asegurado")) return;
        const endoso = Number(get(row, "endoso")) || 0;
        const desde = parseExcelDateToIso(get(row, "fecha desde"));
        const hasta = parseExcelDateToIso(get(row, "fecha hasta"));
        let p = porPoliza.get(numero);
        if (!p) { p = { endoso, filas: [], desdeMin: desde, hastaMax: hasta }; porPoliza.set(numero, p); }
        if (desde && (!p.desdeMin || desde < p.desdeMin)) p.desdeMin = desde;
        if (hasta && (!p.hastaMax || hasta > p.hastaMax)) p.hastaMax = hasta;
        if (endoso > p.endoso) { p.endoso = endoso; p.filas = []; }
        if (endoso === p.endoso) p.filas.push(row);
    });

    // 2) Estructura estándar de importación
    return Array.from(porPoliza.entries()).map(([numero, { filas, desdeMin, hastaMax }]) => {
        const vigentes = filas.filter(r => !/no vigente/i.test(get(r, "estado item")));
        const items = vigentes.length ? vigentes : filas;
        const row = items[0];

        const nombreArchivo = get(row, "asegurado").replace(/\s+/g, " ").toUpperCase();
        const esEmpresa = esNombreDeEmpresa(nombreArchivo) ||
            ["30", "33", "34"].includes(get(row, "cuit").replace(/\D/g, "").slice(0, 2));

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            const sep = separarApellidoNombre(nombreArchivo);
            apellido = sep.apellido;
            primerNombre = sep.nombre;
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const esFlota = /^s/i.test(get(row, "flota")) || items.length > 1;
        const producto = get(row, "producto");
        const ramo = ramoZurich(producto, get(row, "seccion"), esFlota);
        const esVehiculo = ["Automotor", "Motovehículo", "Flota"].includes(ramo);

        // Flota: el ERP guarda un vehículo por póliza; el resto queda listado en el detalle del riesgo
        const detalleFlota = esVehiculo && items.length > 1
            ? `Flota: ${items.length} vehículos — ` + items.map(r =>
                `${get(r, "marca")} ${get(r, "modelo")}${get(r, "patente") ? ` (${get(r, "patente")})` : ""}`.trim()
              ).join("; ")
            : "";
        const telefono = get(row, "telefono");

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni: "",
            nombreAsegurado,
            mail: "",
            telefono: /^0+$/.test(telefono) ? "" : telefono,
            domicilio: get(row, "domicilio").replace(/\s+/g, " "),
            numeroPoliza: numero,
            ramo,
            esVehiculo,
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio", "Consorcio"].includes(ramo),
            marca: esVehiculo ? get(row, "marca") : "",
            modelo: esVehiculo ? get(row, "modelo") : "",
            anio: esVehiculo ? get(row, "año") : "",
            patente: esVehiculo ? get(row, "patente") : "",
            motor: esVehiculo ? get(row, "motor") : "",
            chasis: esVehiculo ? get(row, "chasis") : "",
            cobertura: get(row, "cobertura"),
            rubro: "", domicilioRiesgo: "",
            // Fuera de autos, el nombre del producto queda como detalle (ej. "6% NO DED Tradicional")
            detalleRiesgo: detalleFlota || (esVehiculo ? "" : producto.replace(/^\s*\d+\s*-\s*/, "")),
            nota: "",
            pago: pagoDefault,
            inicioVigencia: desdeMin || getTodayIsoLocal(),
            finVigencia: hastaMax || getTodayIsoLocal()
        };
    });
}

// ------------------------------------------------------------------
// FORMATO "cartera vigente" DE PROVIDENCIA SEGUROS (.xlsx)
// Columnas: Póliza Nro | Estado | Rama | Productor | Tomador ("APELLIDO , NOMBRE") | Fecha emisión |
//           Vigencia desde | Vigencia hasta | Moneda | Prima | Premio | Saldo | Descripción
// En autos, Descripción = "MARCA-MODELO AÑO PATENTE" (ej. "FIAT-CRONOS 1.3 GSE DRIVE PACK PLUS L/23 2024 AF959FT").
// ------------------------------------------------------------------
function esFormatoCarteraProvidencia(rows) {
    if (!Array.isArray(rows) || !rows.length) return false;
    const keys = encabezadosArchivo(rows[0]).map(mapfreClave);
    return ["poliza nro", "rama", "tomador", "vigencia desde", "vigencia hasta", "descripcion"].every(k => keys.includes(k));
}

function parseDescripcionAutoProvidencia(desc) {
    const txt = String(desc || "").replace(/\s+/g, " ").trim();
    const out = { marca: "", modelo: "", anio: "", patente: "" };
    if (!txt) return out;
    const guion = txt.indexOf("-");
    out.marca = (guion > 0 ? txt.slice(0, guion) : txt.split(" ")[0]).trim();
    const tokens = (guion > 0 ? txt.slice(guion + 1) : txt.split(" ").slice(1).join(" ")).trim().split(" ").filter(Boolean);
    // Patente: último dato, con letras y números (AF959FT, FUO528)
    const ult = tokens[tokens.length - 1] || "";
    if (/^[A-Z0-9]{5,9}$/i.test(ult) && /\d/.test(ult) && /[A-Z]/i.test(ult)) out.patente = tokens.pop().toUpperCase();
    // Año: anteúltimo dato (19xx / 20xx)
    if (/^(19|20)\d{2}$/.test(tokens[tokens.length - 1] || "")) out.anio = tokens.pop();
    out.modelo = tokens.join(" ");
    return out;
}

function parseCarteraProvidencia(rows, compania, pagoDefault) {
    const get = (row, nombre) => segurometalValores(row, nombre)[0] || "";

    // Una póliza por número (si se repite, la de vigencia más nueva)
    const porPoliza = new Map();
    rows.forEach(row => {
        const numero = get(row, "poliza nro").replace(/\.0+$/, "");
        if (!numero || !get(row, "tomador")) return;
        const desde = parseExcelDateToIso(get(row, "vigencia desde"));
        const prev = porPoliza.get(numero);
        if (!prev || desde > prev.desde) porPoliza.set(numero, { row, desde });
    });

    return Array.from(porPoliza.entries()).map(([numero, { row }]) => {
        // "GREGORIO , JUAN CARLOS" → "GREGORIO, JUAN CARLOS"
        const nombreArchivo = get(row, "tomador").replace(/\s+/g, " ").replace(/\s*,\s*/g, ", ").toUpperCase().trim();
        const esEmpresa = esNombreDeEmpresa(nombreArchivo);

        let apellido = "";
        let primerNombre = "";
        let nombreAsegurado = nombreArchivo;
        if (!esEmpresa) {
            if (nombreArchivo.includes(",")) {
                const i = nombreArchivo.indexOf(",");
                apellido = nombreArchivo.slice(0, i).trim();
                primerNombre = nombreArchivo.slice(i + 1).trim();
            } else {
                const sep = separarApellidoNombre(nombreArchivo);
                apellido = sep.apellido;
                primerNombre = sep.nombre;
            }
            nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
        }

        const ramo = ramoDesdeDescripcionBbva(get(row, "rama"));
        const esVehiculo = ["Automotor", "Motovehículo", "Flota"].includes(ramo);
        const descripcion = get(row, "descripcion");
        const auto = esVehiculo ? parseDescripcionAutoProvidencia(descripcion) : { marca: "", modelo: "", anio: "", patente: "" };
        const estadoTxt = get(row, "estado");
        const anulada = /anul|cancel|baja/.test(normalizeSearchText(estadoTxt));

        return {
            compania,
            tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
            apellido,
            primerNombre,
            dni: "",
            nombreAsegurado,
            mail: "", telefono: "", domicilio: "",
            numeroPoliza: numero,
            ramo,
            esVehiculo,
            esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
            marca: auto.marca,
            modelo: auto.modelo,
            anio: auto.anio,
            patente: auto.patente,
            motor: "", chasis: "",
            cobertura: "", rubro: "", domicilioRiesgo: "",
            detalleRiesgo: esVehiculo ? "" : descripcion,
            nota: "",
            pago: pagoDefault,
            inicioVigencia: parseExcelDateToIso(get(row, "vigencia desde")) || getTodayIsoLocal(),
            finVigencia: parseExcelDateToIso(get(row, "vigencia hasta")) || getTodayIsoLocal(),
            anulada,
            motivoAnulacion: anulada ? `${estadoTxt} en Providencia` : "",
            fechaAnulacion: ""
        };
    });
}

// Extrae un documento real (DNI 7-8 dígitos o CUIT XX-XXXXXXXX-X / J30-XXXXXXXX-X)
// de la columna "Cliente" de los reportes. Devuelve "" si es un código interno
// (ej: "D0000032218226") o cualquier otra cosa que no sea un documento.
function extraerDocumentoDeCliente(rawVal) {
    const s = String(rawVal || "").trim();
    if (!s) return "";
    if (/^\d{7,8}$/.test(s)) return s;
    if (/^[A-Za-z]?\d{2}-\d{8}-\d$/.test(s)) return s;
    // Sancor: "D0000032218226" = letra D + 5 ceros + DNI (32218226)
    const mD = s.match(/^D0{5}(\d{7,8})$/i);
    if (mD) return mD[1];
    return "";
}

// ---------- Importación específica: cartera vigente de San Cristóbal ----------
// Columnas del portal: CLIENTE ("APELLIDO, NOMBRE"), DNI / CUIT, RAMO, PRODUCTO (cobertura),
// PATENTE, RIESGO (marca + modelo), N° DE PÓLIZA, FECHA INICIO/FIN VIGENCIA, ESTADO, MOTIVO DE CANCELACIÓN.
const MARCAS_MULTIPALABRA = ["CF MOTO", "MERCEDES BENZ", "ALFA ROMEO", "LAND ROVER", "GREAT WALL", "RAM TRUCKS", "MINI COOPER", "ROYAL ENFIELD", "HARLEY DAVIDSON", "ZONGSHEN MOTOS"];

function splitMarcaModelo(riesgo) {
    const txt = String(riesgo || "").replace(/\s+/g, " ").trim();
    if (!txt) return { marca: "", modelo: "" };
    const up = txt.toUpperCase();
    const multi = MARCAS_MULTIPALABRA.find(m => up === m || up.startsWith(m + " "));
    if (multi) return { marca: multi, modelo: txt.slice(multi.length).trim() };
    const idx = txt.indexOf(" ");
    return idx < 0 ? { marca: txt, modelo: "" } : { marca: txt.slice(0, idx), modelo: txt.slice(idx + 1).trim() };
}

// Documento de un cliente a partir de DNI o CUIT (texto o número).
// CUIT de empresa (30/33/34...) -> NN-NNNNNNNN-N, empresa. CUIT de persona (20/23/24/27...) -> se toma el DNI (8 dígitos del medio).
function interpretarDocumentoCliente(raw, nombre) {
    const digits = String(raw ?? "").replace(/\.0+$/, "").replace(/\D/g, "");
    const nombreEsEmpresa = /(^|\s)(s\.?a\.?|s\.?r\.?l\.?|s\.?a\.?s\.?|s\.?c\.?a\.?)(\s|$)|empresa|sociedad|transport|comercio|consorcio|cooperativa|asociacion|fundacion/i.test(nombre || "");
    if (digits.length === 11) {
        const pref = digits.slice(0, 2);
        const esCuitEmpresa = ["30", "33", "34"].includes(pref) || nombreEsEmpresa;
        if (esCuitEmpresa) return { dni: `${digits.slice(0, 2)}-${digits.slice(2, 10)}-${digits.slice(10)}`, esEmpresa: true };
        return { dni: digits.slice(2, 10).replace(/^0+/, ""), esEmpresa: false };
    }
    return { dni: digits, esEmpresa: nombreEsEmpresa };
}

function esFilaCarteraSanCristobal(row) {
    const keys = Object.keys(row).map(k => normalizeSearchText(k).replace(/[^a-z0-9 ]/g, " ").replace(/\s+/g, " ").trim());
    return keys.includes("cliente") && keys.some(k => k.includes("poliza")) && keys.includes("producto");
}

function normalizeSanCristobalRow(row, compania, pagoDefault) {
    const get = (...names) => {
        const wanted = names.map(n => normalizeSearchText(n).replace(/[^a-z0-9 ]/g, " ").replace(/\s+/g, " ").trim());
        for (const [k, v] of Object.entries(row)) {
            const nk = normalizeSearchText(k).replace(/[^a-z0-9 ]/g, " ").replace(/\s+/g, " ").trim();
            if (wanted.includes(nk)) {
                const val = String(v ?? "").trim();
                // Hay columnas vacías de la plantilla con el mismo nombre: se salta hasta encontrar la que trae dato
                if (val && !/^(none|null|undefined|-)$/i.test(val)) return val;
            }
        }
        return "";
    };

    const clienteRaw = get("cliente").replace(/\s+/g, " ");
    const docRaw = get("dni / cuit", "dni cuit", "dni", "cuit");
    // CUIT de empresa: NN-NNNNNNNN-N ; persona: DNI (si viene con CUIT se toma el DNI del medio)
    const { dni, esEmpresa } = interpretarDocumentoCliente(docRaw, clienteRaw);

    let apellido = "", primerNombre = "", nombreAsegurado = clienteRaw;
    if (!esEmpresa && clienteRaw.includes(",")) {
        const i = clienteRaw.indexOf(",");
        apellido = clienteRaw.slice(0, i).trim().toUpperCase();
        primerNombre = clienteRaw.slice(i + 1).trim().toUpperCase();
        nombreAsegurado = `${apellido}, ${primerNombre}`;
    } else if (!esEmpresa) {
        nombreAsegurado = clienteRaw.toUpperCase();
        apellido = nombreAsegurado;
    }

    const ramoRaw = get("ramo");
    const rn = normalizeSearchText(ramoRaw);
    let ramo;
    if (/\bmoto/.test(rn)) ramo = "Motovehículo";
    else if (rn.includes("automotor") || rn === "auto") ramo = "Automotor";
    else if (rn.includes("hogar") || rn.includes("combinado")) ramo = "Combinado familiar";
    else if (rn.includes("comercio")) ramo = "Integral de comercio";
    else if (rn.includes("incendio")) ramo = "Incendio";
    else if (rn.startsWith("ap ") || rn.includes("accidentes")) ramo = "Accidentes personales";
    else ramo = ramoRaw || "Automotor";

    const esVehiculo = ramo === "Automotor" || ramo === "Motovehículo";
    const riesgo = get("riesgo");
    let patente = get("patente");
    if (/tr[aá]mite/i.test(patente)) patente = "En trámite";
    const esFlota = esVehiculo && /^flota/i.test(riesgo);
    const mm = esVehiculo && !esFlota ? splitMarcaModelo(riesgo) : { marca: "", modelo: "" };
    const producto = get("producto");

    const estadoRaw = normalizeSearchText(get("estado"));
    const anulada = /cancel|anul|baja/.test(estadoRaw);

    return {
        compania,
        tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
        apellido: esEmpresa ? "" : apellido,
        primerNombre,
        dni,
        nombreAsegurado,
        mail: "", telefono: "", domicilio: "",
        numeroPoliza: get("n de poliza", "n° de poliza", "nro de poliza", "poliza", "numero de poliza"),
        ramo,
        esVehiculo,
        esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
        marca: mm.marca,
        modelo: mm.modelo,
        anio: "",
        patente: esVehiculo ? patente : "",
        motor: "", chasis: "",
        cobertura: esVehiculo ? producto : "",
        rubro: "", domicilioRiesgo: "",
        detalleRiesgo: esVehiculo ? (esFlota ? "Flota" : "") : riesgo,
        nota: "",
        pago: pagoDefault,
        inicioVigencia: parseExcelDateToIso(get("fecha inicio vigencia", "inicio vigencia")) || getTodayIsoLocal(),
        finVigencia: parseExcelDateToIso(get("fecha fin vigencia", "fin vigencia")) || getTodayIsoLocal(),
        anulada,
        motivoAnulacion: anulada ? (get("motivo de cancelacion") || "Cancelada en San Cristóbal") : "",
        fechaAnulacion: anulada ? parseExcelDateToIso(get("fecha de cancelacion")) : ""
    };
}

// ---------- Importación específica: cartera vigente de Mercantil Andina ----------
// Columnas: PÓLIZA, ASEGURADO ("APELLIDO NOMBRE"), DNI o CUIT, BIEN, DESDE, FIN (fin de vigencia)
// BIEN = Marca + modelo + año + cobertura + patente, todo en una línea.
const BIEN_PREFIJOS_TIPO = ["PICK UP", "JEEP", "CAMIONETA", "UTILITARIO", "FURGON", "MOTOCICLETA", "CICLOMOTOR", "CUATRICICLO"];

function parseBienMercantil(bienRaw) {
    let txt = String(bienRaw || "").replace(/\s+/g, " ").trim();
    const out = { ramo: "", marca: "", modelo: "", anio: "", cobertura: "", patente: "", detalle: "", esVehiculo: false };
    if (!txt) return out;

    // Prefijo "RAMO: detalle" (ej. "MOTOVEHICULOS: MOTOCICLETA KELLER...", "ACC.PERSONALES: MEDICINA - ENFERMERO")
    const mPref = txt.match(/^([^:]{3,30}):\s*(.*)$/);
    if (mPref) {
        const r = normalizeSearchText(mPref[1]);
        txt = mPref[2];
        if (r.includes("moto")) out.ramo = "Motovehículo";
        else if (r.includes("acc") && r.includes("pers")) out.ramo = "Accidentes personales";
        else if (r.includes("hogar") || r.includes("combinado")) out.ramo = "Combinado familiar";
        else if (r.includes("comercio")) out.ramo = "Integral de comercio";
        else if (r.includes("incendio")) out.ramo = "Incendio";
        else if (r.includes("vida")) out.ramo = "Seguro de vida";
        else if (r.includes("resp")) out.ramo = "Responsabilidad Civil";
        else out.ramo = mPref[1].trim();
        if (out.ramo !== "Motovehículo") { out.detalle = txt; return out; }
    }

    const tokens = txt.split(" ");
    // Patente: último token con letras y números (ej. KMJ215, AA234UY, 123AMN, 101DJN364)
    const last = tokens[tokens.length - 1];
    if (/^[A-Z0-9]{5,9}$/i.test(last) && /\d/.test(last) && /[A-Za-z]/.test(last)) {
        out.patente = last.toUpperCase();
        tokens.pop();
    }
    // Año: último token de 4 dígitos 19xx / 20xx
    let iAnio = -1;
    tokens.forEach((t, i) => { if (/^(19|20)\d{2}$/.test(t)) iAnio = i; });
    let antes = tokens;
    if (iAnio >= 0) {
        out.anio = tokens[iAnio];
        out.cobertura = tokens.slice(iAnio + 1).join(" ").trim();
        antes = tokens.slice(0, iAnio);
    }
    // Quitar tipo de vehículo del comienzo (PICK UP, JEEP, MOTOCICLETA...)
    let again = true;
    while (again && antes.length > 1) {
        again = false;
        const joined = antes.join(" ").toUpperCase();
        const pref = BIEN_PREFIJOS_TIPO.find(p => joined.startsWith(p + " "));
        if (pref) { antes = antes.slice(pref.split(" ").length); again = true; }
    }
    const upAntes = antes.join(" ").toUpperCase();
    const multi = MARCAS_MULTIPALABRA.find(m => upAntes === m || upAntes.startsWith(m + " "));
    if (multi) {
        out.marca = multi;
        out.modelo = antes.join(" ").slice(multi.length).trim();
    } else {
        out.marca = antes[0] || "";
        out.modelo = antes.slice(1).join(" ").trim();
    }
    out.esVehiculo = true;
    if (!out.ramo) out.ramo = "Automotor";
    return out;
}

function esFilaCarteraMercantil(row) {
    const keys = Object.keys(row).map(k => normalizeSearchText(k).replace(/[^a-z0-9 ]/g, " ").replace(/\s+/g, " ").trim());
    return keys.includes("asegurado") && keys.includes("bien") && keys.some(k => k.startsWith("dni"));
}

function normalizeMercantilRow(row, compania, pagoDefault) {
    const clean = (k) => normalizeSearchText(k).replace(/[^a-z0-9 ]/g, " ").replace(/\s+/g, " ").trim();
    const get = (...names) => {
        const wanted = names.map(clean);
        for (const [k, v] of Object.entries(row)) {
            if (wanted.includes(clean(k))) {
                const val = String(v ?? "").trim();
                if (val && !/^(none|null|undefined)$/i.test(val)) return val;
            }
        }
        return "";
    };

    const aseguradoRaw = get("asegurado").replace(/\s+/g, " ").toUpperCase();
    const { dni, esEmpresa } = interpretarDocumentoCliente(get("dni o cuit", "dni cuit", "dni"), aseguradoRaw);

    let apellido = "", primerNombre = "", nombreAsegurado = aseguradoRaw;
    if (!esEmpresa) {
        if (aseguradoRaw.includes(",")) {
            const i = aseguradoRaw.indexOf(",");
            apellido = aseguradoRaw.slice(0, i).trim();
            primerNombre = aseguradoRaw.slice(i + 1).trim();
        } else {
            const partes = aseguradoRaw.split(" ");
            apellido = partes[0];
            primerNombre = partes.slice(1).join(" ");
        }
        nombreAsegurado = primerNombre ? `${apellido}, ${primerNombre}` : apellido;
    }

    const bien = parseBienMercantil(get("bien"));
    return {
        compania,
        tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
        apellido: esEmpresa ? "" : apellido,
        primerNombre: esEmpresa ? "" : primerNombre,
        dni,
        nombreAsegurado,
        mail: "", telefono: "", domicilio: "",
        numeroPoliza: String(get("poliza")).replace(/\.0+$/, ""),
        ramo: bien.ramo || "Automotor",
        esVehiculo: bien.esVehiculo,
        esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(bien.ramo),
        marca: bien.marca,
        modelo: bien.modelo,
        anio: bien.anio,
        patente: bien.patente,
        motor: "", chasis: "",
        cobertura: bien.cobertura,
        rubro: "", domicilioRiesgo: "",
        detalleRiesgo: bien.detalle,
        nota: "",
        pago: pagoDefault,
        inicioVigencia: parseExcelDateToIso(get("desde")) || getTodayIsoLocal(),
        finVigencia: parseExcelDateToIso(get("fin")) || getTodayIsoLocal()
    };
}

// ---------- Importación específica: cartera vigente de Integrity ("Consulta de pólizas") ----------
// Desc_Seccion = ramo, Poliza (sin ceros iniciales), FechaVigencia = inicio, Fec_fin_contrato = fin,
// Apellido + Nombre, Nuero_documento = DNI, Item = "MARCA-MODELO-[PATENTE]" en automotores y motos.
function esFilaCarteraIntegrity(row) {
    const keys = Object.keys(row).map(k => normalizeSearchText(k).replace(/[^a-z0-9]+/g, " ").trim());
    return keys.includes("desc seccion") && keys.includes("poliza") && keys.includes("item") && keys.some(k => k.includes("documento"));
}

function parseItemIntegrity(itemRaw) {
    const txt = String(itemRaw || "").replace(/\s+/g, " ").trim();
    const mPat = txt.match(/\[([^\]]+)\]\s*$/);
    if (!mPat) return { marca: "", modelo: "", patente: "" };
    const antes = txt.slice(0, mPat.index).replace(/-+\s*$/, "").trim();
    const i = antes.indexOf("-");
    return {
        marca: (i < 0 ? antes : antes.slice(0, i)).trim().toUpperCase(),
        modelo: i < 0 ? "" : antes.slice(i + 1).trim(),
        patente: mPat[1].trim().toUpperCase()
    };
}

function normalizeIntegrityRow(row, compania, pagoDefault) {
    const clean = (k) => normalizeSearchText(k).replace(/[^a-z0-9]+/g, " ").trim();
    const get = (...names) => {
        const wanted = names.map(clean);
        for (const [k, v] of Object.entries(row)) {
            if (wanted.includes(clean(k))) {
                const val = String(v ?? "").trim();
                if (val && !/^(none|null|undefined)$/i.test(val)) return val;
            }
        }
        return "";
    };

    const apellidoRaw = get("apellido").replace(/\s+/g, " ").toUpperCase();
    const nombreRaw = get("nombre").replace(/\s+/g, " ").toUpperCase();
    // El DNI se toma tal cual viene en Nuero_documento (aunque sea un CUIL de 11 dígitos); solo un CUIT de empresa se formatea con guiones
    const docRaw = get("nuero documento", "numero documento", "nro documento").replace(/\.0+$/, "");
    const docInterp = interpretarDocumentoCliente(docRaw, `${apellidoRaw} ${nombreRaw}`);
    const esEmpresa = docInterp.esEmpresa;
    const dni = esEmpresa ? docInterp.dni : docRaw.replace(/\D/g, "");
    const nombreAsegurado = esEmpresa
        ? [apellidoRaw, nombreRaw].filter(Boolean).join(" ")
        : (nombreRaw ? `${apellidoRaw}, ${nombreRaw}` : apellidoRaw);

    const secc = normalizeSearchText(get("desc seccion"));
    let ramo;
    if (secc.includes("moto")) ramo = "Motovehículo";
    else if (secc.includes("auto")) ramo = "Automotor";
    else if (secc.includes("accidentes")) ramo = "Accidentes personales";
    else if (secc.includes("hogar") || secc.includes("combinado")) ramo = "Combinado familiar";
    else if (secc.includes("comercio")) ramo = "Integral de comercio";
    else if (secc.includes("incendio")) ramo = "Incendio";
    else if (secc.includes("responsabilidad")) ramo = "Responsabilidad Civil";
    else if (secc.includes("vida")) ramo = "Seguro de vida";
    else if (secc.includes("tecnico")) ramo = "Seguro técnico";
    else ramo = get("desc seccion") || "Automotor";

    const esVehiculo = ramo === "Automotor" || ramo === "Motovehículo";
    const item = esVehiculo ? parseItemIntegrity(get("item")) : { marca: "", modelo: "", patente: "" };

    return {
        compania,
        tipoCliente: esEmpresa ? "EMPRESA" : "PERSONA",
        apellido: esEmpresa ? "" : apellidoRaw,
        primerNombre: esEmpresa ? "" : nombreRaw,
        dni,
        nombreAsegurado,
        mail: get("mail cliente", "mail").toLowerCase(),
        telefono: get("telefono cliente", "telefono").replace(/\s+/g, " "),
        domicilio: "",
        numeroPoliza: get("poliza").replace(/^0+/, ""),
        ramo,
        esVehiculo,
        esInmueble: ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramo),
        marca: item.marca,
        modelo: item.modelo,
        anio: "",
        patente: item.patente,
        motor: "", chasis: "",
        cobertura: "",
        rubro: "", domicilioRiesgo: "",
        detalleRiesgo: "",
        nota: "",
        // F_pago: CUPONES = Efectivo; débito bancario; tarjetas (Visa, Mastercard, Naranja...)
        pago: (() => {
            const f = normalizeSearchText(get("f pago"));
            if (f.includes("cupon") || f.includes("efectivo")) return "Efectivo";
            if (f.includes("debito") || f.includes("cbu")) return "Débito automático (CBU)";
            if (f.includes("tarjeta")) return "Tarjeta de crédito";
            return pagoDefault;
        })(),
        inicioVigencia: parseExcelDateToIso(get("fechavigencia")) || getTodayIsoLocal(),
        finVigencia: parseExcelDateToIso(get("fec fin contrato")) || getTodayIsoLocal()
    };
}

function normalizeExcelRowToPolicySchema(row, compania, pagoDefault) {
    if (normalizeSearchText(compania).includes("integrity") && esFilaCarteraIntegrity(row)) {
        return normalizeIntegrityRow(row, compania, pagoDefault);
    }
    if (normalizeSearchText(compania).includes("mercantil") && esFilaCarteraMercantil(row)) {
        return normalizeMercantilRow(row, compania, pagoDefault);
    }
    if (normalizeSearchText(compania).includes("cristobal") && esFilaCarteraSanCristobal(row)) {
        return normalizeSanCristobalRow(row, compania, pagoDefault);
    }
    const entries = Object.entries(row).map(([k, v]) => [normalizeSearchText(k), String(v ?? "").trim()]);
    const findVal = (candidates) => {
        for (const cand of candidates) {
            const normCand = normalizeSearchText(cand);
            const exact = entries.find(([k, val]) => k === normCand && val !== "");
            if (exact) return exact[1];
        }
        for (const cand of candidates) {
            const normCand = normalizeSearchText(cand);
            const partial = entries.find(([k, val]) => k.includes(normCand) && val !== "");
            if (partial) return partial[1];
        }
        return "";
    };

    const dniDirecto = findVal(["dni", "cuit", "cuil", "documento", "nro doc", "n doc", "identificacion"]);
    const clienteCol = findVal(["cliente"]);
    const docDeCliente = extraerDocumentoDeCliente(clienteCol);
    const esCuitDeCliente = /^[A-Za-z]?\d{2}-\d{8}-\d$/.test(String(docDeCliente).trim());
    let dni = dniDirecto || docDeCliente;
    // CUIT con prefijo de letra (ej. "J30-71873073-9") -> "30-71873073-9"
    if (/^[A-Za-z]\d{2}-\d{8}-\d$/.test(String(dni).trim())) dni = String(dni).trim().slice(1);

    let apellido = findVal(["apellido", "apellidos"]);
    let nombreSolo = findVal(["nombre", "nombres", "primer nombre"]);
    // Nombre real: Denominación primero; "Cliente" solo si NO es un nro./CUIT/código interno
    const denominacion = findVal(["denominacion", "denominacia3n", "asegurado", "nombre y apellido", "apellido y nombre", "titular", "razon social"]);

    let nombreAsegurado = denominacion;
    if (!nombreAsegurado && (apellido || nombreSolo)) {
        nombreAsegurado = apellido && nombreSolo
            ? `${apellido.toUpperCase()}, ${nombreSolo.toUpperCase()}`
            : (apellido || nombreSolo).toUpperCase();
    }
    if (!nombreAsegurado && clienteCol) {
        const esCodigoInterno = /^[A-Za-z]\d{8,}$/.test(clienteCol) || /^\d+$/.test(clienteCol);
        if (!docDeCliente && !esCodigoInterno) {
            nombreAsegurado = clienteCol;
        }
    }

    let tipoCliente = /(^|\s)(s\.?a\.?|s\.?r\.?l\.?|s\.?a\.?s\.?|s\.?c\.?a\.?)(\s|$)|empresa|sociedad|transport|comercio|consorcio|cooperativa|asociacion|fundacion/i.test(nombreAsegurado)
        ? "EMPRESA"
        : "PERSONA";
    if (esCuitDeCliente) tipoCliente = "EMPRESA";

    // Denominación completa ("MAINELLA GABRIEL GUSTAVO") -> "APELLIDO, NOMBRE"
    if (tipoCliente === "PERSONA" && nombreAsegurado && !apellido && !nombreSolo && !nombreAsegurado.includes(",")) {
        const partes = nombreAsegurado.trim().split(/\s+/);
        if (partes.length > 1) {
            apellido = partes[0].toUpperCase();
            nombreSolo = partes.slice(1).join(" ").toUpperCase();
            nombreAsegurado = `${apellido}, ${nombreSolo}`;
        }
    }

    const mail = findVal(["correo electronico", "correo electrónico", "correo", "mail", "email", "e-mail"]);
    const telefono = findVal(["telefono", "teléfono", "tel", "celular", "cel", "whatsapp", "movil"]);
    const domicilio = findVal(["domicilio", "direccion", "dirección", "calle", "localidad"]);
    const esSancor = normalizeSearchText(compania).includes("sancor");
    // Sancor: el número de póliza es la columna "Referencia" (la columna "Póliza" es otro dato interno)
    const numeroPoliza = findVal([...(esSancor ? ["referencia"] : []), "poliza", "pa3liza", "póliza", "nro poliza", "n poliza", "numero de poliza", "num poliza", "certificado"]);
    const ramoRaw = findVal(["ramo", "riesgo", "tipo de seguro", "seccion", "sección"]);

    const marca = findVal(["marca", "marca vehiculo", "marca auto"]);
    const modelo = findVal(["modelo", "modelo vehiculo", "version", "versión", "descripcion"]);
    const anio = findVal(["anio", "año", "ano", "modelo ano"]);
    const patente = findVal(["patente", "dominio", "chapapatente", "nro patente"]);
    const motor = findVal(["motor", "nro motor", "n motor", "numero de motor"]);
    const chasis = findVal(["chasis", "nro chasis", "n chasis", "bastidor", "numero de chasis"]);
    const cobertura = esSancor ? "" : findVal(["cobertura", "plan", "producto", "suma asegurada"]);

    const rubro = findVal(["rubro", "uso", "destino"]);
    const domicilioRiesgo = findVal(["domicilio riesgo", "ubicacion", "ubicación"]);
    const detalleRiesgo = findVal(["detalle", "observaciones riesgo", "bien"]);
    const nota = findVal(["nota", "observacion", "observación", "observaciones", "comentario"]);
    const pago = findVal(["forma de pago", "pago", "medio de pago", "cobranza"]) || pagoDefault;

    const inicioRaw = findVal(["fecha inicio vigencia", "inicio", "inicio vigencia", "desde", "vigencia desde", "fecha inicio", "alta"]);
    const finRaw = findVal(["fecha fin vigencia", "fin", "fin vigencia", "hasta", "vigencia hasta", "vencimiento", "vto", "fecha vencimiento"]);

    const ramoCodeRaw = String(ramoRaw || "").trim();
    const esArchivoSancor = normalizeSearchText(compania).includes("sancor");
    let ramoNorm;
    if (esArchivoSancor && SANCOR_RAMO_CODES[ramoCodeRaw]) {
        ramoNorm = SANCOR_RAMO_CODES[ramoCodeRaw];
    } else if (esArchivoSancor && /^\d+$/.test(ramoCodeRaw)) {
        ramoNorm = `Ramo ${ramoCodeRaw}`;
    } else {
        ramoNorm = mapExcelRamo(ramoRaw, patente, motor, chasis, marca);
    }
    const esVehiculo = ["Automotor", "Motovehículo", "Flota"].includes(ramoNorm) || Boolean(patente || motor || chasis);
    const esInmueble = ["Combinado familiar", "Integral de comercio", "Incendio"].includes(ramoNorm);

    return {
        compania,
        tipoCliente,
        apellido: apellido.toUpperCase(),
        primerNombre: nombreSolo.toUpperCase(),
        dni,
        nombreAsegurado,
        mail,
        telefono,
        domicilio,
        numeroPoliza,
        ramo: ramoNorm,
        esVehiculo,
        esInmueble,
        marca,
        modelo,
        anio,
        patente,
        motor,
        chasis,
        cobertura,
        rubro,
        domicilioRiesgo,
        detalleRiesgo,
        nota,
        pago,
        inicioVigencia: parseExcelDateToIso(inicioRaw) || getTodayIsoLocal(),
        finVigencia: parseExcelDateToIso(finRaw) || getTodayIsoLocal()
    };
}

function mapExcelRamo(raw, patente, motor, chasis, marca) {
    const t = normalizeSearchText(raw);
    if (/\bmoto/.test(t)) return "Motovehículo";
    if (t.includes("flota")) return "Flota";
    if (t.includes("combinado") || t.includes("hogar") || t.includes("familiar")) return "Combinado familiar";
    if (t.includes("comercio") || t.includes("integral")) return "Integral de comercio";
    if (t.includes("incendio")) return "Incendio";
    if (t.includes("accidente")) return "Accidentes personales";
    if (t.includes("tecnico") || t.includes("técnico")) return "Seguro técnico";
    if (t.includes("responsabilidad") || t.includes("rc")) return "Responsabilidad Civil";
    if (t.includes("art")) return "ART";
    if (t.includes("vida")) return "Seguro de vida";
    if (t.includes("robo")) return "Robo";
    if (t.includes("auto") || t.includes("vehiculo") || t.includes("vehículo") || patente || motor || chasis || marca) {
        return "Automotor";
    }
    return raw || "Automotor";
}

function parseExcelDateToIso(val) {
    if (!val) return "";
    const numVal = Number(String(val).replace(",", "."));
    if (Number.isFinite(numVal) && numVal > 20000 && numVal < 80000) {
        const utcDays = Math.floor(numVal - 25569);
        const dateObj = new Date(utcDays * 86400 * 1000);
        if (!isNaN(dateObj.getTime())) return dateObj.toISOString().slice(0, 10);
    }
    const str = String(val).trim().split(/\s+/)[0];
    if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
    const matchLatam = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (matchLatam) {
        const d = matchLatam[1].padStart(2, "0");
        const m = matchLatam[2].padStart(2, "0");
        let y = matchLatam[3];
        if (y.length === 2) y = Number(y) > 50 ? `19${y}` : `20${y}`;
        return `${y}-${m}-${d}`;
    }
    const parsed = new Date(str);
    if (!isNaN(parsed.getTime())) return parsed.toISOString().slice(0, 10);
    return "";
}

// ==========================================
// 7. SINIESTROS (CON HISTORIAL DE GESTIONES, TRAMITADOR, DOCS Y AVISOS)
// ==========================================
const siniestroClientePicker = createClientePicker({
    selectId: "sin-cliente",
    searchId: "sin-cliente-search",
    hintId: "sin-cliente-hint",
    onSelect: (id) => populateSiniestroPolizasSelect(id)
});

const filterSiniestroClienteOptions = () => siniestroClientePicker.filter();
const onSelectSiniestroCliente = () => siniestroClientePicker.onSelect();

function populateSiniestroCompanyFilter() {
    const sel = document.getElementById("filter-siniestro-compania");
    if (!sel) return;
    const prev = sel.value || "TODAS";
    const comps = DB.getCompanias();
    sel.innerHTML = `<option value="TODAS">Todas las compañías</option>`;
    comps.forEach(c => {
        const opt = document.createElement("option");
        opt.value = c;
        opt.textContent = c;
        if (c === prev) opt.selected = true;
        sel.appendChild(opt);
    });
}

function populateSiniestroPolizasSelect(clienteId, selectedPolizaId = "", preferredCompania = "") {
    const polSel = document.getElementById("sin-poliza");
    const compSel = document.getElementById("sin-compania");
    if (!polSel) return;

    const setCompOptions = (placeholder) => {
        if (compSel) compSel.innerHTML = `<option value="">${placeholder}</option>`;
    };

    polSel.innerHTML = "";
    if (!clienteId) {
        polSel.innerHTML = `<option value="">Seleccione primero un asegurado...</option>`;
        setCompOptions("Seleccione primero un asegurado...");
        return;
    }

    // Pólizas vigentes del asegurado (más la póliza del siniestro que se está editando, aunque ya no esté vigente)
    const elegibles = DB.getPolizas().filter(p =>
        p.clienteId === clienteId && (getPolizaVigenciaStatus(p) === "VIGENTE" || p.id === selectedPolizaId)
    );

    if (elegibles.length === 0) {
        polSel.innerHTML = `<option value="">Este asegurado no tiene pólizas vigentes</option>`;
        setCompOptions("El asegurado no tiene pólizas");
        return;
    }

    // Solo se ofrecen las compañías en las que el asegurado tiene una póliza
    const companiasCliente = [];
    elegibles.forEach(p => { if (p.compania && !companiasCliente.includes(p.compania)) companiasCliente.push(p.compania); });

    const selPol = elegibles.find(p => p.id === selectedPolizaId);
    let chosenComp = "";
    if (preferredCompania && companiasCliente.includes(preferredCompania)) chosenComp = preferredCompania;
    else if (selPol) chosenComp = selPol.compania;
    else if (compSel && companiasCliente.includes(compSel.value)) chosenComp = compSel.value;
    else chosenComp = companiasCliente[0];

    if (compSel) {
        compSel.innerHTML = "";
        companiasCliente.forEach(c => {
            const opt = document.createElement("option");
            opt.value = c;
            opt.textContent = c;
            if (c === chosenComp) opt.selected = true;
            compSel.appendChild(opt);
        });
        compSel.value = chosenComp;
    }

    const deLaCompania = elegibles.filter(p => p.compania === chosenComp);
    deLaCompania.forEach(p => {
        const opt = document.createElement("option");
        opt.value = p.id;
        opt.dataset.compania = p.compania;
        opt.dataset.numero = p.numero;
        const ramoLabel = p.ramo || (p.bien && p.bien.tipo) || "Riesgo";
        opt.textContent = `#${p.numero} — ${p.compania} (${ramoLabel})`;
        if (p.id === selectedPolizaId) opt.selected = true;
        polSel.appendChild(opt);
    });
    if (!polSel.value && deLaCompania.length > 0) polSel.value = deLaCompania[0].id;
}

function onSiniestroCompaniaChange() {
    const clienteId = siniestroClientePicker.getElegido();
    const comp = document.getElementById("sin-compania")?.value || "";
    populateSiniestroPolizasSelect(clienteId, "", comp);
}

function renderSiniestroGestionesTemp() {
    const listEl = document.getElementById("sin-gestiones-list");
    if (!listEl) return;
    if (tempSiniestroGestiones.length === 0) {
        listEl.innerHTML = `<span class="muted-text">Aún no hay gestiones registradas en este siniestro.</span>`;
        return;
    }
    listEl.innerHTML = tempSiniestroGestiones.map((g, idx) => `
        <div class="gestion-item-row">
            <div>
                <div class="gestion-item-time"><i class="fa-regular fa-clock"></i> ${escapeHtml(g.fechaHora)}</div>
                <div class="gestion-item-text">${escapeHtml(g.texto)}</div>
            </div>
            <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="quitarGestionSiniestroTemp(${idx})" title="Quitar gestión">×</button>
        </div>
    `).join("");
}

function agregarGestionSiniestroTemp() {
    const txtInp = document.getElementById("sin-nueva-gestion-texto");
    const fhInp = document.getElementById("sin-nueva-gestion-fechahora");
    if (!txtInp) return;
    const texto = txtInp.value.trim();
    if (!texto) {
        alert("Escribí el detalle de la gestión realizada.");
        return;
    }
    const fechaHora = formatDateTimeFromInput(fhInp ? fhInp.value : "");
    tempSiniestroGestiones.unshift({
        id: nextUid("GES"),
        fechaHora,
        texto
    });
    txtInp.value = "";
    if (fhInp) fhInp.value = formatDateTimeInputValue(new Date());
    renderSiniestroGestionesTemp();
}

function quitarGestionSiniestroTemp(idx) {
    tempSiniestroGestiones.splice(idx, 1);
    renderSiniestroGestionesTemp();
}

function renderSiniestroDocsTemp() {
    const listEl = document.getElementById("sin-docs-list");
    if (!listEl) return;
    if (tempSiniestroDocs.length === 0) {
        listEl.innerHTML = `<span class="muted-text">Sin documentación adjunta todavía.</span>`;
        return;
    }
    listEl.innerHTML = tempSiniestroDocs.map((doc, idx) => {
        const isImg = (doc.tipo || "").startsWith("image/") || (doc.dataUrl || "").startsWith("data:image/");
        return `
            <div class="attachment-row">
                <div style="display:flex; align-items:center; gap:0.5rem;">
                    ${isImg && doc.dataUrl ? `<img src="${doc.dataUrl}" class="attachment-thumb" alt="${escapeAttr(doc.etiqueta || doc.nombre)}">` : `<i class="fa-regular fa-file-lines"></i>`}
                    <div>
                        <strong>${escapeHtml(doc.etiqueta || doc.nombre)}</strong>
                        <div class="muted-text" style="font-size:0.7rem;">${doc.etiqueta ? `${escapeHtml(doc.nombre)} • ` : ""}${escapeHtml(doc.tamano || "")}</div>
                    </div>
                </div>
                <div class="actions-cell">
                    ${doc.dataUrl ? `<button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(doc.etiqueta || doc.nombre)}', '${escapeAttr(doc.dataUrl)}', '${escapeAttr(doc.tipo || "")}', '${escapeAttr(nombreDescargaArchivo(doc))}')">Ver</button>` : ""}
                    <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="quitarDocSiniestroTemp(${idx})">×</button>
                </div>
            </div>
        `;
    }).join("");
}

function quitarDocSiniestroTemp(idx) {
    tempSiniestroDocs.splice(idx, 1);
    renderSiniestroDocsTemp();
}

function agregarDocsSiniestroTemp() {
    const inp = document.getElementById("sin-docs-input");
    if (!inp || !inp.files.length) {
        alert("Seleccioná uno o más documentos o fotos del siniestro.");
        return;
    }
    const nombreBase = leerNombreArchivo("sin-docs-nombre", "Denuncia firmada, Fotos del paragolpe");
    if (!nombreBase) return;
    const files = Array.from(inp.files);
    const maxBytes = 2.5 * 1024 * 1024;

    files.forEach((file, i) => {
        const etiqueta = files.length > 1 ? `${nombreBase} (${i + 1})` : nombreBase;
        const sizeLabel = file.size < 1024 * 1024
            ? `${Math.max(1, Math.round(file.size / 1024))} KB`
            : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

        if (file.size <= maxBytes) {
            const reader = new FileReader();
            reader.onload = function (evt) {
                tempSiniestroDocs.push({
                    id: nextUid("SDOC"),
                    etiqueta,
                    nombre: file.name,
                    tipo: file.type || "archivo",
                    tamano: sizeLabel,
                    dataUrl: evt.target.result
                });
                renderSiniestroDocsTemp();
            };
            reader.readAsDataURL(file);
        } else {
            tempSiniestroDocs.push({
                id: nextUid("SDOC"),
                etiqueta,
                nombre: file.name,
                tipo: file.type || "archivo",
                tamano: `${sizeLabel} (sin vista previa)`,
                dataUrl: ""
            });
            renderSiniestroDocsTemp();
        }
    });

    inp.value = "";
    const nomInp = document.getElementById("sin-docs-nombre");
    if (nomInp) nomInp.value = "";
}

// Fecha de cierre: se muestra solo con un estado cerrado. Por defecto, hoy; se puede corregir si se cerró antes.
function toggleSiniestroCierreField() {
    const estado = document.getElementById("sin-estado")?.value || "";
    const group = document.getElementById("sin-cierre-group");
    const inp = document.getElementById("sin-fecha-cierre");
    if (!group || !inp) return;
    const cerrado = !!(SINIESTRO_ESTADOS[estado] || {}).closed;
    group.classList.toggle("hidden", !cerrado);
    inp.required = cerrado;
    inp.max = getTodayIsoLocal();
    inp.min = document.getElementById("sin-fecha")?.value || "";
    if (cerrado && !inp.value) inp.value = getTodayIsoLocal();
}

// La fecha de cierre no puede ser anterior al siniestro ni posterior a hoy. Devuelve el error o "".
function errorFechaCierreSiniestro(fechaSiniestro, fechaCierre) {
    if (!fechaCierre) return "Poné la fecha en que se cerró el siniestro.";
    if (fechaCierre > getTodayIsoLocal()) return "La fecha de cierre no puede ser posterior a hoy.";
    if (fechaSiniestro && fechaCierre < fechaSiniestro) return `La fecha de cierre no puede ser anterior a la fecha del siniestro (${formatDate(fechaSiniestro)}).`;
    return "";
}

function openSiniestroModal(siniestroId = null, preselectedClienteId = null, preselectedPolizaId = null) {
    const form = document.getElementById("form-siniestro");
    form.reset();
    document.getElementById("sin-id").value = "";
    const sinCompSel = document.getElementById("sin-compania");
    if (sinCompSel) sinCompSel.innerHTML = `<option value="">Seleccione primero un asegurado...</option>`;
    tempSiniestroDocs = [];
    tempSiniestroGestiones = [];
    const fhInp = document.getElementById("sin-nueva-gestion-fechahora");
    if (fhInp) fhInp.value = formatDateTimeInputValue(new Date());

    if (siniestroId) {
        const s = DB.getSiniestros().find(item => item.id === siniestroId);
        if (s) {
            document.getElementById("modal-siniestro-title").innerHTML = `<i class="fa-solid fa-pen"></i> Editar Siniestro #${escapeHtml(s.numero)}`;
            document.getElementById("sin-id").value = s.id;
            siniestroClientePicker.populate(s.clienteId || "");
            populateSiniestroPolizasSelect(s.clienteId || "", s.polizaId || "", s.compania || "");
            document.getElementById("sin-numero").value = s.numero;
            document.getElementById("sin-fecha").value = s.fecha || "";
            document.getElementById("sin-estado").value = s.estado || "ABIERTO";
            document.getElementById("sin-fecha-cierre").value = s.fechaCierre || "";
            const tram = s.tramitador || {};
            document.getElementById("sin-tramitador-nombre").value = tram.nombre || "";
            document.getElementById("sin-tramitador-tel").value = tram.telefono || "";
            document.getElementById("sin-tramitador-mail").value = tram.mail || "";
            document.getElementById("sin-detalle").value = s.detalle || "";
            document.getElementById("sin-aviso-texto").value = s.avisoTexto || "";
            document.getElementById("sin-aviso-fecha").value = s.avisoFecha || "";
            document.getElementById("sin-aviso-resuelto").checked = !!s.avisoResuelto;
            tempSiniestroDocs = Array.isArray(s.documentos) ? [...s.documentos] : [];
            tempSiniestroGestiones = Array.isArray(s.gestiones) ? [...s.gestiones] : [];
        }
    } else {
        document.getElementById("modal-siniestro-title").innerHTML = `<i class="fa-solid fa-car-burst"></i> Nuevo Siniestro`;
        document.getElementById("sin-fecha").value = getTodayIsoLocal();
        document.getElementById("sin-estado").value = "ABIERTO";
        if (preselectedClienteId) {
            siniestroClientePicker.populate(preselectedClienteId);
            populateSiniestroPolizasSelect(preselectedClienteId, preselectedPolizaId || "");
        } else {
            siniestroClientePicker.populate("");
            populateSiniestroPolizasSelect("", "");
        }
        if (preselectedPolizaId) {
            const p = DB.getPolizas().find(item => item.id === preselectedPolizaId);
            if (p) {
                siniestroClientePicker.populate(p.clienteId);
                populateSiniestroPolizasSelect(p.clienteId, p.id, p.compania);
            }
        }
    }

    renderSiniestroGestionesTemp();
    renderSiniestroDocsTemp();
    toggleSiniestroCierreField();
    openModal("modal-siniestro");
}

document.getElementById("form-siniestro").addEventListener("submit", (e) => {
    e.preventDefault();
    const existingId = document.getElementById("sin-id").value;
    const clienteId = siniestroClientePicker.getElegido();
    const cliente = DB.getClientes().find(c => c.id === clienteId);
    const polizaId = document.getElementById("sin-poliza").value;
    const poliza = DB.getPolizas().find(p => p.id === polizaId);

    if (!cliente) {
        alert("Elegí el asegurado: buscalo y hacé clic en su nombre en la lista.");
        return;
    }
    if (!poliza) {
        alert("Seleccione una póliza vigente asociada al asegurado.");
        return;
    }

    const compania = document.getElementById("sin-compania").value || poliza.compania;
    if (compania !== poliza.compania) {
        alert(`La compañía elegida (${compania}) no coincide con la de la póliza #${poliza.numero} (${poliza.compania}). Elegí una compañía en la que el asegurado tenga póliza.`);
        return;
    }
    const numero = document.getElementById("sin-numero").value.trim();
    const fecha = document.getElementById("sin-fecha").value;
    const estado = document.getElementById("sin-estado").value;
    const cierreElegido = document.getElementById("sin-fecha-cierre")?.value || "";
    if ((SINIESTRO_ESTADOS[estado] || {}).closed) {
        const errCierre = errorFechaCierreSiniestro(fecha, cierreElegido);
        if (errCierre) {
            alert(errCierre);
            document.getElementById("sin-fecha-cierre")?.focus();
            return;
        }
    }
    const tramitador = {
        nombre: document.getElementById("sin-tramitador-nombre").value.trim(),
        telefono: document.getElementById("sin-tramitador-tel").value.trim(),
        mail: document.getElementById("sin-tramitador-mail").value.trim()
    };
    const detalle = document.getElementById("sin-detalle").value.trim();
    const avisoTexto = document.getElementById("sin-aviso-texto").value.trim();
    const avisoFecha = document.getElementById("sin-aviso-fecha").value;
    const avisoResuelto = document.getElementById("sin-aviso-resuelto").checked;

    const pendingGestTxt = document.getElementById("sin-nueva-gestion-texto")?.value.trim();
    if (pendingGestTxt) {
        const pendingFh = document.getElementById("sin-nueva-gestion-fechahora")?.value || "";
        tempSiniestroGestiones.unshift({
            id: nextUid("GES"),
            fechaHora: formatDateTimeFromInput(pendingFh),
            texto: pendingGestTxt
        });
    }

    // Cambios automáticos en el historial de gestiones
    const prevSin = existingId ? DB.getSiniestros().find(item => item.id === existingId) : null;
    const ahoraTxt = formatNowDateTime();
    const hoyIso = getTodayIsoLocal();
    let avisoTextoFinal = avisoTexto;
    let avisoFechaFinal = avisoFecha;
    let avisoResueltoFinal = avisoResuelto;
    if (avisoTexto && avisoResuelto) {
        // El aviso realizado deja de figurar como aviso y queda registrado como gestión
        tempSiniestroGestiones.unshift({
            id: nextUid("GES"),
            fechaHora: ahoraTxt,
            texto: `Aviso realizado: ${avisoTexto}${avisoFecha ? ` (programado para el ${formatDate(avisoFecha)})` : ""}`,
            auto: true
        });
        avisoTextoFinal = "";
        avisoFechaFinal = "";
        avisoResueltoFinal = false;
    }

    const estabaCerrado = !!(prevSin && (SINIESTRO_ESTADOS[prevSin.estado] || {}).closed);
    const quedaCerrado = !!(SINIESTRO_ESTADOS[estado] || {}).closed;
    const cierrePrevio = prevSin ? (prevSin.fechaCierre || "") : "";
    let fechaCierre = cierrePrevio;
    if (quedaCerrado && (!estabaCerrado || !cierrePrevio)) {
        fechaCierre = cierreElegido || hoyIso;
        const diasRes = getDiasResolucionSiniestro(fecha, fechaCierre);
        tempSiniestroGestiones.unshift({
            id: nextUid("GES"),
            fechaHora: ahoraTxt,
            texto: `Siniestro cerrado: ${SINIESTRO_ESTADOS[estado].label}${fechaCierre !== hoyIso ? ` el ${formatDate(fechaCierre)}` : ""}${diasRes !== null ? ` (se resolvió en ${diasRes} día${diasRes === 1 ? "" : "s"})` : ""}`,
            auto: true
        });
    } else if (quedaCerrado && estabaCerrado) {
        if (prevSin.estado !== estado) {
            tempSiniestroGestiones.unshift({
                id: nextUid("GES"),
                fechaHora: ahoraTxt,
                texto: `Cambio de cierre: ${SINIESTRO_ESTADOS[prevSin.estado].label} → ${SINIESTRO_ESTADOS[estado].label}`,
                auto: true
            });
        }
        if (cierreElegido && cierreElegido !== cierrePrevio) {
            fechaCierre = cierreElegido;
            tempSiniestroGestiones.unshift({
                id: nextUid("GES"),
                fechaHora: ahoraTxt,
                texto: `Fecha de cierre corregida: ${formatDate(cierrePrevio)} → ${formatDate(fechaCierre)}`,
                auto: true
            });
        }
    } else if (!quedaCerrado && estabaCerrado) {
        fechaCierre = "";
        tempSiniestroGestiones.unshift({
            id: nextUid("GES"),
            fechaHora: ahoraTxt,
            texto: `Siniestro reabierto: ${(SINIESTRO_ESTADOS[estado] || { label: estado }).label}`,
            auto: true
        });
    }

    const siniestroObj = {
        id: existingId || nextUid("SIN"),
        clienteId: cliente.id,
        clienteNombre: cliente.nombre,
        clienteDni: cliente.dni,
        polizaId: poliza.id,
        polizaNumero: poliza.numero,
        compania,
        numero,
        fecha,
        estado,
        tramitador,
        detalle,
        gestiones: [...tempSiniestroGestiones],
        documentos: [...tempSiniestroDocs],
        avisoTexto: avisoTextoFinal,
        avisoFecha: avisoFechaFinal,
        avisoResuelto: avisoResueltoFinal,
        fechaCierre
    };

    const sinPrevio = existingId ? DB.getSiniestros().find(s => s.id === existingId) : null;
    DB.upsertSiniestro(siniestroObj);
    {
        const estLabel = (SINIESTRO_ESTADOS[estado] || {}).label || estado;
        let msg;
        if (!sinPrevio) {
            msg = `Se cargó el siniestro #${numero} de ${cliente.nombre} (póliza #${poliza.numero}, ${compania}) — ${estLabel}.`;
        } else {
            const cambios = [];
            if (sinPrevio.estado !== estado) {
                cambios.push(`estado: ${(SINIESTRO_ESTADOS[sinPrevio.estado] || {}).label || sinPrevio.estado} → ${estLabel}`);
            }
            const nuevasGestiones = siniestroObj.gestiones.length - (sinPrevio.gestiones || []).length;
            if (nuevasGestiones > 0) cambios.push(`${nuevasGestiones} gestión(es) nueva(s)`);
            const nuevosDocs = siniestroObj.documentos.length - (Array.isArray(sinPrevio.documentos) ? sinPrevio.documentos.length : 0);
            if (nuevosDocs > 0) cambios.push(`${nuevosDocs} documento(s) nuevo(s)`);
            msg = `Se modificó el siniestro #${numero} de ${cliente.nombre}${cambios.length ? ` (${cambios.join(", ")})` : ""}.`;
        }
        registrarActividad("SINIESTRO", msg);
    }
    closeModal("modal-siniestro");
    renderSiniestros();
    syncSystemNotifications();
    renderInicioClosableNotices();
});

let siniestroPolizaFilterId = "";

function irASiniestroDePoliza(polizaId) {
    const p = DB.getPolizas().find(item => item.id === polizaId);
    if (!p) return;
    const cant = DB.getSiniestros().filter(sin => sin.polizaId === polizaId).length;
    if (cant === 0) return;
    const modalDetalle = document.getElementById("modal-detalle");
    if (modalDetalle && !modalDetalle.classList.contains("hidden")) closeModal("modal-detalle");

    siniestroPolizaFilterId = polizaId;
    currentSiniestroStatusFilter = "TODOS";
    document.querySelectorAll("#view-siniestros [data-siniestro-status]").forEach(b => {
        b.classList.toggle("active", b.dataset.siniestroStatus === "TODOS");
    });
    const searchInp = document.getElementById("search-siniestros");
    if (searchInp) searchInp.value = "";
    switchMainTab("siniestros");
    const compSel = document.getElementById("filter-siniestro-compania");
    if (compSel) compSel.value = "TODAS";
    siniestrosCurrentPage = 1;
    renderSiniestros();
    setTimeout(() => {
        document.querySelector("#siniestros-tbody tr.row-highlight")?.scrollIntoView({ behavior: "smooth", block: "center" });
    }, 60);
}

function limpiarFiltroSiniestrosPoliza() {
    siniestroPolizaFilterId = "";
    siniestrosCurrentPage = 1;
    renderSiniestros();
}

function renderSiniestroPolizaBanner() {
    const el = document.getElementById("siniestro-poliza-filter-banner");
    if (!el) return;
    if (!siniestroPolizaFilterId) { el.classList.add("hidden"); el.innerHTML = ""; return; }
    const p = DB.getPolizas().find(item => item.id === siniestroPolizaFilterId);
    el.classList.remove("hidden");
    el.innerHTML = `<span><i class="fa-solid fa-filter"></i> Mostrando solo los siniestros de la póliza <strong>#${escapeHtml(p ? p.numero : "")}</strong>${p ? ` (${escapeHtml(p.clienteNombre)})` : ""}</span>
        <button type="button" class="btn-outline-dark btn-xs" onclick="limpiarFiltroSiniestrosPoliza()"><i class="fa-solid fa-xmark"></i> Ver todos</button>`;
}

function setSiniestroStatusFilter(status, btnElement) {
    currentSiniestroStatusFilter = status;
    document.querySelectorAll('[data-siniestro-status]').forEach(b => b.classList.remove("active"));
    if (btnElement) btnElement.classList.add("active");
    const sortWrap = document.getElementById("siniestro-gestion-sort-wrap");
    if (sortWrap) {
        sortWrap.classList.toggle("hidden", status !== "ACTIVOS");
    }
    siniestrosCurrentPage = 1;
    renderSiniestros();
}

document.getElementById("search-siniestros").addEventListener("input", () => {
    siniestrosCurrentPage = 1;
    renderSiniestros();
});

// Fecha/hora de una gestión ("dd/mm/aaaa hh:mm") a milisegundos, para ordenar
function parseGestionFechaHora(str) {
    const m = /^(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{2}):(\d{2}))?/.exec(String(str || "").trim());
    if (!m) return 0;
    return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), Number(m[4] || 0), Number(m[5] || 0)).getTime();
}

// Las N gestiones más recientes (la más nueva primero)
function getUltimasGestiones(gestiones, n = 3) {
    return gestiones
        .map((g, i) => ({ g, i, t: parseGestionFechaHora(g.fechaHora) }))
        .sort((a, b) => (b.t - a.t) || (a.i - b.i))
        .slice(0, n)
        .map(x => x.g);
}

const SINIESTRO_DIAS_RELOJ = 7; // desde esta cantidad de días el siniestro muestra el reloj de días pendientes

function toggleInlineSiniestroGestiones(siniestroId) {
    if (expandedSiniestroGestionesIds.has(siniestroId)) {
        expandedSiniestroGestionesIds.delete(siniestroId);
    } else {
        expandedSiniestroGestionesIds.add(siniestroId);
    }
    renderSiniestros();
}

function toggleRelatoSiniestro(siniestroId) {
    if (expandedSiniestroRelatoIds.has(siniestroId)) {
        expandedSiniestroRelatoIds.delete(siniestroId);
    } else {
        expandedSiniestroRelatoIds.add(siniestroId);
    }
    renderSiniestros();
}

function verHistorialSiniestro(siniestroId) {
    const s = DB.getSiniestros().find(item => item.id === siniestroId);
    if (!s) return;

    const stInfo = SINIESTRO_ESTADOS[s.estado] || { label: s.estado, badge: "badge-info", closed: false };
    const tram = s.tramitador || {};
    const gestiones = Array.isArray(s.gestiones) ? s.gestiones : [];
    const docs = Array.isArray(s.documentos) ? s.documentos : [];
    const dias = getDaysElapsedFromDate(s.fecha);

    const gestionesHtml = gestiones.length > 0
        ? gestiones.map(g => `
            <div class="gestion-item-row">
                <div>
                    <div class="gestion-item-time"><i class="fa-regular fa-clock"></i> ${escapeHtml(g.fechaHora)}</div>
                    <div class="gestion-item-text">${escapeHtml(g.texto)}</div>
                </div>
            </div>
        `).join("")
        : `<p class="muted-text">No hay gestiones cargadas en este siniestro.</p>`;

    const docsHtml = docs.length > 0
        ? docs.map(doc => `
            <div class="attachment-row">
                <div><strong>${escapeHtml(doc.etiqueta || doc.nombre)}</strong> <span class="muted-text">${doc.etiqueta ? `${escapeHtml(doc.nombre)} • ` : ""}${escapeHtml(doc.tamano || "")}</span></div>
                <div class="actions-cell">
                    ${doc.dataUrl ? `
                        <button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(doc.etiqueta || doc.nombre)}', '${escapeAttr(doc.dataUrl)}', '${escapeAttr(doc.tipo || "")}', '${escapeAttr(nombreDescargaArchivo(doc))}')">Ver</button>
                        <a href="${doc.dataUrl}" download="${escapeAttr(nombreDescargaArchivo(doc))}" class="btn-primary btn-xs" style="text-decoration:none;">Bajar</a>
                    ` : ""}
                </div>
            </div>
        `).join("")
        : `<p class="muted-text">Sin documentación adjunta.</p>`;

    document.getElementById("historial-siniestro-titulo").innerHTML =
        `<i class="fa-solid fa-eye"></i> Historial del Siniestro #${escapeHtml(s.numero)}`;

    document.getElementById("historial-siniestro-body").innerHTML = `
        <p><strong>Siniestro N°:</strong> #${escapeHtml(s.numero)} | <strong>Fecha:</strong> ${formatDate(s.fecha)} ${!stInfo.closed && dias !== null ? `(${dias} día(s) transcurridos)` : ""}</p>
        <p><strong>Estado:</strong> <span class="badge ${stInfo.badge}">${escapeHtml(stInfo.label)}</span></p>
        ${stInfo.closed ? (() => {
            const diasRes = getDiasResolucionSiniestro(s.fecha, s.fechaCierre);
            const lapiz = `<button type="button" class="pol-acc" onclick="editarFechaCierreHistorial('${escapeAttr(s.id)}')" title="Corregir fecha de cierre" aria-label="Corregir fecha de cierre"><i class="fa-solid fa-pen"></i></button>`;
            return s.fechaCierre
                ? `<div class="cierre-siniestro-box" id="hist-cierre-box"><i class="fa-solid fa-flag-checkered"></i> <span><strong>Fecha de finalización:</strong> ${formatDate(s.fechaCierre)}</span>${lapiz}<span class="cierre-dias"><strong>${diasRes}</strong> día${diasRes === 1 ? "" : "s"} en resolverse</span></div>`
                : `<div class="cierre-siniestro-box" id="hist-cierre-box"><i class="fa-solid fa-flag-checkered"></i> <span><strong>Fecha de finalización:</strong> no registrada (se cerró antes de que Ordoc guardara esta fecha)</span>${lapiz}</div>`;
        })() : ""}
        <p><strong>Asegurado / Cliente:</strong> ${escapeHtml(s.clienteNombre)} (DNI/CUIT: ${escapeHtml(s.clienteDni || "-")})</p>
        <p><strong>Compañía / Póliza:</strong> ${escapeHtml(s.compania)} — Póliza #${escapeHtml(s.polizaNumero)}</p>
        ${(tram.nombre || tram.telefono || tram.mail) ? `
            <div class="tramitador-inline-box" style="margin:0.5rem 0;">
                <strong><i class="fa-solid fa-user-headset"></i> Tramitador asignado:</strong>
                ${tram.nombre ? escapeHtml(tram.nombre) : "Sin nombre"}
                ${tram.telefono ? ` • Tel: ${escapeHtml(tram.telefono)}` : ""}
                ${tram.mail ? ` • Mail: ${escapeHtml(tram.mail)}` : ""}
            </div>
        ` : ""}
        ${s.detalle ? `<p><strong>Detalle / Relato:</strong> ${escapeHtml(s.detalle)}</p>` : ""}
        ${s.avisoTexto && !s.avisoResuelto ? `<p><strong>Aviso programado:</strong> ${escapeHtml(s.avisoTexto)} ${s.avisoFecha ? `(${formatDate(s.avisoFecha)})` : ""} <span class="badge badge-warn">Pendiente</span></p>` : ""}
        <hr>
        <h4>Historial de Gestiones (${gestiones.length})</h4>
        <div class="gestiones-timeline" style="margin-bottom:0.75rem;">${gestionesHtml}</div>
        <hr>
        <h4>Documentación Adjunta (${docs.length})</h4>
        <div class="attachments-list">${docsHtml}</div>
    `;

    document.getElementById("btn-historial-editar-sin").onclick = () => {
        closeModal("modal-historial-siniestro");
        openSiniestroModal(s.id);
    };

    openModal("modal-historial-siniestro");
}

// Corregir la fecha de cierre desde la ficha del siniestro (por si se cerró tarde en Ordoc)
function editarFechaCierreHistorial(siniestroId) {
    const s = DB.getSiniestros().find(item => item.id === siniestroId);
    const box = document.getElementById("hist-cierre-box");
    if (!s || !box) return;
    box.innerHTML = `
        <i class="fa-solid fa-flag-checkered"></i>
        <label for="hist-cierre-input"><strong>Fecha de finalización:</strong></label>
        <input type="date" id="hist-cierre-input" class="cierre-input" value="${escapeAttr(s.fechaCierre || "")}" min="${escapeAttr(s.fecha || "")}" max="${getTodayIsoLocal()}">
        <button type="button" class="btn-primary btn-xs" onclick="guardarFechaCierreHistorial('${escapeAttr(s.id)}')"><i class="fa-solid fa-check"></i> Guardar</button>
        <button type="button" class="btn-outline-dark btn-xs" onclick="verHistorialSiniestro('${escapeAttr(s.id)}')">Cancelar</button>`;
    document.getElementById("hist-cierre-input")?.focus();
}

function guardarFechaCierreHistorial(siniestroId) {
    const s = DB.getSiniestros().find(item => item.id === siniestroId);
    if (!s) return;
    const nueva = document.getElementById("hist-cierre-input")?.value || "";
    const err = errorFechaCierreSiniestro(s.fecha, nueva);
    if (err) { alert(err); document.getElementById("hist-cierre-input")?.focus(); return; }
    if (nueva !== s.fechaCierre) {
        const gestiones = Array.isArray(s.gestiones) ? [...s.gestiones] : [];
        gestiones.unshift({
            id: nextUid("GES"),
            fechaHora: formatNowDateTime(),
            texto: s.fechaCierre
                ? `Fecha de cierre corregida: ${formatDate(s.fechaCierre)} → ${formatDate(nueva)}`
                : `Fecha de cierre cargada: ${formatDate(nueva)}`,
            auto: true
        });
        DB.upsertSiniestro({ ...s, fechaCierre: nueva, gestiones });
        registrarActividad("SINIESTRO", `Se corrigió la fecha de cierre del siniestro #${s.numero} (${s.clienteNombre}): ${formatDate(nueva)}.`);
        renderSiniestros();
    }
    verHistorialSiniestro(s.id);
}

function getFilteredSiniestrosList() {
    const term = normalizeSearchText(document.getElementById("search-siniestros")?.value || "");
    const compFilter = document.getElementById("filter-siniestro-compania")?.value || "TODAS";
    const gestionSort = document.getElementById("sort-siniestros-gestion")?.value || "ANTIGUO_ASC";
    let list = DB.getSiniestros();

    if (siniestroPolizaFilterId) {
        list = list.filter(s => s.polizaId === siniestroPolizaFilterId);
    }

    if (currentSiniestroStatusFilter === "ACTIVOS") {
        list = list.filter(s => !(SINIESTRO_ESTADOS[s.estado]?.closed));
    } else if (currentSiniestroStatusFilter !== "TODOS") {
        list = list.filter(s => s.estado === currentSiniestroStatusFilter);
    }

    if (compFilter !== "TODAS") {
        list = list.filter(s => s.compania === compFilter);
    }

    if (term) {
        list = list.filter(s => {
            const tram = s.tramitador || {};
            const gestTxt = (s.gestiones || []).map(g => `${g.fechaHora} ${g.texto}`).join(" ");
            const hay = [
                s.numero, s.polizaNumero, s.clienteNombre, s.clienteDni, s.compania, s.detalle, s.avisoTexto,
                tram.nombre, tram.telefono, tram.mail, gestTxt
            ].map(normalizeSearchText).join(" ");
            return hay.includes(term);
        });
    }

    if (currentSiniestroStatusFilter === "ACTIVOS") {
        list.sort((a, b) => {
            const da = a.fecha || "";
            const db = b.fecha || "";
            return gestionSort === "NUEVO_DESC" ? db.localeCompare(da) : da.localeCompare(db);
        });
    }

    return list;
}

function renderSiniestros() {
    const allSiniestros = DB.getSiniestros();
    const openCount = allSiniestros.filter(s => !(SINIESTRO_ESTADOS[s.estado]?.closed)).length;
    const badge = document.getElementById("siniestros-open-badge");
    if (badge) {
        if (openCount > 0) {
            badge.textContent = openCount;
            badge.classList.remove("hidden");
        } else {
            badge.classList.add("hidden");
        }
    }

    const tbody = document.getElementById("siniestros-tbody");
    if (!tbody) return;
    renderSiniestroPolizaBanner();
    const setCnt = (id, n) => { const el = document.getElementById(id); if (el) el.textContent = n; };
    setCnt("sin-cnt-todos", allSiniestros.length);
    setCnt("sin-cnt-activos", openCount);
    setCnt("sin-cnt-resueltos", allSiniestros.filter(s => s.estado === "CERRADO_RESUELTO").length);
    setCnt("sin-cnt-rechazados", allSiniestros.filter(s => s.estado === "CERRADO_RECHAZADO").length);

    const allFiltered = getFilteredSiniestrosList();
    const pageSize = getPageSizeValue("page-size-siniestros");
    const pagination = paginateItems(allFiltered, siniestrosCurrentPage, pageSize);
    siniestrosCurrentPage = pagination.currentPage;
    const list = pagination.pageItems;

    tbody.innerHTML = "";
    if (list.length === 0) {
        tbody.innerHTML = `<tr><td colspan="7" class="tabla-vacia">No hay siniestros con este filtro.</td></tr>`;
        renderPaginationBar("siniestros-pagination-bar", pagination, "setSiniestrosPage");
        return;
    }

    const unaSolaCompaniaSin = (document.getElementById("filter-siniestro-compania")?.value || "TODAS") !== "TODAS";

    list.forEach(s => {
        const stInfo = SINIESTRO_ESTADOS[s.estado] || { label: s.estado, badge: "badge-info", closed: false };
        const nDocs = Array.isArray(s.documentos) ? s.documentos.length : 0;
        const gestiones = Array.isArray(s.gestiones) ? s.gestiones : [];
        const tram = s.tramitador || {};
        const diasTranscurridos = getDaysElapsedFromDate(s.fecha);

        // Íconos con el detalle en el globito
        const iconos = [];
        if (s.avisoTexto && !s.avisoResuelto) {
            const tip = `Aviso: ${s.avisoTexto}${s.avisoFecha ? ` (${formatDate(s.avisoFecha)})` : ""}`;
            iconos.push(`<span class="pol-ico pol-ico-aviso" title="${escapeAttr(tip)}" aria-label="${escapeAttr(tip)}"><i class="fa-solid fa-bell"></i></span>`);
        }
        if (s.detalle) {
            const rel = s.detalle.length > 280 ? s.detalle.slice(0, 280) + "…" : s.detalle;
            iconos.push(`<button type="button" class="pol-ico" onclick="verHistorialSiniestro('${s.id}')" title="${escapeAttr(`Relato: ${rel}`)}" aria-label="Ver relato"><i class="fa-solid fa-file-lines"></i></button>`);
        }
        if (nDocs) {
            const tip = `${nDocs} documento${nDocs === 1 ? "" : "s"} adjunto${nDocs === 1 ? "" : "s"}`;
            iconos.push(`<span class="pol-ico" title="${tip}" aria-label="${tip}"><i class="fa-solid fa-paperclip"></i></span>`);
        }

        // Fecha + antigüedad (o cuánto tardó, si está cerrado)
        let fechaSub = "";
        if (stInfo.closed && s.fechaCierre) {
            const diasRes = getDiasResolucionSiniestro(s.fecha, s.fechaCierre);
            fechaSub = `<div class="pol-sub" title="Cerrado el ${formatDate(s.fechaCierre)}">Cerró en ${diasRes} día${diasRes === 1 ? "" : "s"}</div>`;
        } else if (!stInfo.closed && diasTranscurridos !== null) {
            const cls = diasTranscurridos >= SINIESTRO_DIAS_RELOJ ? " pol-sub-aviso" : "";
            fechaSub = `<div class="pol-sub${cls}">${diasTranscurridos === 0 ? "Hoy" : `Hace ${diasTranscurridos} día${diasTranscurridos === 1 ? "" : "s"}`}</div>`;
        }

        // Última gestión en una línea
        let gestionHtml = `<span class="pol-sub">Sin gestiones</span>`;
        if (gestiones.length) {
            const ult = getUltimasGestiones(gestiones, 1)[0];
            const t = parseGestionFechaHora(ult.fechaHora);
            const hace = t ? Math.max(0, Math.floor((Date.now() - t) / 86400000)) : null;
            const cuando = hace === null ? escapeHtml(ult.fechaHora || "") : hace === 0 ? "hoy" : `hace ${hace} día${hace === 1 ? "" : "s"}`;
            gestionHtml = `
                <div class="pol-main pol-trunc-largo" title="${escapeAttr(`${ult.fechaHora || ""} · ${ult.texto || ""}`)}">${escapeHtml(ult.texto || "")}</div>
                <div class="pol-sub">${cuando} · <button type="button" class="pol-link-sub" onclick="verHistorialSiniestro('${s.id}')">${gestiones.length} gestion${gestiones.length === 1 ? "" : "es"}</button></div>`;
        }

        const tramTip = [tram.nombre, tram.telefono, tram.mail].filter(Boolean).join(" · ");
        const compHtml = unaSolaCompaniaSin
            ? `<span class="pol-comp">${escapeHtml(s.compania)}</span>`
            : `<span class="pol-comp"><span class="co-dot ${getCompanyBadgeClass(s.compania)}" aria-hidden="true"></span>${escapeHtml(s.compania)}</span>`;

        const tr = document.createElement("tr");
        const clases = [];
        if (siniestroPolizaFilterId && s.polizaId === siniestroPolizaFilterId) clases.push("row-highlight");
        if (stInfo.closed) clases.push("pol-row-inactiva");
        tr.className = clases.join(" ");
        tr.innerHTML = `
            <td class="pol-col-num">
                <div class="pol-num-line"><button type="button" class="pol-num-link" onclick="verHistorialSiniestro('${s.id}')" title="Ver historial">${escapeHtml(s.numero)}</button>${iconos.length ? `<span class="pol-iconos">${iconos.join("")}</span>` : ""}</div>
            </td>
            <td class="pol-col-vence">
                <div class="pol-main">${formatDate(s.fecha)}</div>
                ${fechaSub}
            </td>
            <td class="pol-col-aseg">
                <div class="pol-main">${escapeHtml(s.clienteNombre)}</div>
                <div class="pol-sub">Póliza ${escapeHtml(s.polizaNumero || "-")}</div>
            </td>
            <td${tramTip ? ` title="${escapeAttr(`Tramitador: ${tramTip}`)}"` : ""}>
                <div class="pol-main">${compHtml}</div>
                ${tram.nombre ? `<div class="pol-sub pol-trunc">${escapeHtml(tram.nombre)}</div>` : ""}
            </td>
            <td class="sin-col-gestion">${gestionHtml}</td>
            <td><span class="sin-estado ${stInfo.closed ? "is-cerrado" : ""} ${s.estado === "CERRADO_RECHAZADO" ? "is-rechazado" : ""}">${escapeHtml(stInfo.label)}</span></td>
            <td class="col-acciones">
                <div class="pol-acciones">
                    <button type="button" class="pol-acc" onclick="verHistorialSiniestro('${s.id}')" title="Ver historial completo" aria-label="Ver historial completo"><i class="fa-solid fa-eye"></i></button>
                    <button type="button" class="pol-acc" onclick="openSiniestroModal('${s.id}')" title="Editar siniestro" aria-label="Editar siniestro"><i class="fa-solid fa-pen"></i></button>
                    <button type="button" class="pol-acc pol-acc-danger" onclick="eliminarSiniestro('${s.id}')" title="Eliminar siniestro" aria-label="Eliminar siniestro"><i class="fa-solid fa-trash"></i></button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });

    renderPaginationBar("siniestros-pagination-bar", pagination, "setSiniestrosPage");
}

function eliminarSiniestro(id) {
    if (!confirm("¿Seguro que desea eliminar este siniestro?")) return;
    const sBorr = DB.getSiniestros().find(s => s.id === id);
    DB.deleteSiniestro(id);
    if (sBorr) registrarActividad("SINIESTRO", `Se eliminó el siniestro #${sBorr.numero} de ${sBorr.clienteNombre}.`);
    expandedSiniestroGestionesIds.delete(id);
    expandedSiniestroRelatoIds.delete(id);
    renderSiniestros();
    syncSystemNotifications();
    renderInicioClosableNotices();
}

// ==========================================
// 7A. SOPORTE ORDOC (problemas, sugerencias y pedidos de plan)
//   Por ahora los pedidos se envían por mail con FormSubmit
//   (servicio gratuito sin servidor propio). Mientras se prueba, todo llega
//   a ginapenelli@gmail.com. Cambiar SOPORTE_EMAIL
//   cuando haya una casilla o sistema de tickets definitivo.
// ==========================================
const SOPORTE_EMAIL = "ginapenelli@gmail.com";
const SOPORTE_ENDPOINT = `https://formsubmit.co/ajax/${SOPORTE_EMAIL}`;
const SOPORTE_CATEGORIAS = {
    PROBLEMA: { label: "Problema", desc: "Algo no funciona o da error", icon: "fa-bug" },
    SUGERENCIA: { label: "Sugerencia", desc: "Una idea para mejorar Ordoc", icon: "fa-lightbulb" },
    PLAN: { label: "Subir de plan", desc: "Quiero ampliar mi plan", icon: "fa-rocket" }
};

function getSoporteTickets() {
    try {
        const list = JSON.parse(localStorage.getItem("mp_soporte_tickets")) || [];
        return Array.isArray(list) ? list : [];
    } catch {
        return [];
    }
}

function saveSoporteTickets(list) {
    localStorage.setItem("mp_soporte_tickets", JSON.stringify(list.slice(0, 200)));
}

function getSoporteUsuario() {
    const perfil = DB.getPasProfile();
    const c = ORDO_CUENTA || {};
    return {
        usuario: document.getElementById("current-user")?.textContent.trim() || c.mail || "usuario",
        mail: perfil.mail || (String(c.mail || "").includes("@") ? c.mail : ""),
        matricula: perfil.matricula || c.matricula || "",
        plan: (window.OrdoAuth && OrdoAuth.PLANES[c.plan]) ? OrdoAuth.PLANES[c.plan].nombre : (c.plan || "")
    };
}

function renderSoporteView() {
    const u = getSoporteUsuario();
    const set = (id, val) => { const el = document.getElementById(id); if (el) el.textContent = val || "—"; };
    set("sop-dato-usuario", u.usuario);
    set("sop-dato-matricula", u.matricula || "Sin cargar en Perfil");
    const mailInp = document.getElementById("sop-mail");
    if (mailInp && !mailInp.value) mailInp.value = u.mail;
    renderSoporteHistorial();
}

function setSoporteCategoria(cat) {
    const hidden = document.getElementById("sop-categoria");
    if (hidden) hidden.value = cat;
    document.querySelectorAll(".sop-cat-card").forEach(card => {
        const on = card.dataset.cat === cat;
        card.classList.toggle("active", on);
        card.setAttribute("aria-checked", on ? "true" : "false");
    });
    const txt = document.getElementById("sop-mensaje");
    if (txt) {
        txt.placeholder = cat === "PROBLEMA"
            ? "Contanos qué pasó: en qué sección estabas, qué hiciste y qué esperabas que pasara."
            : cat === "PLAN"
                ? "Contanos qué necesitás: más usuarios, más pólizas, alguna función en especial..."
                : "Contanos tu idea: qué te gustaría que haga Ordoc y cómo te ayudaría en el día a día.";
    }
}

function generarNumeroTicket() {
    const d = new Date();
    const ymd = `${String(d.getFullYear()).slice(2)}${String(d.getMonth() + 1).padStart(2, "0")}${String(d.getDate()).padStart(2, "0")}`;
    return `ORDOC-${ymd}-${Math.random().toString(36).slice(2, 6).toUpperCase()}`;
}

function armarMailtoSoporte(t) {
    const cuerpo = [
        `Ticket: ${t.numero}`,
        `Categoría: ${SOPORTE_CATEGORIAS[t.categoria]?.label || t.categoria}`,
        `Usuario: ${t.usuario}`,
        `Mail de contacto: ${t.mail}`,
        t.telefono ? `Teléfono: ${t.telefono}` : "",
        t.matricula ? `Matrícula: ${t.matricula}` : "",
        `Cartera: ${t.resumenCartera}`,
        "",
        t.mensaje
    ].filter(l => l !== null).join("\n");
    return `mailto:${SOPORTE_EMAIL}?subject=${encodeURIComponent(`[Ordoc] ${SOPORTE_CATEGORIAS[t.categoria]?.label || "Pedido"} — ${t.numero}`)}&body=${encodeURIComponent(cuerpo)}`;
}

async function enviarTicketSoporte(ev) {
    if (ev) ev.preventDefault();
    const categoria = document.getElementById("sop-categoria")?.value || "";
    const mensaje = (document.getElementById("sop-mensaje")?.value || "").trim();
    const mail = (document.getElementById("sop-mail")?.value || "").trim();
    const telefono = (document.getElementById("sop-telefono")?.value || "").trim();
    const errorEl = document.getElementById("sop-error");
    const mostrarError = msg => { if (errorEl) { errorEl.textContent = msg; errorEl.classList.toggle("hidden", !msg); } };

    if (!SOPORTE_CATEGORIAS[categoria]) return mostrarError("Elegí una categoría: problema, sugerencia o subir de plan.");
    if (mensaje.length < 10) return mostrarError("Contanos un poco más en el pedido (al menos 10 caracteres).");
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(mail)) return mostrarError("Escribí un mail de contacto válido para que el soporte pueda responderte.");
    mostrarError("");

    const u = getSoporteUsuario();
    const polizas = DB.getPolizas();
    const ticket = {
        id: nextUid("TCK"),
        numero: generarNumeroTicket(),
        categoria,
        mensaje,
        mail,
        telefono,
        usuario: u.usuario,
        matricula: u.matricula,
        resumenCartera: `${u.plan ? `Plan ${u.plan} · ` : ""}${DB.getClientes().length} asegurados · ${polizas.length} pólizas (${polizas.filter(p => getPolizaVigenciaStatus(p) === "VIGENTE").length} vigentes) · ${DB.getCompanias().length} compañías`,
        fechaHora: formatNowDateTime(),
        estado: "ENVIANDO"
    };

    const btn = document.getElementById("sop-btn-enviar");
    if (btn) { btn.disabled = true; btn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Enviando...`; }

    let enviado = false;
    try {
        const resp = await fetch(SOPORTE_ENDPOINT, {
            method: "POST",
            headers: { "Content-Type": "application/json", "Accept": "application/json" },
            body: JSON.stringify({
                _subject: `[Ordoc] ${SOPORTE_CATEGORIAS[categoria].label} — ${ticket.numero}`,
                _template: "table",
                _captcha: "false",
                _replyto: mail,
                "Ticket": ticket.numero,
                "Categoría": SOPORTE_CATEGORIAS[categoria].label,
                "Usuario": ticket.usuario,
                "Mail de contacto": mail,
                "Teléfono": telefono || "-",
                "Matrícula": ticket.matricula || "-",
                "Cartera": ticket.resumenCartera,
                "Fecha": ticket.fechaHora,
                "Pedido": mensaje
            })
        });
        const data = await resp.json().catch(() => ({}));
        enviado = resp.ok && (data.success === true || data.success === "true");
    } catch (err) {
        console.error("Soporte: no se pudo enviar", err);
        enviado = false;
    }

    // Además del mail, el pedido queda en el panel interno de Ordoc
    try {
        const A = await ordoAuthListo;
        const guardado = await A.crearTicket({
            numero: ticket.numero,
            categoria,
            mensaje,
            mail,
            telefono,
            usuario: ticket.usuario,
            resumen: ticket.resumenCartera
        });
        // Solo cuenta como "enviado" si llegó el mail: guardarlo en el panel no alcanza
        // (así, si el mail falla, se ofrece mandarlo a mano a SOPORTE_EMAIL)
        if (!guardado) console.warn("Soporte: el pedido no se guardó en el panel interno");
    } catch (err) {
        console.error("Soporte: no se pudo guardar en el panel", err);
    }

    ticket.estado = enviado ? "ENVIADO" : "PENDIENTE";
    saveSoporteTickets([ticket, ...getSoporteTickets()]);
    registrarActividad("SOPORTE", `Se ${enviado ? "envió" : "registró"} el pedido de soporte ${ticket.numero} (${SOPORTE_CATEGORIAS[categoria].label}).`);

    if (btn) { btn.disabled = false; btn.innerHTML = `<i class="fa-solid fa-paper-plane"></i> Enviar pedido`; }
    mostrarResultadoSoporte(ticket);
}

function mostrarResultadoSoporte(ticket) {
    const form = document.getElementById("form-soporte");
    const res = document.getElementById("sop-resultado");
    if (!form || !res) return;
    const ok = ticket.estado === "ENVIADO";
    res.innerHTML = `
        <div class="sop-ok-icon ${ok ? "" : "is-pend"}"><i class="fa-solid ${ok ? "fa-circle-check" : "fa-envelope-open-text"}"></i></div>
        <h3>${ok ? "¡Recibimos tu pedido!" : "Tu pedido quedó registrado"}</h3>
        <p>${ok
            ? "El soporte de Ordoc se comunicará con vos lo antes posible."
            : "No pudimos enviarlo automáticamente. Tocá «Enviar por mail» para mandarlo desde tu correo y el soporte de Ordoc se comunicará con vos lo antes posible."}</p>
        <p class="muted-text">N° de pedido: <strong>${escapeHtml(ticket.numero)}</strong> · Te respondemos a ${escapeHtml(ticket.mail)}</p>
        <div class="sop-res-actions">
            ${ok ? "" : `<a class="btn-primary btn-sm" style="text-decoration:none;" href="${escapeAttr(armarMailtoSoporte(ticket))}" onclick="marcarTicketEnviadoPorMail('${ticket.id}')"><i class="fa-solid fa-envelope"></i> Enviar por mail</a>`}
            <button type="button" class="btn-outline-dark btn-sm" onclick="nuevoTicketSoporte()"><i class="fa-solid fa-plus"></i> Hacer otro pedido</button>
        </div>`;
    form.classList.add("hidden");
    res.classList.remove("hidden");
    renderSoporteHistorial();
}

function marcarTicketEnviadoPorMail(ticketId) {
    const list = getSoporteTickets().map(t => t.id === ticketId ? { ...t, estado: "ENVIADO_MAIL" } : t);
    saveSoporteTickets(list);
    setTimeout(() => {
        const res = document.getElementById("sop-resultado");
        if (res) {
            const p = res.querySelector("p");
            if (p) p.textContent = "¡Listo! El soporte de Ordoc se comunicará con vos lo antes posible.";
        }
        renderSoporteHistorial();
    }, 400);
}

function nuevoTicketSoporte() {
    const form = document.getElementById("form-soporte");
    const res = document.getElementById("sop-resultado");
    if (form) {
        const mailPrev = document.getElementById("sop-mail")?.value || "";
        form.reset();
        document.getElementById("sop-mail").value = mailPrev;
        form.classList.remove("hidden");
    }
    setSoporteCategoria("");
    if (res) res.classList.add("hidden");
}

function renderSoporteHistorial() {
    const cont = document.getElementById("sop-historial");
    if (!cont) return;
    const list = getSoporteTickets();
    if (list.length === 0) {
        cont.innerHTML = `<p class="muted-text">Todavía no enviaste pedidos al soporte.</p>`;
        return;
    }
    const estadoTxt = { ENVIADO: ["Enviado", "badge-auto"], ENVIADO_MAIL: ["Enviado por mail", "badge-auto"], PENDIENTE: ["Sin enviar", "badge-warn"] };
    cont.innerHTML = list.slice(0, 20).map(t => {
        const cat = SOPORTE_CATEGORIAS[t.categoria] || { label: t.categoria, icon: "fa-ticket" };
        const [txt, cls] = estadoTxt[t.estado] || ["Registrado", "badge-info"];
        return `
            <div class="sop-ticket-row">
                <div class="sop-ticket-head">
                    <span class="sop-ticket-cat"><i class="fa-solid ${cat.icon}"></i> ${escapeHtml(cat.label)}</span>
                    <span class="badge ${cls}">${txt}</span>
                </div>
                <div class="sop-ticket-msg">${escapeHtml(t.mensaje)}</div>
                <div class="muted-text">${escapeHtml(t.numero)} · ${escapeHtml(t.fechaHora)}
                    ${t.estado === "PENDIENTE" ? ` · <a href="${escapeAttr(armarMailtoSoporte(t))}" onclick="marcarTicketEnviadoPorMail('${t.id}')">Enviar por mail</a>` : ""}
                </div>
            </div>`;
    }).join("");
}

// ---------- Montaje: pestaña Soporte, premio/etiquetas en pólizas y filtros de la campanita ----------
// (se arma desde acá, igual que Comercial, para no tener que tocar index.html)
(function montarMejorasOrdo() {
    // 1) Pestaña "Soporte" en la barra lateral (después de Perfil)
    const navPerfil = document.querySelector('.nav-tab[data-tab="perfil"]');
    if (navPerfil && !document.querySelector('.nav-tab[data-tab="soporte"]')) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "nav-tab";
        btn.dataset.tab = "soporte";
        btn.setAttribute("onclick", "switchMainTab('soporte')");
        btn.innerHTML = `<i class="fa-solid fa-headset"></i> <span>Soporte</span>`;
        navPerfil.insertAdjacentElement("afterend", btn);
    }

    // 2) Vista de Soporte
    const main = document.querySelector(".main-content");
    if (main && !document.getElementById("view-soporte")) {
        const view = document.createElement("div");
        view.id = "view-soporte";
        view.className = "hidden";
        view.innerHTML = `
            <div class="actions-header">
                <h2><i class="fa-solid fa-headset"></i> Soporte Ordoc</h2>
            </div>
            <p class="muted-text sop-intro">¿Encontraste un problema, tenés una idea para mejorar la web o querés subir de plan? Escribinos y te respondemos.</p>
            <div class="sop-layout">
                <div class="compania-detail-panel sop-main">
                    <form id="form-soporte" novalidate>
                        <h3 class="section-subtitle"><i class="fa-solid fa-user-check"></i> Tus datos</h3>
                        <div class="sop-datos">
                            <div class="sop-dato"><span class="muted-text">Usuario</span><strong id="sop-dato-usuario">—</strong></div>
                            <div class="sop-dato"><span class="muted-text">Matrícula</span><strong id="sop-dato-matricula">—</strong></div>
                        </div>
                        <div class="form-grid">
                            <div class="input-group">
                                <label for="sop-mail">Mail de contacto *</label>
                                <input type="email" id="sop-mail" placeholder="Donde querés recibir la respuesta">
                            </div>
                            <div class="input-group">
                                <label for="sop-telefono">Teléfono (opcional)</label>
                                <input type="tel" id="sop-telefono" placeholder="Ej: 3464 123456">
                            </div>
                        </div>

                        <h3 class="section-subtitle"><i class="fa-solid fa-tag"></i> ¿Sobre qué es tu pedido? *</h3>
                        <input type="hidden" id="sop-categoria" value="">
                        <div class="sop-cats" role="radiogroup" aria-label="Categoría del pedido">
                            ${Object.entries(SOPORTE_CATEGORIAS).map(([k, c]) => `
                                <button type="button" class="sop-cat-card" data-cat="${k}" role="radio" aria-checked="false" onclick="setSoporteCategoria('${k}')">
                                    <i class="fa-solid ${c.icon}"></i>
                                    <strong>${c.label}</strong>
                                    <span>${c.desc}</span>
                                </button>`).join("")}
                        </div>

                        <div class="input-group">
                            <label for="sop-mensaje">Tu pedido *</label>
                            <textarea id="sop-mensaje" rows="6" maxlength="3000" placeholder="Contanos con el mayor detalle posible."></textarea>
                        </div>
                        <p id="sop-error" class="error-msg hidden"></p>
                        <div class="sop-footer">
                            <span class="muted-text"><i class="fa-solid fa-circle-info"></i> El pedido se envía con tus datos de usuario y un resumen de tu cartera para ayudarte más rápido.</span>
                            <button type="submit" id="sop-btn-enviar" class="btn-primary"><i class="fa-solid fa-paper-plane"></i> Enviar pedido</button>
                        </div>
                    </form>
                    <div id="sop-resultado" class="sop-resultado hidden" role="status" aria-live="polite"></div>
                </div>
                <aside class="compania-detail-panel sop-side">
                    <h3 class="section-subtitle"><i class="fa-solid fa-clock-rotate-left"></i> Mis pedidos</h3>
                    <div id="sop-historial"></div>
                </aside>
            </div>`;
        main.appendChild(view);
        view.querySelector("#form-soporte").addEventListener("submit", enviarTicketSoporte);
    }

    // 3) Filtro por etiqueta en Pólizas
    const efectivoField = document.querySelector("#view-polizas .filter-field-check");
    if (efectivoField && !document.getElementById("filter-pol-etiqueta")) {
        const f = document.createElement("div");
        f.className = "filter-field";
        f.innerHTML = `
            <label for="filter-pol-etiqueta"><i class="fa-solid fa-bookmark"></i> Etiqueta</label>
            <select id="filter-pol-etiqueta" onchange="onPolizaFilterChange()">
                <option value="TODAS">Todas</option>
            </select>`;
        efectivoField.insertAdjacentElement("beforebegin", f);
    }

    // 4) Premio mensual y etiquetas en la ventana de la póliza (antes de los adjuntos)
    const adjBox = document.getElementById("pol-adjuntos-input")?.closest(".bien-box");
    if (adjBox && !document.getElementById("pol-premios-box")) {
        adjBox.insertAdjacentHTML("beforebegin", `
            <div id="pol-premios-box" class="bien-box premios-box">
                <h4><i class="fa-solid fa-money-bill-trend-up"></i> Premio mensual (historial de aumentos)</h4>
                <p class="muted-text" style="margin-bottom:0.5rem;">Cargá cuánto paga y desde qué fecha. Ej: 08/12/26 → 35.000 y 08/01/27 → 47.000: Ordoc calcula y marca el aumento.</p>
                <div class="inline-form premio-add-row">
                    <input type="date" id="pol-premio-fecha" title="Fecha desde la que rige el premio">
                    <input type="text" id="pol-premio-monto" inputmode="decimal" placeholder="Monto (Ej: 35.000)"
                        onkeydown="if(event.key==='Enter'){event.preventDefault(); agregarPremioPolizaTemp();}">
                    <button type="button" class="btn-secondary btn-xs" onclick="agregarPremioPolizaTemp()"><i class="fa-solid fa-plus"></i> Agregar premio</button>
                </div>
                <div id="pol-premios-list" style="margin-top:0.55rem;"></div>
            </div>
            <div class="bien-box">
                <h4><i class="fa-solid fa-bookmark"></i> Etiquetas de la póliza</h4>
                <div id="pol-etiquetas-seleccionadas" class="etiquetas-chips-wrap"></div>
                <div style="display:flex; gap:0.4rem; margin-top:0.45rem;">
                    <input type="text" id="pol-nueva-etiqueta" class="inline-field-input" style="max-width:none; margin-top:0;" placeholder="Ej: Recotizar, Para ver, Pasar a otra compañía..."
                        onkeydown="if(event.key==='Enter'){event.preventDefault(); agregarEtiquetaPolizaModal();}">
                    <button type="button" class="btn-secondary btn-xs" onclick="agregarEtiquetaPolizaModal()"><i class="fa-solid fa-plus"></i> Agregar</button>
                </div>
                <div id="pol-etiquetas-existentes-bar" class="etiquetas-chips-wrap" style="margin-top:0.4rem;"></div>
            </div>`);
    }

    // 5) Campanita: filtros Todo / Avisos / Actividad
    const filtrosHtml = `
        <div class="notif-filtros" role="tablist">
            <button type="button" class="chip-btn active" data-notif-filtro="TODAS" onclick="setNotifFiltro('TODAS')">Todo</button>
            <button type="button" class="chip-btn" data-notif-filtro="AVISOS" onclick="setNotifFiltro('AVISOS')"><i class="fa-solid fa-bell"></i> Avisos</button>
            <button type="button" class="chip-btn" data-notif-filtro="ACTIVIDAD" onclick="setNotifFiltro('ACTIVIDAD')"><i class="fa-solid fa-clock-rotate-left"></i> Actividad</button>
        </div>`;
    const ddHeader = document.querySelector("#notif-dropdown .notif-dropdown-header");
    if (ddHeader && !document.querySelector("#notif-dropdown .notif-filtros")) {
        ddHeader.insertAdjacentHTML("afterend", filtrosHtml);
    }
    const modalNotif = document.getElementById("modal-notificaciones");
    if (modalNotif && !modalNotif.querySelector(".notif-filtros")) {
        const titulo = modalNotif.querySelector(".modal-header h3");
        if (titulo) titulo.innerHTML = `<i class="fa-solid fa-bell"></i> Notificaciones y registro de actividad`;
        const tableWrap = modalNotif.querySelector(".table-responsive");
        if (tableWrap) {
            tableWrap.insertAdjacentHTML("beforebegin", `
                <div class="notif-modal-toolbar">
                    ${filtrosHtml}
                    <input type="text" id="notif-search" placeholder="Buscar (Ej: un asegurado, una póliza, «importó»...)" oninput="renderAllNotificationsModal()">
                </div>`);
        }
    }
})();

// ---------- Estilos de las mejoras (en vez de styles.css) ----------
(function agregarEstilosMejorasOrdo() {
    if (document.getElementById("estilos-mejoras-ordo")) return;
    const st = document.createElement("style");
    st.id = "estilos-mejoras-ordo";
    st.textContent = `
/* ---- Pólizas: la fila de filtros suma "Etiqueta" ---- */
@media (min-width: 961px) {
    .polizas-filter-row { grid-template-columns: repeat(4, minmax(130px, 1fr)) auto auto; }
}

/* ---- Premio mensual ---- */
.premio-add-row input[type="date"] { max-width: 170px; }
.premio-add-row input[type="text"] { max-width: 190px; }
.premios-list { display: flex; flex-direction: column; gap: 0.35rem; }
.premio-row {
    display: flex; align-items: center; flex-wrap: wrap; gap: 0.35rem 0.75rem;
    padding: 0.42rem 0.65rem; background: var(--bg-card); border: 1px solid var(--border-color);
    border-radius: 7px; font-size: 0.82rem;
}
.premio-row.is-actual { border-color: #93c5fd; box-shadow: inset 3px 0 0 var(--primary); }
.premio-fecha { font-weight: 600; min-width: 5.6rem; color: var(--text-muted); }
.premio-monto { font-weight: 700; min-width: 7rem; }
.premio-var { display: inline-flex; align-items: center; gap: 0.25rem; padding: 0.1rem 0.5rem; border-radius: 999px; font-size: 0.72rem; font-weight: 700; }
.premio-var-sube { background: #fee2e2; color: #b91c1c; }
.premio-var-baja { background: #dcfce7; color: #15803d; }
.premio-var-igual, .premio-var-base { background: #f1f5f9; color: #475569; font-weight: 600; }
.premio-actual-tag { font-size: 0.66rem; font-weight: 800; letter-spacing: 0.04em; text-transform: uppercase; color: var(--primary); }
.premio-remove { margin-left: auto; background: transparent; color: var(--text-muted); width: 1.5rem; height: 1.5rem; padding: 0; font-size: 0.8rem; }
.premio-remove:hover { background: #fee2e2; color: #b91c1c; }
.premio-resumen { font-size: 0.8rem; margin-bottom: 0.45rem; padding: 0.4rem 0.6rem; border-radius: 7px; background: #eff6ff; border: 1px solid #bfdbfe; color: #1e3a8a; }
.premios-title { color: var(--primary); margin-bottom: 0.5rem; font-size: 0.9rem; }
.premio-mini { margin-top: 0.3rem; font-size: 0.72rem; color: var(--text-muted); display: flex; align-items: center; gap: 0.3rem; flex-wrap: wrap; }
.premio-var-mini { display: inline-flex; align-items: center; gap: 0.15rem; padding: 0 0.35rem; border-radius: 999px; font-weight: 700; font-size: 0.68rem; }

/* ---- Etiquetas de póliza ---- */
.etiqueta-chip.etiqueta-poliza { background: #f1f5f9; color: #334155; border-color: #cbd5e1; }
.etiqueta-chip.etq-pol-recotizar { background: #ffedd5; color: #c2410c; border-color: #fed7aa; }
.etiqueta-chip.etq-pol-ver { background: #e0f2fe; color: #0369a1; border-color: #bae6fd; }
#policies-tbody .etiquetas-chips-wrap .etiqueta-chip { font-size: 0.66rem; padding: 0.08rem 0.45rem; }
.detalle-etiquetas-pol { display: flex; align-items: center; flex-wrap: wrap; gap: 0.35rem; margin-bottom: 0.45rem; font-size: 0.86rem; }
.etiqueta-preset-btn.is-on { background: #dbeafe; border-style: solid; border-color: #93c5fd; color: #1e3a8a; font-weight: 600; }
.etiqueta-preset-btn.is-on.etq-pol-recotizar { background: #ffedd5; color: #c2410c; border-color: #fdba74; }
.etiqueta-preset-btn.is-on.etq-pol-ver { background: #e0f2fe; color: #0369a1; border-color: #7dd3fc; }

/* ---- Campanita: filtros y registro de actividad ---- */
.notif-filtros { display: flex; gap: 0.3rem; flex-wrap: wrap; }
#notif-dropdown .notif-filtros { padding: 0.45rem 0.85rem; border-bottom: 1px solid var(--border-color); }
#notif-dropdown .chip-btn { font-size: 0.72rem; padding: 0.25rem 0.6rem; }
.notif-item-icon { display: inline-flex; width: 1rem; justify-content: center; color: var(--primary); }
.notif-dropdown-item.is-actividad .notif-item-icon { color: #64748b; }
.notif-modal-toolbar { display: flex; justify-content: space-between; align-items: center; gap: 0.6rem; flex-wrap: wrap; margin-bottom: 0.7rem; }
.notif-modal-toolbar input { flex: 1; min-width: 200px; max-width: 340px; padding: 0.45rem 0.7rem; border: 1px solid #cbd5e1; border-radius: 7px; font-size: 0.84rem; font-family: inherit; background: #fff; color: var(--text-main); }
.badge-actividad { background: #f1f5f9; color: #334155; border: 1px solid #e2e8f0; }
.notif-row-unread td { background: #eff6ff; }

/* ---- Soporte ---- */
.sop-intro { font-size: 0.86rem; margin: -0.4rem 0 1rem; }
.sop-layout { display: grid; grid-template-columns: minmax(0, 1.7fr) minmax(260px, 1fr); gap: 1rem; align-items: start; }
.sop-datos { display: flex; flex-wrap: wrap; gap: 0.6rem; margin-bottom: 0.8rem; }
.sop-dato { display: flex; flex-direction: column; padding: 0.5rem 0.8rem; background: var(--bg-main); border: 1px solid var(--border-color); border-radius: 8px; min-width: 160px; }
.sop-cats { display: grid; grid-template-columns: repeat(3, 1fr); gap: 0.6rem; margin-bottom: 0.9rem; }
.sop-cat-card {
    flex-direction: column; align-items: flex-start; gap: 0.2rem; text-align: left;
    padding: 0.8rem 0.9rem; background: var(--bg-card); border: 1.5px solid var(--border-color);
    border-radius: 10px; color: var(--text-main); font-weight: 400;
}
.sop-cat-card i { font-size: 1.1rem; color: var(--primary); margin-bottom: 0.2rem; }
.sop-cat-card strong { font-size: 0.9rem; }
.sop-cat-card span { font-size: 0.75rem; color: var(--text-muted); }
.sop-cat-card:hover { border-color: #93c5fd; background: #f8fafc; }
.sop-cat-card.active { border-color: var(--primary); background: #eff6ff; box-shadow: 0 0 0 3px rgba(15, 76, 129, 0.12); }
.sop-footer { display: flex; justify-content: space-between; align-items: center; gap: 0.8rem; flex-wrap: wrap; padding-top: 0.75rem; border-top: 1px solid var(--border-color); }
.sop-footer .muted-text { flex: 1; min-width: 200px; }
.sop-resultado { text-align: center; padding: 1.6rem 1rem; }
.sop-resultado h3 { color: var(--primary-dark); margin-bottom: 0.4rem; font-size: 1.2rem; }
.sop-resultado p { margin-bottom: 0.45rem; font-size: 0.92rem; }
.sop-ok-icon { font-size: 2.6rem; color: var(--secondary); margin-bottom: 0.4rem; }
.sop-ok-icon.is-pend { color: var(--warning); }
.sop-res-actions { display: flex; gap: 0.5rem; justify-content: center; flex-wrap: wrap; margin-top: 0.9rem; }
.sop-ticket-row { padding: 0.6rem 0.7rem; border: 1px solid var(--border-color); border-radius: 8px; margin-bottom: 0.5rem; background: var(--bg-card); }
.sop-ticket-head { display: flex; justify-content: space-between; align-items: center; gap: 0.5rem; margin-bottom: 0.25rem; }
.sop-ticket-cat { font-size: 0.8rem; font-weight: 700; color: var(--primary-dark); }
.sop-ticket-msg { font-size: 0.8rem; margin-bottom: 0.25rem; display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden; word-break: break-word; }
@media (max-width: 960px) { .sop-layout { grid-template-columns: 1fr; } }
@media (max-width: 720px) { .sop-cats { grid-template-columns: 1fr; } }

/* ---- Modo oscuro ---- */
html[data-theme="dark"] .premio-row.is-actual { border-color: #233851; }
html[data-theme="dark"] .premio-var-sube { background: #3b1518; color: #fca5a5; }
html[data-theme="dark"] .premio-var-baja { background: #12301f; color: #86efac; }
html[data-theme="dark"] .premio-var-igual, html[data-theme="dark"] .premio-var-base { background: #1a222d; color: #b6c0ce; }
html[data-theme="dark"] .premio-actual-tag, html[data-theme="dark"] .premios-title { color: #8fbbef; }
html[data-theme="dark"] .premio-remove:hover { background: #3b1518; color: #fca5a5; }
html[data-theme="dark"] .premio-resumen { background: #0f2238; color: #bcd7f5; border-color: #1d3a5c; }
html[data-theme="dark"] .etiqueta-chip.etiqueta-poliza { background: #1a222d; color: #c0cbd9; border-color: #263342; }
html[data-theme="dark"] .etiqueta-chip.etq-pol-recotizar { background: #3d2310; color: #fdba74; border-color: #5a3416; }
html[data-theme="dark"] .etiqueta-chip.etq-pol-ver { background: #14222c; color: #94d3f6; border-color: #1e3846; }
html[data-theme="dark"] .etiqueta-preset-btn.is-on { background: #111a26; border-color: #233851; color: #a9cdf5; }
html[data-theme="dark"] .etiqueta-preset-btn.is-on.etq-pol-recotizar { background: #3d2310; color: #fdba74; border-color: #5a3416; }
html[data-theme="dark"] .etiqueta-preset-btn.is-on.etq-pol-ver { background: #14222c; color: #94d3f6; border-color: #1e3846; }
html[data-theme="dark"] .notif-item-icon { color: #8fbbef; }
html[data-theme="dark"] .notif-modal-toolbar input { background: #11161c; border-color: #263342; }
html[data-theme="dark"] .badge-actividad { background: #1a222d; color: #c0cbd9; border-color: #263342; }
html[data-theme="dark"] .notif-row-unread td { background: #111a26; }
html[data-theme="dark"] .sop-cat-card:hover { background: #111a22; border-color: #233851; }
html[data-theme="dark"] .sop-cat-card.active { background: #111a26; border-color: var(--primary); }
html[data-theme="dark"] .sop-cat-card i { color: #8fbbef; }
html[data-theme="dark"] .sop-resultado h3, html[data-theme="dark"] .sop-ticket-cat { color: #a9cdf5; }
`;
    document.head.appendChild(st);
})();

// ==========================================
// 7B. INICIO: RECORDATORIOS Y PEDIDOS A COMPAÑÍAS
// ==========================================
function renderHomeNotes() {
    const recListEl = document.getElementById("home-recordatorios-list");
    const pedListEl = document.getElementById("home-pedidos-list");
    if (!recListEl || !pedListEl) return;

    const notes = DB.getHomeNotes();

    // En el Inicio solo se muestran los PENDIENTES; los listos pasan al registro ("Ver registro")
    const recPendientes = notes.recordatorios.filter(r => !r.hecho);
    const pedPendientes = notes.pedidosCompanias.filter(p => !p.resuelto);

    const recCount = document.getElementById("home-registro-rec-count");
    if (recCount) recCount.textContent = notes.recordatorios.length;
    const pedCount = document.getElementById("home-registro-ped-count");
    if (pedCount) pedCount.textContent = notes.pedidosCompanias.length;

    if (recPendientes.length === 0) {
        recListEl.innerHTML = `<p class="muted-text">${notes.recordatorios.length > 0 ? "No hay recordatorios pendientes. Los listos están en el registro." : "No hay recordatorios cargados todavía."}</p>`;
    } else {
        recListEl.innerHTML = recPendientes.map(r => `
            <div class="home-note-row">
                <label class="checkbox-label" style="margin:0; flex:1;">
                    <input type="checkbox" onchange="toggleRecordatorioHome('${r.id}')">
                    <span>${escapeHtml(r.texto)}</span>
                </label>
                <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarRecordatorioHome('${r.id}')" title="Eliminar">×</button>
            </div>
        `).join("");
    }

    if (pedPendientes.length === 0) {
        pedListEl.innerHTML = `<p class="muted-text">${notes.pedidosCompanias.length > 0 ? "No hay pedidos pendientes. Los listos están en el registro." : "No hay pedidos a compañías registrados todavía."}</p>`;
    } else {
        pedListEl.innerHTML = pedPendientes.map(p => `
            <div class="home-note-row">
                <label class="checkbox-label" style="margin:0; flex:1;">
                    <input type="checkbox" onchange="togglePedidoCompaniaHome('${p.id}')">
                    <span>
                        ${p.compania ? `<span class="badge badge-info">${escapeHtml(p.compania)}</span> ` : ""}
                        ${escapeHtml(p.texto)}
                        ${p.fecha ? `<small class="muted-text"> (${formatDate(p.fecha)})</small>` : ""}
                    </span>
                </label>
                <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarPedidoCompaniaHome('${p.id}')" title="Eliminar">×</button>
            </div>
        `).join("");
    }

    refreshRegistroHomeIfOpen();
}

// ----- Registro (ventana emergente) de recordatorios y pedidos -----
let registroHomeKind = "pedidos";

function openRegistroHome(kind) {
    registroHomeKind = kind === "recordatorios" ? "recordatorios" : "pedidos";
    const search = document.getElementById("registro-home-search");
    const filter = document.getElementById("registro-home-filter");
    if (search) search.value = "";
    if (filter) filter.value = "TODOS";
    renderRegistroHome();
    openModal("modal-registro-home");
}

function refreshRegistroHomeIfOpen() {
    const modal = document.getElementById("modal-registro-home");
    if (modal && !modal.classList.contains("hidden")) renderRegistroHome();
}

function renderRegistroHome() {
    const body = document.getElementById("registro-home-body");
    const titulo = document.getElementById("registro-home-titulo");
    if (!body) return;

    const esRec = registroHomeKind === "recordatorios";
    if (titulo) {
        titulo.innerHTML = esRec
            ? `<i class="fa-solid fa-clock-rotate-left"></i> Registro de Recordatorios`
            : `<i class="fa-solid fa-clock-rotate-left"></i> Registro de Pedidos a Compañías`;
    }

    const notes = DB.getHomeNotes();
    const term = normalizeSearchText(document.getElementById("registro-home-search")?.value || "");
    const filtro = document.getElementById("registro-home-filter")?.value || "TODOS";

    let items = (esRec ? notes.recordatorios : notes.pedidosCompanias).map(it => ({
        ...it,
        _listo: esRec ? !!it.hecho : !!it.resuelto
    }));

    if (filtro === "PENDIENTES") items = items.filter(it => !it._listo);
    if (filtro === "LISTOS") items = items.filter(it => it._listo);
    if (term) {
        items = items.filter(it => normalizeSearchText(`${it.texto} ${it.compania || ""}`).includes(term));
    }

    // Pendientes primero, luego listos
    items.sort((a, b) => Number(a._listo) - Number(b._listo));

    if (items.length === 0) {
        body.innerHTML = `<p class="muted-text">No hay elementos en el registro con este filtro.</p>`;
        return;
    }

    body.innerHTML = items.map(it => {
        const fechaListo = esRec ? it.hechoEn : it.resueltoEn;
        const estadoBadge = it._listo
            ? `<span class="badge badge-auto"><i class="fa-solid fa-check"></i> Listo</span>`
            : `<span class="badge badge-warn">Pendiente</span>`;
        const fechas = [
            it.fecha ? `Cargado: ${formatDate(it.fecha)}` : "",
            (it._listo && fechaListo) ? `Listo: ${formatDate(fechaListo)}` : ""
        ].filter(Boolean).join(" • ");
        const idEsc = escapeAttr(it.id);
        return `
            <div class="registro-home-row ${it._listo ? "is-done" : ""}">
                <div class="registro-home-main">
                    <div>
                        ${estadoBadge}
                        ${it.compania ? `<span class="badge badge-info">${escapeHtml(it.compania)}</span>` : ""}
                    </div>
                    <div class="registro-home-text">${escapeHtml(it.texto)}</div>
                    ${fechas ? `<div class="muted-text" style="font-size:0.72rem;">${fechas}</div>` : ""}
                </div>
                <div class="actions-cell">
                    ${it._listo
                        ? `<button type="button" class="btn-secondary btn-xs" onclick="reabrirItemRegistroHome('${idEsc}')" title="Volver a ponerlo como pendiente"><i class="fa-solid fa-rotate-left"></i> Volver a pendiente</button>`
                        : `<button type="button" class="btn-primary btn-xs" onclick="completarItemRegistroHome('${idEsc}')" title="Marcar como listo"><i class="fa-solid fa-check"></i> Listo</button>`}
                    <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarItemRegistroHome('${idEsc}')" title="Eliminar del registro">×</button>
                </div>
            </div>
        `;
    }).join("");
}

function setItemHomeListo(id, listo) {
    const notes = DB.getHomeNotes();
    const hoy = getTodayIsoLocal();
    if (registroHomeKind === "recordatorios") {
        notes.recordatorios = notes.recordatorios.map(r => r.id === id
            ? { ...r, hecho: listo, hechoEn: listo ? hoy : "" } : r);
    } else {
        notes.pedidosCompanias = notes.pedidosCompanias.map(p => p.id === id
            ? { ...p, resuelto: listo, resueltoEn: listo ? hoy : "" } : p);
    }
    DB.saveHomeNotes(notes);
    renderHomeNotes();
}

function reabrirItemRegistroHome(id) { setItemHomeListo(id, false); }
function completarItemRegistroHome(id) { setItemHomeListo(id, true); }

function eliminarItemRegistroHome(id) {
    if (!confirm("¿Eliminar definitivamente este elemento del registro?")) return;
    const notes = DB.getHomeNotes();
    if (registroHomeKind === "recordatorios") {
        notes.recordatorios = notes.recordatorios.filter(r => r.id !== id);
    } else {
        notes.pedidosCompanias = notes.pedidosCompanias.filter(p => p.id !== id);
    }
    DB.saveHomeNotes(notes);
    renderHomeNotes();
}

function agregarRecordatorioHome() {
    const inp = document.getElementById("home-recordatorio-input");
    if (!inp) return;
    const texto = inp.value.trim();
    if (!texto) return;
    const notes = DB.getHomeNotes();
    notes.recordatorios.unshift({ id: nextUid("REC"), texto, hecho: false });
    DB.saveHomeNotes(notes);
    inp.value = "";
    renderHomeNotes();
}

function toggleRecordatorioHome(id) {
    const notes = DB.getHomeNotes();
    notes.recordatorios = notes.recordatorios.map(r => r.id === id
        ? { ...r, hecho: !r.hecho, hechoEn: !r.hecho ? getTodayIsoLocal() : "" } : r);
    DB.saveHomeNotes(notes);
    renderHomeNotes();
}

function eliminarRecordatorioHome(id) {
    const notes = DB.getHomeNotes();
    notes.recordatorios = notes.recordatorios.filter(r => r.id !== id);
    DB.saveHomeNotes(notes);
    renderHomeNotes();
}

function agregarPedidoCompaniaHome() {
    const compInp = document.getElementById("home-pedido-comp");
    const txtInp = document.getElementById("home-pedido-input");
    if (!txtInp) return;
    const texto = txtInp.value.trim();
    const compania = compInp ? compInp.value.trim() : "";
    if (!texto) return;
    const notes = DB.getHomeNotes();
    notes.pedidosCompanias.unshift({
        id: nextUid("PED"),
        compania,
        texto,
        fecha: getTodayIsoLocal(),
        resuelto: false
    });
    DB.saveHomeNotes(notes);
    if (compInp) compInp.value = "";
    txtInp.value = "";
    renderHomeNotes();
}

function togglePedidoCompaniaHome(id) {
    const notes = DB.getHomeNotes();
    notes.pedidosCompanias = notes.pedidosCompanias.map(p => p.id === id
        ? { ...p, resuelto: !p.resuelto, resueltoEn: !p.resuelto ? getTodayIsoLocal() : "" } : p);
    DB.saveHomeNotes(notes);
    renderHomeNotes();
}

function eliminarPedidoCompaniaHome(id) {
    const notes = DB.getHomeNotes();
    notes.pedidosCompanias = notes.pedidosCompanias.filter(p => p.id !== id);
    DB.saveHomeNotes(notes);
    renderHomeNotes();
}

// ==========================================
// 7C. PERFIL DEL PAS Y MI CARPETA
// ==========================================
function getPasProfile() {
    return DB.getPasProfile();
}

function copyTextValue(text, btnEl = null) {
    const val = String(text || "").trim();
    if (!val) {
        alert("No hay ningún dato cargado para copiar.");
        return;
    }

    const showCopiedFeedback = () => {
        if (!btnEl) return;
        const orig = btnEl.innerHTML;
        btnEl.innerHTML = `<i class="fa-solid fa-check"></i> Copiado`;
        setTimeout(() => {
            btnEl.innerHTML = orig;
        }, 1400);
    };

    if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(val).then(showCopiedFeedback).catch(() => {
            fallbackCopyText(val);
            showCopiedFeedback();
        });
    } else {
        fallbackCopyText(val);
        showCopiedFeedback();
    }
}

function fallbackCopyText(text) {
    const ta = document.createElement("textarea");
    ta.value = text;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    document.body.removeChild(ta);
}

function toggleInlineProfileField(field, showEdit) {
    const viewRow = document.getElementById(`row-pas-${field}`);
    const editRow = document.getElementById(`edit-row-pas-${field}`);
    const inputEl = document.getElementById(`inline-input-${field}`);
    if (!viewRow || !editRow) return;

    if (showEdit) {
        const profile = DB.getPasProfile();
        if (inputEl) {
            inputEl.value = field === "matricula" ? (profile.matricula || "") : (profile.mail || "");
        }
        viewRow.classList.add("hidden");
        editRow.classList.remove("hidden");
        if (inputEl) inputEl.focus();
    } else {
        editRow.classList.add("hidden");
        viewRow.classList.remove("hidden");
    }
}

function saveInlineProfileField(field) {
    const inputEl = document.getElementById(`inline-input-${field}`);
    if (!inputEl) return;
    const profile = DB.getPasProfile();
    if (field === "matricula") {
        profile.matricula = inputEl.value.trim();
    } else if (field === "mail") {
        profile.mail = inputEl.value.trim();
    }
    DB.savePasProfile(profile);
    registrarActividad("PERFIL", `Se actualizó ${field === "mail" ? "el mail profesional" : "la matrícula"} del perfil.`);
    toggleInlineProfileField(field, false);
    renderPerfilView();
}

function renderPerfilView() {
    const profile = DB.getPasProfile();
    const dispMat = document.getElementById("display-pas-matricula");
    const dispMail = document.getElementById("display-pas-mail");
    if (dispMat) dispMat.textContent = profile.matricula || "Sin matrícula cargada";
    if (dispMail) dispMail.textContent = profile.mail || "Sin mail profesional cargado";

    if (!Array.isArray(draftCbusPerfil) || draftCbusPerfil.length === 0) {
        draftCbusPerfil = profile.cbus.map(c => ({ ...c }));
    }
    renderCbusPerfilList();
    renderMiCarpetaList();
}

function renderCbusPerfilList() {
    const listEl = document.getElementById("pas-cbu-list");
    if (!listEl) return;

    listEl.innerHTML = draftCbusPerfil.map((item, idx) => `
        <div class="cbu-row-card">
            <input type="text" value="${escapeAttr(item.banco || "")}" placeholder="Banco / Alias (Ej: Banco Nación)" style="max-width:190px;" oninput="draftCbusPerfil[${idx}].banco = this.value">
            <div class="cbu-campo">
                <input type="text" id="pas-cbu-input-${idx}" value="${escapeAttr(item.cbu || "")}" placeholder="CBU (22 números)" inputmode="numeric" maxlength="22" aria-describedby="pas-cbu-hint-${idx}" oninput="draftCbusPerfil[${idx}].cbu = onInputCbu(this, 'pas-cbu-hint-${idx}')">
                <small id="pas-cbu-hint-${idx}" class="numero-hint hidden"></small>
            </div>
            <button type="button" class="btn-outline-dark btn-xs" onclick="copyTextValue(draftCbusPerfil[${idx}].cbu, this)" title="Copiar este CBU">
                <i class="fa-regular fa-copy"></i> Copiar
            </button>
            ${draftCbusPerfil.length > 1 ? `
                <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="quitarFilaCbuPerfil(${idx})" title="Quitar CBU">
                    <i class="fa-solid fa-trash"></i>
                </button>
            ` : ""}
        </div>
    `).join("");
    draftCbusPerfil.forEach((item, idx) => {
        const inp = document.getElementById(`pas-cbu-input-${idx}`);
        if (inp && inp.value) onInputCbu(inp, `pas-cbu-hint-${idx}`);
    });
}

function agregarFilaCbuPerfil() {
    draftCbusPerfil.push({ id: nextUid("CBU"), banco: "", cbu: "" });
    renderCbusPerfilList();
}

function quitarFilaCbuPerfil(idx) {
    draftCbusPerfil.splice(idx, 1);
    if (draftCbusPerfil.length === 0) {
        draftCbusPerfil.push({ id: nextUid("CBU"), banco: "", cbu: "" });
    }
    renderCbusPerfilList();
}

function guardarCbusPerfil() {
    const profile = DB.getPasProfile();
    // Cada CBU cargado tiene que tener sí o sí 22 números
    for (let idx = 0; idx < draftCbusPerfil.length; idx++) {
        const c = draftCbusPerfil[idx];
        const digitos = String(c.cbu || "").replace(/\D/g, "");
        if (!digitos && !String(c.banco || "").trim()) continue; // fila vacía: se descarta
        const r = validarOrdoc("cbu", digitos);
        if (!r.ok) {
            const inp = document.getElementById(`pas-cbu-input-${idx}`);
            setHintCampo(`pas-cbu-hint-${idx}`, digitos ? r.msg : "Falta el CBU (22 números).", "error");
            if (inp) { inp.classList.add("input-campo-error"); inp.focus(); }
            alert(`No se guardó: ${c.banco ? `el CBU de "${c.banco.trim()}"` : "un CBU"} ${digitos ? `tiene ${digitos.length} números y tiene que tener 22` : "está vacío"}.`);
            return;
        }
    }
    const cleaned = draftCbusPerfil
        .map(c => ({
            id: c.id || nextUid("CBU"),
            banco: (c.banco || "").trim(),
            cbu: String(c.cbu || "").replace(/\D/g, "")
        }))
        .filter(c => c.banco || c.cbu);

    profile.cbus = cleaned.length > 0 ? cleaned : [{ id: nextUid("CBU"), banco: "", cbu: "" }];
    draftCbusPerfil = profile.cbus.map(c => ({ ...c }));
    DB.savePasProfile(profile);
    renderCbusPerfilList();
    alert("CBUs del perfil guardados.");
}

function renderMiCarpetaList() {
    const listEl = document.getElementById("mi-carpeta-list");
    if (!listEl) return;
    const profile = DB.getPasProfile();
    const docs = profile.carpeta || [];

    if (docs.length === 0) {
        listEl.innerHTML = `<p class="muted-text">No hay documentos guardados en Mi carpeta todavía.</p>`;
        return;
    }

    listEl.innerHTML = docs.map(d => `
        <div class="material-item">
            <div>
                <strong><i class="fa-regular fa-file-lines"></i> ${escapeHtml(d.etiqueta || d.nombre)}</strong>
                <div class="muted-text" style="font-size:0.72rem;">Archivo: ${escapeHtml(d.nombre)} • Subido: ${formatDate(d.fecha)} ${d.tamano ? `• ${escapeHtml(d.tamano)}` : ""}</div>
            </div>
            <div class="actions-cell">
                ${d.dataUrl ? `
                    <button type="button" class="btn-outline-dark btn-xs" onclick="openFilePreview('${escapeAttr(d.etiqueta || d.nombre)}', '${escapeAttr(d.dataUrl)}', '${escapeAttr(d.tipo || "")}', '${escapeAttr(d.nombre)}')">
                        <i class="fa-solid fa-eye"></i> Ver
                    </button>
                    <a href="${d.dataUrl}" download="${escapeAttr(nombreDescargaArchivo(d))}" class="btn-primary btn-xs" style="text-decoration:none;">
                        <i class="fa-solid fa-download"></i> Bajar
                    </a>
                ` : `<span class="muted-text">Sin vista previa</span>`}
                <button type="button" class="btn-outline-xs" style="color:#ef4444; border-color:#fecaca;" onclick="eliminarArchivoMiCarpeta('${d.id}')">
                    <i class="fa-solid fa-trash"></i>
                </button>
            </div>
        </div>
    `).join("");
}

function subirArchivoMiCarpeta() {
    const etqInp = document.getElementById("mi-carpeta-etiqueta");
    const fileInp = document.getElementById("mi-carpeta-file");
    if (!fileInp || !fileInp.files.length) {
        alert("Seleccioná una imagen o PDF para subir a Mi carpeta.");
        return;
    }

    const etiqueta = leerNombreArchivo("mi-carpeta-etiqueta", "DNI frente, Matrícula SSN, Constancia de IIBB");
    if (!etiqueta) return;
    const file = fileInp.files[0];
    const maxBytes = 2.5 * 1024 * 1024;
    const todayStr = getTodayIsoLocal();
    const sizeLabel = file.size < 1024 * 1024
        ? `${Math.max(1, Math.round(file.size / 1024))} KB`
        : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

    const profile = DB.getPasProfile();

    const finishSave = (dataUrl) => {
        profile.carpeta.unshift({
            id: nextUid("CARP"),
            etiqueta: etiqueta || file.name,
            nombre: file.name,
            tipo: file.type || "archivo",
            tamano: sizeLabel,
            fecha: todayStr,
            dataUrl
        });
        DB.savePasProfile(profile);
        if (etqInp) etqInp.value = "";
        fileInp.value = "";
        renderMiCarpetaList();
    };

    if (file.size <= maxBytes) {
        const reader = new FileReader();
        reader.onload = function (evt) {
            finishSave(evt.target.result);
        };
        reader.readAsDataURL(file);
    } else {
        finishSave("");
        alert("El archivo supera 2.5 MB; se guardó la referencia en Mi carpeta.");
    }
}

function eliminarArchivoMiCarpeta(id) {
    const profile = DB.getPasProfile();
    profile.carpeta = (profile.carpeta || []).filter(d => d.id !== id);
    DB.savePasProfile(profile);
    renderMiCarpetaList();
}

// ==========================================
// 7D. COMERCIAL: VENTA CRUZADA
// Lista de asegurados a los que se les puede ofrecer otro riesgo.
// Cada fila = un asegurado + un riesgo a ofrecer, con su estado
// (por ofrecer, ofrecido, tomado, rechazado, sin respuesta) y un comentario.
// "Cotizado" se unificó con "Ofrecido": lo guardado como cotizado se lee como ofrecido.
// Se guarda en localStorage ("mp_comercial"). El reporte está en Reportes › Comercial.
// La pestaña, la vista y su ventana se arman desde acá (no están en index.html).
// ==========================================
const COMERCIAL_ESTADOS = {
    POR_OFRECER:   { label: "Por ofrecer",   cls: "com-st-pendiente" },
    OFRECIDO:      { label: "Ofrecido",      cls: "com-st-ofrecido" },
    TOMADO:        { label: "Tomado",        cls: "com-st-tomado" },
    RECHAZADO:     { label: "Rechazado",     cls: "com-st-rechazado" },
    SIN_RESPUESTA: { label: "Sin respuesta", cls: "com-st-sinresp" }
};
const COMERCIAL_CERRADOS = ["TOMADO", "RECHAZADO", "SIN_RESPUESTA"];

// Riesgos que se sugieren según lo que el asegurado ya tiene emitido
const COMERCIAL_SUGERENCIAS = [
    { si: ["Automotor", "Motovehículo", "Flota"], ofrecer: ["Combinado familiar", "Accidentes personales", "Seguro de vida"] },
    { si: ["Combinado familiar"], ofrecer: ["Automotor", "Accidentes personales", "Seguro de vida"] },
    { si: ["Integral de comercio"], ofrecer: ["ART", "Responsabilidad Civil", "Accidentes personales", "Seguro técnico"] },
    { si: ["ART"], ofrecer: ["Integral de comercio", "Responsabilidad Civil", "Vida Obligatorio"] }
];
const COMERCIAL_SUGERENCIAS_DEFAULT = ["Combinado familiar", "Accidentes personales", "Seguro de vida"];

let comercialCurrentPage = 1;
let comercialFiltroEstado = "TODOS";
let comercialAddClienteId = "";

const DBComercial = {
    getAll() {
        try {
            const list = JSON.parse(localStorage.getItem("mp_comercial")) || [];
            return list.filter(o => o && typeof o === "object" && o.id).map(o => ({
                ...o,
                estado: o.estado === "COTIZADO" ? "OFRECIDO" : (COMERCIAL_ESTADOS[o.estado] ? o.estado : "POR_OFRECER"),
                historial: Array.isArray(o.historial) ? o.historial : []
            }));
        } catch {
            return [];
        }
    },
    saveAll(list) {
        localStorage.setItem("mp_comercial", JSON.stringify(list));
    }
};

// ---------- Montaje de la pestaña, la vista y la ventana ----------
(function montarSeccionComercial() {
    const navClientes = document.querySelector('.nav-tab[data-tab="clientes"]');
    if (navClientes && !document.querySelector('.nav-tab[data-tab="comercial"]')) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "nav-tab";
        btn.dataset.tab = "comercial";
        btn.setAttribute("onclick", "switchMainTab('comercial')");
        btn.innerHTML = `<i class="fa-solid fa-handshake"></i> <span>Comercial</span>
            <span id="comercial-pendientes-badge" class="nav-badge hidden">0</span>`;
        navClientes.insertAdjacentElement("afterend", btn);
    }

    const main = document.querySelector(".main-content");
    if (main && !document.getElementById("view-comercial")) {
        const view = document.createElement("div");
        view.id = "view-comercial";
        view.className = "hidden";
        view.innerHTML = `
            <div class="actions-header">
                <h2>Comercial · Venta cruzada</h2>
                <div class="action-buttons">
                    <button type="button" class="btn-primary btn-sm btn-icon-only" onclick="openComercialAddModal()" title="Agregar asegurado a la lista" aria-label="Agregar asegurado a la lista"><i class="fa-solid fa-user-plus"></i></button>
                    <button type="button" class="btn-excel btn-sm btn-icon-only" onclick="descargarReporte('venta-cruzada')" title="Descargar reporte de venta cruzada (Excel)" aria-label="Descargar reporte de venta cruzada (Excel)"><i class="fa-solid fa-file-arrow-down"></i></button>
                </div>
            </div>

            <div id="comercial-resumen" class="com-resumen"></div>

            <div class="filters-bar">
                <div class="search-box">
                    <i class="fa-solid fa-magnifying-glass"></i>
                    <input type="text" id="search-comercial" placeholder="Buscar asegurado de tu cartera (nombre o DNI), riesgo o comentario..." oninput="comercialCurrentPage = 1; renderComercialView();">
                </div>
                <div class="quick-filters" id="comercial-estado-chips"></div>
                <div class="sort-control">
                    <label for="filter-comercial-riesgo"><i class="fa-solid fa-shield-halved"></i> Riesgo:</label>
                    <select id="filter-comercial-riesgo" onchange="comercialCurrentPage = 1; renderComercialView();">
                        <option value="TODOS">Todos</option>
                    </select>
                </div>
                <div class="sort-control">
                    <label for="page-size-comercial"><i class="fa-solid fa-table-list"></i> Por página:</label>
                    <select id="page-size-comercial" onchange="comercialCurrentPage = 1; renderComercialView();">
                        <option value="10">10</option>
                        <option value="50" selected>50</option>
                        <option value="100">100</option>
                    </select>
                </div>
            </div>

            <div id="comercial-cartera-matches" class="com-matches hidden"></div>

            <div class="table-responsive">
                <table class="policies-table com-table">
                    <thead>
                        <tr>
                            <th>Asegurado</th>
                            <th>Tiene emitido (ramo · compañía)</th>
                            <th>Para ofrecer</th>
                            <th>Estado</th>
                            <th>Comentario</th>
                            <th></th>
                        </tr>
                    </thead>
                    <tbody id="comercial-tbody"></tbody>
                </table>
            </div>
            <div id="comercial-pagination-bar" class="pagination-bar"></div>`;
        const reportes = document.getElementById("view-reportes");
        if (reportes) reportes.insertAdjacentElement("afterend", view);
        else main.appendChild(view);
    }

    if (!document.getElementById("modal-comercial-add")) {
        const modal = document.createElement("div");
        modal.id = "modal-comercial-add";
        modal.className = "modal hidden";
        modal.innerHTML = `
            <div class="modal-content">
                <div class="modal-header">
                    <h3><i class="fa-solid fa-handshake"></i> Agregar a venta cruzada</h3>
                    <span class="close-btn" onclick="closeModal('modal-comercial-add')">×</span>
                </div>
                <form id="form-comercial-add">
                    <div class="input-group">
                        <label>Buscar asegurado por nombre o DNI/CUIT *</label>
                        <input type="text" id="com-cliente-search" placeholder="Escriba nombre, apellido o DNI..." autocomplete="off" oninput="comercialClientePicker.filter()">
                        <select id="com-cliente" size="4" class="client-picker-select hidden" onchange="comercialClientePicker.onSelect()"></select>
                        <small id="com-cliente-hint" class="muted-text">Escriba nombre o DNI/CUIT para mostrar coincidencias.</small>
                    </div>
                    <div id="com-cliente-emitido" class="bien-box hidden"></div>
                    <div class="input-group" style="margin-top:0.6rem;">
                        <label>Riesgos para ofrecer *</label>
                        <div id="com-riesgos-opciones" class="com-riesgos-grid">
                            <p class="muted-text">Elegí primero un asegurado.</p>
                        </div>
                    </div>
                    <div class="input-group">
                        <label>Comentario (opcional)</label>
                        <input type="text" id="com-comentario" placeholder="Ej: Tiene casa propia, preguntar por el hogar en la renovación">
                    </div>
                    <div class="modal-footer">
                        <button type="button" class="btn-outline-dark btn-sm" onclick="closeModal('modal-comercial-add')">Cancelar</button>
                        <button type="submit" class="btn-primary btn-sm"><i class="fa-solid fa-plus"></i> Agregar a la lista</button>
                    </div>
                </form>
            </div>`;
        document.body.appendChild(modal);
        modal.querySelector("#form-comercial-add").addEventListener("submit", guardarComercialAdd);
    }
})();

const comercialClientePicker = createClientePicker({
    selectId: "com-cliente",
    searchId: "com-cliente-search",
    hintId: "com-cliente-hint",
    onSelect: (id) => onSelectComercialCliente(id)
});

// ---------- Datos auxiliares ----------
// Pólizas vigentes del asegurado agrupadas: [{ ramo, compania }]
function getEmitidoCliente(clienteId, polizas) {
    const vistos = new Set();
    const out = [];
    (polizas || DB.getPolizas()).forEach(p => {
        if (p.clienteId !== clienteId || getPolizaVigenciaStatus(p) !== "VIGENTE") return;
        const ramo = p.ramo || (p.bien && p.bien.tipo) || "Sin ramo";
        const key = `${ramo}||${p.compania}`;
        if (vistos.has(key)) return;
        vistos.add(key);
        out.push({ ramo, compania: p.compania || "" });
    });
    return out.sort((a, b) => a.ramo.localeCompare(b.ramo, "es"));
}

function getSugerenciasComercial(ramosTiene) {
    const tiene = new Set(ramosTiene);
    const sug = [];
    COMERCIAL_SUGERENCIAS.forEach(regla => {
        if (regla.si.some(r => tiene.has(r))) regla.ofrecer.forEach(r => { if (!sug.includes(r)) sug.push(r); });
    });
    if (!sug.length) COMERCIAL_SUGERENCIAS_DEFAULT.forEach(r => sug.push(r));
    return sug.filter(r => !tiene.has(r));
}

function comercialEstadoBadge(estado) {
    const st = COMERCIAL_ESTADOS[estado] || COMERCIAL_ESTADOS.POR_OFRECER;
    return `<span class="com-estado ${st.cls}">${escapeHtml(st.label)}</span>`;
}

// Resumen para la vista y para el reporte
function calcularResumenComercial(lista) {
    const porEstado = {};
    Object.keys(COMERCIAL_ESTADOS).forEach(k => { porEstado[k] = 0; });
    lista.forEach(o => { porEstado[o.estado] = (porEstado[o.estado] || 0) + 1; });
    const ofrecidos = lista.length - porEstado.POR_OFRECER;
    const respondidos = porEstado.TOMADO + porEstado.RECHAZADO + porEstado.SIN_RESPUESTA;
    const pct = (a, b) => b ? Math.round((a / b) * 1000) / 10 : 0;
    return {
        total: lista.length,
        porEstado,
        ofrecidos,
        respondidos,
        conversionOfrecidos: pct(porEstado.TOMADO, ofrecidos),
        conversionRespondidos: pct(porEstado.TOMADO, respondidos)
    };
}

function calcularResumenPorRiesgo(lista) {
    const map = new Map();
    lista.forEach(o => {
        const r = map.get(o.riesgo) || { riesgo: o.riesgo, total: 0, ofrecidos: 0, tomados: 0, rechazados: 0, sinRespuesta: 0, abiertos: 0 };
        r.total++;
        if (o.estado !== "POR_OFRECER") r.ofrecidos++;
        if (o.estado === "TOMADO") r.tomados++;
        if (o.estado === "RECHAZADO") r.rechazados++;
        if (o.estado === "SIN_RESPUESTA") r.sinRespuesta++;
        if (o.estado === "OFRECIDO") r.abiertos++;
        map.set(o.riesgo, r);
    });
    return [...map.values()].sort((a, b) => b.total - a.total || a.riesgo.localeCompare(b.riesgo, "es"));
}

// Lista con los datos del asegurado ya resueltos (se descartan las de asegurados eliminados)
function getComercialListaResuelta() {
    const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
    const polizas = DB.getPolizas();
    return DBComercial.getAll()
        .filter(o => clientesById.has(o.clienteId))
        .map(o => {
            const cli = clientesById.get(o.clienteId);
            const emitido = getEmitidoCliente(o.clienteId, polizas);
            return { ...o, cli, emitido, yaTieneRiesgo: emitido.some(e => e.ramo === o.riesgo) };
        });
}

// ---------- Vista ----------
function renderComercialView() {
    const tbody = document.getElementById("comercial-tbody");
    if (!tbody) return;
    const todas = getComercialListaResuelta();

    // Resumen ("¿sirve la venta cruzada?")
    const res = calcularResumenComercial(todas);
    const resumenEl = document.getElementById("comercial-resumen");
    if (resumenEl) {
        const porRiesgo = calcularResumenPorRiesgo(todas).slice(0, 6);
        resumenEl.innerHTML = `
            <div class="stats-row com-stats">
                <div class="stat-box"><div class="stat-num">${res.total}</div><div class="stat-label">En la lista</div></div>
                <div class="stat-box"><div class="stat-num">${res.ofrecidos}</div><div class="stat-label">Ofrecidos</div></div>
                <div class="stat-box"><div class="stat-num">${res.porEstado.TOMADO}</div><div class="stat-label">Tomados</div></div>
                <div class="stat-box stat-danger"><div class="stat-num">${res.porEstado.RECHAZADO}</div><div class="stat-label">Rechazados</div></div>
                <div class="stat-box"><div class="stat-num">${res.conversionOfrecidos}%</div><div class="stat-label" title="Tomados sobre todo lo ofrecido">Conversión</div></div>
            </div>
            ${porRiesgo.length ? `
            <div class="com-por-riesgo">
                ${porRiesgo.map(r => {
                    const conv = r.ofrecidos ? Math.round((r.tomados / r.ofrecidos) * 100) : 0;
                    return `<div class="com-riesgo-item" title="${escapeAttr(`${r.ofrecidos} ofrecido(s), ${r.tomados} tomado(s), ${r.rechazados} rechazado(s)`)}">
                        <span class="com-riesgo-nombre">${escapeHtml(r.riesgo)}</span>
                        <span class="distribucion-track"><span class="distribucion-fill" style="width:${conv}%; background:#10b981;"></span></span>
                        <span class="com-riesgo-num">${r.tomados}/${r.ofrecidos}</span>
                    </div>`;
                }).join("")}
                <p class="muted-text" style="margin-top:0.2rem;">Tomados sobre ofrecidos, por riesgo.</p>
            </div>` : ""}`;
    }

    // Chips de estado
    const chips = document.getElementById("comercial-estado-chips");
    if (chips) {
        const opts = [["TODOS", "Todos", todas.length], ...Object.entries(COMERCIAL_ESTADOS).map(([k, v]) => [k, v.label, res.porEstado[k] || 0])];
        chips.innerHTML = opts.map(([k, label, n]) =>
            `<button type="button" class="chip-btn ${comercialFiltroEstado === k ? "active" : ""}" onclick="setComercialEstadoFilter('${k}')">${escapeHtml(label)} <span class="com-chip-n">${n}</span></button>`
        ).join("");
    }

    // Filtro de riesgo
    const selRiesgo = document.getElementById("filter-comercial-riesgo");
    if (selRiesgo) {
        const prev = selRiesgo.value || "TODOS";
        const riesgos = [...new Set(todas.map(o => o.riesgo))].sort((a, b) => a.localeCompare(b, "es"));
        selRiesgo.innerHTML = `<option value="TODOS">Todos</option>` + riesgos.map(r => `<option value="${escapeAttr(r)}">${escapeHtml(r)}</option>`).join("");
        selRiesgo.value = riesgos.includes(prev) ? prev : "TODOS";
    }

    const q = normalizeSearchText(document.getElementById("search-comercial")?.value || "");
    const riesgoSel = selRiesgo ? selRiesgo.value : "TODOS";
    const filtradas = todas.filter(o => {
        if (comercialFiltroEstado !== "TODOS" && o.estado !== comercialFiltroEstado) return false;
        if (riesgoSel !== "TODOS" && o.riesgo !== riesgoSel) return false;
        if (!q) return true;
        const texto = normalizeSearchText([o.cli.nombre, o.cli.dni, o.riesgo, o.comentario, ...o.emitido.map(e => `${e.ramo} ${e.compania}`)].join(" "));
        return texto.includes(q);
    }).sort((a, b) => {
        // Abiertas primero (por ofrecer, ofrecido), después por asegurado
        const ca = COMERCIAL_CERRADOS.includes(a.estado) ? 1 : 0;
        const cb = COMERCIAL_CERRADOS.includes(b.estado) ? 1 : 0;
        return ca - cb || a.cli.nombre.localeCompare(b.cli.nombre, "es") || a.riesgo.localeCompare(b.riesgo, "es");
    });

    const pagination = paginateItems(filtradas, comercialCurrentPage, getPageSizeValue("page-size-comercial"));
    comercialCurrentPage = pagination.currentPage;

    if (!pagination.pageItems.length) {
        tbody.innerHTML = `<tr><td colspan="6" style="text-align:center; padding:2rem; color:#64748b;">
            ${todas.length ? "No hay oportunidades con estos filtros." : `Todavía no agregaste asegurados. Tocá <i class="fa-solid fa-user-plus"></i> para empezar la lista de venta cruzada.`}
        </td></tr>`;
    } else {
        tbody.innerHTML = pagination.pageItems.map(o => {
            const emitidoHtml = o.emitido.length
                ? o.emitido.map(e => `<div class="com-emitido-line"><strong>${escapeHtml(e.ramo)}</strong> · ${escapeHtml(e.compania)}</div>`).join("")
                : `<span class="muted-text">Sin pólizas vigentes</span>`;
            const fechas = [
                o.fechaOfrecido ? `Ofrecido: ${formatDate(o.fechaOfrecido)}` : "",
                o.fechaRespuesta ? `${COMERCIAL_ESTADOS[o.estado].label}: ${formatDate(o.fechaRespuesta)}` : ""
            ].filter(Boolean).join(" · ");
            const avisoYaTiene = o.yaTieneRiesgo && o.estado !== "TOMADO"
                ? `<button type="button" class="com-ya-tiene" onclick="cambiarEstadoComercial('${o.id}', 'TOMADO')" title="Ya tiene una póliza vigente de este riesgo. Tocá para marcarlo como tomado.">
                       <i class="fa-solid fa-circle-check"></i> Ya tiene ${escapeHtml(o.riesgo)} vigente
                   </button>`
                : "";
            return `<tr>
                <td>
                    <strong>${escapeHtml(o.cli.nombre)}</strong>
                    <div class="muted-text">DNI/CUIT: ${escapeHtml(o.cli.dni)}${o.cli.telefono ? ` • ${escapeHtml(o.cli.telefono)}` : ""}</div>
                </td>
                <td>${emitidoHtml}</td>
                <td><strong>${escapeHtml(o.riesgo)}</strong>${avisoYaTiene}</td>
                <td>
                    <select class="com-estado-select ${COMERCIAL_ESTADOS[o.estado].cls}" onchange="cambiarEstadoComercial('${o.id}', this.value)" aria-label="Estado de la oferta">
                        ${Object.entries(COMERCIAL_ESTADOS).map(([k, v]) => `<option value="${k}" ${k === o.estado ? "selected" : ""}>${escapeHtml(v.label)}</option>`).join("")}
                    </select>
                    ${fechas ? `<div class="muted-text" style="margin-top:0.2rem;">${fechas}</div>` : ""}
                </td>
                <td>
                    <input type="text" class="com-comentario-input" value="${escapeAttr(o.comentario || "")}" placeholder="Agregar comentario..."
                        onchange="guardarComentarioComercial('${o.id}', this.value)" onkeydown="if(event.key==='Enter'){this.blur();}">
                </td>
                <td>
                    <button type="button" class="btn-danger btn-pol-action" onclick="eliminarOportunidadComercial('${o.id}')" title="Quitar de la lista" aria-label="Quitar de la lista"><i class="fa-solid fa-trash"></i></button>
                </td>
            </tr>`;
        }).join("");
    }
    renderPaginationBar("comercial-pagination-bar", pagination, "setComercialPage");
    renderComercialCarteraMatches(q, todas);
    actualizarBadgeComercial(todas);
}

// Al buscar, también se muestran los asegurados de toda la cartera que coinciden,
// para poder sumarlos a la lista sin abrir la ventana y buscarlos de nuevo.
function renderComercialCarteraMatches(q, todas) {
    const box = document.getElementById("comercial-cartera-matches");
    if (!box) return;
    if (!q || q.length < 2) {
        box.classList.add("hidden");
        box.innerHTML = "";
        return;
    }
    const qDig = q.replace(/\D/g, "");
    const matches = DB.getClientes().filter(c =>
        normalizeSearchText(c.nombre).includes(q) ||
        normalizeSearchText(c.dni).includes(q) ||
        (qDig.length >= 3 && String(c.dni).replace(/\D/g, "").includes(qDig))
    ).sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    if (!matches.length) {
        box.innerHTML = `<div class="com-matches-title"><i class="fa-solid fa-users"></i> No hay asegurados en tu cartera que coincidan con la búsqueda.</div>`;
        box.classList.remove("hidden");
        return;
    }
    const enListaPorCliente = new Map();
    todas.forEach(o => {
        if (COMERCIAL_CERRADOS.includes(o.estado)) return;
        enListaPorCliente.set(o.clienteId, (enListaPorCliente.get(o.clienteId) || 0) + 1);
    });
    const polizas = DB.getPolizas();
    const MAX = 8;
    box.innerHTML = `
        <div class="com-matches-title"><i class="fa-solid fa-users"></i> Asegurados de tu cartera (${matches.length})</div>
        ${matches.slice(0, MAX).map(c => {
            const emitido = getEmitidoCliente(c.id, polizas);
            const enLista = enListaPorCliente.get(c.id) || 0;
            return `<div class="com-match-row">
                <div class="com-match-info">
                    <strong>${escapeHtml(c.nombre)}</strong>
                    <span class="muted-text">DNI/CUIT: ${escapeHtml(c.dni)}</span>
                    <span class="muted-text">${emitido.length ? emitido.map(e => `${escapeHtml(e.ramo)} · ${escapeHtml(e.compania)}`).join(" | ") : "Sin pólizas vigentes"}</span>
                    ${enLista ? `<span class="com-match-tag">${enLista} oferta(s) abierta(s)</span>` : ""}
                </div>
                <button type="button" class="btn-primary btn-xs" onclick="openComercialAddModal('${escapeAttr(c.id)}')" title="Agregar riesgos para ofrecerle">
                    <i class="fa-solid fa-plus"></i> Agregar
                </button>
            </div>`;
        }).join("")}
        ${matches.length > MAX ? `<p class="muted-text" style="margin-top:0.3rem;">…y ${matches.length - MAX} más. Escribí más letras o el DNI para achicar la búsqueda.</p>` : ""}`;
    box.classList.remove("hidden");
}

function setComercialPage(page) {
    comercialCurrentPage = page;
    renderComercialView();
}

function setComercialEstadoFilter(estado) {
    comercialFiltroEstado = estado;
    comercialCurrentPage = 1;
    renderComercialView();
}

// Cantidad de oportunidades "por ofrecer" en la barra lateral
function actualizarBadgeComercial(lista) {
    const badge = document.getElementById("comercial-pendientes-badge");
    if (!badge) return;
    const n = (lista || getComercialListaResuelta()).filter(o => o.estado === "POR_OFRECER").length;
    badge.textContent = n;
    badge.classList.toggle("hidden", n === 0);
    badge.title = `${n} oportunidad(es) por ofrecer`;
}

// ---------- Cambios ----------
function cambiarEstadoComercial(id, nuevoEstado) {
    if (!COMERCIAL_ESTADOS[nuevoEstado]) return;
    const list = DBComercial.getAll();
    const o = list.find(x => x.id === id);
    if (!o || o.estado === nuevoEstado) { renderComercialView(); return; }
    const hoy = getTodayIsoLocal();
    if (nuevoEstado === "POR_OFRECER") {
        o.fechaOfrecido = "";
        o.fechaRespuesta = "";
    } else {
        if (!o.fechaOfrecido) o.fechaOfrecido = hoy;
        o.fechaRespuesta = COMERCIAL_CERRADOS.includes(nuevoEstado) ? hoy : "";
    }
    o.estado = nuevoEstado;
    o.historial.unshift({ fecha: new Date().toISOString(), estado: nuevoEstado });
    DBComercial.saveAll(list);
    renderComercialView();
}

function guardarComentarioComercial(id, texto) {
    const list = DBComercial.getAll();
    const o = list.find(x => x.id === id);
    if (!o) return;
    o.comentario = String(texto || "").trim();
    DBComercial.saveAll(list);
}

async function eliminarOportunidadComercial(id) {
    const list = DBComercial.getAll();
    const o = list.find(x => x.id === id);
    if (!o) return;
    const cli = DB.getClientes().find(c => c.id === o.clienteId);
    const ok = confirm(`¿Quitar "${o.riesgo}" de ${cli ? cli.nombre : "este asegurado"} de la lista de venta cruzada?`);
    if (!ok) return;
    DBComercial.saveAll(list.filter(x => x.id !== id));
    renderComercialView();
}

// ---------- Ventana "Agregar" ----------
function openComercialAddModal(clienteId = "") {
    comercialAddClienteId = "";
    document.getElementById("form-comercial-add").reset();
    document.getElementById("com-cliente-emitido").classList.add("hidden");
    document.getElementById("com-riesgos-opciones").innerHTML = `<p class="muted-text">Elegí primero un asegurado.</p>`;
    comercialClientePicker.populate(clienteId);
    openModal("modal-comercial-add");
    if (!clienteId) setTimeout(() => document.getElementById("com-cliente-search")?.focus(), 50);
}

function onSelectComercialCliente(clienteId) {
    comercialAddClienteId = clienteId || "";
    const boxEmitido = document.getElementById("com-cliente-emitido");
    const opciones = document.getElementById("com-riesgos-opciones");
    if (!clienteId) {
        boxEmitido.classList.add("hidden");
        opciones.innerHTML = `<p class="muted-text">Elegí primero un asegurado.</p>`;
        return;
    }
    const emitido = getEmitidoCliente(clienteId);
    boxEmitido.innerHTML = `<h4 style="margin-bottom:0.35rem;">Tiene emitido</h4>` + (emitido.length
        ? emitido.map(e => `<div class="com-emitido-line"><strong>${escapeHtml(e.ramo)}</strong> · ${escapeHtml(e.compania)}</div>`).join("")
        : `<span class="muted-text">No tiene pólizas vigentes cargadas.</span>`);
    boxEmitido.classList.remove("hidden");

    const ramosTiene = emitido.map(e => e.ramo);
    const yaEnLista = new Set(DBComercial.getAll()
        .filter(o => o.clienteId === clienteId && !COMERCIAL_CERRADOS.includes(o.estado))
        .map(o => o.riesgo));
    const sugeridos = getSugerenciasComercial(ramosTiene);
    const disponibles = RAMOS_LISTA.filter(r => !ramosTiene.includes(r));
    const ordenados = [...sugeridos.filter(r => disponibles.includes(r)), ...disponibles.filter(r => !sugeridos.includes(r))];
    opciones.innerHTML = ordenados.map(r => {
        const enLista = yaEnLista.has(r);
        const esSug = sugeridos.includes(r);
        return `<label class="com-riesgo-opt ${esSug ? "is-sugerido" : ""} ${enLista ? "is-disabled" : ""}" title="${enLista ? "Ya está en la lista para este asegurado" : ""}">
            <input type="checkbox" value="${escapeAttr(r)}" ${enLista ? "disabled" : ""}>
            <span>${escapeHtml(r)}</span>
            ${enLista ? `<small>en lista</small>` : (esSug ? `<small>sugerido</small>` : "")}
        </label>`;
    }).join("") || `<p class="muted-text">Ya tiene todos los riesgos de la lista.</p>`;
}

function guardarComercialAdd(e) {
    e.preventDefault();
    if (!comercialAddClienteId) {
        alert("Elegí un asegurado.");
        return;
    }
    const riesgos = [...document.querySelectorAll("#com-riesgos-opciones input[type=checkbox]:checked")].map(i => i.value);
    if (!riesgos.length) {
        alert("Marcá al menos un riesgo para ofrecer.");
        return;
    }
    const comentario = document.getElementById("com-comentario").value.trim();
    const list = DBComercial.getAll();
    const hoy = getTodayIsoLocal();
    riesgos.forEach(riesgo => {
        list.push({
            id: nextUid("COM"),
            clienteId: comercialAddClienteId,
            riesgo,
            estado: "POR_OFRECER",
            comentario,
            fechaAlta: hoy,
            fechaOfrecido: "",
            fechaRespuesta: "",
            historial: [{ fecha: new Date().toISOString(), estado: "POR_OFRECER" }]
        });
    });
    DBComercial.saveAll(list);
    closeModal("modal-comercial-add");
    comercialFiltroEstado = "TODOS";
    comercialCurrentPage = 1;
    renderComercialView();
}

// ---------- Botones solo con ícono (Comisiones y detalle de póliza) ----------
// Esos botones están escritos en index.html con texto; acá se dejan solo con el ícono
// (el texto queda como ayuda al pasar el cursor).
(function dejarBotonesSoloIcono() {
    const soloIcono = (btn, titulo) => {
        if (!btn) return;
        const icon = btn.querySelector("i");
        if (!icon) return;
        btn.innerHTML = "";
        btn.appendChild(icon);
        btn.title = titulo;
        btn.setAttribute("aria-label", titulo);
        btn.classList.add("btn-icon-only");
    };
    const accionesComisiones = document.querySelectorAll("#view-comisiones .actions-header .action-buttons button");
    accionesComisiones.forEach(btn => {
        const onclick = btn.getAttribute("onclick") || "";
        if (onclick.includes("exportComisionesExcel")) soloIcono(btn, "Descargar Excel");
        else if (onclick.includes("companias")) soloIcono(btn, "Ver CUITs de compañías");
    });
    const pieDetalle = document.querySelector("#modal-detalle .modal-footer");
    if (pieDetalle) {
        pieDetalle.querySelectorAll("button").forEach(btn => {
            const onclick = btn.getAttribute("onclick") || "";
            if (onclick.includes("imprimirVentana")) soloIcono(btn, "Imprimir / guardar PDF");
        });
    }
    soloIcono(document.getElementById("btn-detalle-siniestro"), "Registrar siniestro");
})();

// ---------- Estilos de la sección (en vez de styles.css) ----------
(function agregarEstilosComercial() {
    if (document.getElementById("estilos-comercial")) return;
    const st = document.createElement("style");
    st.id = "estilos-comercial";
    st.textContent = `
.com-stats { grid-template-columns: repeat(5, 1fr); margin-top: 0; }
.com-por-riesgo { background: var(--bg-card); border: 1px solid var(--border-color); border-radius: var(--radius); padding: 0.75rem 1rem; margin-bottom: 0.9rem; display: flex; flex-direction: column; gap: 0.45rem; }
.com-riesgo-item { display: grid; grid-template-columns: 170px 1fr 48px; align-items: center; gap: 0.75rem; font-size: 0.8rem; }
.com-riesgo-nombre { font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.com-riesgo-num { text-align: right; font-weight: 700; }
.com-chip-n { opacity: 0.7; margin-left: 0.15rem; font-weight: 700; }
.com-table td { vertical-align: middle; }
.com-matches { background: var(--bg-card); border: 1px solid #bfdbfe; border-left: 4px solid var(--primary); border-radius: var(--radius); padding: 0.65rem 0.9rem; margin-bottom: 0.9rem; }
.com-matches-title { font-size: 0.8rem; font-weight: 700; color: var(--primary-dark); margin-bottom: 0.4rem; }
.com-match-row { display: flex; justify-content: space-between; align-items: center; gap: 0.75rem; padding: 0.4rem 0; border-top: 1px solid var(--border-color); }
.com-match-row:first-of-type { border-top: none; }
.com-match-info { display: flex; flex-wrap: wrap; align-items: baseline; gap: 0.2rem 0.7rem; font-size: 0.84rem; }
.com-match-tag { font-size: 0.68rem; font-weight: 700; color: #1d4ed8; background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 999px; padding: 0.05rem 0.45rem; }
html[data-theme="dark"] .com-matches { border-color: #1d3a5c; border-left-color: var(--primary); }
html[data-theme="dark"] .com-matches-title { color: #a9cdf5; }
html[data-theme="dark"] .com-match-tag { color: #93c5fd; background: #11264a; border-color: #1d3a6b; }
.com-emitido-line { font-size: 0.78rem; line-height: 1.35; }
.com-emitido-line strong { font-weight: 600; }
.com-estado-select { padding: 0.28rem 0.45rem; border-radius: 6px; border: 1px solid #cbd5e1; font-size: 0.78rem; font-weight: 600; font-family: inherit; background: #fff; color: var(--text-main); cursor: pointer; }
.com-comentario-input { width: 100%; min-width: 180px; padding: 0.32rem 0.5rem; border: 1px solid transparent; border-radius: 6px; font-size: 0.8rem; font-family: inherit; background: transparent; color: var(--text-main); }
.com-comentario-input:hover { border-color: #cbd5e1; }
.com-comentario-input:focus { outline: none; border-color: var(--primary); background: #fff; }
.com-st-pendiente { color: #475569; }
.com-st-ofrecido  { color: #1d4ed8; border-color: #93c5fd !important; background: #eff6ff !important; }
.com-st-tomado    { color: #047857; border-color: #6ee7b7 !important; background: #ecfdf5 !important; }
.com-st-rechazado { color: #b91c1c; border-color: #fca5a5 !important; background: #fef2f2 !important; }
.com-st-sinresp   { color: #92400e; border-color: #fcd34d !important; background: #fffbeb !important; }
.com-ya-tiene { display: inline-flex; align-items: center; gap: 0.25rem; margin-top: 0.25rem; padding: 0.12rem 0.45rem; border-radius: 6px; border: 1px solid #6ee7b7; background: #ecfdf5; color: #047857; font-size: 0.7rem; font-weight: 600; }
.com-ya-tiene:hover { background: #d1fae5; }
.com-riesgos-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 0.35rem; }
.com-riesgo-opt { display: flex; align-items: center; gap: 0.4rem; padding: 0.38rem 0.55rem; border: 1px solid var(--border-color); border-radius: 7px; font-size: 0.8rem; cursor: pointer; background: var(--bg-card); }
.com-riesgo-opt input { width: auto; }
.com-riesgo-opt small { margin-left: auto; font-size: 0.66rem; font-weight: 700; color: var(--text-muted); text-transform: uppercase; }
.com-riesgo-opt.is-sugerido { border-color: #6ee7b7; background: #f0fdf4; }
.com-riesgo-opt.is-sugerido small { color: #047857; }
.com-riesgo-opt.is-disabled { opacity: 0.55; cursor: not-allowed; }
@media (max-width: 720px) { .com-stats { grid-template-columns: repeat(2, 1fr); } .com-riesgos-grid { grid-template-columns: 1fr; } .com-riesgo-item { grid-template-columns: 110px 1fr 40px; } }
html[data-theme="dark"] .com-estado-select { background: #11161c; border-color: #263342; }
html[data-theme="dark"] .com-comentario-input:focus { background: #11161c; }
html[data-theme="dark"] .com-st-ofrecido  { color: #93c5fd; background: #11264a !important; border-color: #1d3a6b !important; }
html[data-theme="dark"] .com-st-tomado    { color: #6ee7b7; background: #12281d !important; border-color: #214e39 !important; }
html[data-theme="dark"] .com-st-rechazado { color: #fca5a5; background: #3b1518 !important; border-color: #5b2226 !important; }
html[data-theme="dark"] .com-st-sinresp   { color: #fcd34d; background: #35300f !important; border-color: #5a4d14 !important; }
html[data-theme="dark"] .com-ya-tiene { background: #12281d; color: #6ee7b7; border-color: #214e39; }
html[data-theme="dark"] .com-riesgo-opt.is-sugerido { background: #12281d; border-color: #214e39; }
html[data-theme="dark"] .com-riesgo-opt.is-sugerido small { color: #6ee7b7; }
`;
    document.head.appendChild(st);
})();

// ==========================================
// 8. HELPERS DE FORMATO Y FECHAS
// ==========================================
// Cada compañía tiene su propio color (se asigna la primera vez que aparece y queda guardado en este navegador)
const COMPANY_COLOR_COUNT = 12;
let companyColorCache = null;

function getCompanyColorIdx(comp) {
    if (!companyColorCache) {
        try { companyColorCache = JSON.parse(localStorage.getItem("mp_company_colors")) || {}; } catch (e) { companyColorCache = {}; }
    }
    const key = normalizeSearchText(comp);
    if (typeof companyColorCache[key] === "number") return companyColorCache[key];

    const used = new Set(Object.values(companyColorCache));
    let idx = -1;
    for (let i = 0; i < COMPANY_COLOR_COUNT; i++) { if (!used.has(i)) { idx = i; break; } }
    if (idx < 0) {
        let h = 0;
        for (const ch of key) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
        idx = h % COMPANY_COLOR_COUNT;
    }
    companyColorCache[key] = idx;
    try { localStorage.setItem("mp_company_colors", JSON.stringify(companyColorCache)); } catch (e) { /* sin almacenamiento */ }
    return idx;
}

function getCompanyBadgeClass(comp) {
    return `co-tint co-tint-${getCompanyColorIdx(comp)}`;
}

function formatDate(dateStr) {
    if (!dateStr) return "-";
    const parts = String(dateStr).split("-");
    if (parts.length !== 3) return dateStr;
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

function getDaysUntilDate(dateStr) {
    if (!dateStr) return null;
    const parts = String(dateStr).split("-");
    if (parts.length !== 3) return null;
    const target = new Date(parts[0], parts[1] - 1, parts[2]);
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    target.setHours(0, 0, 0, 0);
    return Math.round((target - today) / (1000 * 60 * 60 * 24));
}

// Días entre la fecha del siniestro y su cierre
function getDiasResolucionSiniestro(fechaIso, cierreIso) {
    if (!fechaIso || !cierreIso) return null;
    const a = String(fechaIso).split("-").map(Number);
    const b = String(cierreIso).split("-").map(Number);
    if (a.length !== 3 || b.length !== 3) return null;
    const d1 = new Date(a[0], a[1] - 1, a[2]);
    const d2 = new Date(b[0], b[1] - 1, b[2]);
    return Math.max(0, Math.round((d2 - d1) / 86400000));
}

function getDaysElapsedFromDate(dateStr) {
    const daysUntil = getDaysUntilDate(dateStr);
    if (daysUntil === null) return null;
    return Math.max(0, -daysUntil);
}

function getDefaultFinVigencia(inicioIso) {
    const parts = String(inicioIso).split("-");
    if (parts.length !== 3) return "";
    const d = new Date(parts[0], parts[1] - 1, parts[2]);
    d.setFullYear(d.getFullYear() + 1);
    return d.toISOString().split("T")[0];
}

function parseExcelDate(val) {
    if (!val) return "";
    if (typeof val === "number") {
        const utcDays = Math.floor(val - 25569);
        const date = new Date(utcDays * 86400 * 1000);
        if (!isNaN(date.getTime())) return date.toISOString().split("T")[0];
    }
    const str = String(val).trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
    const parts = str.split(/[\/\-]/);
    if (parts.length === 3) {
        let day = parts[0].padStart(2, "0");
        let month = parts[1].padStart(2, "0");
        let year = parts[2];
        if (year.length === 2) year = "20" + year;
        if (year.length === 4) return `${year}-${month}-${day}`;
    }
    return "";
}


function escapeHtml(str) { 
return String(str || "") 
.replace(/&/g, "&amp;") 
.replace(/</g, "&lt;") 
.replace(/>/g, "&gt;") 
.replace(/"/g, "&quot;") 
.replace(/'/g, "&#39;"); 
}

function escapeAttr(str) {
    return String(str || "")
        .replace(/&/g, "&amp;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;");
}

// ==========================================
// 9. REPORTES (descargas a Excel a pedido)
//    Cada reporte arma una o más hojas; la tarjeta muestra
//    cuántos registros va a bajar con los filtros elegidos.
// ==========================================
function repIsoDaysAgo(days) {
    const d = new Date();
    d.setDate(d.getDate() - days);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function repIsoDaysAhead(days) {
    return repIsoDaysAgo(-days);
}

function repVal(id, fallback = "") {
    const el = document.getElementById(id);
    if (!el) return fallback;
    if (el.type === "checkbox") return el.checked;
    return el.value !== undefined && el.value !== "" ? el.value : fallback;
}

function repInRange(iso, desde, hasta) {
    if (!iso) return false;
    const d = String(iso).slice(0, 10);
    if (desde && d < desde) return false;
    if (hasta && d > hasta) return false;
    return true;
}

function repRangoLabel(desde, hasta) {
    if (desde && hasta) return `${formatDate(desde)} al ${formatDate(hasta)}`;
    if (desde) return `desde ${formatDate(desde)}`;
    if (hasta) return `hasta ${formatDate(hasta)}`;
    return "todo el período";
}

function repSlug(txt) {
    return String(txt || "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-zA-Z0-9]+/g, "_").replace(/^_|_$/g, "");
}

function repClienteNombreSplit(p, clientesById) {
    const cli = clientesById.get(p.clienteId) || { nombre: p.clienteNombre || "" };
    return splitClienteNombreParaExcel(cli);
}

// Fila estándar de póliza para los reportes
function repPolizaRow(p, clientesById, extra = {}) {
    const b = p.bien || {};
    const cli = clientesById.get(p.clienteId) || {};
    return {
        "Compañía": p.compania || "",
        "N° Póliza": p.numero || "",
        "Asegurado": cli.nombre || p.clienteNombre || "",
        "DNI / CUIT": cli.dni || p.clienteDni || "",
        "Teléfono": cli.telefono || p.clienteTelefono || "",
        "Email": cli.mail || p.clienteMail || "",
        "Ramo": p.ramo || b.tipo || "",
        "Riesgo / Bien": [b.marca, b.modelo, b.anio, b.patente].filter(Boolean).join(" ") || b.rubro || b.detalle || "",
        "Cobertura": b.cobertura || "",
        "Inicio Vigencia": formatDate(p.inicioVigencia),
        "Fin Vigencia": formatDate(p.finVigencia),
        "Forma de Pago": p.pago || "",
        "Estado": getPolizaVigenciaStatus(p),
        ...extra
    };
}

function repSortPolizas(list) {
    return [...list].sort((a, b) =>
        String(a.compania || "").localeCompare(String(b.compania || ""), "es", { sensitivity: "base" })
        || String(a.clienteNombre || "").localeCompare(String(b.clienteNombre || ""), "es", { sensitivity: "base" })
    );
}

function repCompaniaSelectHtml(id) {
    const opts = DB.getCompanias().map(c => `<option value="${escapeAttr(c)}">${escapeHtml(c)}</option>`).join("");
    return `<select id="${id}"><option value="TODAS">Todas las compañías</option>${opts}</select>`;
}

function repAniosComisiones() {
    const years = new Set([String(new Date().getFullYear())]);
    Object.values(DB.getComisiones() || {}).forEach(yearsObj => Object.keys(yearsObj || {}).forEach(y => years.add(String(y))));
    return [...years].sort().reverse();
}

const REPORTES = [
    {
        id: "vigentes-compania",
        grupo: "Cartera",
        icon: "fa-file-shield",
        titulo: "Pólizas vigentes por compañía",
        desc: "Resumen con cantidad por compañía y ramo, más el detalle de cada póliza vigente.",
        params: () => `
            <label>Compañía ${repCompaniaSelectHtml("rep-vigentes-compania-comp")}</label>`,
        build() {
            const comp = repVal("rep-vigentes-compania-comp", "TODAS");
            const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
            const list = repSortPolizas(DB.getPolizas().filter(p =>
                getPolizaVigenciaStatus(p) === "VIGENTE" && (comp === "TODAS" || p.compania === comp)));
            const resumen = new Map();
            list.forEach(p => {
                const key = `${p.compania}||${p.ramo || "Sin ramo"}`;
                resumen.set(key, (resumen.get(key) || 0) + 1);
            });
            const totalPorComp = new Map();
            list.forEach(p => totalPorComp.set(p.compania, (totalPorComp.get(p.compania) || 0) + 1));
            const resumenRows = [...resumen.entries()]
                .map(([k, n]) => { const [c, r] = k.split("||"); return { "Compañía": c, "Ramo": r, "Pólizas vigentes": n, "% de la compañía": totalPorComp.get(c) ? Math.round((n / totalPorComp.get(c)) * 1000) / 10 : 0 }; })
                .sort((a, b) => a["Compañía"].localeCompare(b["Compañía"], "es") || b["Pólizas vigentes"] - a["Pólizas vigentes"]);
            if (resumenRows.length) resumenRows.push({ "Compañía": "TOTAL", "Ramo": "", "Pólizas vigentes": list.length, "% de la compañía": "" });
            return {
                fileName: `Polizas_Vigentes_${comp === "TODAS" ? "Todas" : repSlug(comp)}`,
                count: list.length,
                sheets: [
                    { name: "Resumen", rows: resumenRows },
                    { name: "Detalle", rows: list.map(p => repPolizaRow(p, clientesById, { "Nota": p.nota || "" })) }
                ]
            };
        }
    },
    {
        id: "clientes",
        grupo: "Asegurados",
        icon: "fa-users",
        titulo: "Listado de asegurados",
        desc: "Datos de contacto, etiquetas y pólizas de cada asegurado.",
        params: () => {
            const tags = getAllClienteEtiquetas().map(t => `<option value="${escapeAttr(t)}">${escapeHtml(t)}</option>`).join("");
            return `
            <label>Etiqueta <select id="rep-clientes-tag"><option value="TODAS">Todas</option>${tags}</select></label>
            <label>Mostrar <select id="rep-clientes-filtro">
                <option value="TODOS">Todos los asegurados</option>
                <option value="CON_VIGENTE">Solo con póliza vigente</option>
                <option value="SIN_VIGENTE">Sin póliza vigente (para recuperar)</option>
                <option value="INCOMPLETOS">Solo con datos faltantes</option>
            </select></label>`;
        },
        build() {
            const tag = repVal("rep-clientes-tag", "TODAS");
            const filtro = repVal("rep-clientes-filtro", "TODOS");
            const polizas = DB.getPolizas();
            const porCliente = new Map();
            polizas.forEach(p => {
                if (!porCliente.has(p.clienteId)) porCliente.set(p.clienteId, []);
                porCliente.get(p.clienteId).push(p);
            });
            const rows = DB.getClientes()
                .filter(c => tag === "TODAS" || (c.etiquetas || []).some(t => normalizeSearchText(t) === normalizeSearchText(tag)))
                .map(c => {
                    const pols = porCliente.get(c.id) || [];
                    const vig = pols.filter(p => getPolizaVigenciaStatus(p) === "VIGENTE");
                    return { c, pols, vig, falt: getFaltantesCliente(c) };
                })
                .filter(({ vig, falt }) => {
                    if (filtro === "CON_VIGENTE") return vig.length > 0;
                    if (filtro === "SIN_VIGENTE") return vig.length === 0;
                    if (filtro === "INCOMPLETOS") return falt.length > 0;
                    return true;
                })
                .sort((a, b) => String(a.c.nombre).localeCompare(String(b.c.nombre), "es", { sensitivity: "base" }))
                .map(({ c, pols, vig, falt }) => {
                    const { nombre, apellido } = splitClienteNombreParaExcel(c);
                    return {
                        "Tipo": c.tipoCliente === "EMPRESA" ? "Empresa" : "Persona",
                        "Apellido / Razón social": apellido,
                        "Nombre": nombre,
                        "DNI / CUIT": c.dni || "",
                        "Domicilio": c.domicilio || "",
                        "Teléfono": c.telefono || "",
                        "Email": c.mail || "",
                        "Etiquetas": (c.etiquetas || []).join(", "),
                        "Pólizas vigentes": vig.length,
                        "Pólizas totales": pols.length,
                        "Compañías": [...new Set(vig.map(p => p.compania))].join(", "),
                        "Detalle vigentes": vig.map(p => `${p.numero} (${p.compania} - ${p.ramo || ""})`).join(" | "),
                        "Datos faltantes": falt.join(", "),
                        "Nota": c.nota || ""
                    };
                });
            return { fileName: "Asegurados", count: rows.length, sheets: [{ name: "Asegurados", rows }] };
        }
    },
    {
        id: "anuladas",
        grupo: "Cartera",
        icon: "fa-ban",
        titulo: "Pólizas anuladas",
        desc: "Anulaciones del período elegido (por defecto, el último mes) con su motivo.",
        params: () => `
            <label>Desde <input type="date" id="rep-anuladas-desde" value="${repIsoDaysAgo(30)}"></label>
            <label>Hasta <input type="date" id="rep-anuladas-hasta" value="${getTodayIsoLocal()}"></label>
            <label>Compañía ${repCompaniaSelectHtml("rep-anuladas-comp")}</label>`,
        nota: "Solo entran las pólizas que tienen fecha de anulación cargada.",
        build() {
            const desde = repVal("rep-anuladas-desde");
            const hasta = repVal("rep-anuladas-hasta");
            const comp = repVal("rep-anuladas-comp", "TODAS");
            const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
            const list = DB.getPolizas()
                .filter(p => p.estado === "ANULADA" && repInRange(p.fechaAnulacion, desde, hasta) && (comp === "TODAS" || p.compania === comp))
                .sort((a, b) => String(b.fechaAnulacion).localeCompare(String(a.fechaAnulacion)));
            const motivos = new Map();
            list.forEach(p => motivos.set(p.motivoAnulacion || "Sin motivo", (motivos.get(p.motivoAnulacion || "Sin motivo") || 0) + 1));
            const resumen = [...motivos.entries()].sort((a, b) => b[1] - a[1]).map(([m, n]) => ({ "Motivo": m, "Cantidad": n }));
            return {
                fileName: `Polizas_Anuladas_${desde || "inicio"}_a_${hasta || "hoy"}`,
                count: list.length,
                sheets: [
                    { name: "Anuladas", rows: list.map(p => repPolizaRow(p, clientesById, { "Fecha Anulación": formatDate(p.fechaAnulacion), "Motivo": p.motivoAnulacion || "" })) },
                    { name: "Por motivo", rows: resumen }
                ]
            };
        }
    },
    {
        id: "comisiones",
        grupo: "Comisiones",
        icon: "fa-coins",
        titulo: "Comisiones por compañía",
        desc: "Monto facturado mes a mes, estado de cada factura y total anual por compañía.",
        params: () => `
            <label>Compañía ${repCompaniaSelectHtml("rep-comisiones-comp")}</label>
            <label>Año <select id="rep-comisiones-anio">${repAniosComisiones().map(y => `<option value="${y}">${y}</option>`).join("")}</select></label>`,
        build() {
            const comp = repVal("rep-comisiones-comp", "TODAS");
            const anio = repVal("rep-comisiones-anio", String(new Date().getFullYear()));
            const allComs = DB.getComisiones();
            const metaMap = DB.getCompaniasMetaMap();
            const comps = comp === "TODAS" ? DB.getCompanias() : [comp];
            const detalle = [];
            const resumen = [];
            comps.forEach(c => {
                const months = ((allComs[c] || {})[anio]) || {};
                let total = 0, enviadas = 0, conMonto = 0;
                for (let m = 0; m < 12; m++) {
                    const e = months[m] || {};
                    const monto = e.monto !== "" && e.monto !== undefined && e.monto !== null ? Number(e.monto) || 0 : 0;
                    total += monto;
                    if (e.enviada) enviadas++;
                    if (monto > 0) conMonto++;
                    detalle.push({
                        "Compañía": c,
                        "CUIT": (metaMap[c] && metaMap[c].cuit) || "",
                        "Año": Number(anio),
                        "Mes": MESES_NOMBRE[m],
                        "Monto Facturado ($)": monto,
                        "Estado Factura": e.enviada ? "Enviada" : "Pendiente",
                        "Fecha y Hora Envío": e.fechaEnvio || "",
                        "Facturas adjuntas": Array.isArray(e.facturas) ? e.facturas.length : 0,
                        "Nota": e.nota || ""
                    });
                }
                resumen.push({
                    "Compañía": c,
                    "Año": Number(anio),
                    "Total facturado ($)": total,
                    "Promedio mensual ($)": conMonto ? Math.round((total / conMonto) * 100) / 100 : 0,
                    "Meses con factura enviada": enviadas,
                    "Meses pendientes": 12 - enviadas
                });
            });
            const totalGeneral = resumen.reduce((s, r) => s + r["Total facturado ($)"], 0);
            if (resumen.length > 1) resumen.push({ "Compañía": "TOTAL", "Año": Number(anio), "Total facturado ($)": totalGeneral, "Promedio mensual ($)": "", "Meses con factura enviada": "", "Meses pendientes": "" });
            return {
                fileName: `Comisiones_${comp === "TODAS" ? "Todas" : repSlug(comp)}_${anio}`,
                count: comps.length,
                countLabel: "compañía(s)",
                sheets: [
                    { name: "Resumen anual", rows: resumen },
                    { name: "Detalle mensual", rows: detalle }
                ]
            };
        }
    },
    {
        id: "siniestros",
        grupo: "Siniestros",
        icon: "fa-car-burst",
        titulo: "Siniestros por fechas",
        desc: "Siniestros ocurridos en el período, con estado, tramitador y gestiones.",
        params: () => `
            <label>Desde <input type="date" id="rep-siniestros-desde" value="${new Date().getFullYear()}-01-01"></label>
            <label>Hasta <input type="date" id="rep-siniestros-hasta" value="${getTodayIsoLocal()}"></label>
            <label>Estado <select id="rep-siniestros-estado">
                <option value="TODOS">Todos</option>
                <option value="ACTIVOS">En gestión</option>
                <option value="CERRADOS">Cerrados</option>
            </select></label>
            <label>Compañía ${repCompaniaSelectHtml("rep-siniestros-comp")}</label>`,
        build() {
            const desde = repVal("rep-siniestros-desde");
            const hasta = repVal("rep-siniestros-hasta");
            const estado = repVal("rep-siniestros-estado", "TODOS");
            const comp = repVal("rep-siniestros-comp", "TODAS");
            const list = DB.getSiniestros()
                .filter(s => repInRange(s.fecha, desde, hasta))
                .filter(s => comp === "TODAS" || s.compania === comp)
                .filter(s => {
                    const closed = !!(SINIESTRO_ESTADOS[s.estado] || {}).closed;
                    return estado === "TODOS" || (estado === "ACTIVOS" ? !closed : closed);
                })
                .sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
            const rows = list.map(s => {
                const st = SINIESTRO_ESTADOS[s.estado] || { label: s.estado || "" };
                const tram = s.tramitador || {};
                const ult = (s.gestiones || [])[0] ? (s.gestiones[0].fechaHora || "") : "";
                return {
                    "N° Siniestro": s.numero || "",
                    "Fecha": formatDate(s.fecha),
                    "Días transcurridos": getDaysElapsedFromDate(s.fecha) ?? "",
                    "Asegurado": s.clienteNombre || "",
                    "DNI / CUIT": s.clienteDni || "",
                    "Compañía": s.compania || "",
                    "N° Póliza": s.polizaNumero || "",
                    "Estado": st.label,
                    "Tramitador": tram.nombre || "",
                    "Tel. Tramitador": tram.telefono || "",
                    "Mail Tramitador": tram.mail || "",
                    "Fecha de cierre": s.fechaCierre ? formatDate(s.fechaCierre) : "",
                    "Días en resolverse": s.fechaCierre ? getDiasResolucionSiniestro(s.fecha, s.fechaCierre) : "",
                    "Cantidad de gestiones": (s.gestiones || []).length,
                    "Última gestión": ult,
                    "Detalle": s.detalle || ""
                };
            });
            const porEstado = new Map();
            list.forEach(s => {
                const k = `${s.compania || "Sin compañía"}||${(SINIESTRO_ESTADOS[s.estado] || { label: s.estado || "" }).label}`;
                porEstado.set(k, (porEstado.get(k) || 0) + 1);
            });
            const resumen = [...porEstado.entries()].map(([k, n]) => { const [c, e] = k.split("||"); return { "Compañía": c, "Estado": e, "Cantidad": n }; })
                .sort((a, b) => a["Compañía"].localeCompare(b["Compañía"], "es") || b["Cantidad"] - a["Cantidad"]);
            return {
                fileName: `Siniestros_${desde || "inicio"}_a_${hasta || "hoy"}`,
                count: list.length,
                sheets: [{ name: "Siniestros", rows }, { name: "Por compañía y estado", rows: resumen }]
            };
        }
    },
    {
        id: "vencimientos",
        grupo: "Cartera",
        icon: "fa-hourglass-half",
        titulo: "Vencimientos próximos",
        desc: "Pólizas vigentes que terminan su vigencia en los próximos días, para planificar renovaciones.",
        params: () => `
            <label>Próximos <select id="rep-vencimientos-dias">
                <option value="15">15 días</option>
                <option value="30" selected>30 días</option>
                <option value="60">60 días</option>
                <option value="90">90 días</option>
            </select></label>
            <label>Compañía ${repCompaniaSelectHtml("rep-vencimientos-comp")}</label>
            <label class="rep-check"><input type="checkbox" id="rep-vencimientos-noauto"> Solo sin renovación automática</label>`,
        build() {
            const dias = Number(repVal("rep-vencimientos-dias", "30"));
            const comp = repVal("rep-vencimientos-comp", "TODAS");
            const soloNoAuto = repVal("rep-vencimientos-noauto", false);
            const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
            const list = DB.getPolizas().filter(p => {
                if (getPolizaVigenciaStatus(p) !== "VIGENTE") return false;
                if (comp !== "TODAS" && p.compania !== comp) return false;
                if (soloNoAuto && !p.noRenovacionAuto) return false;
                const d = getDaysUntilDate(p.finVigencia);
                return d !== null && d >= 0 && d <= dias;
            }).sort((a, b) => String(a.finVigencia).localeCompare(String(b.finVigencia)));
            return {
                fileName: `Vencimientos_proximos_${dias}_dias`,
                count: list.length,
                sheets: [{ name: "Vencimientos", rows: list.map(p => repPolizaRow(p, clientesById, {
                    "Días para vencer": getDaysUntilDate(p.finVigencia),
                    "Renovación automática": p.noRenovacionAuto ? "No" : "Sí"
                })) }]
            };
        }
    },
    {
        id: "nuevas",
        grupo: "Cartera",
        icon: "fa-chart-line",
        titulo: "Producción del período",
        desc: "Pólizas que iniciaron vigencia en el período, separando nuevas y renovaciones.",
        params: () => {
            const d = new Date();
            const primeroMes = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-01`;
            return `
            <label>Desde <input type="date" id="rep-nuevas-desde" value="${primeroMes}"></label>
            <label>Hasta <input type="date" id="rep-nuevas-hasta" value="${getTodayIsoLocal()}"></label>
            <label>Compañía ${repCompaniaSelectHtml("rep-nuevas-comp")}</label>`;
        },
        build() {
            const desde = repVal("rep-nuevas-desde");
            const hasta = repVal("rep-nuevas-hasta");
            const comp = repVal("rep-nuevas-comp", "TODAS");
            const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
            const list = repSortPolizas(DB.getPolizas().filter(p =>
                repInRange(p.inicioVigencia, desde, hasta) && (comp === "TODAS" || p.compania === comp)));
            const resumen = new Map();
            list.forEach(p => {
                const k = p.compania || "Sin compañía";
                const r = resumen.get(k) || { nuevas: 0, renov: 0 };
                if (p.renuevaDeId) r.renov++; else r.nuevas++;
                resumen.set(k, r);
            });
            const resumenRows = [...resumen.entries()].map(([c, r]) => ({ "Compañía": c, "Nuevas": r.nuevas, "Renovaciones": r.renov, "Total": r.nuevas + r.renov }));
            return {
                fileName: `Produccion_${desde || "inicio"}_a_${hasta || "hoy"}`,
                count: list.length,
                sheets: [
                    { name: "Resumen", rows: resumenRows },
                    { name: "Detalle", rows: list.map(p => repPolizaRow(p, clientesById, { "Tipo": p.renuevaDeId ? "Renovación" : "Nueva" })) }
                ]
            };
        }
    },
    {
        id: "impagas",
        grupo: "Cobranzas",
        icon: "fa-circle-exclamation",
        titulo: "Efectivo impagas",
        desc: "Pólizas en efectivo con el cobro vencido y sin pago informado, con los días de atraso.",
        params: () => `<label>Compañía ${repCompaniaSelectHtml("rep-impagas-comp")}</label>`,
        build() {
            const comp = repVal("rep-impagas-comp", "TODAS");
            const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
            const list = DB.getPolizas()
                .filter(p => isCobranzaEfectivoImpaga(p) && (comp === "TODAS" || p.compania === comp))
                .sort((a, b) => String(getEffectiveCobranzaDate(a)).localeCompare(String(getEffectiveCobranzaDate(b))));
            return {
                fileName: "Efectivo_impagas",
                count: list.length,
                sheets: [{ name: "Impagas", rows: list.map(p => repPolizaRow(p, clientesById, {
                    "Vencimiento cobro": formatDate(getEffectiveCobranzaDate(p)),
                    "Días de atraso": Math.abs(getDaysUntilDate(getEffectiveCobranzaDate(p)) || 0),
                    "Último pago informado": (p.historialPagos[0] && p.historialPagos[0].fechaPagoRegistrado) || "Nunca",
                    "Nota cobranza": p.notaCobranza || ""
                })) }]
            };
        }
    },
    {
        id: "pagos",
        grupo: "Cobranzas",
        icon: "fa-money-bill-wave",
        titulo: "Cobros en efectivo registrados",
        desc: "Cada vez que se marcó «Pagó», según el vencimiento cobrado en el período.",
        params: () => {
            const d = new Date();
            const primeroMes = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-01`;
            return `
            <label>Desde <input type="date" id="rep-pagos-desde" value="${primeroMes}"></label>
            <label>Hasta <input type="date" id="rep-pagos-hasta" value="${getTodayIsoLocal()}"></label>`;
        },
        build() {
            const desde = repVal("rep-pagos-desde");
            const hasta = repVal("rep-pagos-hasta");
            const rows = [];
            DB.getPolizas().forEach(p => {
                (p.historialPagos || []).forEach(h => {
                    if (!repInRange(h.fechaVencimientoPagada, desde, hasta)) return;
                    rows.push({
                        _orden: h.fechaVencimientoPagada || "",
                        "Vencimiento cobrado": formatDate(h.fechaVencimientoPagada),
                        "Registrado el": h.fechaPagoRegistrado || "",
                        "Asegurado": p.clienteNombre || "",
                        "DNI / CUIT": p.clienteDni || "",
                        "Compañía": p.compania || "",
                        "N° Póliza": p.numero || "",
                        "Ramo": p.ramo || "",
                        "Próximo vencimiento": formatDate(h.proximoVencimientoProgramado),
                        "Nota": h.nota || ""
                    });
                });
            });
            rows.sort((a, b) => String(a._orden).localeCompare(String(b._orden)));
            rows.forEach(r => delete r._orden);
            return { fileName: `Cobros_efectivo_${desde || "inicio"}_a_${hasta || "hoy"}`, count: rows.length, sheets: [{ name: "Cobros", rows }] };
        }
    },
    {
        id: "ramos",
        grupo: "Cartera",
        icon: "fa-table-cells",
        titulo: "Cartera por ramo y compañía",
        desc: "Tabla cruzada de pólizas vigentes: un ramo por fila y una compañía por columna.",
        params: () => "",
        build() {
            const vig = DB.getPolizas().filter(p => getPolizaVigenciaStatus(p) === "VIGENTE");
            const comps = [...new Set(vig.map(p => p.compania || "Sin compañía"))].sort((a, b) => a.localeCompare(b, "es"));
            const ramos = [...new Set(vig.map(p => p.ramo || "Sin ramo"))].sort((a, b) => a.localeCompare(b, "es"));
            const rows = ramos.map(r => {
                const row = { "Ramo": r };
                let tot = 0;
                comps.forEach(c => {
                    const n = vig.filter(p => (p.ramo || "Sin ramo") === r && (p.compania || "Sin compañía") === c).length;
                    row[c] = n;
                    tot += n;
                });
                row["Total"] = tot;
                return row;
            });
            if (rows.length) {
                const totRow = { "Ramo": "TOTAL" };
                comps.forEach(c => { totRow[c] = vig.filter(p => (p.compania || "Sin compañía") === c).length; });
                totRow["Total"] = vig.length;
                rows.push(totRow);
            }
            return { fileName: "Cartera_por_ramo", count: vig.length, sheets: [{ name: "Ramo x Compañía", rows }] };
        }
    },
    {
        id: "calidad",
        grupo: "Asegurados",
        icon: "fa-clipboard-check",
        titulo: "Datos a corregir",
        desc: "Asegurados con datos faltantes y pólizas con el número mal cargado.",
        params: () => "",
        build() {
            const clientes = DB.getClientes()
                .map(c => ({ c, falt: getFaltantesCliente(c) }))
                .filter(x => x.falt.length > 0)
                .sort((a, b) => String(a.c.nombre).localeCompare(String(b.c.nombre), "es"))
                .map(({ c, falt }) => ({
                    "Asegurado": c.nombre || "",
                    "DNI / CUIT": c.dni || "",
                    "Teléfono": c.telefono || "",
                    "Email": c.mail || "",
                    "Falta": falt.join(", ")
                }));
            const polizas = DB.getPolizas()
                .filter(p => p.estado !== "ANULADA" && getPolizaNumeroIssue(p))
                .map(p => ({
                    "Compañía": p.compania || "",
                    "N° Póliza cargado": p.numero || "",
                    "Asegurado": p.clienteNombre || "",
                    "Ramo": p.ramo || "",
                    "Problema": getPolizaNumeroIssue(p)
                }));
            return {
                fileName: "Datos_a_corregir",
                count: clientes.length + polizas.length,
                sheets: [{ name: "Asegurados incompletos", rows: clientes }, { name: "N° de póliza mal cargado", rows: polizas }]
            };
        }
    }
    ,
    {
        id: "venta-cruzada",
        grupo: "Comercial",
        icon: "fa-handshake",
        titulo: "Venta cruzada",
        desc: "Resultado de lo ofrecido: conversión general y por riesgo, más el detalle de cada oferta con su estado y comentario.",
        params: () => `
            <label>Desde (fecha de alta) <input type="date" id="rep-vc-desde"></label>
            <label>Hasta <input type="date" id="rep-vc-hasta"></label>`,
        build() {
            const desde = repVal("rep-vc-desde", "");
            const hasta = repVal("rep-vc-hasta", "");
            const lista = getComercialListaResuelta().filter(o =>
                (!desde || (o.fechaAlta || "") >= desde) && (!hasta || (o.fechaAlta || "") <= hasta));
            const res = calcularResumenComercial(lista);
            const pct = (a, b) => b ? Math.round((a / b) * 1000) / 10 : 0;
            const resumen = [
                { "Indicador": "Oportunidades en la lista", "Valor": res.total },
                ...Object.entries(COMERCIAL_ESTADOS).map(([k, v]) => ({ "Indicador": v.label, "Valor": res.porEstado[k] || 0 })),
                { "Indicador": "Ofrecidos (todo lo que salió de \"Por ofrecer\")", "Valor": res.ofrecidos },
                { "Indicador": "Conversión sobre ofrecidos (%)", "Valor": res.conversionOfrecidos },
                { "Indicador": "Conversión sobre respondidos (%)", "Valor": res.conversionRespondidos }
            ];
            const porRiesgo = calcularResumenPorRiesgo(lista).map(r => ({
                "Riesgo ofrecido": r.riesgo,
                "En lista": r.total,
                "Ofrecidos": r.ofrecidos,
                "En curso (ofrecido)": r.abiertos,
                "Tomados": r.tomados,
                "Rechazados": r.rechazados,
                "Sin respuesta": r.sinRespuesta,
                "Conversión (%)": pct(r.tomados, r.ofrecidos)
            }));
            const detalle = lista
                .slice()
                .sort((a, b) => a.cli.nombre.localeCompare(b.cli.nombre, "es") || a.riesgo.localeCompare(b.riesgo, "es"))
                .map(o => ({
                    "Asegurado": o.cli.nombre,
                    "DNI/CUIT": o.cli.dni,
                    "Teléfono": o.cli.telefono || "",
                    "Tiene emitido (ramo · compañía)": o.emitido.map(e => `${e.ramo} · ${e.compania}`).join(" | "),
                    "Riesgo ofrecido": o.riesgo,
                    "Estado": COMERCIAL_ESTADOS[o.estado].label,
                    "Agregado": o.fechaAlta ? formatDate(o.fechaAlta) : "",
                    "Ofrecido": o.fechaOfrecido ? formatDate(o.fechaOfrecido) : "",
                    "Respuesta": o.fechaRespuesta ? formatDate(o.fechaRespuesta) : "",
                    "Comentario": o.comentario || ""
                }));
            return {
                fileName: desde || hasta ? `Venta_cruzada_${desde || "inicio"}_a_${hasta || getTodayIsoLocal()}` : "Venta_cruzada",
                count: lista.length,
                countLabel: lista.length === 1 ? "oportunidad" : "oportunidades",
                sheets: [
                    { name: "Resumen", rows: lista.length ? resumen : [] },
                    { name: "Por riesgo", rows: porRiesgo },
                    { name: "Detalle", rows: detalle }
                ]
            };
        }
    }
];

const REPORTES_GRUPOS = ["Cartera", "Asegurados", "Cobranzas", "Comisiones", "Siniestros", "Comercial"];

function downloadWorkbookSheets(sheets, fileNamePrefix) {
    if (typeof XLSX === "undefined") {
        alert("No se pudo cargar la librería de Excel.");
        return false;
    }
    const conDatos = (sheets || []).filter(s => Array.isArray(s.rows) && s.rows.length > 0);
    if (conDatos.length === 0) {
        alert("No hay datos para este reporte con los filtros elegidos.");
        return false;
    }
    const wb = XLSX.utils.book_new();
    const usados = new Set();
    conDatos.forEach(s => {
        const ws = XLSX.utils.json_to_sheet(s.rows);
        const headers = Object.keys(s.rows[0]);
        ws["!cols"] = headers.map(h => {
            const maxLen = s.rows.reduce((m, r) => Math.max(m, String(r[h] ?? "").length), String(h).length);
            return { wch: Math.min(Math.max(maxLen + 2, 8), 60) };
        });
        if (ws["!ref"]) ws["!autofilter"] = { ref: ws["!ref"] };
        let name = String(s.name || "Hoja").replace(/[\\\/\?\*\[\]:]/g, " ").slice(0, 31);
        let n = 2;
        while (usados.has(name)) name = `${name.slice(0, 28)} ${n++}`;
        usados.add(name);
        XLSX.utils.book_append_sheet(wb, ws, name);
    });
    // Si el nombre ya trae el período (fechas), no se repite la fecha de hoy
    const conFecha = /\d{4}-\d{2}-\d{2}/.test(fileNamePrefix);
    XLSX.writeFile(wb, conFecha ? `Ordoc_${fileNamePrefix}.xlsx` : `Ordoc_${fileNamePrefix}_${getTodayIsoLocal()}.xlsx`);
    return true;
}

function renderReportesView() {
    const cont = document.getElementById("reportes-grid");
    if (!cont) return;
    cont.innerHTML = REPORTES_GRUPOS.map(grupo => {
        const items = REPORTES.filter(r => r.grupo === grupo);
        if (!items.length) return "";
        return `
            <section class="rep-group">
                <h3 class="rep-group-title">${escapeHtml(grupo)}</h3>
                <div class="rep-cards">
                    ${items.map(r => `
                        <article class="rep-card" id="rep-card-${r.id}">
                            <div class="rep-card-head">
                                <span class="rep-card-icon"><i class="fa-solid ${r.icon}"></i></span>
                                <div>
                                    <h4>${escapeHtml(r.titulo)}</h4>
                                    <p>${escapeHtml(r.desc)}</p>
                                </div>
                            </div>
                            ${r.params() ? `<div class="rep-params" oninput="updateReporteCount('${r.id}')" onchange="updateReporteCount('${r.id}')">${r.params()}</div>` : ""}
                            ${r.nota ? `<p class="rep-nota">${escapeHtml(r.nota)}</p>` : ""}
                            <div class="rep-card-foot">
                                <span class="rep-count" id="rep-count-${r.id}">—</span>
                                <button type="button" class="btn-excel btn-sm btn-icon-only" onclick="descargarReporte('${r.id}')" title="Descargar Excel" aria-label="Descargar ${escapeAttr(r.titulo)} en Excel">
                                    <i class="fa-solid fa-file-arrow-down"></i>
                                </button>
                            </div>
                        </article>`).join("")}
                </div>
            </section>`;
    }).join("");
    REPORTES.forEach(r => updateReporteCount(r.id));
}

function updateReporteCount(id) {
    const rep = REPORTES.find(r => r.id === id);
    const el = document.getElementById(`rep-count-${id}`);
    if (!rep || !el) return;
    try {
        const res = rep.build();
        const n = res.count || 0;
        el.textContent = `${n} ${res.countLabel || (n === 1 ? "registro" : "registros")}`;
        el.classList.toggle("is-empty", n === 0);
    } catch (e) {
        el.textContent = "—";
    }
}

function descargarReporte(id) {
    const rep = REPORTES.find(r => r.id === id);
    if (!rep) return;
    const res = rep.build();
    downloadWorkbookSheets(res.sheets, res.fileName);
}

// Un solo Excel con las hojas principales de la cartera
function descargarReporteCompleto() {
    const clientesById = new Map(DB.getClientes().map(c => [c.id, c]));
    const polizas = repSortPolizas(DB.getPolizas());
    const resumenVig = (() => {
        const map = new Map();
        polizas.forEach(p => {
            const c = p.compania || "Sin compañía";
            const r = map.get(c) || { VIGENTE: 0, VENCIDA: 0, ANULADA: 0 };
            r[getPolizaVigenciaStatus(p)]++;
            map.set(c, r);
        });
        return [...map.entries()].sort((a, b) => a[0].localeCompare(b[0], "es"))
            .map(([c, r]) => ({ "Compañía": c, "Vigentes": r.VIGENTE, "Vencidas": r.VENCIDA, "Anuladas": r.ANULADA, "Total cargadas": r.VIGENTE + r.VENCIDA + r.ANULADA }));
    })();
    const clientesRep = REPORTES.find(r => r.id === "clientes");
    const sinRep = DB.getSiniestros().map(s => ({
        "N° Siniestro": s.numero || "",
        "Fecha": formatDate(s.fecha),
        "Asegurado": s.clienteNombre || "",
        "Compañía": s.compania || "",
        "N° Póliza": s.polizaNumero || "",
        "Estado": (SINIESTRO_ESTADOS[s.estado] || { label: s.estado || "" }).label
    }));
    // Para asegurados se usa el listado completo, sin filtros de la tarjeta
    const prevTag = repVal("rep-clientes-tag"), prevFiltro = repVal("rep-clientes-filtro");
    const tagEl = document.getElementById("rep-clientes-tag"), filEl = document.getElementById("rep-clientes-filtro");
    if (tagEl) tagEl.value = "TODAS";
    if (filEl) filEl.value = "TODOS";
    const clientesRows = clientesRep.build().sheets[0].rows;
    if (tagEl) tagEl.value = prevTag || "TODAS";
    if (filEl) filEl.value = prevFiltro || "TODOS";
    downloadWorkbookSheets([
        { name: "Resumen por compañía", rows: resumenVig },
        { name: "Pólizas", rows: polizas.map(p => repPolizaRow(p, clientesById, { "Fecha Anulación": p.fechaAnulacion ? formatDate(p.fechaAnulacion) : "", "Motivo Anulación": p.motivoAnulacion || "", "Nota": p.nota || "" })) },
        { name: "Asegurados", rows: clientesRows },
        { name: "Siniestros", rows: sinRep }
    ], "Cartera_completa");
}

// ==========================================
// 10. IMPRIMIR / GUARDAR PDF (ventanas de póliza y siniestro)
//     Se imprime una copia limpia del contenido en un iframe oculto;
//     desde el diálogo del navegador se elige "Guardar como PDF".
// ==========================================
function imprimirVentana(bodyId, tituloId, tituloFallback) {
    const body = document.getElementById(bodyId);
    if (!body) return;
    const titleEl = tituloId ? document.getElementById(tituloId) : null;
    const titulo = (titleEl ? titleEl.textContent : "").trim() || tituloFallback || "Ordoc";

    const copia = body.cloneNode(true);
    copia.querySelectorAll("button, input, select, textarea, script, .no-print").forEach(el => el.remove());
    copia.querySelectorAll("a").forEach(a => {
        const href = a.getAttribute("href") || "";
        if (href.startsWith("data:") || !a.textContent.trim()) a.remove();
    });
    copia.querySelectorAll("[onclick]").forEach(el => el.removeAttribute("onclick"));

    const pas = DB.getPasProfile();
    const pie = [pas.matricula, pas.mail].filter(Boolean).map(escapeHtml).join(" · ");
    const html = `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><title>${escapeHtml(titulo)}</title>
<style>
  @page { size: A4; margin: 16mm 14mm; }
  * { box-sizing: border-box; }
  body { font-family: "Segoe UI", Roboto, Helvetica, Arial, sans-serif; color: #1e293b; font-size: 11pt; line-height: 1.45; margin: 0; }
  .doc-head { display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #0f4c81; padding-bottom: 8px; margin-bottom: 14px; }
  .doc-brand { font-family: "Outfit", "Segoe UI", Arial, sans-serif; font-weight: 700; font-size: 22pt; letter-spacing: -0.03em; color: #0b1f3a; line-height: 1; }
  .doc-meta { font-size: 9pt; color: #64748b; text-align: right; }
  h1 { font-size: 14pt; color: #093256; margin: 0 0 12px; }
  h4 { font-size: 11.5pt; color: #093256; margin: 12px 0 6px; }
  p { margin: 0 0 6px; }
  hr { border: none; border-top: 1px solid #e2e8f0; margin: 10px 0; }
  i[class*="fa-"] { display: none; }
  .badge { display: inline-block; padding: 1px 7px; border: 1px solid #cbd5e1; border-radius: 5px; font-size: 9pt; font-weight: 600; }
  .gestion-item-row, .attachment-row, .tramitador-inline-box, .bien-box, .client-poliza-pill, .cierre-siniestro-box, .numero-alerta, .gestiones-timeline > div {
    border: 1px solid #e2e8f0; border-radius: 6px; padding: 5px 9px; margin: 0 0 5px; background: #fff; break-inside: avoid; }
  .cierre-siniestro-box { display: flex; gap: 14px; flex-wrap: wrap; border-color: #a7f3d0; background: #f0fdf4; }
  .gestion-item-time { font-size: 9pt; font-weight: 700; color: #0369a1; }
  .muted-text { color: #64748b; font-size: 9.5pt; }
  table { width: 100%; border-collapse: collapse; font-size: 9.5pt; }
  th, td { border: 1px solid #e2e8f0; padding: 4px 6px; text-align: left; }
  img { max-width: 100%; }
  .doc-foot { margin-top: 18px; padding-top: 6px; border-top: 1px solid #e2e8f0; font-size: 8.5pt; color: #94a3b8; display: flex; justify-content: space-between; }
</style></head><body>
  <div class="doc-head"><div class="doc-brand">ordoc<span style="color:#d4a017">.</span></div><div class="doc-meta">Emitido el ${escapeHtml(formatNowDateTime())}</div></div>
  <h1>${escapeHtml(titulo)}</h1>
  <div class="doc-body">${copia.innerHTML}</div>
  <div class="doc-foot"><span>${pie}</span><span>ordoc<span style="color:#d4a017">.</span></span></div>
</body></html>`;

    let frame = document.getElementById("ordo-print-frame");
    if (frame) frame.remove();
    frame = document.createElement("iframe");
    frame.id = "ordo-print-frame";
    frame.setAttribute("aria-hidden", "true");
    frame.style.cssText = "position:fixed; right:0; bottom:0; width:0; height:0; border:0; visibility:hidden;";
    document.body.appendChild(frame);
    const doc = frame.contentWindow.document;
    doc.open();
    doc.write(html);
    doc.close();
    const lanzar = () => {
        try {
            frame.contentWindow.focus();
            frame.contentWindow.print();
        } catch (e) {
            alert("No se pudo abrir la impresión. Probá nuevamente.");
        }
    };
    // Espera a que carguen las imágenes adjuntas antes de imprimir
    const imgs = Array.from(doc.images || []);
    if (imgs.length === 0) { setTimeout(lanzar, 50); return; }
    let pendientes = imgs.length;
    const listo = () => { if (--pendientes <= 0) lanzar(); };
    imgs.forEach(img => { if (img.complete) listo(); else { img.onload = listo; img.onerror = listo; } });
}
