/* ============================================================
   ORDOC — Cuentas, planes y pedidos (capa compartida)
   Usado por web/ (registro), admin/ (panel interno) e index.html (sistema).

   Dos modos, según ordo-config.js:
     • SUPABASE: cuentas reales (mail + contraseña) en la nube.
     • DEMO: todo en el localStorage de este navegador, para probar.
   ============================================================ */
(function () {
    "use strict";

    const CFG = window.ORDO_CONFIG || {};
    const MODO = (CFG.supabaseUrl && CFG.supabaseAnonKey) ? "SUPABASE" : "DEMO";

    // Carpeta donde está ordo-config.js: las rutas de la config son relativas a ella
    const BASE = (() => {
        const s = document.querySelector('script[src*="ordo-config.js"]');
        try { return new URL(".", s ? s.src : location.href).href; } catch { return "./"; }
    })();
    const url = ruta => { try { return new URL(ruta, BASE).href; } catch { return ruta; } };

    // ---------- Planes: qué incluye cada uno y qué habilita dentro del sistema ----------
    // limites: null = sin límite. funciones: lo que el sistema deja usar en ese plan.
    const PLANES = {
        ESENCIAL: {
            nombre: "Esencial",
            bajada: "Para el productor que arranca o tiene una cartera chica.",
            limites: { polizas: 300, companias: 3 },
            funciones: { importarExcel: false, whatsapp: false, historialPremios: false, comisiones: false, comercial: false },
            incluye: [
                "Hasta 300 pólizas y 3 compañías",
                "Carga manual de pólizas y asegurados",
                "Vencimientos, renovaciones y avisos",
                "Seguimiento de pólizas en efectivo",
                "Siniestros, agenda y recordatorios",
                "Exportar listados a Excel"
            ]
        },
        PROFESIONAL: {
            nombre: "Profesional",
            bajada: "Para la cartera armada que necesita ahorrar tiempo.",
            destacado: true,
            limites: { polizas: 1500, companias: null },
            funciones: { importarExcel: true, whatsapp: true, historialPremios: true, comisiones: true, comercial: true },
            incluye: [
                "Hasta 1.500 pólizas y compañías ilimitadas",
                "Todo lo de Esencial",
                "Importar la cartera desde el Excel de cada compañía",
                "Aviso de cobranza por WhatsApp",
                "Historial de premios y aumentos",
                "Comisiones, reportes completos y venta cruzada",
                "Soporte prioritario"
            ]
        },
        ESTUDIO: {
            nombre: "Estudio",
            bajada: "Para oficinas con equipo, organizadores y sociedades de productores.",
            limites: { polizas: null, companias: null },
            funciones: { importarExcel: true, whatsapp: true, historialPremios: true, comisiones: true, comercial: true },
            incluye: [
                "Pólizas ilimitadas",
                "Todo lo de Profesional",
                { txt: "Varios usuarios con permisos", proximamente: true },
                { txt: "Cartera de varios productores en una cuenta", proximamente: true },
                { txt: "Registro de quién hizo cada cambio", proximamente: true },
                "Ayuda con la primera importación"
            ]
        }
    };
    const ORDEN_PLANES = ["ESENCIAL", "PROFESIONAL", "ESTUDIO"];

    function planPermite(plan, funcion) {
        const p = PLANES[plan] || PLANES.ESENCIAL;
        return !!p.funciones[funcion];
    }
    function limitePlan(plan, clave) {
        const p = PLANES[plan] || PLANES.ESENCIAL;
        return p.limites[clave] ?? null;
    }
    // Primer plan que habilita una función (para el cartel "Disponible en ...")
    function planQueHabilita(funcion) {
        return ORDEN_PLANES.find(k => PLANES[k].funciones[funcion]) || "PROFESIONAL";
    }

    // ---------- Precios ----------
    const formatoPesos = n => "$ " + Math.round(n).toLocaleString("es-AR");
    function precioLista(plan) { return Number((CFG.precios || {})[plan]) || 0; }
    function precioPromo(plan) {
        const pct = Number(CFG.descuento?.porcentaje) || 0;
        const lista = precioLista(plan);
        if (!lista || !pct) return 0;
        return Math.round((lista * (1 - pct / 100)) / 100) * 100; // redondeado a $100
    }
    const DIAS_PRUEBA = Number(CFG.diasPrueba) || 0;
    function pruebaVencida(c) { return !!(c && c.prueba_hasta && new Date(c.prueba_hasta) < new Date()); }
    function diasDePruebaRestantes(c) {
        if (!c || !c.prueba_hasta) return null;
        return Math.ceil((new Date(c.prueba_hasta) - Date.now()) / 86400000);
    }
    function pruebaAlActivar() {
        return DIAS_PRUEBA > 0 ? new Date(Date.now() + DIAS_PRUEBA * 86400000).toISOString() : null;
    }

    const ESTADOS = {
        PENDIENTE: { label: "Pendiente", clase: "est-pendiente" },
        ACTIVO: { label: "Activa", clase: "est-activo" },
        SUSPENDIDO: { label: "Suspendida", clase: "est-suspendido" },
        RECHAZADO: { label: "Rechazada", clase: "est-rechazado" }
    };

    const TICKET_ESTADOS = {
        NUEVO: { label: "Nuevo", clase: "est-pendiente" },
        EN_CURSO: { label: "En curso", clase: "est-curso" },
        RESUELTO: { label: "Resuelto", clase: "est-activo" }
    };

    const CAMPOS_PERFIL = ["nombre", "apellido", "telefono", "matricula", "localidad", "cuit", "plan", "mensaje"];

    // ---------- Utilidades ----------
    function cargarScript(src) {
        return new Promise((resolve, reject) => {
            const s = document.createElement("script");
            s.src = src;
            s.onload = resolve;
            s.onerror = () => reject(new Error(`No se pudo cargar ${src}`));
            document.head.appendChild(s);
        });
    }

    const limpiarMail = m => String(m || "").trim().toLowerCase();
    const mailValido = m => /^[^\s@]+@[^\s@.]+(\.[^\s@.]+)*\.[a-z]{2,}$/i.test(limpiarMail(m));
    const soloDigitos = v => String(v ?? "").replace(/\D/g, "");

    // ---------- Validaciones compartidas (web pública y sistema) ----------
    // Cada una devuelve { ok, msg }. msg sirve para mostrar debajo del campo.
    const validar = {
        // Nombre, apellido: al menos 3 caracteres
        nombre(v, etiqueta = "Este dato") {
            const t = String(v ?? "").trim();
            if (!t) return { ok: false, msg: `${etiqueta} es obligatorio.` };
            if (t.length < 3) return { ok: false, msg: "Tiene que tener al menos 3 caracteres." };
            return { ok: true, msg: "" };
        },
        mail(v) {
            const t = String(v ?? "").trim();
            if (!t) return { ok: false, msg: "Escribí un mail." };
            return mailValido(t) ? { ok: true, msg: "" } : { ok: false, msg: "El mail no es válido." };
        },
        // Teléfono: código de área + número = 10 dígitos, sin el 0 y sin el 15
        telefono(v) {
            const d = soloDigitos(v);
            if (!d) return { ok: false, msg: "Código de área + número, sin el 0 y sin el 15 (10 números)." };
            if (d.startsWith("0")) return { ok: false, msg: "Sacá el 0 del principio." };
            if (d.startsWith("15")) return { ok: false, msg: "Empezá por el código de área, sin el 15." };
            if (d.length < 10) { const f = 10 - d.length; return { ok: false, msg: `Falta${f === 1 ? "" : "n"} ${f} número${f === 1 ? "" : "s"}. Son 10: código de área + número, sin el 0 y sin el 15.` }; }
            if (d.length > 10) return { ok: false, msg: "Tiene más de 10 números: sacá el 0 y el 15." };
            return { ok: true, msg: "Listo" };
        },
        clave(v) {
            const t = String(v ?? "");
            const faltan = [];
            if (t.length < 8) faltan.push("8 caracteres");
            if (!/[a-zñ]/i.test(t)) faltan.push("una letra");
            if (!/\d/.test(t)) faltan.push("un número");
            if (faltan.length) return { ok: false, msg: `Le falta: ${faltan.join(", ")}.` };
            return { ok: true, msg: "Listo" };
        },
        // DNI: 8 dígitos (se aceptan puntos al escribirlo)
        dni(v) {
            const d = soloDigitos(v);
            if (!d) return { ok: false, msg: "Escribí el DNI (8 números)." };
            if (d.length !== 8) return { ok: false, msg: `El DNI tiene que tener 8 números (ahora tiene ${d.length}).` };
            return { ok: true, msg: "Listo" };
        },
        // CBU: 22 dígitos
        cbu(v) {
            const d = soloDigitos(v);
            if (d.length !== 22) return { ok: false, msg: `El CBU tiene que tener 22 números (ahora tiene ${d.length}).` };
            return { ok: true, msg: "Listo" };
        }
    };
    const ahoraIso = () => new Date().toISOString();

    async function hashClave(txt) {
        try {
            const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`ordo|${txt}`));
            return "sha256:" + [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, "0")).join("");
        } catch {
            return "plain:" + txt;
        }
    }

    function traducirError(msg) {
        const m = String(msg || "").toLowerCase();
        if (m.includes("invalid login")) return "Mail o contraseña incorrectos.";
        if (m.includes("email not confirmed")) return "Todavía no confirmaste tu mail. Buscá el correo de confirmación (revisá también Spam).";
        if (m.includes("already registered") || m.includes("already been registered")) return "Ya existe una cuenta con ese mail. Probá ingresar o recuperar la contraseña.";
        if (m.includes("password should be")) return "La contraseña es muy corta: usá al menos 8 caracteres.";
        if (m.includes("rate limit") || m.includes("too many")) return "Hubo demasiados intentos seguidos. Esperá unos minutos y volvé a probar.";
        if (m.includes("failed to fetch") || m.includes("network")) return "No hay conexión con el servidor. Revisá tu internet.";
        return msg || "Ocurrió un error inesperado.";
    }

    // ============================================================
    // MODO SUPABASE
    // ============================================================
    let sb = null;

    const listo = (async () => {
        if (MODO !== "SUPABASE") return true;
        if (!window.supabase || !window.supabase.createClient) {
            await cargarScript("https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2");
        }
        sb = window.supabase.createClient(CFG.supabaseUrl, CFG.supabaseAnonKey);
        return true;
    })();

    async function sbCuentaPropia() {
        const { data: { user } } = await sb.auth.getUser();
        if (!user) return null;
        const { data, error } = await sb.from("cuentas").select("*").eq("id", user.id).maybeSingle();
        if (error) throw error;
        return data;
    }

    const supa = {
        async registrar(d) {
            const { data, error } = await sb.auth.signUp({
                email: limpiarMail(d.mail),
                password: d.clave,
                options: {
                    data: Object.fromEntries(CAMPOS_PERFIL.map(k => [k, d[k] || ""])),
                    emailRedirectTo: url(CFG.rutas?.sistema || "index.html")
                }
            });
            if (error) return { ok: false, error: traducirError(error.message) };
            // Con confirmación de mail activa, Supabase no avisa que el mail ya existe: lo detectamos así
            if (data.user && Array.isArray(data.user.identities) && data.user.identities.length === 0) {
                return { ok: false, error: traducirError("already registered") };
            }
            const necesitaConfirmar = !data.session;
            if (data.session) await sb.auth.signOut();
            return { ok: true, necesitaConfirmarMail: necesitaConfirmar };
        },

        async ingresar(mail, clave) {
            const { error } = await sb.auth.signInWithPassword({ email: limpiarMail(mail), password: clave });
            if (error) return { ok: false, error: traducirError(error.message) };
            let cuenta = null;
            try { cuenta = await sbCuentaPropia(); } catch (e) { await sb.auth.signOut(); return { ok: false, error: traducirError(e.message) }; }
            if (!cuenta) { await sb.auth.signOut(); return { ok: false, error: "No encontramos tu cuenta de Ordoc. Escribinos para revisarlo." }; }
            if (cuenta.estado !== "ACTIVO") { await sb.auth.signOut(); return { ok: false, motivo: cuenta.estado, cuenta, error: mensajeEstado(cuenta.estado) }; }
            if (pruebaVencida(cuenta)) { await sb.auth.signOut(); return { ok: false, motivo: "PRUEBA_VENCIDA", cuenta, error: mensajeEstado("PRUEBA_VENCIDA") }; }
            sb.rpc("registrar_ingreso").then(() => {}, () => {});
            return { ok: true, cuenta };
        },

        async sesionActual() {
            const { data: { session } } = await sb.auth.getSession();
            if (!session) return null;
            try {
                const cuenta = await sbCuentaPropia();
                return cuenta && cuenta.estado === "ACTIVO" && !pruebaVencida(cuenta) ? cuenta : null;
            } catch { return null; }
        },

        async ingresarAdmin(mail, clave) {
            const { error } = await sb.auth.signInWithPassword({ email: limpiarMail(mail), password: clave });
            if (error) return { ok: false, error: traducirError(error.message) };
            const { data: esAdmin } = await sb.rpc("es_admin");
            if (!esAdmin) { await sb.auth.signOut(); return { ok: false, error: "Esta cuenta no tiene acceso al panel interno." }; }
            return { ok: true, mail: limpiarMail(mail) };
        },

        async sesionAdmin() {
            const { data: { session } } = await sb.auth.getSession();
            if (!session) return null;
            const { data: esAdmin } = await sb.rpc("es_admin");
            return esAdmin ? { mail: session.user.email } : null;
        },

        async salir() { await sb.auth.signOut(); },

        async listarCuentas() {
            const { data, error } = await sb.from("cuentas").select("*").order("creado_en", { ascending: false });
            if (error) throw new Error(traducirError(error.message));
            return data || [];
        },

        async actualizarCuenta(id, cambios) {
            const c = { ...cambios };
            if (c.estado === "ACTIVO") {
                const { data: previa } = await sb.from("cuentas").select("activado_en").eq("id", id).maybeSingle();
                if (!previa || !previa.activado_en) {
                    c.activado_en = ahoraIso();
                    if (!("prueba_hasta" in c)) c.prueba_hasta = pruebaAlActivar(); // la prueba arranca con la primera activación
                }
            }
            const { data, error } = await sb.from("cuentas").update(c).eq("id", id).select().maybeSingle();
            if (error) throw new Error(traducirError(error.message));
            return data;
        },

        async crearTicket(t) {
            const { data: { user } } = await sb.auth.getUser();
            if (!user) return false;
            const { error } = await sb.from("tickets").insert({ ...t, cuenta_id: user.id });
            if (error) { console.error(error); return false; }
            return true;
        },

        async listarTickets() {
            const { data, error } = await sb.from("tickets").select("*").order("creado_en", { ascending: false });
            if (error) throw new Error(traducirError(error.message));
            return data || [];
        },

        async actualizarTicket(id, cambios) {
            const { error } = await sb.from("tickets").update(cambios).eq("id", id);
            if (error) throw new Error(traducirError(error.message));
        },

        async recuperarClave(mail) {
            const { error } = await sb.auth.resetPasswordForEmail(limpiarMail(mail), { redirectTo: url(CFG.rutas?.sistema || "index.html") });
            if (error) return { ok: false, error: traducirError(error.message) };
            return { ok: true };
        },

        alRecuperarClave(cb) {
            sb.auth.onAuthStateChange(evento => { if (evento === "PASSWORD_RECOVERY") cb(); });
        },

        async cambiarClave(nueva) {
            const { error } = await sb.auth.updateUser({ password: nueva });
            if (error) return { ok: false, error: traducirError(error.message) };
            return { ok: true };
        }
    };

    // ============================================================
    // MODO DEMO (localStorage de este navegador)
    // ============================================================
    const K_CUENTAS = "ordo_demo_cuentas";
    const K_TICKETS = "ordo_demo_tickets";
    const K_SESION = "ordo_demo_sesion";
    const K_ADMIN = "ordo_demo_admin";
    const DEMO_ADMIN = { mail: "admin@ordoc.demo", clave: "admin1234" };

    const leer = k => { try { const v = JSON.parse(localStorage.getItem(k)); return Array.isArray(v) ? v : []; } catch { return []; } };
    const guardar = (k, v) => localStorage.setItem(k, JSON.stringify(v));

    async function demoSembrar() {
        const list = leer(K_CUENTAS);
        if (!list.some(c => c.mail === "pasprueba")) {
            list.push({
                id: "demo-pasprueba", mail: "pasprueba", clave: await hashClave("paspororo"),
                nombre: "Productor", apellido: "de prueba", telefono: "", matricula: "", localidad: "", cuit: "",
                plan: "PROFESIONAL", estado: "ACTIVO", mensaje: "Cuenta de demostración", nota_admin: "",
                creado_en: ahoraIso(), activado_en: ahoraIso(), ultimo_ingreso: null
            });
            guardar(K_CUENTAS, list);
        }
    }
    const demoListo = MODO === "DEMO" ? demoSembrar() : Promise.resolve();

    const sinClave = c => { if (!c) return c; const { clave, ...resto } = c; return resto; };

    const demo = {
        async registrar(d) {
            await demoListo;
            const list = leer(K_CUENTAS);
            const mail = limpiarMail(d.mail);
            if (list.some(c => c.mail === mail)) return { ok: false, error: traducirError("already registered") };
            list.unshift({
                id: "demo-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
                mail, clave: await hashClave(d.clave),
                ...Object.fromEntries(CAMPOS_PERFIL.map(k => [k, d[k] || ""])),
                plan: PLANES[d.plan] ? d.plan : "ESENCIAL",
                estado: "PENDIENTE", nota_admin: "", creado_en: ahoraIso(), activado_en: null, ultimo_ingreso: null
            });
            guardar(K_CUENTAS, list);
            return { ok: true, necesitaConfirmarMail: false };
        },

        async ingresar(mail, clave) {
            await demoListo;
            const list = leer(K_CUENTAS);
            const c = list.find(x => x.mail === limpiarMail(mail));
            if (!c || c.clave !== await hashClave(clave)) return { ok: false, error: "Mail o contraseña incorrectos." };
            if (c.estado !== "ACTIVO") return { ok: false, motivo: c.estado, cuenta: sinClave(c), error: mensajeEstado(c.estado) };
            if (pruebaVencida(c)) return { ok: false, motivo: "PRUEBA_VENCIDA", cuenta: sinClave(c), error: mensajeEstado("PRUEBA_VENCIDA") };
            c.ultimo_ingreso = ahoraIso();
            guardar(K_CUENTAS, list);
            sessionStorage.setItem(K_SESION, c.id);
            return { ok: true, cuenta: sinClave(c) };
        },

        async sesionActual() {
            await demoListo;
            const id = sessionStorage.getItem(K_SESION);
            const c = id && leer(K_CUENTAS).find(x => x.id === id);
            return c && c.estado === "ACTIVO" && !pruebaVencida(c) ? sinClave(c) : null;
        },

        async ingresarAdmin(mail, clave) {
            if (limpiarMail(mail) !== DEMO_ADMIN.mail || clave !== DEMO_ADMIN.clave) return { ok: false, error: "Mail o contraseña incorrectos." };
            sessionStorage.setItem(K_ADMIN, DEMO_ADMIN.mail);
            return { ok: true, mail: DEMO_ADMIN.mail };
        },

        async sesionAdmin() {
            const m = sessionStorage.getItem(K_ADMIN);
            return m ? { mail: m } : null;
        },

        async salir() { sessionStorage.removeItem(K_SESION); sessionStorage.removeItem(K_ADMIN); },

        async listarCuentas() { await demoListo; return leer(K_CUENTAS).map(sinClave); },

        async actualizarCuenta(id, cambios) {
            const list = leer(K_CUENTAS);
            const c = list.find(x => x.id === id);
            if (!c) throw new Error("Cuenta no encontrada.");
            if (cambios.estado === "ACTIVO" && !c.activado_en) {
                c.activado_en = ahoraIso();
                if (!("prueba_hasta" in cambios)) c.prueba_hasta = pruebaAlActivar();
            }
            Object.assign(c, cambios);
            guardar(K_CUENTAS, list);
            return sinClave(c);
        },

        async crearTicket(t) {
            const id = sessionStorage.getItem(K_SESION);
            const list = leer(K_TICKETS);
            list.unshift({ ...t, id: Date.now(), cuenta_id: id || null, estado: "NUEVO", nota_admin: "", creado_en: ahoraIso() });
            guardar(K_TICKETS, list.slice(0, 500));
            return true;
        },

        async listarTickets() { return leer(K_TICKETS); },

        async actualizarTicket(id, cambios) {
            const list = leer(K_TICKETS);
            const t = list.find(x => String(x.id) === String(id));
            if (t) Object.assign(t, cambios);
            guardar(K_TICKETS, list);
        },

        async recuperarClave() {
            return { ok: false, error: "En modo demo no se pueden recuperar contraseñas: pedile al administrador que te cree la cuenta de nuevo." };
        },
        alRecuperarClave() {},
        async cambiarClave() { return { ok: false, error: "No disponible en modo demo." }; }
    };

    function mensajeEstado(estado) {
        if (estado === "PRUEBA_VENCIDA") return `Terminó tu prueba gratis de ${DIAS_PRUEBA} días. Escribinos para contratar tu plan y seguir usando Ordoc: tus datos quedan guardados.`;
        if (estado === "PENDIENTE") return "Tu cuenta está pendiente de activación. Te avisamos apenas esté lista.";
        if (estado === "SUSPENDIDO") return "Tu cuenta está suspendida. Escribinos para reactivarla.";
        if (estado === "RECHAZADO") return "Tu solicitud no fue aprobada. Escribinos si creés que es un error.";
        return "Tu cuenta no está activa.";
    }

    // Aviso por mail (FormSubmit). Devuelve true si el servicio lo aceptó.
    async function avisarPorMail(asunto, campos, responderA = "") {
        if (!CFG.mailAvisos) return false;
        try {
            const resp = await fetch(`https://formsubmit.co/ajax/${CFG.mailAvisos}`, {
                method: "POST",
                headers: { "Content-Type": "application/json", "Accept": "application/json" },
                body: JSON.stringify({ _subject: asunto, _template: "table", _captcha: "false", ...(responderA ? { _replyto: responderA } : {}), ...campos })
            });
            const data = await resp.json().catch(() => ({}));
            return resp.ok && (data.success === true || data.success === "true");
        } catch {
            return false;
        }
    }

    const impl = MODO === "SUPABASE" ? supa : demo;
    const conListo = fn => async (...args) => { await listo; return fn(...args); };

    window.OrdoAuth = {
        MODO,
        PLANES,
        ORDEN_PLANES,
        ESTADOS,
        DIAS_PRUEBA,
        planPermite,
        limitePlan,
        planQueHabilita,
        precioLista,
        precioPromo,
        formatoPesos,
        pruebaVencida,
        diasDePruebaRestantes,
        TICKET_ESTADOS,
        DEMO_ADMIN: MODO === "DEMO" ? DEMO_ADMIN : null,
        config: CFG,
        listo,
        url,
        mailValido,
        soloDigitos,
        validar,
        mensajeEstado,
        avisarPorMail,
        registrar: conListo(impl.registrar),
        ingresar: conListo(impl.ingresar),
        sesionActual: conListo(impl.sesionActual),
        ingresarAdmin: conListo(impl.ingresarAdmin),
        sesionAdmin: conListo(impl.sesionAdmin),
        salir: conListo(impl.salir),
        listarCuentas: conListo(impl.listarCuentas),
        actualizarCuenta: conListo(impl.actualizarCuenta),
        crearTicket: conListo(impl.crearTicket),
        listarTickets: conListo(impl.listarTickets),
        actualizarTicket: conListo(impl.actualizarTicket),
        recuperarClave: conListo(impl.recuperarClave),
        alRecuperarClave: cb => { listo.then(() => impl.alRecuperarClave(cb)); },
        cambiarClave: conListo(impl.cambiarClave)
    };
})();
