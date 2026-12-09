/* ============================================================
   ORDOC — Configuración compartida
   La usan las tres partes: la web pública (web/), el panel
   interno (admin/) y el sistema (index.html).

   Mientras supabaseUrl y supabaseAnonKey estén vacíos, Ordoc
   funciona en MODO DEMO: las cuentas se guardan solo en este
   navegador (sirve para probar, no para clientes reales).
   ============================================================ */
window.ORDO_CONFIG = {
    // 1) Datos del proyecto de Supabase: Project Settings → API
    //    (Project URL y la clave "anon public"). La clave anon es pública:
    //    la seguridad la ponen las reglas del archivo supabase/configuracion.sql.
    supabaseUrl: "",
    supabaseAnonKey: "",

    // 2) Dónde está cada parte, relativo a la carpeta de este archivo
    rutas: {
        sistema: "index.html",
        registro: "web/index.html",
        admin: "admin/index.html"
    },

    // 3) Mail que recibe el aviso de cada registro nuevo y los pedidos de soporte
    mailAvisos: "ginapenelli@gmail.com",

    // 4) Precios que muestra la web pública. Vacío = "Consultá el precio".
    //    Ej: PROFESIONAL: "$ 25.000 / mes"
    precios: {
        ESENCIAL: "",
        PROFESIONAL: "",
        ESTUDIO: ""
    },

    // 5) Contacto que aparece en la web pública (opcional)
    whatsappVentas: ""   // Ej: "5493464123456"
};
