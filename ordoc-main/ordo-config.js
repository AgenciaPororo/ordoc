/* ============================================================
   ORDOC — Configuración compartida
   La usan las tres partes: la web pública (index.html), el
   sistema (app/) y el panel interno (admin/).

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
        registro: "index.html",       // web pública (ordoc.com.ar)
        sistema: "app/index.html",    // el sistema (ordoc.com.ar/app/)
        admin: "admin/index.html"     // panel interno (ordoc.com.ar/admin/)
    },

    // 3) Mail que recibe el aviso de cada registro nuevo y los pedidos de soporte
    mailAvisos: "ginapenelli@gmail.com",

    // 4) Precio mensual de lista de cada plan, en pesos (solo el número).
    //    0 o vacío = la web muestra "Consultá el precio".
    precios: {
        ESENCIAL: 24900,
        PROFESIONAL: 44900,
        ESTUDIO: 69900
    },

    // 5) Descuento de bienvenida que muestra la web (porcentaje 0 = sin descuento)
    descuento: {
        porcentaje: 30,
        meses: 3
    },

    // 6) Días de prueba gratis. Empiezan a contar cuando activás la cuenta en el panel.
    diasPrueba: 7,

    // 7) Contacto que aparece en la web pública (opcional)
    whatsappVentas: "",   // Ej: "5493464123456"

    // 8) Redes del pie de la web. Mientras estén vacías, los íconos se ven pero no llevan a ningún lado.
    redes: {
        instagram: "",    // Ej: "https://www.instagram.com/ordoc.ar"
        mail: "",         // Ej: "hola@ordoc.com.ar"
        whatsapp: ""      // Ej: "5493464123456" (si queda vacío, usa whatsappVentas)
    }
};
