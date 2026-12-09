# Ordoc: registro de cuentas, panel interno y login

## Cómo quedan las carpetas

```
(carpeta del sistema, donde ya está index.html)
├── index.html             ← el sistema (no cambia)
├── script.js              ← actualizado: ingreso con mail y contraseña
├── styles.css             ← no cambia
├── ordo-config.js         ← NUEVO: datos de configuración (lo único que se edita)
├── ordo-auth.js           ← NUEVO: cuentas, planes y pedidos (no hace falta tocarlo)
├── web/index.html         ← NUEVO: la web pública con el registro
├── admin/index.html       ← NUEVO: el panel interno
└── supabase/configuracion.sql ← NUEVO: se pega una sola vez en Supabase
```

Con la página publicada, por ejemplo en GitHub Pages, las direcciones quedan así:
- Sistema: `.../index.html`
- Web pública: `.../web/`
- Panel interno: `.../admin/` (no la publiques en ningún lado; está marcada para que Google no la muestre)

## 1. Probar ya, en modo demo

Mientras `ordo-config.js` no tenga los datos de Supabase, todo funciona **solo en ese navegador**:
- Panel interno: `admin@ordoc.demo` / `admin1234`
- Sistema: `pasprueba` / `paspororo`, o una cuenta que registres en `web/` y actives en el panel.

## 2. Pasar a cuentas reales con Supabase (una sola vez, unos 15 minutos)

1. Entrá a https://supabase.com, creá una cuenta y un proyecto nuevo (plan Free). Anotá la contraseña de la base de datos.
2. En el proyecto, andá a **SQL Editor → New query**, pegá todo el contenido de `supabase/configuracion.sql` y tocá **Run**. Si querés que otro mail también entre al panel, cambialo en la última línea antes de correrlo.
3. Andá a **Authentication → Users → Add user → Create new user**. Usá `ginapenelli@gmail.com`, una contraseña y tildá **Auto Confirm User**. Con ese mail y esa contraseña se entra al panel interno.
4. Andá a **Authentication → URL Configuration**:
   - **Site URL**: la dirección del sistema (ej. `https://agenciapororo.github.io/ordo/index.html`)
   - **Redirect URLs**: agregá esa misma dirección.
   Sirve para que funcionen los mails de confirmación y de "olvidé mi contraseña".
5. Andá a **Project Settings → API**. Copiá **Project URL** y la clave **anon public** en `ordo-config.js`:
   ```js
   supabaseUrl: "https://xxxxx.supabase.co",
   supabaseAnonKey: "eyJhbGciOi...",
   ```
   La clave "anon" se puede publicar. **Nunca** pegues la clave `service_role`.
6. Subí todos los archivos. Listo: los registros de cualquier persona llegan a tu panel.

### Mails de Supabase
Por defecto Supabase pide a cada persona que confirme su mail antes de poder ingresar, y la web ya se lo explica. El envío de mails incluido en Supabase tiene un límite bajo (pocos por hora). Cuando haya muchos registros, configurá tu propio servidor de correo en **Authentication → Emails → SMTP Settings**, o desactivá la confirmación en **Authentication → Providers → Email → Confirm email**.

## 3. Avisos por mail (FormSubmit)
Cada registro nuevo y cada pedido de soporte también llegan por mail a `mailAvisos` (en `ordo-config.js`). La primera vez llega un mail de FormSubmit con el botón **Activate Form**: hay que tocarlo una vez. Solo funciona con la web publicada, no abriendo el archivo con doble clic.

## 4. El día a día
1. Alguien se registra en la web y te llega un mail "Nuevo registro".
2. En el panel tocás **Activar** y después **Avisar por WhatsApp** o **Avisar por mail**, que ya tienen el mensaje escrito con el link.
3. La persona entra al sistema con su mail y su contraseña.
4. Los pedidos de Soporte aparecen en **Pedidos de soporte**. Desde ahí respondés, cambiás el estado y abrís la cuenta para cambiar el plan.

## Qué todavía no hace
- **La cartera de cada productor sigue guardada en su navegador**, no en la nube: si cambia de compu no ve sus datos. Lo que pasa a estar en la nube son las cuentas, los planes y los pedidos. Llevar la cartera a la nube es el próximo paso grande.
- Los límites de cada plan (cantidad de pólizas, funciones bloqueadas) todavía no se aplican dentro del sistema.
- No hay cobro online: el plan se cambia a mano desde el panel.
- En una misma compu, cada cuenta ve solo sus datos. Los datos cargados antes de este cambio pasan a la primera cuenta que ingresa en esa compu.
