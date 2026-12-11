-- ============================================================
-- ORDOC — Configuración de la base de datos en Supabase
-- Cómo usarlo: en Supabase → SQL Editor → New query → pegar
-- todo este archivo → Run. Se puede volver a correr sin problema.
-- ============================================================

-- 1) Cuentas de los productores (una por usuario registrado)
create table if not exists public.cuentas (
    id              uuid primary key references auth.users(id) on delete cascade,
    mail            text not null,
    nombre          text,
    apellido        text,
    telefono        text,
    matricula       text,
    localidad       text,
    cuit            text,
    plan            text not null default 'ESENCIAL'
                    check (plan in ('ESENCIAL', 'PROFESIONAL', 'ESTUDIO')),
    estado          text not null default 'PENDIENTE'
                    check (estado in ('PENDIENTE', 'ACTIVO', 'SUSPENDIDO', 'RECHAZADO')),
    mensaje         text,
    nota_admin      text,
    creado_en       timestamptz not null default now(),
    activado_en     timestamptz,
    ultimo_ingreso  timestamptz
);

-- 1b) Prueba gratis: hasta cuándo puede entrar sin haber pagado (vacío = suscripción paga)
alter table public.cuentas add column if not exists prueba_hasta timestamptz;

-- 2) Mails con acceso al panel interno
create table if not exists public.admins (
    mail text primary key
);

-- 3) Pedidos de soporte que llegan desde el sistema
create table if not exists public.tickets (
    id          bigint generated always as identity primary key,
    cuenta_id   uuid references public.cuentas(id) on delete set null,
    numero      text,
    categoria   text not null,
    mensaje     text not null,
    mail        text,
    telefono    text,
    usuario     text,
    resumen     text,
    estado      text not null default 'NUEVO'
                check (estado in ('NUEVO', 'EN_CURSO', 'RESUELTO')),
    nota_admin  text,
    creado_en   timestamptz not null default now()
);

-- 4) ¿El usuario que hace la consulta es administrador?
create or replace function public.es_admin()
returns boolean
language sql stable security definer set search_path = public
as $$
    select exists (
        select 1 from public.admins a
        where lower(a.mail) = lower(coalesce(auth.jwt() ->> 'email', ''))
    );
$$;

-- 5) Al registrarse, se crea la cuenta en estado PENDIENTE (nadie puede activarse solo)
create or replace function public.crear_cuenta_al_registrarse()
returns trigger
language plpgsql security definer set search_path = public
as $$
declare
    m jsonb := coalesce(new.raw_user_meta_data, '{}'::jsonb);
begin
    if exists (select 1 from public.admins a where lower(a.mail) = lower(new.email)) then
        return new; -- los administradores no aparecen como clientes
    end if;
    insert into public.cuentas (id, mail, nombre, apellido, telefono, matricula, localidad, cuit, plan, mensaje)
    values (
        new.id, new.email,
        left(m ->> 'nombre', 120), left(m ->> 'apellido', 120), left(m ->> 'telefono', 60),
        left(m ->> 'matricula', 60), left(m ->> 'localidad', 120), left(m ->> 'cuit', 20),
        case when m ->> 'plan' in ('ESENCIAL', 'PROFESIONAL', 'ESTUDIO') then m ->> 'plan' else 'ESENCIAL' end,
        left(m ->> 'mensaje', 2000)
    )
    on conflict (id) do nothing;
    return new;
end;
$$;

drop trigger if exists al_registrarse on auth.users;
create trigger al_registrarse
    after insert on auth.users
    for each row execute function public.crear_cuenta_al_registrarse();

-- 6) Guarda la fecha del último ingreso al sistema (solo de la propia cuenta)
create or replace function public.registrar_ingreso()
returns void
language sql security definer set search_path = public
as $$
    update public.cuentas set ultimo_ingreso = now() where id = auth.uid();
$$;

-- 7) Reglas de seguridad: cada productor ve solo lo suyo; el admin ve y cambia todo
alter table public.cuentas enable row level security;
alter table public.tickets enable row level security;
alter table public.admins  enable row level security;  -- sin reglas: nadie la lee desde la web

drop policy if exists "ver mi cuenta o admin"  on public.cuentas;
drop policy if exists "solo admin modifica"    on public.cuentas;
drop policy if exists "solo admin borra"       on public.cuentas;
create policy "ver mi cuenta o admin" on public.cuentas for select using (auth.uid() = id or public.es_admin());
create policy "solo admin modifica"   on public.cuentas for update using (public.es_admin()) with check (public.es_admin());
create policy "solo admin borra"      on public.cuentas for delete using (public.es_admin());

drop policy if exists "crear mis tickets"       on public.tickets;
drop policy if exists "ver mis tickets o admin" on public.tickets;
drop policy if exists "admin modifica tickets"  on public.tickets;
create policy "crear mis tickets"       on public.tickets for insert with check (auth.uid() = cuenta_id and estado = 'NUEVO');
create policy "ver mis tickets o admin" on public.tickets for select using (auth.uid() = cuenta_id or public.es_admin());
create policy "admin modifica tickets"  on public.tickets for update using (public.es_admin()) with check (public.es_admin());

-- 8) Administradora del panel interno (cambiá o agregá mails acá)
insert into public.admins (mail) values ('ginapenelli@gmail.com') on conflict do nothing;
