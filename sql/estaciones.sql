-- Estaciones autorizadas por chofer.
-- Las tablas viven en un esquema propio que la API no expone: desde afuera
-- solo se llega por las funciones est_* del final.
-- La clave del administrador NO va acá (el repositorio es público). Se carga aparte:
--   insert into estaciones.ajustes(admin_hash)
--   values (extensions.crypt('LA-CLAVE', extensions.gen_salt('bf', 10)));

create schema estaciones;
revoke all on schema estaciones from public;

create table estaciones.ajustes (
  id boolean primary key default true check (id),
  admin_hash text not null
);
create table estaciones.estacion (
  codigo bigint primary key,
  nombre text not null, direccion text, ciudad text,
  provincia text not null,
  lat double precision not null, lon double precision not null
);
create table estaciones.chofer (
  id bigint generated always as identity primary key,
  nombre text not null unique,
  patente text not null,
  patente_clave text generated always as (upper(regexp_replace(patente, '[^A-Za-z0-9]', '', 'g'))) stored unique,
  interno text, residencia text, uso text,
  pin_hash text not null,
  activo boolean not null default true
);
create table estaciones.permiso_provincia (
  chofer_id bigint references estaciones.chofer on delete cascade,
  provincia text not null,
  primary key (chofer_id, provincia)
);
create table estaciones.permiso_estacion (
  chofer_id bigint references estaciones.chofer on delete cascade,
  codigo bigint references estaciones.estacion on delete cascade,
  permitido boolean not null,
  primary key (chofer_id, codigo)
);
create index on estaciones.permiso_estacion (codigo);
-- chofer_id nulo = sesión de administrador
create table estaciones.sesion (
  token_hash text primary key,
  chofer_id bigint references estaciones.chofer on delete cascade,
  expira timestamptz not null
);
create index on estaciones.sesion (chofer_id);
create table estaciones.intento (
  clave text not null,
  creado timestamptz not null default now()
);
create index on estaciones.intento (clave, creado);

alter table estaciones.ajustes enable row level security;
alter table estaciones.estacion enable row level security;
alter table estaciones.chofer enable row level security;
alter table estaciones.permiso_provincia enable row level security;
alter table estaciones.permiso_estacion enable row level security;
alter table estaciones.sesion enable row level security;
alter table estaciones.intento enable row level security;

create function estaciones.hash_token(p text) returns text
language sql immutable set search_path = '' as
$$ select encode(extensions.digest(p, 'sha256'), 'hex') $$;

create function estaciones.abrir_sesion(p_chofer bigint, p_dura interval) returns text
language plpgsql set search_path = '' as $$
declare t text := encode(extensions.gen_random_bytes(32), 'hex');
begin
  delete from estaciones.sesion where expira < now();
  insert into estaciones.sesion values (estaciones.hash_token(t), p_chofer, now() + p_dura);
  return t;
end $$;

-- Cinco errores en 15 minutos traban esa clave. Los errores se devuelven, no se
-- lanzan: una excepción desharía el registro del intento.
create function estaciones.trabado(p_clave text) returns boolean
language plpgsql set search_path = '' as $$
begin
  perform pg_advisory_xact_lock(hashtext('est:' || p_clave));
  delete from estaciones.intento where creado < now() - interval '1 day';
  return (select count(*) >= 5 from estaciones.intento
          where clave = p_clave and creado > now() - interval '15 minutes');
end $$;

create function public.est_login(p_patente text, p_pin text) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare
  k text := left(upper(regexp_replace(coalesce(p_patente, ''), '[^A-Za-z0-9]', '', 'g')), 20);
  c estaciones.chofer;
begin
  if estaciones.trabado(k) then
    return jsonb_build_object('error', 'Demasiados intentos. Esperá 15 minutos y probá de nuevo.');
  end if;
  select * into c from estaciones.chofer where patente_clave = k and activo;
  if c.id is null or extensions.crypt(coalesce(p_pin, ''), c.pin_hash) <> c.pin_hash then
    insert into estaciones.intento(clave) values (k);
    return jsonb_build_object('error', 'Patente o PIN incorrectos.');
  end if;
  delete from estaciones.intento where clave = k;
  return jsonb_build_object('token', estaciones.abrir_sesion(c.id, interval '90 days'));
end $$;

create function public.est_mias(p_token text) returns jsonb
language plpgsql stable security definer set search_path = '' as $$
declare c estaciones.chofer;
begin
  select ch.* into c from estaciones.sesion s join estaciones.chofer ch on ch.id = s.chofer_id
  where s.token_hash = estaciones.hash_token(p_token) and s.expira > now() and ch.activo;
  if c.id is null then return jsonb_build_object('error', 'sesion'); end if;
  return jsonb_build_object('chofer', c.nombre, 'patente', c.patente, 'estaciones', (
    select coalesce(jsonb_agg(to_jsonb(e) order by e.provincia, e.ciudad, e.nombre), '[]')
    from estaciones.estacion e
    left join estaciones.permiso_estacion pe on pe.codigo = e.codigo and pe.chofer_id = c.id
    left join estaciones.permiso_provincia pp on pp.provincia = e.provincia and pp.chofer_id = c.id
    -- lo marcado en la estación le gana a la provincia
    where coalesce(pe.permitido, pp.provincia is not null)));
end $$;

create function public.est_salir(p_token text) returns void
language sql security definer set search_path = '' as
$$ delete from estaciones.sesion where token_hash = estaciones.hash_token(p_token) $$;

create function public.est_admin_login(p_clave text) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare h text;
begin
  if estaciones.trabado('*admin*') then
    return jsonb_build_object('error', 'Demasiados intentos. Esperá 15 minutos y probá de nuevo.');
  end if;
  select admin_hash into h from estaciones.ajustes;
  if h is null or extensions.crypt(coalesce(p_clave, ''), h) <> h then
    insert into estaciones.intento(clave) values ('*admin*');
    return jsonb_build_object('error', 'Clave incorrecta.');
  end if;
  delete from estaciones.intento where clave = '*admin*';
  return jsonb_build_object('token', estaciones.abrir_sesion(null, interval '8 hours'));
end $$;

create function estaciones.es_admin(p_token text) returns boolean
language sql stable set search_path = '' as $$
  select exists (select 1 from estaciones.sesion
    where token_hash = estaciones.hash_token(p_token) and chofer_id is null and expira > now()) $$;

create function public.est_admin_exportar(p_token text) returns jsonb
language plpgsql stable security definer set search_path = '' as $$
begin
  if not estaciones.es_admin(p_token) then return jsonb_build_object('error', 'sesion'); end if;
  return jsonb_build_object(
    'estaciones', (select coalesce(jsonb_agg(to_jsonb(e) order by e.provincia, e.ciudad, e.nombre), '[]') from estaciones.estacion e),
    'choferes', (select coalesce(jsonb_agg(jsonb_build_object(
        'nombre', c.nombre, 'patente', c.patente, 'interno', c.interno,
        'residencia', c.residencia, 'uso', c.uso, 'activo', c.activo,
        'provincias', (select coalesce(jsonb_agg(provincia), '[]') from estaciones.permiso_provincia where chofer_id = c.id),
        'estaciones', (select coalesce(jsonb_object_agg(codigo, permitido), '{}') from estaciones.permiso_estacion where chofer_id = c.id)
      ) order by c.id), '[]') from estaciones.chofer c));
end $$;

-- Reemplaza todo por lo que trae el Excel, en una sola transacción.
create function public.est_admin_importar(p_token text, p_datos jsonb) returns jsonb
language plpgsql security definer set search_path = '' as $$
declare falta text;
begin
  if not estaciones.es_admin(p_token) then return jsonb_build_object('error', 'sesion'); end if;
  perform pg_advisory_xact_lock(hashtext('est:importar'));

  create temp table t_c on commit drop as
    select x.*, row_number() over () as orden from jsonb_to_recordset(p_datos->'choferes') as x(
      nombre text, patente text, interno text, residencia text, uso text,
      pin text, activo boolean, provincias jsonb, estaciones jsonb);
  if not exists (select 1 from pg_temp.t_c) or jsonb_array_length(p_datos->'estaciones') = 0 then
    return jsonb_build_object('error', 'El Excel no tiene choferes o estaciones.');
  end if;
  select string_agg(t.nombre, ', ') into falta from pg_temp.t_c t
    where t.pin is null and not exists (select 1 from estaciones.chofer c where c.nombre = t.nombre);
  if falta is not null then
    return jsonb_build_object('error', 'Son choferes nuevos y les falta el PIN: ' || falta);
  end if;

  delete from estaciones.permiso_provincia where true;
  delete from estaciones.permiso_estacion where true;
  delete from estaciones.estacion where true;
  insert into estaciones.estacion
    select codigo, nombre, direccion, ciudad, provincia, lat, lon
    from jsonb_populate_recordset(null::estaciones.estacion, p_datos->'estaciones');

  delete from estaciones.chofer c where not exists (select 1 from pg_temp.t_c t where t.nombre = c.nombre);
  -- con PIN nuevo se cierran las sesiones abiertas de ese chofer
  delete from estaciones.sesion s using estaciones.chofer c, pg_temp.t_c t
    where s.chofer_id = c.id and t.nombre = c.nombre and t.pin is not null
      and extensions.crypt(t.pin, c.pin_hash) <> c.pin_hash;
  -- patente provisoria: así dos choferes pueden intercambiar unidad sin chocar
  update estaciones.chofer set patente = 'TMP' || id where true;
  update estaciones.chofer c set patente = t.patente, interno = t.interno, residencia = t.residencia,
      uso = t.uso, activo = t.activo,
      pin_hash = case when t.pin is null then c.pin_hash else extensions.crypt(t.pin, extensions.gen_salt('bf', 8)) end
    from pg_temp.t_c t where t.nombre = c.nombre;
  insert into estaciones.chofer(nombre, patente, interno, residencia, uso, activo, pin_hash)
    select nombre, patente, interno, residencia, uso, activo, extensions.crypt(pin, extensions.gen_salt('bf', 8))
    from pg_temp.t_c t where not exists (select 1 from estaciones.chofer c where c.nombre = t.nombre) order by orden;

  insert into estaciones.permiso_provincia
    select c.id, p from pg_temp.t_c t join estaciones.chofer c using (nombre), jsonb_array_elements_text(t.provincias) p;
  insert into estaciones.permiso_estacion
    select c.id, p.key::bigint, p.value::boolean
    from pg_temp.t_c t join estaciones.chofer c using (nombre), jsonb_each_text(t.estaciones) p;
  drop table pg_temp.t_c;
  return jsonb_build_object('ok', true);
end $$;

revoke all on all functions in schema estaciones from public;
revoke all on function public.est_login(text, text), public.est_mias(text), public.est_salir(text),
  public.est_admin_login(text), public.est_admin_exportar(text), public.est_admin_importar(text, jsonb)
  from public, authenticated;
grant execute on function public.est_login(text, text), public.est_mias(text), public.est_salir(text),
  public.est_admin_login(text), public.est_admin_exportar(text), public.est_admin_importar(text, jsonb) to anon;
