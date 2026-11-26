-- Ejecutar en Supabase: SQL Editor -> New query -> pegar -> Run.
-- Activa Row Level Security sin crear políticas: la API pública de Supabase (clave anon)
-- deja de poder leer o escribir estas tablas. La app sigue funcionando si se conecta con
-- el usuario dueño de las tablas (el usuario "postgres" de la cadena de conexión).
-- Ejecutar DESPUÉS de reiniciar la app nueva (para que existan todas las tablas).
-- Si otra aplicación lee estas tablas con la clave anon, dejará de poder hacerlo.

alter table public.productos         enable row level security;
alter table public.ventas            enable row level security;
alter table public.compras           enable row level security;
alter table public.tasas_retribucion enable row level security;
alter table public.pedidos           enable row level security;
alter table public.comprobantes      enable row level security;

-- Comprobación: las seis filas deben mostrar rowsecurity = true.
select tablename, rowsecurity from pg_tables
where schemaname = 'public'
  and tablename in ('productos','ventas','compras','tasas_retribucion','pedidos','comprobantes');
