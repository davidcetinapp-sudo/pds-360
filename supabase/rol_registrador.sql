-- Rol «Registrador»: solo los módulos de Inspecciones (formatos) y Registros de todas las especialidades.
-- Puede diligenciar, modificar lo suyo, firmar (también la firma de revisión) e imprimir/descargar.
-- No ve Planeación, Asistencia, Reporte, Dashboard, Informes ni la administración.
-- Idempotente: agrega 'registrador' donde hoy está 'tecnico' en las políticas de esos módulos.

alter table public.profiles drop constraint if exists profiles_rol_check;
alter table public.profiles add constraint profiles_rol_check
  check (rol = any (array['admin','lider','tecnico','gerencia','cliente','visualizador','registrador']));

do $$
declare r record; q text; w text; sql text;
begin
  for r in select * from pg_policies where schemaname = 'public'
            and tablename in ('inspecciones_kit','kits','kit_movimientos','hallazgos','zodme_movimientos','zodme_vehiculos','zodme_materiales')
  loop
    q := r.qual; w := r.with_check;
    if coalesce(q,'') ~ 'registrador' or coalesce(w,'') ~ 'registrador' then continue; end if;
    -- dentro de listas: ARRAY['admin', …, 'tecnico'] → … 'tecnico', 'registrador'
    q := regexp_replace(q, '(ARRAY\[[^\]]*)''tecnico''::text', '\1''tecnico''::text, ''registrador''::text', 'g');
    w := regexp_replace(w, '(ARRAY\[[^\]]*)''tecnico''::text', '\1''tecnico''::text, ''registrador''::text', 'g');
    -- comparación sola: = 'tecnico' → = ANY (['tecnico','registrador'])
    q := replace(q, '= ''tecnico''::text', '= ANY (ARRAY[''tecnico''::text, ''registrador''::text])');
    w := replace(w, '= ''tecnico''::text', '= ANY (ARRAY[''tecnico''::text, ''registrador''::text])');
    -- firmas de revisión del Kit (hoy admin, líder, gerencia)
    if r.tablename = 'inspecciones_kit' and r.cmd = 'UPDATE' and q !~ '''tecnico''' then
      q := regexp_replace(q, '(ARRAY\[[^\]]*)''gerencia''::text', '\1''gerencia''::text, ''registrador''::text', 'g');
      w := regexp_replace(w, '(ARRAY\[[^\]]*)''gerencia''::text', '\1''gerencia''::text, ''registrador''::text', 'g');
    end if;
    if q is not distinct from r.qual and w is not distinct from r.with_check then continue; end if;
    sql := format('alter policy %I on public.%I', r.policyname, r.tablename);
    if q is not null then sql := sql || format(' using (%s)', q); end if;
    if w is not null then sql := sql || format(' with check (%s)', w); end if;
    execute sql;
  end loop;
end $$;
