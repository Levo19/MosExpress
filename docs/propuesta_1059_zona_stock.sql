-- ============================================================
-- PROPUESTA 1059_zona_stock_por_zona.sql  (NO APLICADA — la revisa/aplica backend)
-- Tanda B (carga DB): me.zona_stock devuelve TODA la tabla de todas las zonas en cada bump de
-- me.ops_meta 'stock_zonas'. Con N cajas por zona y N zonas, cada venta dispara N descargas completas.
--
-- Cambio COMPATIBLE HACIA ATRAS:
--   · sin p->>'zona'  => IDENTICO a 149_me_zona_stock.sql (mismo shape, sin la llave 'zona').
--   · con p->>'zona'  => solo filas de esa zona (comparacion normalizada: 'ZONA-01' = 'zona1' = 'Zona 1',
--                        igual que el cliente) y agrega 'zona' (eco normalizado) a la respuesta.
-- El cliente (app.js, const ME_ZONA_STOCK_POR_ZONA, hoy FALSE) detecta soporte por la llave 'zona' del
-- eco: si falta, trata la respuesta como tabla completa (comportamiento actual).
-- ============================================================

create or replace function me.zona_stock(p jsonb default '{}'::jsonb)
returns jsonb
language sql
stable
security definer
set search_path = ''
as $fn$
  with par as (
    select nullif(regexp_replace(upper(coalesce(p->>'zona','')), '[^A-Z0-9]', '', 'g'), '') as zn
  )
  select jsonb_build_object(
    'ok', true,
    'stock', coalesce(
      (
        select jsonb_agg(
          jsonb_build_object(
            'Cod_Barras', sz.cod_barras,
            'Zona_ID',    sz.zona_id,
            'Cantidad',   sz.cantidad
          )
          order by sz.zona_id, sz.cod_barras
        )
        from me.stock_zonas sz, par
        where coalesce(sz.cantidad, 0) <> 0
          and (par.zn is null
               or regexp_replace(upper(coalesce(sz.zona_id,'')), '[^A-Z0-9]', '', 'g') = par.zn)
      ),
      '[]'::jsonb
    )
  ) || coalesce(
    (select jsonb_build_object('zona', par.zn) from par where par.zn is not null),
    '{}'::jsonb
  );
$fn$;

revoke all on function me.zona_stock(jsonb) from public;
grant execute on function me.zona_stock(jsonb) to service_role, authenticated;
-- Nota: indice sugerido si no existe: me.stock_zonas (zona_id).
