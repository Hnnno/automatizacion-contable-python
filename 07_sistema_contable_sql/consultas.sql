-- 07 · Consultas contables — datos de ejemplo
-- Cada sección comienza con "-- nombre: ..." y la lee el ejecutor de Python.

-- nombre: Libro diario
SELECT a.id AS "Asiento", a.fecha AS "Fecha", a.descripcion AS "Descripción",
       p.codigo AS "Código", p.nombre AS "Cuenta", COALESCE(t.nombre,'') AS "Tercero",
       r.debe_centavos / 100.0 AS "Debe", r.haber_centavos / 100.0 AS "Haber"
FROM renglones r
JOIN asientos a ON a.id = r.asiento_id
JOIN plan_cuentas p ON p.codigo = r.cuenta
LEFT JOIN terceros t ON t.id = r.tercero_id
ORDER BY a.fecha, a.id, (r.haber_centavos > 0), r.id;

-- nombre: Libro mayor
SELECT p.codigo AS "Código", p.nombre AS "Cuenta", a.fecha AS "Fecha",
       a.id AS "Asiento", a.descripcion AS "Descripción",
       r.debe_centavos / 100.0 AS "Debe", r.haber_centavos / 100.0 AS "Haber",
       SUM(CASE WHEN p.naturaleza = 'Deudora'
                THEN r.debe_centavos - r.haber_centavos
                ELSE r.haber_centavos - r.debe_centavos END)
         OVER (PARTITION BY p.codigo ORDER BY a.fecha, a.id, r.id
               ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) / 100.0
         AS "Saldo acumulado según naturaleza",
       p.naturaleza AS "Naturaleza"
FROM renglones r
JOIN asientos a ON a.id = r.asiento_id
JOIN plan_cuentas p ON p.codigo = r.cuenta
ORDER BY p.codigo, a.fecha, a.id, r.id;

-- nombre: Sumas y saldos
WITH totales AS (
 SELECT p.codigo, p.nombre, p.rubro,
        COALESCE(SUM(r.debe_centavos),0) AS debe,
        COALESCE(SUM(r.haber_centavos),0) AS haber
 FROM plan_cuentas p LEFT JOIN renglones r ON r.cuenta = p.codigo
 GROUP BY p.codigo, p.nombre, p.rubro
)
SELECT codigo AS "Código", nombre AS "Cuenta", rubro AS "Rubro",
       debe / 100.0 AS "Sumas Debe", haber / 100.0 AS "Sumas Haber",
       CASE WHEN debe > haber THEN (debe-haber)/100.0 ELSE 0 END AS "Saldo deudor",
       CASE WHEN haber > debe THEN (haber-debe)/100.0 ELSE 0 END AS "Saldo acreedor"
FROM totales
ORDER BY codigo;

-- nombre: Clientes y proveedores
SELECT t.tipo AS "Tipo", t.nombre AS "Tercero", t.cuit AS "CUIT ficticio",
       (CASE WHEN t.tipo='Cliente' THEN COALESCE(SUM(r.debe_centavos),0)
             ELSE COALESCE(SUM(r.haber_centavos),0) END) / 100.0 AS "Facturado (neto de notas de crédito)",
       (CASE WHEN t.tipo='Cliente' THEN COALESCE(SUM(r.haber_centavos),0)
             ELSE COALESCE(SUM(r.debe_centavos),0) END) / 100.0 AS "Cobrado, pagado o acreditado",
       (CASE WHEN t.tipo='Cliente'
             THEN COALESCE(SUM(r.debe_centavos-r.haber_centavos),0)
             ELSE COALESCE(SUM(r.haber_centavos-r.debe_centavos),0) END) / 100.0 AS "Saldo pendiente"
FROM terceros t LEFT JOIN renglones r ON r.tercero_id = t.id
GROUP BY t.id, t.tipo, t.nombre, t.cuit
ORDER BY t.tipo, "Saldo pendiente" DESC, t.nombre;

-- nombre: Resultado mensual
SELECT substr(a.fecha,1,7) AS "Mes",
       SUM(CASE WHEN p.rubro='Ingreso' THEN r.haber_centavos-r.debe_centavos ELSE 0 END)/100.0 AS "Ingresos",
       SUM(CASE WHEN p.rubro='Egreso' THEN r.debe_centavos-r.haber_centavos ELSE 0 END)/100.0 AS "Costos y gastos",
       SUM(CASE WHEN p.rubro IN ('Ingreso','Egreso') THEN r.haber_centavos-r.debe_centavos ELSE 0 END)/100.0 AS "Resultado del mes"
FROM asientos a
JOIN renglones r ON r.asiento_id=a.id
JOIN plan_cuentas p ON p.codigo=r.cuenta
GROUP BY substr(a.fecha,1,7)
ORDER BY 1;

-- nombre: Plan de cuentas
SELECT codigo AS "Código", nombre AS "Cuenta", rubro AS "Rubro", naturaleza AS "Naturaleza"
FROM plan_cuentas ORDER BY codigo;
