-- ============================================================
-- SCRIPT: Reporte Facturación Vehículo
-- Origen: SQL Server (BDPremierPrueba)
-- Destino: Oracle - GoAnywhere MFT
-- ============================================================
-- CAMBIOS APLICADOS:
--   1. USE BDPremierPrueba                    -> eliminado
--   2. dbo.tabla                              -> nombre de tabla sin prefijo dbo
--   3. CAST(x AS varchar)                     -> TO_CHAR(x)
--   4. CAST(x AS numeric)                     -> TO_NUMBER(x)
--   5. CAST(x AS date)                        -> TRUNC(x)
--   6. ISNULL(x, y)                           -> NVL(x, y)
--   7. LEN(col)                               -> LENGTH(col)
--   8. LEFT(col, n)                           -> SUBSTR(col, 1, n)
--   9. RIGHT(col, n)                          -> SUBSTR(col, -n)
--  10. SUBSTRING(col, pos, len)               -> SUBSTR(col, pos, len)
--  11. CONCAT(a, b, c, ...)                   -> a || b || c (Oracle CONCAT solo acepta 2 args)
--  12. DATEADD(year, n, fecha)                -> ADD_MONTHS(fecha, n*12)
--  13. FORMAT(fecha, 'yyyyMM')                -> TO_CHAR(TRUNC(fecha), 'YYYYMM')
--  14. GETDATE()                              -> SYSDATE
--  15. DATEADD(month, -2, getdate())          -> ADD_MONTHS(SYSDATE, -2)
--  16. SELECT * FROM siif.siil22 WHERE ...    -> subconsulta con columnas explícitas
--      (Oracle permite SELECT * en subconsulta inline; se mantiene para brevedad
--       pero se recomienda listar columnas en producción)
--  17. WITH (NOLOCK)                          -> eliminado (Oracle usa MVCC nativo)
--  18. [IP].[BD].[dbo].[Tabla] linked server  -> tabla@dblink o SYNONYM (ver nota al pie)
--  19. FORMAT(fecha) >= FORMAT(fecha2)        -> TO_CHAR(TRUNC(f),'YYYYMM') >= TO_CHAR(...)
--      comparación de strings YYYYMM es lexicográficamente correcta al ser formato fijo 6 chars
--  20. ORDER BY número de columna             -> se mantiene (válido en Oracle)
-- ============================================================

SELECT
    cre.Id,
    cre.NumeroIdentificacion                                            AS Num_Documento,
    cli.Nombre_RazonSocial                                              AS Nombre,
    cre.FechaDesembolso                                                 AS Fecha_Desembolso,

    -- Fecha_Inicio_Cargo_Fijo
    -- CAST(CASE...AS varchar) -> TO_CHAR(CASE...)
    -- L22FEF es VARCHAR YYYYMMDD con un dígito extra al inicio (SUBSTRING empieza en pos 2)
    TO_CHAR(
        CASE
            WHEN s22.L22FEF = '000000000'
                THEN cre.FechaDesembolso
            ELSE TO_DATE(
                     SUBSTR(s22.L22FEF, 2, 4) || '-' ||
                     SUBSTR(s22.L22FEF, 6, 2) || '-' ||
                     SUBSTR(s22.L22FEF, -2),
                     'YYYY-MM-DD'
                 )
        END,
        'YYYY-MM-DD'
    )                                                                   AS Fecha_Inicio_Cargo_Fijo,

    -- Fecha_Fin_Cargo_Fijo
    -- DATEADD(year, n, fecha) -> ADD_MONTHS(fecha, n*12) para años completos
    -- NumeroPagosPactados/12  -> división entera; en Oracle NUMBER ya es numérico exacto
    TO_CHAR(
        CASE
            WHEN cre.UnidadTiempo = 'M' AND s22.L22FRV = '000000000'
                THEN ADD_MONTHS(cre.FechaDesembolso, TRUNC(cre.NumeroPagosPactados / 12) * 12)
            WHEN cre.UnidadTiempo = 'A' AND s22.L22FRV = '000000000'
                THEN ADD_MONTHS(cre.FechaDesembolso, cre.NumeroPagosPactados * 12)
            ELSE TO_DATE(
                     SUBSTR(s22.L22FRV, 2, 4) || '-' ||
                     SUBSTR(s22.L22FRV, 6, 2) || '-' ||
                     SUBSTR(s22.L22FRV, -2),
                     'YYYY-MM-DD'
                 )
        END,
        'YYYY-MM-DD'
    )                                                                   AS Fecha_Fin_Cargo_Fijo,

    -- CAST(x AS date) -> TRUNC(x) en Oracle (elimina componente de hora)
    TRUNC(pf.FechaPagoFacturado)                                        AS Fecha_Facturacion_Cargo,
    TRUNC(fpc.FechaPrimeraCuota)                                        AS Fecha_Primera_Cuota,

    cre.DiasMora                                                        AS Dias_Mora,
    s22.L22CCF                                                          AS Codigo_Cargo_Fijo,
    TO_NUMBER(s22.L22VCF)                                               AS Valor_Cargo_Fijo,

    -- ISNULL(CAST(x AS numeric), 0) -> NVL(TO_NUMBER(x), 0)
    NVL(TO_NUMBER(pf.ValorTodoRiesgoMensualPagado), 0)                  AS Valor_Pagado_Cargo,

    s92.S92NPL                                                          AS Placa,

    -- LEN -> LENGTH / LEFT -> SUBSTR / ISNULL -> NVL
    CASE
        WHEN LENGTH(NVL(fa.VINFactura, '')) = 17 THEN fa.VINFactura
        ELSE SUBSTR(s92.S92CCH, 1, 17)
    END                                                                  AS nroVIN

FROM Credito cre                                        -- dbo eliminado

INNER JOIN Cliente cli
        ON cli.NumeroIdentificacion = cre.NumeroIdentificacion

INNER JOIN siif.siil18 s18
        ON s18.L18NPR = cre.Id

INNER JOIN siif.siif92 s92
        ON s92.S92NRG = s18.L18NRG

-- Subconsulta siil22: SELECT * permitido en inline view Oracle, pero se recomienda
-- listar columnas en producción para mayor control y rendimiento
INNER JOIN (
    SELECT *
    FROM siif.siil22
    WHERE L22CCF IN (69, 70, 71, 72, 73, 74)
) s22 ON TO_NUMBER(s22.L22NPR) = cre.Id

-- Subconsulta Factura + siil23
INNER JOIN (
    SELECT
        fac.idCredito,
        fac.FechaPagoFacturado,
        TRUNC(fac.FechaEfectivaPago)                AS FechaEfectivaPago,   -- CAST AS date -> TRUNC
        fac.ValorTodoRiesgoMensualPagado,
        s23.L23CCF,
        s23.L23VFA
    FROM Factura fac                                -- dbo eliminado
    INNER JOIN siif.siil23 s23
            ON TO_NUMBER(s23.L23NPR) = fac.idCredito
           AND s23.L23NPL            = fac.IdPlanPago
           AND s23.L23NCT            = fac.IdPago
    WHERE fac.idCredito LIKE '83%'
      AND s23.L23CCF IN (69, 70, 71, 72, 73, 74)
      AND s23.L23VFA > 0
) pf ON pf.idCredito = cre.Id

-- Subconsulta FechaPrimeraCuota
LEFT JOIN (
    SELECT
        idCredito,
        MIN(FechaPagoFacturado) AS FechaPrimeraCuota
    FROM Factura                                    -- dbo eliminado
    WHERE idCredito LIKE '83%'
      AND ValorProtecFinancieraFacturado > 0
    GROUP BY idCredito
) fpc ON fpc.idCredito = cre.Id

-- Linked server [180.26.149.41].[OriginacionPROD_SNAPSHOT]:
-- Reemplazar con DATABASE LINK o SYNONYM según ambiente Bantotal Oracle.
-- Ejemplo: Operaciones@dblink_originacion_snap
-- WITH (NOLOCK) eliminado en las 3 referencias (Oracle usa MVCC nativo)
LEFT JOIN Operaciones ope                           -- @dblink_originacion_snap
       ON ope.NumerodeCredito = cre.Id

LEFT JOIN Originacion ori                           -- @dblink_originacion_snap
       ON ori.Operaciones = ope.idOperaciones

LEFT JOIN DatosFactura fa                           -- @dblink_originacion_snap
       ON fa.idDatosFactura = ori.DatosFactura

WHERE cre.Id LIKE '83%'
  -- FORMAT(fecha,'yyyyMM') >= FORMAT(DATEADD(month,-2,getdate()),'yyyyMM')
  -- -> TO_CHAR con formato YYYYMM: comparación lexicográfica correcta (6 chars fijos)
  AND TO_CHAR(TRUNC(pf.FechaPagoFacturado), 'YYYYMM')
      >= TO_CHAR(ADD_MONTHS(TRUNC(SYSDATE), -2), 'YYYYMM')

ORDER BY 1 ASC, 7 ASC;

-- ============================================================
-- NOTA - Linked Server [180.26.149.41].[OriginacionPROD_SNAPSHOT]:
--   Crear un DATABASE LINK en Oracle:
--     CREATE DATABASE LINK dblink_originacion_snap
--       CONNECT TO usuario IDENTIFIED BY clave
--       USING 'tns_alias_o_ip_puerto_servicio';
--   Luego referenciar cada tabla como:
--     Operaciones@dblink_originacion_snap
--     Originacion@dblink_originacion_snap
--     DatosFactura@dblink_originacion_snap
--   O bien crear SYNONYMs para no modificar las queries:
--     CREATE SYNONYM Operaciones  FOR Operaciones@dblink_originacion_snap;
--     CREATE SYNONYM Originacion  FOR Originacion@dblink_originacion_snap;
--     CREATE SYNONYM DatosFactura FOR DatosFactura@dblink_originacion_snap;
--
-- NOTA - Campo L22FEF / L22FRV (formato '0YYYYMMDD', 9 chars):
--   SUBSTR(col, 2, 4) extrae el año (chars 2-5)
--   SUBSTR(col, 6, 2) extrae el mes  (chars 6-7)
--   SUBSTR(col, -2)   extrae el día  (últimos 2 chars)
--   Verificar que el campo en Bantotal Oracle mantiene este mismo formato.
--
-- NOTA - DATEADD(year, NumeroPagosPactados/12, FechaDesembolso) con UnidadTiempo='M':
--   En SQL Server la división entera de NumeroPagosPactados/12 (ambos int) era implícita.
--   En Oracle NUMBER no hace división entera por defecto; se usa TRUNC(...) explícito.
--   Si NumeroPagosPactados ya es múltiplo de 12, TRUNC no altera el resultado.
-- ============================================================
