-- ============================================================================
-- DETALLE CLIENTES - Traduccion a SQL de la rama Detalle_Clientes del workflow
-- de Alteryx de Concilia Pedidos
-- (Pedidos_INSERVICIOS_UltimaVersion_2_12.20.2018_Testing_2_Nuevo)
-- VERSION v2 PRUEBA (07-dic-2026)
--
-- VERSION DE PRUEBA: la tabla de salida es Detalle_Clientes_PRUEBA para
-- comparar contra la que genera Alteryx. No toca la tabla de produccion.
--
-- CAMBIO v2 (07-dic-2026): los tipos de columna de la salida quedan iguales a
--   los de la tabla que genera Alteryx. Material y Solic. varchar(100), ClVt
--   varchar(23), Ordenes nvarchar(250) y las dos fechas como texto
--   varchar(23) en formato aaaa-mm-dd. Los valores no cambian.
--
-- Tabla de salida (se reemplaza completa, igual que en Alteryx):
--   Detalle_Clientes_PRUEBA
--
-- Tablas de entrada: Pedidos, Transporte, OOS, ClasesDePedidos, EliminarMiller,
--   SQVI, Materiales
--
-- Valores de la columna Ordenes y su regla (las mismas del workflow):
--   Pendientes                  estatus A, sin motivo de rechazo, mes de entrega
--                               igual al mes actual, entrega hasta hoy
--   Post-Fechados               igual, con entrega posterior a hoy
--   Post-Fechados Mes siguiente estatus A, sin motivo de rechazo, entrega en un
--                               mes o anio posterior
--   Stockout Total              estatus B o C con motivo de rechazo 99
--   Rechazo por Credito         estatus B o C con motivo de rechazo 08
--   Rechazo Otros               estatus B o C con otro motivo de rechazo
--   Transportes Pendientes      transporte en estatus 0 o 1, entregas ZNP1 y ZNO1
--
-- Diferencias contra el workflow:
--   - El mes y el anio actuales se toman de la fecha del servidor. En Alteryx
--     se escribian a mano cada mes (herramienta 155).
--   - El signo por clase de pedido se lee de la tabla ClasesDePedidos. En
--     Alteryx se leia del archivo Clases de Pedidos.xlsx.
--   - Cada SELECT ... INTO va dentro de BEGIN ... END para que Pentaho no lo
--     ejecute como consulta.
--   - Las tablas temporales (#) requieren que todo el script corra en la
--     misma conexion.
-- ============================================================================

SET NOCOUNT ON;

IF OBJECT_ID('tempdb..#dc_ped_filas') IS NOT NULL DROP TABLE #dc_ped_filas;
IF OBJECT_ID('tempdb..#dc_union')     IS NOT NULL DROP TABLE #dc_union;

-- ----------------------------------------------------------------------------
-- 1. Filas validas de Pedidos (herramientas 412, 268, 83, 80, 85, 256, 108)
--    Sin filas de encabezado y sin el documento 4345611598.
--    Se guardan primero en una temporal para que las conversiones del paso
--    siguiente no toquen los encabezados.
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    [Creado_el]                                   AS [Creadoel],
    [ClVt],
    [Solic.],
    [Material],
    [MR]                                          AS [Motivo de Rechazo],
    LTRIM(RTRIM(ISNULL([SG], '')))                AS [Status],
    REPLACE(LTRIM(RTRIM([Volumen])), ',', '')     AS [Volumen],
    LTRIM(RTRIM([FePrefEnt.]))                    AS [FePrefEnt.]
INTO #dc_ped_filas
FROM [dbo].[Pedidos]
WHERE [ClVt] <> 'ClVt'
  AND ISNULL(TRY_CAST([Doc._venta] AS BIGINT), 0) <> 4345611598
END;

-- ----------------------------------------------------------------------------
-- 2. Union de las tres fuentes con su valor de Ordenes
-- ----------------------------------------------------------------------------
BEGIN
-- 2.1 Pedidos (herramientas 89-99, 101, 104, 109-162, 228-230, 236, 237, 257)
--     Solo clases de pedido de la lista, estatus A, B o C y materiales que no
--     estan en EliminarMiller.
SELECT
    f.[Fecha de Pedido],
    f.[Fecha de Entrega_date],
    CAST(p.[Solic.] AS NVARCHAR(50))              AS [Solic.],
    CAST(p.[Material] AS NVARCHAR(50))            AS [Material],
    CAST(p.[ClVt] AS NVARCHAR(50))                AS [ClVt],
    o.[Órdenes],
    (TRY_CAST(p.[Volumen] AS FLOAT) / 100000) * cl.[Signo] AS [Hls]
INTO #dc_union
FROM #dc_ped_filas p
INNER JOIN [dbo].[ClasesDePedidos] cl ON p.[ClVt] = cl.[Clase doc.ventas]
CROSS APPLY (
    SELECT
        TRY_CONVERT(DATE, RIGHT(p.[Creadoel], 2) + '-' + SUBSTRING(p.[Creadoel], 6, 2) + '-' + LEFT(p.[Creadoel], 4), 105)       AS [Fecha de Pedido],
        TRY_CONVERT(DATE, RIGHT(p.[FePrefEnt.], 2) + '-' + SUBSTRING(p.[FePrefEnt.], 6, 2) + '-' + LEFT(p.[FePrefEnt.], 4), 105) AS [Fecha de Entrega_date]
) f
CROSS APPLY (
    SELECT CASE
        WHEN p.[Status] = 'A' AND ISNULL(p.[Motivo de Rechazo], '') = ''
             AND MONTH(f.[Fecha de Entrega_date]) = MONTH(GETDATE())
             AND f.[Fecha de Entrega_date] <= CAST(GETDATE() AS DATE)
            THEN N'Pendientes'
        WHEN p.[Status] = 'A' AND ISNULL(p.[Motivo de Rechazo], '') = ''
             AND MONTH(f.[Fecha de Entrega_date]) = MONTH(GETDATE())
             AND f.[Fecha de Entrega_date] > CAST(GETDATE() AS DATE)
            THEN N'Post-Fechados'
        WHEN p.[Status] = 'A' AND ISNULL(p.[Motivo de Rechazo], '') = ''
             AND MONTH(f.[Fecha de Entrega_date]) <> MONTH(GETDATE())
             AND (YEAR(f.[Fecha de Entrega_date]) > YEAR(GETDATE()) OR MONTH(f.[Fecha de Entrega_date]) > MONTH(GETDATE()))
            THEN N'Post-Fechados Mes siguiente'
        WHEN p.[Status] IN ('B', 'C') AND p.[Motivo de Rechazo] = '99'
            THEN N'Stockout Total'
        WHEN p.[Status] IN ('B', 'C') AND p.[Motivo de Rechazo] = '08'
            THEN N'Rechazo por Crédito'
        WHEN p.[Status] IN ('B', 'C') AND p.[Motivo de Rechazo] <> '99' AND p.[Motivo de Rechazo] <> '08'
             AND p.[Motivo de Rechazo] <> ''
            THEN N'Rechazo Otros'
    END AS [Órdenes]
) o
WHERE p.[ClVt] IN ('ZNP1', 'ZNPV', 'ZNO1', 'ZNOB', 'ZND1', 'ZND3', 'ZNDB', 'ZNE1', 'ZNRP')
  AND p.[Status] IN ('A', 'B', 'C')
  AND o.[Órdenes] IS NOT NULL
  AND NOT EXISTS (SELECT 1 FROM [dbo].[EliminarMiller] em WHERE em.[Material] = p.[Material])

UNION ALL

-- 2.2 OOS (herramientas 261, 420, 267, 184, 185, 183, 233-235, 232, 231)
--     El workflow filtra la fecha fija 2024.02.28. Se deja igual.
SELECT
    TRY_CONVERT(DATE, RIGHT(s.[Fecha_doc.], 2) + '-' + SUBSTRING(s.[Fecha_doc.], 6, 2) + '-' + LEFT(s.[Fecha_doc.], 4), 105),
    TRY_CONVERT(DATE, RIGHT(s.[FePrefEnt.], 2) + '-' + SUBSTRING(s.[FePrefEnt.], 6, 2) + '-' + LEFT(s.[FePrefEnt.], 4), 105),
    CAST(s.[Solic.] AS NVARCHAR(50)),
    CAST(s.[Material] AS NVARCHAR(50)),
    NULL,
    N'Stockout Total',
    (TRY_CAST(REPLACE(LTRIM(RTRIM(s.[Volumen])), ',', '') AS FLOAT) / 100000) * -1
FROM [dbo].[OOS] s
WHERE s.[Fecha_doc.] = '2024.02.28'

UNION ALL

-- 2.3 Transporte (herramientas 262, 468, 266, 206, 207, 203-205, 387, 208, 251-254)
--     Filas unicas, sin encabezados, entregas ZNP1 y ZNO1, estatus 0 o 1.
SELECT
    TRY_CONVERT(DATE, RIGHT(t.[Creado_el], 2) + '-' + SUBSTRING(t.[Creado_el], 6, 2) + '-' + LEFT(t.[Creado_el], 4), 105),
    TRY_CONVERT(DATE, RIGHT(t.[InPlanTran], 2) + '-' + SUBSTRING(t.[InPlanTran], 6, 2) + '-' + LEFT(t.[InPlanTran], 4), 105),
    CAST(t.[Solic.] AS NVARCHAR(50)),
    CAST(t.[Material] AS NVARCHAR(50)),
    NULL,
    N'Transportes Pendientes',
    TRY_CAST(REPLACE(LTRIM(RTRIM(t.[Volumen])), ',', '') AS FLOAT) / 100000
FROM (
    SELECT DISTINCT
        [TPos], [Material], [Ce.], [Jquía.productos], [Cantidad_entrega], [UM], [Solic.],
        [Transporte], [Céd._Conductor], [Creado_el], [P], [R], [C], [C_1], [D], [T], [T_1],
        [G], [CP], [Entrega], [ClEnt], [InPlanTran], [HPrInT], [ZV], [OfVta], [Volumen], [UV]
    FROM [dbo].[Transporte]
) t
WHERE ISNULL(t.[Material], '') <> ''
  AND t.[Material] <> 'Material'
  AND (t.[ClEnt] = 'ZNP1' OR t.[ClEnt] = 'ZNO1')
  AND (t.[G] = '1' OR t.[G] = '0')
END;

-- ----------------------------------------------------------------------------
-- 3. Salida Detalle_Clientes (herramientas 227, 238-240, 215-218, 241-245)
--    Solo clientes que estan en SQVI y materiales que estan en Materiales.
--    Cliente y material se comparan sin ceros a la izquierda.
--    v2: tipos de columna iguales a los de la tabla de Alteryx.
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[Detalle_Clientes_PRUEBA]', 'U') IS NOT NULL DROP TABLE dbo.[Detalle_Clientes_PRUEBA];

BEGIN
SELECT
    CAST(u.[Material] AS VARCHAR(100))            AS [Material],
    CAST(u.[ClVt] AS VARCHAR(23))                 AS [ClVt],
    CAST(u.[Órdenes] AS NVARCHAR(250))            AS [Órdenes],
    s.[Dirección],
    s.[Región],
    s.[Gerencia],
    s.[ZV],
    s.[Nombre 1]                  AS [Centro],
    CAST(u.[Solic.] AS VARCHAR(100))              AS [Solic.],
    s.[Nombre 3],
    m.[Product Category-Global],
    m.[Brand-Local],
    m.[Capacity],
    CONVERT(VARCHAR(23), u.[Fecha de Pedido], 23)       AS [Fecha de Pedido],
    CONVERT(VARCHAR(23), u.[Fecha de Entrega_date], 23) AS [Fecha de Entrega_date],
    SUM(ISNULL(u.[Hls], 0))       AS [Hls]
INTO [dbo].[Detalle_Clientes_PRUEBA]
FROM (
    SELECT x.*,
        COALESCE(CAST(TRY_CAST(x.[Solic.] AS BIGINT) AS NVARCHAR(50)), LTRIM(RTRIM(x.[Solic.])))     AS [llave_cliente],
        COALESCE(CAST(TRY_CAST(x.[Material] AS BIGINT) AS NVARCHAR(50)), LTRIM(RTRIM(x.[Material]))) AS [llave_material]
    FROM #dc_union x
) u
INNER JOIN (
    SELECT [Nombre 3], [Nombre 1], [Dirección], [Región], [Gerencia], [ZV],
        COALESCE(CAST(TRY_CAST([Cliente] AS BIGINT) AS NVARCHAR(50)), LTRIM(RTRIM(CAST([Cliente] AS NVARCHAR(50))))) AS [llave_cliente]
    FROM [dbo].[SQVI]
) s ON u.[llave_cliente] = s.[llave_cliente]
INNER JOIN (
    SELECT [Product Category-Global], [Brand-Local], [Capacity],
        COALESCE(CAST(TRY_CAST([Material] AS BIGINT) AS NVARCHAR(50)), LTRIM(RTRIM(CAST([Material] AS NVARCHAR(50))))) AS [llave_material]
    FROM [dbo].[Materiales]
) m ON u.[llave_material] = m.[llave_material]
GROUP BY
    u.[Material], u.[ClVt], u.[Órdenes], s.[Dirección], s.[Región], s.[Gerencia], s.[ZV], s.[Nombre 1],
    u.[Solic.], s.[Nombre 3], m.[Product Category-Global], m.[Brand-Local], m.[Capacity],
    u.[Fecha de Pedido], u.[Fecha de Entrega_date]
END;

DROP TABLE #dc_ped_filas;
DROP TABLE #dc_union;

PRINT 'Detalle Clientes v2 ejecutado correctamente.';
