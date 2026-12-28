-- ============================================================================
-- VENTAS CIERRE + FACT + PEDIDOS - Traduccion a SQL de 3 workflows de Alteryx
-- VERSION v5 (28-dic-2026)
--
-- Workflows traducidos:
--   1. Vol_Ingreso_Descuentos_EFICIENTE_2018_1_Nuevo_CIERRE_New_Regalias
--   2. Fact_Table_Nuevo
--   3. Pedidos_Alterno_Nuevo2
--
-- Tablas de salida (todas se reemplazan completas, igual que en Alteryx):
--   PARTE 1: 2018_Mes_D, 2018_Mes, 2018_Mes_BTL, 2018_Mes_BTL_2,
--            2018_Mes_D_Fact2, 2018_Mes_D_Fact2_REG
--   PARTE 2: 2018_Mes_D_Fact
--   PARTE 3: Pedidos_Num_M_2020, Pedidos_M_2018
--
-- Tablas de entrada: Ventas_Cierre, REGALIAS_2_CIERRE, Pedidos, DM_D&H,
--   Cuentas_PA_Nuevas_2, Materiales, EliminarMiller, ClasesDePedidos
--
-- CAMBIO v5 (28-dic-2026): en Pedidos se excluyen las filas cuya fecha de creacion
--   no es una fecha. Es la linea de totales que trae el archivo de SAP al final
--   (por ejemplo 34.080,000 CRT / CCM / USD). No es un pedido.
--
-- CAMBIO v4 (28-dic-2026): en Pedidos, el cliente, el material y el volumen se
--   convierten con TRY_CAST. Un valor que no es numero queda vacio en lugar de
--   detener el script, igual que en Alteryx.
--
-- CAMBIO v3 (28-dic-2026): las dos fechas de Pedidos (Creado el y FePrefEnt.) se
--   convierten con TRY_CONVERT. Si un pedido trae una fecha que no se puede leer,
--   la fecha queda vacia en lugar de detener todo el script. Es lo mismo que hacia
--   Alteryx. Lo demas no cambia.
--
-- CAMBIO v2 (07-dic-2026): cada SELECT ... INTO va dentro de BEGIN ... END.
--   Pentaho ejecuta como consulta toda instruccion que empieza con SELECT y
--   falla porque SELECT ... INTO no devuelve filas. La logica no cambia.
--
-- Notas:
--   - Los archivos CSV de C:\SAP_DATA que generaba Alteryx no salen de este
--     script. Si se necesitan, se generan en Pentaho con Table input mas
--     Text file output leyendo las tablas de salida.
--   - El archivo Evita_Error_Utilizacion.xlsx ya no se usa. Solo servia para
--     garantizar las columnas BTL del CrossTab. Aqui las columnas son fijas.
--   - Los campos Month y Year que se actualizaban a mano cada mes en el
--     workflow de Pedidos no llegaban a ninguna tabla de salida. No se incluyen.
--   - Las tablas temporales (#) requieren que todo el script corra en la
--     misma conexion (un solo paso Execute SQL script).
-- ============================================================================

SET NOCOUNT ON;

IF OBJECT_ID('tempdb..#ventas')     IS NOT NULL DROP TABLE #ventas;
IF OBJECT_ID('tempdb..#reg_filas')  IS NOT NULL DROP TABLE #reg_filas;
IF OBJECT_ID('tempdb..#regalias')   IS NOT NULL DROP TABLE #regalias;
IF OBJECT_ID('tempdb..#reg_grupo')  IS NOT NULL DROP TABLE #reg_grupo;
IF OBJECT_ID('tempdb..#btl')        IS NOT NULL DROP TABLE #btl;
IF OBJECT_ID('tempdb..#base')       IS NOT NULL DROP TABLE #base;
IF OBJECT_ID('tempdb..#detalle')    IS NOT NULL DROP TABLE #detalle;
IF OBJECT_ID('tempdb..#ped_filas')  IS NOT NULL DROP TABLE #ped_filas;
IF OBJECT_ID('tempdb..#ped')        IS NOT NULL DROP TABLE #ped;

-- ============================================================================
-- PARTE 1: Vol_Ingreso_Descuentos (ventas de cierre con regalias)
-- ============================================================================

-- ----------------------------------------------------------------------------
-- 1.1 Ventas_Cierre con numero de pedido, signo D/H y clase de cuenta
--     (herramientas 2, 213-219, 266, 214, 212, 3, 6, 130, 136, 87, 91, 7, 8, 11)
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    v.[UMB],
    v.[Cuenta],
    v.[Fe.contab.],
    v.[Factura],
    v.[Doc.ventas],
    v.[Material],
    v.[Util.],
    v.[ClFac],
    v.[Solic.]            AS [CodCliente],
    p.[NumeroPedido],
    c.[Clase Cta],
    CAST(REPLACE(LTRIM(RTRIM(v.[Importe])), ',', '') AS DECIMAL(20,6)) AS [Importe],
    (CAST(REPLACE(LTRIM(v.[Volumen_1]), ',', '') AS DECIMAL(20,6)) * dh.[+/-]) / 100000 AS [HL]
INTO #ventas
FROM [dbo].[Ventas_Cierre] v
LEFT JOIN (
    SELECT [Doc._venta], [Num_Pedido] AS [NumeroPedido]
    FROM [dbo].[Pedidos]
    WHERE [Num_Pedido] IS NOT NULL
    GROUP BY [Doc._venta], [Num_Pedido]
) p ON v.[Doc.ventas] = p.[Doc._venta]
INNER JOIN [dbo].[DM_D&H] dh ON v.[D/H] = dh.[D/H]
INNER JOIN [dbo].[Cuentas_PA_Nuevas_2] c ON v.[Cuenta] = c.[Cuenta]
WHERE c.[Clase Cta] IN ('GSI', 'Desc_Precio', 'Desc_Trade', 'Desc_Rewards', 'Desc_NCr')
END;

-- ----------------------------------------------------------------------------
-- 1.2 REGALIAS_2_CIERRE: facturas ZNO3 y ZNS6 o cuenta S624100ZT0, sin PAC
--     (herramientas 37, 309, 285, 38, 100, 101, 39, 40, 124, 42, 74, 75)
--     Primero se filtran las filas y despues se convierten los numeros.
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    r.[D/H], r.[Cuenta], r.[Fe.contab.], r.[Factura], r.[UM], r.[Doc.ventas], r.[Material],
    r.[TPos], r.[ClFac], r.[Pagador], r.[Util.],
    r.[Volumen], r.[Importe], r.[Importe_del_impuesto]
INTO #reg_filas
FROM [dbo].[REGALIAS_2_CIERRE] r
WHERE (r.[ClFac] IN ('ZNO3', 'ZNS6') OR r.[Cuenta] = 'S624100ZT0')
  AND r.[Util.] <> 'PAC'
END;

BEGIN
SELECT
    r.[D/H],
    r.[Cuenta],
    REPLACE(r.[Fe.contab.], '-', '.') AS [Fe.contab.],
    r.[Factura],
    r.[UM],
    r.[Doc.ventas],
    r.[Material],
    r.[TPos],
    r.[ClFac],
    r.[Pagador]           AS [Solic.],
    c.[Clase Cta],
    c.[CD_SD],
    CASE WHEN r.[Util.] = 'D0' THEN 'HL_BTL_Mercadeo'
         WHEN r.[Util.] = 'D6' OR r.[Util.] = 'D8' OR r.[Util.] = 'D9' THEN 'HL_BTL_Ventas'
         WHEN r.[Util.] = 'D1' OR r.[Util.] = 'D2' OR r.[Util.] = 'D7' OR r.[Util.] = 'C2' THEN 'HL_BTL_TradeMarketing'
         WHEN r.[Util.] = 'D3' OR r.[Util.] = 'D4' OR r.[Util.] = 'D5' OR r.[Util.] = 'R4' THEN 'HL_BTL_Eventos'
         WHEN r.[Util.] = 'PAC' THEN 'HL_BTL_Corporate'
         ELSE r.[Util.] END AS [BTL],
    CASE WHEN r.[Cuenta] IN ('S411505AT0','S411505ATI','S411505CT0','S411505FT0','S5313011TP') THEN 0
         ELSE (n.[Volumen] * ISNULL(dh.[+/-], 0)) / 100000 END AS [HL],
    CASE WHEN r.[Cuenta] IN ('S411505AT0','S411505ATI','S411505CT0','S411505FT0','S5313011TP') THEN 0
         WHEN r.[Cuenta] IN ('S431105BT0','S431105CT0','S431105ET0','S431105FT0') THEN n.[Importe]
         ELSE n.[Importe] + n.[ITBMS] * ISNULL(dh.[+/-], 0) END AS [Regalia Total]
INTO #regalias
FROM #reg_filas r
INNER JOIN [dbo].[DM_D&H] dh ON r.[D/H] = dh.[D/H]
INNER JOIN [dbo].[Cuentas_PA_Nuevas_2] c ON r.[Cuenta] = c.[Cuenta]
CROSS APPLY (
    SELECT
        ISNULL(CAST(LTRIM(RTRIM(r.[Volumen])) AS DECIMAL(20,6)), 0) AS [Volumen],
        ISNULL(CAST(LTRIM(RTRIM(r.[Importe])) AS DECIMAL(15,2)), 0) AS [Importe],
        ISNULL(CAST(REPLACE(LTRIM(RTRIM(r.[Importe_del_impuesto])), ',', '') AS DECIMAL(15,2)), 0) AS [ITBMS]
) n
END;

-- ----------------------------------------------------------------------------
-- 1.3 Equivalente a los dos CrossTab (45 en dolares, 76 en HL), agrupados por
--     las mismas 12 llaves. Una columna por tipo de BTL mas la columna DA.
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    [D/H], [Cuenta], [Fe.contab.], [Factura], [UM], [Doc.ventas], [Material],
    [TPos], [ClFac], [Solic.], [Clase Cta], [CD_SD],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Corporate'      THEN [HL] END) AS FLOAT) AS [HL_BTL_Corporate],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Eventos'        THEN [HL] END) AS FLOAT) AS [HL_BTL_Eventos],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Mercadeo'       THEN [HL] END) AS FLOAT) AS [HL_BTL_Mercadeo],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_TradeMarketing' THEN [HL] END) AS FLOAT) AS [HL_BTL_TradeMarketing],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Ventas'         THEN [HL] END) AS FLOAT) AS [HL_BTL_Ventas],
    CAST(SUM(CASE WHEN [BTL] = 'DA'                    THEN [HL] END) AS FLOAT) AS [HL_DA],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Corporate'      THEN [Regalia Total] END) AS FLOAT) AS [$_BTL_Corporate],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Eventos'        THEN [Regalia Total] END) AS FLOAT) AS [$_BTL_Eventos],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Mercadeo'       THEN [Regalia Total] END) AS FLOAT) AS [$_BTL_Mercadeo],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_TradeMarketing' THEN [Regalia Total] END) AS FLOAT) AS [$_BTL_TradeMarketing],
    CAST(SUM(CASE WHEN [BTL] = 'HL_BTL_Ventas'         THEN [Regalia Total] END) AS FLOAT) AS [$_BTL_Ventas],
    CAST(SUM(CASE WHEN [BTL] = 'DA'                    THEN [Regalia Total] END) AS FLOAT) AS [$_DA]
INTO #reg_grupo
FROM #regalias
GROUP BY
    [D/H], [Cuenta], [Fe.contab.], [Factura], [UM], [Doc.ventas], [Material],
    [TPos], [ClFac], [Solic.], [Clase Cta], [CD_SD]
END;

-- ----------------------------------------------------------------------------
-- 1.4 Equivalente al Join Multiple (58): lado dolares (entrada 1) contra lado
--     HL (entrada 2) por Factura, Doc.ventas, Material, D/H y Cuenta.
--     Los nulos se igualan entre si, como hace Alteryx.
--     Filtros 78 y 77: Cuenta no vacia y Factura no nula.
--     HL_BTL_TOTAL = suma de los 5 BTL mas DA (herramientas 67 y 66)
--     GSI_BTL_TOTAL = DESC_BTL_TOTAL = DA en dolares (herramienta 306)
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    d.[Cuenta],
    d.[Fe.contab.],
    d.[Factura],
    d.[Doc.ventas],
    d.[Material],
    d.[ClFac],
    d.[Solic.]            AS [CodCliente],
    d.[Clase Cta],
    ISNULL(h.[HL_BTL_Eventos], 0) + ISNULL(h.[HL_BTL_Mercadeo], 0) + ISNULL(h.[HL_BTL_TradeMarketing], 0)
        + ISNULL(h.[HL_BTL_Ventas], 0) + ISNULL(h.[HL_BTL_Corporate], 0) + ISNULL(h.[HL_DA], 0) AS [HL_BTL_TOTAL],
    d.[$_BTL_Corporate],
    d.[$_BTL_Eventos],
    d.[$_BTL_Mercadeo],
    d.[$_BTL_TradeMarketing],
    d.[$_BTL_Ventas],
    d.[$_DA]              AS [GSI_BTL_TOTAL],
    d.[$_DA]              AS [DESC_BTL_TOTAL]
INTO #btl
FROM #reg_grupo d
INNER JOIN #reg_grupo h
    ON  (d.[Factura]    = h.[Factura]    OR (d.[Factura]    IS NULL AND h.[Factura]    IS NULL))
    AND (d.[Doc.ventas] = h.[Doc.ventas] OR (d.[Doc.ventas] IS NULL AND h.[Doc.ventas] IS NULL))
    AND (d.[Material]   = h.[Material]   OR (d.[Material]   IS NULL AND h.[Material]   IS NULL))
    AND (d.[D/H]        = h.[D/H]        OR (d.[D/H]        IS NULL AND h.[D/H]        IS NULL))
    AND (d.[Cuenta]     = h.[Cuenta]     OR (d.[Cuenta]     IS NULL AND h.[Cuenta]     IS NULL))
WHERE d.[Cuenta] <> ''
  AND d.[Factura] IS NOT NULL
END;

-- ----------------------------------------------------------------------------
-- 1.5 Union de ventas por clase de cuenta mas las filas de regalias
--     (herramientas 13-26, 209-211, 250, 256, 99, 27)
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    v.[Fe.contab.],
    v.[CodCliente],
    v.[Material],
    v.[Doc.ventas],
    v.[Factura],
    v.[ClFac],
    v.[NumeroPedido],
    v.[Clase Cta],
    v.[Cuenta],
    ISNULL(CASE WHEN v.[Clase Cta] = 'GSI' AND v.[UMB] IS NOT NULL THEN v.[Importe] * -1 END, 0) AS [Ingresos],
    ISNULL(CASE WHEN v.[Clase Cta] = 'GSI' AND v.[UMB] IS NULL     THEN v.[Importe] * -1 END, 0) AS [Diff_Price],
    ISNULL(CASE WHEN v.[Clase Cta] = 'GSI' AND v.[UMB] IS NOT NULL
                THEN CASE WHEN v.[Util.] = 'E5' THEN 0 ELSE v.[HL] * -1 END END, 0)              AS [HL_Vendido],
    ISNULL(CASE WHEN v.[Clase Cta] = 'Desc_Precio'  THEN v.[Importe] END, 0)                     AS [Desc_Precio],
    ISNULL(CASE WHEN v.[Clase Cta] = 'Desc_Trade'   THEN v.[Importe] END, 0)                     AS [Desc_Trade],
    ISNULL(CASE WHEN v.[Clase Cta] = 'Desc_Trade'
                THEN CASE WHEN v.[Util.] = 'E5' THEN v.[HL] ELSE 0 END END, 0)                   AS [HL_Trade],
    ISNULL(CASE WHEN v.[Clase Cta] = 'Desc_Rewards' THEN v.[Importe] END, 0)                     AS [Desc_Rewards],
    ISNULL(CASE WHEN v.[Clase Cta] = 'Desc_Rewards'
                THEN CASE WHEN v.[Util.] = 'R4' AND v.[UMB] = 'CRT' THEN v.[HL] * -1
                          WHEN v.[Util.] = 'R4' AND v.[UMB] = 'BT'  THEN v.[HL] * -1
                          WHEN v.[Util.] = 'R4' AND v.[UMB] = 'BAG' THEN v.[HL] * -1
                          ELSE 0 END END, 0)                                                     AS [HL_Rewards],
    ISNULL(CASE WHEN v.[Clase Cta] = 'Desc_NCr'     THEN v.[Importe] END, 0)                     AS [Desc_NCr],
    CAST(0 AS FLOAT) AS [HL_BTL_TOTAL],
    CAST(0 AS FLOAT) AS [$_BTL_Corporate],
    CAST(0 AS FLOAT) AS [$_BTL_Eventos],
    CAST(0 AS FLOAT) AS [$_BTL_Mercadeo],
    CAST(0 AS FLOAT) AS [$_BTL_TradeMarketing],
    CAST(0 AS FLOAT) AS [$_BTL_Ventas],
    CAST(0 AS FLOAT) AS [GSI_BTL_TOTAL],
    CAST(0 AS FLOAT) AS [DESC_BTL_TOTAL]
INTO #base
FROM #ventas v
UNION ALL
SELECT
    b.[Fe.contab.],
    b.[CodCliente],
    b.[Material],
    b.[Doc.ventas],
    b.[Factura],
    b.[ClFac],
    NULL,
    b.[Clase Cta],
    b.[Cuenta],
    0, 0, 0, 0, 0, 0, 0, 0, 0,
    ISNULL(b.[HL_BTL_TOTAL], 0),
    ISNULL(b.[$_BTL_Corporate], 0),
    ISNULL(b.[$_BTL_Eventos], 0),
    ISNULL(b.[$_BTL_Mercadeo], 0),
    ISNULL(b.[$_BTL_TradeMarketing], 0),
    ISNULL(b.[$_BTL_Ventas], 0),
    ISNULL(b.[GSI_BTL_TOTAL], 0),
    ISNULL(b.[DESC_BTL_TOTAL], 0)
FROM #btl b
END;

-- ----------------------------------------------------------------------------
-- 1.6 GSI, descuentos, HL reportado, Excise y NTO por fila
--     (herramientas 29, 31-35, 30, 36, 148, 328)
--     Excise se toma sin prefijo de tabla, igual que en Alteryx, del cruce
--     Materiales con EliminarMiller.
--     Desc_Rewards cambia de signo despues de calcular Desc_Total y NTO.
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    b.[Fe.contab.],
    CAST(b.[Fe.contab.] AS VARCHAR)            AS [Fecha],
    LEFT(CAST(b.[Fe.contab.] AS VARCHAR), 7)   AS [Calendar Month],
    b.[CodCliente],
    b.[Material],
    b.[Doc.ventas],
    b.[Factura],
    b.[ClFac],
    b.[NumeroPedido],
    b.[Clase Cta],
    b.[Cuenta],
    k.[GSI],
    k.[Desc_Total],
    k.[HL_Reportado],
    k.[GSI] - k.[Desc_Total]
        - (CASE WHEN b.[Clase Cta] = 'GSI' OR b.[Clase Cta] = 'Desc_Precio' OR b.[Clase Cta] = 'Desc_Trade'
                  OR b.[Clase Cta] = 'Desc_Rewards' OR (b.[Clase Cta] = 'Reg_BTL' AND b.[Cuenta] <> 'S624100ZT0')
                THEN (mm.[Excise] * k.[HL_Reportado]) ELSE 0 END) AS [NTO],
    CASE WHEN b.[Clase Cta] = 'GSI' OR b.[Clase Cta] = 'Desc_Precio' OR b.[Clase Cta] = 'Desc_Trade'
           OR b.[Clase Cta] = 'Desc_Rewards' OR (b.[Clase Cta] = 'Reg_BTL' AND b.[Cuenta] <> 'S624100ZT0')
         THEN (mm.[Excise] * k.[HL_Reportado]) ELSE 0 END          AS [Excise_Total],
    b.[Desc_Trade],
    b.[Desc_Precio],
    b.[HL_Trade],
    b.[HL_BTL_TOTAL],
    b.[Desc_Rewards] * -1                      AS [Desc_Rewards],
    b.[HL_Rewards],
    b.[Desc_NCr],
    b.[$_BTL_Corporate],
    b.[$_BTL_Eventos],
    b.[$_BTL_Mercadeo],
    b.[$_BTL_TradeMarketing],
    b.[$_BTL_Ventas],
    b.[GSI_BTL_TOTAL],
    b.[DESC_BTL_TOTAL]
INTO #detalle
FROM #base b
LEFT JOIN (
    SELECT m.[Material] AS [Material_M], [Excise]
    FROM [dbo].[Materiales] m
    LEFT JOIN [dbo].[EliminarMiller] e ON m.[Material] = e.[Material]
) mm ON b.[Material] = mm.[Material_M]
CROSS APPLY (
    SELECT
        b.[Ingresos] + b.[Diff_Price] + b.[$_BTL_Mercadeo] + b.[GSI_BTL_TOTAL]                           AS [GSI],
        b.[Desc_Precio] + b.[Desc_Trade] + b.[Desc_Rewards] + b.[Desc_NCr] + b.[DESC_BTL_TOTAL]          AS [Desc_Total],
        b.[HL_Vendido] + b.[HL_Trade] + b.[HL_BTL_TOTAL] + b.[HL_Rewards]                                AS [HL_Reportado]
) k
END;

-- ----------------------------------------------------------------------------
-- 1.7 Salida 2018_Mes_D: por dia, cliente y material (88, 149, 89, 142, 143, 152)
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[2018_Mes_D]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes_D];

BEGIN
SELECT
    [CodCliente]                 AS [Customer Code],
    [Material],
    SUM([GSI])                   AS [GSI],
    SUM([NTO])                   AS [NTO],
    SUM([Desc_Trade])            AS [Desc_Trade],
    SUM([Desc_Precio])           AS [Desc_Precio],
    SUM([Desc_Total])            AS [Desc_Total],
    SUM([HL_Reportado])          AS [Sales Volume (HL) - BIL],
    SUM([HL_Trade])              AS [HL_Trade],
    SUM([HL_BTL_TOTAL])          AS [HL_BTL_TOTAL],
    SUM([Desc_Rewards])          AS [Desc_Rewards],
    SUM([HL_Rewards])            AS [HL_Rewards],
    SUM([Desc_NCr])              AS [Desc_NCr],
    CAST(REPLACE([Fecha], '.', '-') AS DATE) AS [Calendar Day]
INTO [dbo].[2018_Mes_D]
FROM #detalle
GROUP BY [Fecha], [CodCliente], [Material]
END;

-- ----------------------------------------------------------------------------
-- 1.8 Salida 2018_Mes: por mes, material y cliente (146, 153, 154)
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[2018_Mes]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes];

BEGIN
SELECT
    [Calendar Month],
    [Material],
    [CodCliente]                 AS [Customer Code],
    SUM([GSI])                   AS [GSI],
    SUM([NTO])                   AS [NTO],
    SUM([Desc_Trade])            AS [Desc_Trade],
    SUM([Desc_Precio])           AS [Desc_Precio],
    SUM([Desc_Total])            AS [Desc_Total],
    SUM([HL_Reportado])          AS [Sales Volume (HL) - BIL],
    SUM([HL_Trade])              AS [HL_Trade],
    SUM([HL_BTL_TOTAL])          AS [HL_BTL_TOTAL],
    SUM([Desc_Rewards])          AS [Desc_Rewards],
    SUM([HL_Rewards])            AS [HL_Rewards],
    SUM([Desc_NCr])              AS [Desc_NCr]
INTO [dbo].[2018_Mes]
FROM #detalle
GROUP BY [Calendar Month], [Material], [CodCliente]
END;

-- ----------------------------------------------------------------------------
-- 1.9 Salida 2018_Mes_BTL: por mes con detalle BTL en dolares (162, 165)
--     Los nombres de columna son los del Summarize, sin renombrar.
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[2018_Mes_BTL]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes_BTL];

BEGIN
SELECT
    [Calendar Month],
    [Material],
    [CodCliente],
    SUM([GSI])                   AS [GSI],
    SUM([NTO])                   AS [NTO],
    SUM([Desc_Trade])            AS [Desc_Trade],
    SUM([Desc_Precio])           AS [Desc_Precio],
    SUM([Desc_Total])            AS [Desc_Total],
    SUM([HL_Reportado])          AS [HL_Reportado],
    SUM([HL_Trade])              AS [HL_Trade],
    SUM([HL_BTL_TOTAL])          AS [HL_BTL_TOTAL],
    SUM([$_BTL_Corporate])       AS [$_BTL_Corporate],
    SUM([$_BTL_Eventos])         AS [$_BTL_Eventos],
    SUM([$_BTL_Mercadeo])        AS [$_BTL_Mercadeo],
    SUM([$_BTL_TradeMarketing])  AS [$_BTL_TradeMarketing],
    SUM([$_BTL_Ventas])          AS [$_BTL_Ventas],
    SUM([Desc_Rewards])          AS [Sum_Desc_Rewards],
    SUM([HL_Rewards])            AS [Sum_HL_Rewards],
    SUM([Desc_NCr])              AS [Sum_Desc_NCr]
INTO [dbo].[2018_Mes_BTL]
FROM #detalle
GROUP BY [Calendar Month], [Material], [CodCliente]
END;

-- ----------------------------------------------------------------------------
-- 1.10 Salida 2018_Mes_BTL_2: por dia con detalle BTL en dolares (277, 278, 279)
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[2018_Mes_BTL_2]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes_BTL_2];

BEGIN
SELECT
    [Fecha],
    SUM([$_BTL_Corporate])       AS [$_BTL_Corporate],
    SUM([$_BTL_Eventos])         AS [$_BTL_Eventos],
    SUM([$_BTL_Mercadeo])        AS [$_BTL_Mercadeo],
    SUM([$_BTL_TradeMarketing])  AS [$_BTL_TradeMarketing],
    SUM([$_BTL_Ventas])          AS [$_BTL_Ventas],
    [Calendar Month],
    [CodCliente]                 AS [Customer Code],
    SUM([Desc_Precio])           AS [Desc_Precio],
    SUM([Desc_Total])            AS [Desc_Total],
    SUM([Desc_Trade])            AS [Desc_Trade],
    SUM([GSI])                   AS [GSI],
    SUM([HL_BTL_TOTAL])          AS [HL_BTL_TOTAL],
    SUM([HL_Reportado])          AS [Sales Volume (HL) - BIL],
    SUM([HL_Trade])              AS [HL_Trade],
    [Material],
    SUM([NTO])                   AS [NTO],
    SUM([Desc_NCr])              AS [Desc_NCr],
    SUM([Desc_Rewards])          AS [Desc_Rewards],
    SUM([HL_Rewards])            AS [HL_Rewards]
INTO [dbo].[2018_Mes_BTL_2]
FROM #detalle
GROUP BY [Fecha], [Calendar Month], [CodCliente], [Material]
END;

-- ----------------------------------------------------------------------------
-- 1.11 Salida 2018_Mes_D_Fact2: por documento y factura, con clase de pedido
--      (179, 173, 168, 169, 175, 221-223, 224, 225, 177)
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[2018_Mes_D_Fact2]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes_D_Fact2];

BEGIN
SELECT
    g.[Doc.ventas]               AS [Doc.venta],
    g.[Factura],
    g.[CodCliente]               AS [Customer Code],
    g.[Material],
    g.[ClFac],
    g.[GSI],
    g.[NTO],
    g.[Desc_Trade],
    g.[Desc_Precio],
    g.[Desc_Total],
    g.[Sales Volume (HL) - BIL],
    g.[HL_Trade],
    g.[HL_BTL_TOTAL],
    g.[Desc_Rewards],
    g.[HL_Rewards],
    g.[NumeroPedido],
    g.[Desc_NCr],
    CAST(REPLACE(g.[Fecha], '.', '-') AS DATE) AS [Calendar Day],
    pc.[Doc._venta],
    pc.[ClPed]
INTO [dbo].[2018_Mes_D_Fact2]
FROM (
    SELECT
        [Doc.ventas], [Fecha], [Factura], [CodCliente], [Material], [ClFac], [NumeroPedido],
        SUM([GSI])               AS [GSI],
        SUM([NTO])               AS [NTO],
        SUM([Desc_Trade])        AS [Desc_Trade],
        SUM([Desc_Precio])       AS [Desc_Precio],
        SUM([Desc_Total])        AS [Desc_Total],
        SUM([HL_Reportado])      AS [Sales Volume (HL) - BIL],
        SUM([HL_Trade])          AS [HL_Trade],
        SUM([HL_BTL_TOTAL])      AS [HL_BTL_TOTAL],
        SUM([Desc_Rewards])      AS [Desc_Rewards],
        SUM([HL_Rewards])        AS [HL_Rewards],
        SUM([Desc_NCr])          AS [Desc_NCr]
    FROM #detalle
    GROUP BY [Doc.ventas], [Fecha], [Factura], [CodCliente], [Material], [ClFac], [NumeroPedido]
) g
LEFT JOIN (
    SELECT [Doc._venta], [ClPed]
    FROM [dbo].[Pedidos]
    GROUP BY [Doc._venta], [ClPed]
) pc ON g.[Doc.ventas] = pc.[Doc._venta]
END;

-- ----------------------------------------------------------------------------
-- 1.12 Salida 2018_Mes_D_Fact2_REG: igual a la anterior mas gsi_btl,
--      descuento_btl y excise (328, 320-327)
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[2018_Mes_D_Fact2_REG]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes_D_Fact2_REG];

BEGIN
SELECT
    g.[Doc.ventas]               AS [Doc.venta],
    g.[Factura],
    g.[CodCliente]               AS [Customer Code],
    g.[Material],
    g.[ClFac],
    g.[GSI],
    g.[NTO],
    g.[Desc_Trade],
    g.[Desc_Precio],
    g.[Desc_Total],
    g.[Sales Volume (HL) - BIL],
    g.[HL_Trade],
    g.[HL_BTL_TOTAL],
    g.[Desc_Rewards],
    g.[HL_Rewards],
    g.[NumeroPedido],
    g.[Desc_NCr],
    g.[gsi_btl],
    g.[descuento_btl],
    g.[excise],
    CAST(REPLACE(g.[Fecha], '.', '-') AS DATE) AS [Calendar Day],
    pc.[Doc._venta],
    pc.[ClPed]
INTO [dbo].[2018_Mes_D_Fact2_REG]
FROM (
    SELECT
        [Doc.ventas], [Fecha], [Factura], [CodCliente], [Material], [ClFac], [NumeroPedido],
        SUM([GSI])               AS [GSI],
        SUM([NTO])               AS [NTO],
        SUM([Desc_Trade])        AS [Desc_Trade],
        SUM([Desc_Precio])       AS [Desc_Precio],
        SUM([Desc_Total])        AS [Desc_Total],
        SUM([HL_Reportado])      AS [Sales Volume (HL) - BIL],
        SUM([HL_Trade])          AS [HL_Trade],
        SUM([HL_BTL_TOTAL])      AS [HL_BTL_TOTAL],
        SUM([Desc_Rewards])      AS [Desc_Rewards],
        SUM([HL_Rewards])        AS [HL_Rewards],
        SUM([Desc_NCr])          AS [Desc_NCr],
        SUM([GSI_BTL_TOTAL])     AS [gsi_btl],
        SUM([DESC_BTL_TOTAL])    AS [descuento_btl],
        SUM([Excise_Total])      AS [excise]
    FROM #detalle
    GROUP BY [Doc.ventas], [Fecha], [Factura], [CodCliente], [Material], [ClFac], [NumeroPedido]
) g
LEFT JOIN (
    SELECT [Doc._venta], [ClPed]
    FROM [dbo].[Pedidos]
    GROUP BY [Doc._venta], [ClPed]
) pc ON g.[Doc.ventas] = pc.[Doc._venta]
END;

-- ============================================================================
-- PARTE 2: Fact_Table_Nuevo - Salida 2018_Mes_D_Fact
--   2018_Mes_D_Fact2 con el usuario que creo el pedido (CreadoPor).
--   Se conservan todas las filas de 2018_Mes_D_Fact2 (Right Outer Join).
--   Los nombres de columna son los que genera el Join de Alteryx: la columna
--   Doc._venta que ya traia 2018_Mes_D_Fact2 queda como R_Doc._venta.
-- ============================================================================
IF OBJECT_ID('dbo.[2018_Mes_D_Fact]', 'U') IS NOT NULL DROP TABLE dbo.[2018_Mes_D_Fact];

BEGIN
SELECT
    cp.[Doc._venta],
    cp.[CreadoPor],
    f.[Doc.venta],
    f.[Factura],
    f.[Customer Code],
    f.[Material],
    f.[ClFac],
    f.[GSI],
    f.[NTO],
    f.[Desc_Trade],
    f.[Desc_Precio],
    f.[Desc_Total],
    f.[Sales Volume (HL) - BIL],
    f.[HL_Trade],
    f.[HL_BTL_TOTAL],
    f.[Desc_Rewards],
    f.[HL_Rewards],
    f.[NumeroPedido],
    f.[Desc_NCr],
    f.[Calendar Day],
    f.[Doc._venta]               AS [R_Doc._venta],
    f.[ClPed]
INTO [dbo].[2018_Mes_D_Fact]
FROM (
    SELECT [Doc._venta], [CreadoPor]
    FROM [dbo].[Pedidos]
    WHERE [CreadoPor] IS NOT NULL
    GROUP BY [Doc._venta], [CreadoPor]
) cp
RIGHT JOIN [dbo].[2018_Mes_D_Fact2] f ON cp.[Doc._venta] = f.[Doc.venta]
END;

-- ============================================================================
-- PARTE 3: Pedidos_Alterno_Nuevo2 - Salidas Pedidos_Num_M_2020 y Pedidos_M_2018
-- ============================================================================

-- ----------------------------------------------------------------------------
-- 3.1 Filas validas de Pedidos: sin filas de encabezado y con fecha de entrega
--     (herramientas 1, 2, 3, 4, 5, 47). Se guardan primero en una temporal para
--     que las conversiones de tipo del paso siguiente no toquen los encabezados.
--     CAMBIO v5: tambien se excluye la linea de totales (fecha de creacion ilegible).
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    [Creado_el]                                   AS [Creadoel],
    [Doc._venta]                                  AS [Doc.venta],
    [ClVt],
    [Solic.],
    [Material],
    [SG]                                          AS [Status],
    [CreadoPor],
    [ClPed],
    REPLACE(LTRIM(RTRIM([Volumen])), ',', '')     AS [Volumen],
    LTRIM(RTRIM([FePrefEnt.]))                    AS [FePrefEnt.]
INTO #ped_filas
FROM [dbo].[Pedidos]
WHERE [Creado_el] <> 'ClVt'
  AND LTRIM(RTRIM([FePrefEnt.])) IS NOT NULL
  AND TRY_CONVERT(DATE, RIGHT([Creado_el], 2) + '-' + SUBSTRING([Creado_el], 6, 2) + '-' + LEFT([Creado_el], 4), 105) IS NOT NULL
END;

-- ----------------------------------------------------------------------------
-- 3.2 Fechas, signo por clase de pedido y HL
--     (herramientas 22, 7, 10, 12, 15, 17, 19, 28, 23, 24, 26)
--     Se excluyen las clases ZNRP y ZNE1.
--     CAMBIO v3: TRY_CONVERT en las dos fechas (fecha ilegible queda vacia).
--     CAMBIO v4: TRY_CAST en cliente, material y volumen (valor no numerico queda vacio).
--     El cruce con EliminarMiller no aporta columnas a las salidas. Se deja
--     porque esta en el workflow original.
-- ----------------------------------------------------------------------------
BEGIN
SELECT
    t.[Fecha de Pedido],
    TRY_CONVERT(DATE, RIGHT(p.[FePrefEnt.], 2) + '-' + SUBSTRING(p.[FePrefEnt.], 6, 2) + '-' + LEFT(p.[FePrefEnt.], 4), 105) AS [Fecha de Entrega_date],
    DATEADD(DAY, 1, t.[Fecha de Pedido])          AS [Fecha DSR],
    p.[Doc.venta],
    p.[Status],
    p.[ClPed],
    p.[CreadoPor],
    p.[Solic.],
    p.[Material],
    TRY_CAST(p.[Solic.] AS BIGINT)                AS [Solic.1],
    TRY_CAST(p.[Material] AS BIGINT)              AS [Material1],
    (TRY_CAST(p.[Volumen] AS DECIMAL(15,4)) / 100000) * cl.[Signo] AS [Hls]
INTO #ped
FROM #ped_filas p
CROSS APPLY (
    SELECT TRY_CONVERT(DATE, RIGHT(p.[Creadoel], 2) + '-' + SUBSTRING(p.[Creadoel], 6, 2) + '-' + LEFT(p.[Creadoel], 4), 105) AS [Fecha de Pedido]
) t
LEFT JOIN [dbo].[ClasesDePedidos] cl ON p.[ClVt] = cl.[Clase doc.ventas]
LEFT JOIN [dbo].[EliminarMiller] em ON p.[Material] = em.[Material]
WHERE NOT (p.[ClVt] = 'ZNRP' OR p.[ClVt] = 'ZNE1')
END;

-- ----------------------------------------------------------------------------
-- 3.3 Salida Pedidos_Num_M_2020: por pedido (33, 35)
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[Pedidos_Num_M_2020]', 'U') IS NOT NULL DROP TABLE dbo.[Pedidos_Num_M_2020];

BEGIN
SELECT
    [Fecha de Pedido],
    [Fecha de Entrega_date],
    [Doc.venta],
    [Status],
    [ClPed],
    [CreadoPor],
    [Solic.],
    [Material],
    SUM([Hls])                   AS [Sum_Hls]
INTO [dbo].[Pedidos_Num_M_2020]
FROM #ped
GROUP BY [Fecha de Pedido], [Fecha de Entrega_date], [Doc.venta], [Status], [ClPed], [CreadoPor], [Solic.], [Material]
END;

-- ----------------------------------------------------------------------------
-- 3.4 Salida Pedidos_M_2018: por fecha, cliente y material (42, 27, 30)
--     Es la tabla que lee el script del DSR.
-- ----------------------------------------------------------------------------
IF OBJECT_ID('dbo.[Pedidos_M_2018]', 'U') IS NOT NULL DROP TABLE dbo.[Pedidos_M_2018];

BEGIN
SELECT
    [Fecha de Pedido],
    [Fecha DSR],
    [Solic.1]                    AS [Solic],
    [Material1]                  AS [Material],
    SUM([Hls])                   AS [Sum_Hls]
INTO [dbo].[Pedidos_M_2018]
FROM #ped
WHERE [Hls] IS NOT NULL
GROUP BY [Fecha de Pedido], [Fecha DSR], [Solic.1], [Material1]
END;

-- ============================================================================
-- Limpieza
-- ============================================================================
DROP TABLE #ventas;
DROP TABLE #reg_filas;
DROP TABLE #regalias;
DROP TABLE #reg_grupo;
DROP TABLE #btl;
DROP TABLE #base;
DROP TABLE #detalle;
DROP TABLE #ped_filas;
DROP TABLE #ped;

PRINT 'Ventas Cierre, Fact y Pedidos v5 ejecutado correctamente.';
PRINT 'Tablas: 2018_Mes_D, 2018_Mes, 2018_Mes_BTL, 2018_Mes_BTL_2, 2018_Mes_D_Fact2, 2018_Mes_D_Fact2_REG, 2018_Mes_D_Fact, Pedidos_Num_M_2020, Pedidos_M_2018';
