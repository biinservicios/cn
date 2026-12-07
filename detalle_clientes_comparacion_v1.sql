-- ============================================================================
-- Comparacion de Detalle_Clientes (Alteryx) contra Detalle_Clientes_PRUEBA (SQL)
-- v1 (07-dic-2026). Solo lectura. Correr en SQL Server Management Studio.
-- ============================================================================

-- Consulta 1: filas y HL por valor de Ordenes. Cada par debe coincidir.
SELECT COALESCE(a.[Órdenes], s.[Órdenes]) AS ordenes,
       a.filas AS filas_alteryx, s.filas AS filas_sql,
       a.hl    AS hl_alteryx,    s.hl    AS hl_sql,
       ISNULL(s.hl, 0) - ISNULL(a.hl, 0) AS dif_hl
FROM (SELECT [Órdenes], COUNT(*) AS filas, SUM([Hls]) AS hl FROM [dbo].[Detalle_Clientes] GROUP BY [Órdenes]) a
FULL OUTER JOIN
     (SELECT [Órdenes], COUNT(*) AS filas, SUM([Hls]) AS hl FROM [dbo].[Detalle_Clientes_PRUEBA] GROUP BY [Órdenes]) s
  ON a.[Órdenes] = s.[Órdenes]
ORDER BY 1;

-- Consulta 2: columnas y tipos de las dos tablas, lado a lado.
SELECT COALESCE(a.COLUMN_NAME, s.COLUMN_NAME) AS columna,
       a.ORDINAL_POSITION AS pos_alteryx, a.DATA_TYPE AS tipo_alteryx, a.CHARACTER_MAXIMUM_LENGTH AS largo_alteryx,
       s.ORDINAL_POSITION AS pos_sql,     s.DATA_TYPE AS tipo_sql,     s.CHARACTER_MAXIMUM_LENGTH AS largo_sql
FROM (SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Detalle_Clientes') a
FULL OUTER JOIN
     (SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'Detalle_Clientes_PRUEBA') s
  ON a.COLUMN_NAME = s.COLUMN_NAME
ORDER BY COALESCE(a.ORDINAL_POSITION, s.ORDINAL_POSITION);

-- Consulta 3: tres filas de ejemplo de cada tabla, para ver el formato de
-- cliente, material y fechas.
SELECT TOP 3 'Alteryx' AS origen, * FROM [dbo].[Detalle_Clientes];
SELECT TOP 3 'SQL' AS origen, * FROM [dbo].[Detalle_Clientes_PRUEBA];
