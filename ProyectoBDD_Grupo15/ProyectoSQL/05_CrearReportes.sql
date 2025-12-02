/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 05_CreacionSPs_Reportes.sql
Descripción: Stored Procedures para los 6 reportes (Entrega 6).
*/

USE [Com2900G15];
GO

-- REPORTE 1: Flujo de Caja Semanal
IF OBJECT_ID('sp_reporte_flujo_caja_semanal', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_flujo_caja_semanal;
GO

CREATE PROCEDURE sp_reporte_flujo_caja_semanal
    @FechaDesde DATE,
    @FechaHasta DATE,
    @ID_Consorcio INT = NULL
AS
BEGIN
    SET NOCOUNT ON;

    ;WITH PagosFiltrados AS (
        SELECT
            p.Fecha,
            p.Importe
        FROM
            dbo.Pago p
        JOIN
            dbo.Unidad_Funcional uf ON p.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
        WHERE
            p.Fecha BETWEEN @FechaDesde AND @FechaHasta
            AND (@ID_Consorcio IS NULL OR uf.ID_Consorcio = @ID_Consorcio)
            AND p.ID_Unidad_Funcional IS NOT NULL
    ),
    RecaudacionSemanal AS (
        SELECT
            DATEPART(year, Fecha) AS Anio,
            DATEPART(week, Fecha) AS Semana,
            CONVERT(DATE, DATEADD(wk, DATEDIFF(wk, 0, Fecha), 0)) AS InicioSemana,
            SUM(Importe) AS TotalSemana
        FROM
            PagosFiltrados
        GROUP BY
            DATEPART(year, Fecha),
            DATEPART(week, Fecha),
            CONVERT(DATE, DATEADD(wk, DATEDIFF(wk, 0, Fecha), 0))
    )
    SELECT
        rs.Anio,
        rs.Semana,
        rs.InicioSemana,
        rs.TotalSemana AS RecaudacionSemanal,
        AVG(rs.TotalSemana) OVER () AS PromedioPeriodo,
        SUM(rs.TotalSemana) OVER (
            ORDER BY rs.Anio, rs.Semana
            ROWS UNBOUNDED PRECEDING
        ) AS AcumuladoProgresivo
    FROM
        RecaudacionSemanal rs
    ORDER BY
        rs.Anio, rs.Semana;
END;
GO

-- REPORTE 2: Recaudación por Mes y Depto
IF OBJECT_ID('sp_reporte_cruzado_mes_depto', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_cruzado_mes_depto;
GO

CREATE PROCEDURE sp_reporte_cruzado_mes_depto
    @Anio INT,
    @ID_Consorcio INT,
    @Piso VARCHAR(10) 
AS
BEGIN
    SET NOCOUNT ON;
    
    WITH RecaudacionPorDepto AS (
        SELECT 
            MONTH(p.Fecha) AS Mes,
            uf.Numero AS Departamento,
            p.Importe
        FROM 
            dbo.Pago p
        JOIN 
            dbo.Unidad_Funcional uf ON p.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
        WHERE 
            uf.ID_Consorcio = @ID_Consorcio
            AND uf.Piso = @Piso
            AND YEAR(p.Fecha) = @Anio
    )
    SELECT 
        Mes,
        ISNULL([A], 0) AS Depto_A,
        ISNULL([B], 0) AS Depto_B,
        ISNULL([C], 0) AS Depto_C,
        ISNULL([D], 0) AS Depto_D,
        ISNULL([E], 0) AS Depto_E
    FROM 
        RecaudacionPorDepto
    PIVOT (
        SUM(Importe)
        FOR Departamento IN ([A], [B], [C], [D], [E])
    ) AS PivotTable
    ORDER BY
        Mes;
END;
GO

-- REPORTE 3: Recaudación por Procedencia
IF OBJECT_ID('sp_reporte_cruzado_procedencia', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_cruzado_procedencia;
GO

CREATE PROCEDURE sp_reporte_cruzado_procedencia
    @Anio INT,
    @ID_Consorcio INT,
    @ID_Unidad_Funcional INT = NULL
AS
BEGIN
    SET NOCOUNT ON;
    
    ;WITH DatosBase AS (
        SELECT 
            MONTH(e.Fecha_Generacion) AS Mes,
            de.Monto_Expensas_Ordinarias,
            de.Monto_Expensas_Extraordinarias
        FROM 
            dbo.Detalle_Expensa de
        JOIN 
            dbo.Expensa e ON de.ID_Expensa = e.ID_Expensa
        WHERE 
            e.ID_Consorcio = @ID_Consorcio
            AND YEAR(e.Fecha_Generacion) = @Anio
            AND (@ID_Unidad_Funcional IS NULL OR de.ID_Unidad_Funcional = @ID_Unidad_Funcional)
    ),
    DatosDespivoteados AS (
        SELECT Mes, 'Ordinaria' AS Tipo, Monto_Expensas_Ordinarias AS Importe FROM DatosBase
        UNION ALL
        SELECT Mes, 'Extraordinaria' AS Tipo, Monto_Expensas_Extraordinarias AS Importe FROM DatosBase
    )
    SELECT 
        Mes,
        ISNULL([Ordinaria], 0) AS Total_Ordinario,
        ISNULL([Extraordinaria], 0) AS Total_Extraordinario
    FROM 
        DatosDespivoteados
    PIVOT (
        SUM(Importe)
        FOR Tipo IN ([Ordinaria], [Extraordinaria])
    ) AS PivotTable
    ORDER BY
        Mes;
END;
GO

-- REPORTE 4: Top 5 Meses
IF OBJECT_ID('sp_reporte_top5_meses', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_top5_meses;
GO

CREATE PROCEDURE sp_reporte_top5_meses
    @Anio INT,
    @ID_Consorcio INT = NULL,
    @TipoReporte VARCHAR(10) -- 'Ingreso', 'Gasto' o 'Ambos'
AS
BEGIN
    SET NOCOUNT ON;
    
    -- Tablas temporales para calcular totales
    CREATE TABLE #TempGastosMensuales (Tipo VARCHAR(10), Mes INT, Total DECIMAL(14,2));
    CREATE TABLE #TempIngresosMensuales (Tipo VARCHAR(10), Mes INT, Total DECIMAL(14,2));

    -- CÁLCULO DE GASTOS
    INSERT INTO #TempGastosMensuales (Tipo, Mes, Total)
    SELECT
        'Gasto' AS Tipo,
        MONTH(Fecha_Generacion) AS Mes,
        SUM(Total_a_Pagar) AS Total
    FROM dbo.Expensa
    WHERE 
        YEAR(Fecha_Generacion) = @Anio
        AND (@ID_Consorcio IS NULL OR ID_Consorcio = @ID_Consorcio)
    GROUP BY
        MONTH(Fecha_Generacion);

    -- CÁLCULO DE INGRESOS
    INSERT INTO #TempIngresosMensuales (Tipo, Mes, Total)
    SELECT
        'Ingreso' AS Tipo,
        MONTH(p.Fecha) AS Mes,
        SUM(p.Importe) AS Total
    FROM dbo.Pago p
    LEFT JOIN dbo.Unidad_Funcional uf ON p.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
    WHERE
        YEAR(p.Fecha) = @Anio
        AND (@ID_Consorcio IS NULL OR uf.ID_Consorcio = @ID_Consorcio)
    GROUP BY
        MONTH(p.Fecha);

    IF @TipoReporte = 'Gasto' OR @TipoReporte = 'Ambos'
    BEGIN
        SELECT TOP 5
            tg.Tipo,
            tg.Mes,
            tg.Total
        FROM #TempGastosMensuales tg
        ORDER BY tg.Total DESC
        FOR XML PATH('MesGasto'), ROOT('ReporteTop5Gastos'); -- Salida XML
    END

    IF @TipoReporte = 'Ingreso' OR @TipoReporte = 'Ambos'
    BEGIN
        SELECT TOP 5
            ti.Tipo,
            ti.Mes,
            ti.Total
        FROM #TempIngresosMensuales ti
        ORDER BY ti.Total DESC
        FOR XML PATH('MesIngreso'), ROOT('ReporteTop5Ingresos'); -- Salida XML
    END

    -- Limpieza
    DROP TABLE #TempGastosMensuales;
    DROP TABLE #TempIngresosMensuales;
END;
GO

-- REPORTE 5: Top 3 Propietarios Morosos (XML)
IF OBJECT_ID('sp_reporte_top3_morosos', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_top3_morosos;
GO

CREATE PROCEDURE sp_reporte_top3_morosos
    @ID_Consorcio INT = NULL,
    @FechaHasta DATE,
    @MontoMinimoDeuda DECIMAL(12, 2) = 1.00
AS
BEGIN
    SET NOCOUNT ON;

    SELECT TOP 3
        p.DNI,
        p.Nombre AS Propietario,
        p.Email,
        p.Telefono,
        SUM(de.Deuda) AS DeudaTotalAcumulada
    FROM
        dbo.Detalle_Expensa de
    JOIN
        dbo.Unidad_Funcional uf ON de.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
    JOIN
        dbo.Propietario p ON uf.ID_Propietario = p.ID_Propietario
    JOIN
        dbo.Expensa e ON de.ID_Expensa = e.ID_Expensa
    WHERE
        de.Deuda >= @MontoMinimoDeuda
        AND e.Fecha_Generacion <= @FechaHasta
        AND (@ID_Consorcio IS NULL OR uf.ID_Consorcio = @ID_Consorcio)
    GROUP BY
        p.ID_Propietario, p.DNI, p.Nombre, p.Email, p.Telefono
    ORDER BY
        DeudaTotalAcumulada DESC
    FOR XML AUTO, ROOT('ReporteMorosos');

END;
GO

-- REPORTE 6: Días entre Pagos
IF OBJECT_ID('sp_reporte_dias_entre_pagos', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_dias_entre_pagos;
GO

CREATE PROCEDURE sp_reporte_dias_entre_pagos
    @ID_Unidad_Funcional INT,
    @FechaDesde DATE,
    @FechaHasta DATE
AS
BEGIN
    SET NOCOUNT ON;

    ;WITH PagosConLag AS (
        SELECT
            Fecha,
            Importe,
            LAG(Fecha, 1, NULL) OVER (PARTITION BY ID_Unidad_Funcional ORDER BY Fecha) AS FechaPagoAnterior
        FROM dbo.Pago
        WHERE ID_Unidad_Funcional = @ID_Unidad_Funcional AND Fecha BETWEEN @FechaDesde AND @FechaHasta
    )
    SELECT Fecha, Importe, FechaPagoAnterior, DATEDIFF(day, FechaPagoAnterior, Fecha) AS DiasDesdeUltimoPago
    FROM PagosConLag
    ORDER BY Fecha;
END;
GO