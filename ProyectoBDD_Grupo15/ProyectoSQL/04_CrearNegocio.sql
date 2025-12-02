/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 04_CrearNegocio.sql
Descripción: Lógica de negocio (Entrega 5): Liquidación de expensas, imputación de pagos, vista de coeficientes y reporte de deudores.
*/

USE [Com2900G15];
GO

-- Vista de Coeficiente
IF OBJECT_ID('v_coeficientes_validos', 'V') IS NOT NULL
    DROP VIEW v_coeficientes_validos;
GO

CREATE VIEW v_coeficientes_validos AS
SELECT
    c.Nombre AS Consorcio,
    SUM(uf.Porcentaje) AS Suma_Coeficientes,
    CASE
        WHEN SUM(uf.Porcentaje) = 100.00 THEN 'Valido'
        ELSE 'Invalido (Suma: ' + CAST(SUM(uf.Porcentaje) AS VARCHAR(10)) + ')'
    END AS Estado_Validacion
FROM
    dbo.Unidad_Funcional uf
JOIN
    dbo.Consorcio c ON uf.ID_Consorcio = c.ID_Consorcio
GROUP BY
    c.ID_Consorcio, c.Nombre;
GO

-- Liquidación de Gastos

IF OBJECT_ID('sp_liquidar_gastos', 'P') IS NOT NULL DROP PROCEDURE sp_liquidar_gastos;
GO
CREATE PROCEDURE sp_liquidar_gastos @ID_Expensa INT AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;

        -- Validaciones
        IF NOT EXISTS (SELECT 1 FROM dbo.Expensa WHERE ID_Expensa = @ID_Expensa)
            THROW 51000, 'La expensa no existe.', 1;
        IF EXISTS (SELECT 1 FROM dbo.Detalle_Expensa WHERE ID_Expensa = @ID_Expensa)
            THROW 51000, 'La expensa ya fue liquidada.', 1;

        -- 1. Obtener datos de la expensa actual
        DECLARE @ID_Consorcio INT, @FechaActual DATE;
        SELECT @ID_Consorcio = ID_Consorcio, @FechaActual = Fecha_Generacion 
        FROM dbo.Expensa WHERE ID_Expensa = @ID_Expensa;

        -- 2. Obtener Totales de Gastos del mes
        DECLARE @TotalOrd DECIMAL(14,2), @TotalExt DECIMAL(14,2);
        SELECT @TotalOrd = ISNULL(SUM(Importe), 0) FROM dbo.Expensa_Ordinaria WHERE ID_Expensa = @ID_Expensa;
        SELECT @TotalExt = ISNULL(SUM(Importe), 0) FROM dbo.Expensa_Extraordinaria WHERE ID_Expensa = @ID_Expensa;
        
        UPDATE dbo.Expensa SET Total_a_Pagar = @TotalOrd + @TotalExt WHERE ID_Expensa = @ID_Expensa;

        -- 3. Buscar la EXPENSA ANTERIOR (para arrastrar saldos)
        DECLARE @ID_Expensa_Anterior INT;
        SELECT TOP 1 @ID_Expensa_Anterior = ID_Expensa
        FROM dbo.Expensa
        WHERE ID_Consorcio = @ID_Consorcio 
          AND Fecha_Generacion < @FechaActual
        ORDER BY Fecha_Generacion DESC;

        -- 4. Insertar Detalle con cálculo de SALDO ANTERIOR e INTERESES
        INSERT INTO dbo.Detalle_Expensa (
            ID_Expensa, ID_Unidad_Funcional, 
            Saldo_Anterior, Pagos_Recibidos, Deuda, Interes_por_Mora, 
            Monto_Expensas_Ordinarias, Monto_Expensas_Extraordinarias, 
            Total_a_Pagar
        )
        SELECT
            @ID_Expensa, 
            uf.ID_Unidad_Funcional,
            ISNULL(Prev.Deuda, 0.00),
            0.00, 
            0.00,
            
            -- Interés (5%)
            CASE WHEN ISNULL(Prev.Deuda, 0.00) > 0 THEN ROUND(ISNULL(Prev.Deuda, 0.00) * 0.05, 2) ELSE 0.00 END,
            
            -- Ordinarias (Prorrateo)
            (@TotalOrd * uf.Porcentaje) / 100.00,
            
            -- Extraordinarias (Prorrateo)
            (@TotalExt * uf.Porcentaje) / 100.00,
            
            -- Total a Pagar = Ord + Extra + SaldoAnt + Int + COCHERA ($50.000 si tiene)
            ((@TotalOrd * uf.Porcentaje) / 100.00) + 
            ((@TotalExt * uf.Porcentaje) / 100.00) + 
            ISNULL(Prev.Deuda, 0.00) +
            (CASE WHEN ISNULL(Prev.Deuda, 0.00) > 0 THEN ROUND(ISNULL(Prev.Deuda, 0.00) * 0.05, 2) ELSE 0.00 END) +
            -- Lógica Cochera: Si existe en tabla Cochera, suma $50.000
            (CASE WHEN EXISTS(SELECT 1 FROM dbo.Cochera c WHERE c.ID_Unidad_Funcional = uf.ID_Unidad_Funcional) THEN 50000.00 ELSE 0.00 END)

        FROM dbo.Unidad_Funcional uf
        LEFT JOIN dbo.Detalle_Expensa Prev 
            ON Prev.ID_Expensa = @ID_Expensa_Anterior 
            AND Prev.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
        WHERE uf.ID_Consorcio = @ID_Consorcio;
        
        PRINT 'Liquidación completada. Saldo anterior arrastrado de Expensa ID: ' + COALESCE(CAST(@ID_Expensa_Anterior AS VARCHAR), 'NINGUNA (Primer Mes)');

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error liquidando: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- Imputación de Gastos

IF OBJECT_ID('sp_imputar_pagos', 'P') IS NOT NULL
    DROP PROCEDURE sp_imputar_pagos;
GO

CREATE PROCEDURE sp_imputar_pagos
    @ID_Expensa INT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;

        IF NOT EXISTS (SELECT 1 FROM dbo.Detalle_Expensa WHERE ID_Expensa = @ID_Expensa)
        BEGIN
            RAISERROR('La expensa ID %d no ha sido liquidada. Ejecute sp_liquidar_gastos primero.', 16, 1, @ID_Expensa);
            ROLLBACK TRANSACTION; RETURN;
        END

        -- Obtenemos el Mes y Año de la Expensa que estamos procesando
        DECLARE @AnioExpensa INT;
        DECLARE @MesExpensa INT;

        SELECT 
            @AnioExpensa = YEAR(Fecha_Generacion),
            @MesExpensa = MONTH(Fecha_Generacion)
        FROM dbo.Expensa 
        WHERE ID_Expensa = @ID_Expensa;

        CREATE TABLE #PagosPorUF (
            ID_Unidad_Funcional INT PRIMARY KEY,
            TotalPagado DECIMAL(12, 2)
        );

        -- Agrupamos solo los pagos 'Asociados' que coincidan con el Mes de la Expensa
        INSERT INTO #PagosPorUF (ID_Unidad_Funcional, TotalPagado)
        SELECT
            p.ID_Unidad_Funcional,
            SUM(p.Importe) AS TotalPagado
        FROM
            dbo.Pago p
        WHERE
            p.Estado = 'Asociado'
            AND p.ID_Unidad_Funcional IN (
                SELECT ID_Unidad_Funcional FROM dbo.Detalle_Expensa WHERE ID_Expensa = @ID_Expensa
            )
            AND YEAR(p.Fecha) = @AnioExpensa
            AND MONTH(p.Fecha) = @MesExpensa
        GROUP BY
            p.ID_Unidad_Funcional;

        UPDATE de
        SET
            de.Pagos_Recibidos = ISNULL(puf.TotalPagado, 0.00),
            de.Deuda = de.Total_a_Pagar - ISNULL(puf.TotalPagado, 0.00)
        FROM
            dbo.Detalle_Expensa de
        LEFT JOIN
            #PagosPorUF puf ON de.ID_Unidad_Funcional = puf.ID_Unidad_Funcional
        WHERE
            de.ID_Expensa = @ID_Expensa;
        
        -- Marcamos 'Imputado' solo a los pagos que usamos del Mes
        UPDATE p
        SET
            p.Estado = 'Imputado'
        FROM
            dbo.Pago p
        JOIN
            #PagosPorUF puf ON p.ID_Unidad_Funcional = puf.ID_Unidad_Funcional
        WHERE
            p.Estado = 'Asociado'
            AND YEAR(p.Fecha) = @AnioExpensa
            AND MONTH(p.Fecha) = @MesExpensa;

        PRINT 'Imputación de pagos para Expensa ID ' + CAST(@ID_Expensa AS VARCHAR) + ' completada.';

        DROP TABLE #PagosPorUF;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error durante la imputación de pagos: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- Reporte Deudores

IF OBJECT_ID('sp_reporte_deudores', 'P') IS NOT NULL
    DROP PROCEDURE sp_reporte_deudores;
GO

CREATE PROCEDURE sp_reporte_deudores
    @ID_Expensa INT
AS
BEGIN
    SET NOCOUNT ON;
    
    PRINT '--- REPORTE DE DEUDORES PARA EXPENSA ID ' + CAST(@ID_Expensa AS VARCHAR) + ' ---';

    SELECT
        c.Nombre AS Consorcio,
        uf.Piso,
        uf.Numero AS Depto,
        p.Nombre AS Propietario,
        p.Telefono,
        p.Email,
        de.Total_a_Pagar AS [Total Liquidado],
        de.Pagos_Recibidos AS [Pagos Recibidos],
        de.Deuda AS [Deuda Pendiente]
    FROM
        dbo.Detalle_Expensa de
    JOIN
        dbo.Unidad_Funcional uf ON de.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
    JOIN
        dbo.Consorcio c ON uf.ID_Consorcio = c.ID_Consorcio
    JOIN
        dbo.Propietario p ON uf.ID_Propietario = p.ID_Propietario
    WHERE
        de.ID_Expensa = @ID_Expensa
        AND de.Deuda > 0
    ORDER BY
        c.Nombre, uf.Piso, uf.Numero;

    IF @@ROWCOUNT = 0
        PRINT '*** No se encontraron deudores para esta expensa. ***';
END;
GO