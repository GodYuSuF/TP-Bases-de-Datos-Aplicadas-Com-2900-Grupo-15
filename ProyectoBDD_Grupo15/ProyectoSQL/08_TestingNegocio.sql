/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 08_TestingNegocio.sql
Descripción: Testing genérico de prorrateo (Entrega 5).
*/

USE [Com2900G15];
GO

PRINT '==================================================';
PRINT 'INICIANDO SCRIPT DE SIMULACIÓN DE NEGOCIO';
PRINT '==================================================';

-- PARÁMETROS DE SIMULACIÓN
-- ==========================================================
DECLARE @ID_Consorcio_Simular INT = 1;
DECLARE @Anio_Simular INT = 2025;
DECLARE @Mes_Simular INT = 5;
-- ==========================================================

DECLARE @RutaBase VARCHAR(MAX) = 'C:\BDD_TEMP\Datos_Fuente\';
DECLARE @RutaServicios VARCHAR(MAX) = @RutaBase + 'Servicios.Servicios.json';

DECLARE @ID_Expensa_Nueva INT;
DECLARE @FechaInicioMes DATE = DATEFROMPARTS(@Anio_Simular, @Mes_Simular, 1);
DECLARE @FechaVencimiento DATE = DATEFROMPARTS(@Anio_Simular, @Mes_Simular, 10);

BEGIN TRY
    BEGIN TRANSACTION;

    DECLARE @Expensa_A_Borrar INT;
    SELECT @Expensa_A_Borrar = ID_Expensa 
    FROM dbo.Expensa 
    WHERE ID_Consorcio = @ID_Consorcio_Simular 
      AND MONTH(Fecha_Generacion) = @Mes_Simular 
      AND YEAR(Fecha_Generacion) = @Anio_Simular;

    IF @Expensa_A_Borrar IS NOT NULL
    BEGIN
        DELETE FROM dbo.Detalle_Expensa WHERE ID_Expensa = @Expensa_A_Borrar;
        DELETE FROM dbo.Expensa_Ordinaria WHERE ID_Expensa = @Expensa_A_Borrar;
        DELETE FROM dbo.Expensa_Extraordinaria WHERE ID_Expensa = @Expensa_A_Borrar;
        DELETE FROM dbo.Expensa WHERE ID_Expensa = @Expensa_A_Borrar;
        PRINT 'Expensa anterior del mes ' + CAST(@Mes_Simular AS VARCHAR) + ' eliminada.';
    END

    IF @Mes_Simular IN (4, 5, 6)
    BEGIN
        UPDATE dbo.Pago 
        SET Estado = 'Asociado' 
        WHERE ID_Unidad_Funcional IN (SELECT ID_Unidad_Funcional FROM dbo.Unidad_Funcional WHERE ID_Consorcio = @ID_Consorcio_Simular)
          AND MONTH(Fecha) = @Mes_Simular 
          AND YEAR(Fecha) = @Anio_Simular;
    END
    ELSE
    BEGIN
        -- Si es un mes simulado, borramos los pagos inventados viejos para generarlos de nuevo
        DELETE FROM dbo.Pago 
        WHERE ID_Unidad_Funcional IN (SELECT ID_Unidad_Funcional FROM dbo.Unidad_Funcional WHERE ID_Consorcio = @ID_Consorcio_Simular)
          AND MONTH(Fecha) = @Mes_Simular 
          AND YEAR(Fecha) = @Anio_Simular;
    END

    PRINT '--- SIMULANDO MES: ' + FORMAT(@FechaInicioMes, 'MMMM yyyy') + ' ---';

    -- 1. CREAR LA EXPENSA
    INSERT INTO dbo.Expensa (ID_Consorcio, Fecha_Generacion, Fecha_Vencimiento, Estado, Total_a_Pagar)
    VALUES (@ID_Consorcio_Simular, @FechaInicioMes, @FechaVencimiento, 'Generada', 0);
    SET @ID_Expensa_Nueva = SCOPE_IDENTITY();
    
    PRINT 'Expensa ID ' + CAST(@ID_Expensa_Nueva AS VARCHAR) + ' generada.';

    -- 2. CARGAR GASTOS (LÓGICA DINÁMICA)
    IF @Mes_Simular IN (4, 5, 6)
    BEGIN
        PRINT 'Cargando gastos reales (JSON)...';
        EXEC sp_ImportarGastosOrdinarios @RutaServicios, @ID_Expensa_Nueva, @Mes_Simular;
    END
    ELSE
    BEGIN
        PRINT 'Generando gastos simulados...';
        DECLARE @ID_Serv_Luz INT = (SELECT TOP 1 ID_Servicio FROM dbo.Servicio WHERE Descripcion LIKE '%Luz%');
        DECLARE @ID_Serv_Agua INT = (SELECT TOP 1 ID_Servicio FROM dbo.Servicio WHERE Descripcion LIKE '%Agua%');
        
        DECLARE @Ruido INT = ABS(CHECKSUM(@Mes_Simular)) % 8000; 
        DECLARE @ImpLuz DECIMAL(12,2) = 120000.00 + (@Mes_Simular * 15000.00) + @Ruido;
        DECLARE @ImpAgua DECIMAL(12,2) = 60000.00 + (@Mes_Simular * 7500.00) - @Ruido;
        
        DECLARE @Prov_Rnd INT = (SELECT TOP 1 ID_Proveedor FROM dbo.Proveedor ORDER BY NEWID());
        
        EXEC sp_CrearGastoOrdinario @ID_Expensa_Nueva, @ID_Serv_Luz, @ImpLuz, 'Factura Edesur', 'B-0001-55555', @Prov_Rnd;
        EXEC sp_CrearGastoOrdinario @ID_Expensa_Nueva, @ID_Serv_Agua, @ImpAgua, 'Factura AySA', 'B-0001-66666', @Prov_Rnd;
        
        -- Generar pagos insuficientes para crear DEUDA en meses simulados
        PRINT 'Generando pagos parciales...';
        INSERT INTO dbo.Pago (ID_Unidad_Funcional, Fecha, Importe, Cuenta_Origen, Medio, Estado)
        SELECT 
            ID_Unidad_Funcional, 
            DATEADD(day, 5, @FechaInicioMes),
            5000.00 + (ABS(CHECKSUM(ID_Unidad_Funcional)) % 2000),
            'CBU-SIM', 'Transf', 'Asociado'
        FROM dbo.Unidad_Funcional WHERE ID_Consorcio = @ID_Consorcio_Simular;
    END
    
    -- Gasto Extraordinario
    DECLARE @ID_Prov INT = (SELECT TOP 1 ID_Proveedor FROM dbo.Proveedor);
    DECLARE @ID_Serv INT = (SELECT TOP 1 ID_Servicio FROM dbo.Servicio);
    DECLARE @Detalle VARCHAR(255) = 'Mantenimiento Gral Mes ' + CAST(@Mes_Simular AS VARCHAR);
    EXEC sp_CrearGastoExtraordinario @ID_Expensa_Nueva, @ID_Prov, @ID_Serv, @Detalle, 15000000.00, 1;

    -- 3. LIQUIDAR E IMPUTAR
    EXEC sp_liquidar_gastos @ID_Expensa = @ID_Expensa_Nueva;
    EXEC sp_imputar_pagos @ID_Expensa = @ID_Expensa_Nueva;
    
    -- 4. VERIFICAR RESULTADOS (FORMATO OFICIAL)
    PRINT '--- DETALLE DE LIQUIDACIÓN DE EXPENSAS ---';
    
   SELECT de.ID_Unidad_Funcional AS [UF],
        CAST(uf.Porcentaje AS DECIMAL(5,2)) AS [%],
        uf.Piso AS [Piso],
        uf.Numero AS [Departamento],
        CAST(p.Nombre AS VARCHAR(30)) AS [Propietario],
        de.Saldo_Anterior AS [Saldo Ant.],
        de.Pagos_Recibidos AS [Pagos Recibidos],
        -- Lógica de Deuda Positiva
        CASE 
            WHEN de.Deuda > 0 THEN de.Deuda 
            ELSE 0.00 
        END AS [Deuda],
        -- Lógica de Saldo a Favor
        CASE 
            WHEN de.Deuda < 0 THEN ABS(de.Deuda) 
            ELSE 0.00 
        END AS [Saldo a Favor],
        de.Interes_por_Mora AS [Int. Mora],
        de.Monto_Expensas_Ordinarias AS [Exp. Ordinaria],
        CASE 
            WHEN EXISTS (SELECT 1 FROM dbo.Cochera c WHERE c.ID_Unidad_Funcional = uf.ID_Unidad_Funcional) 
            THEN 50000.00 
            ELSE 0.00 
        END AS [Cocheras],
        de.Monto_Expensas_Extraordinarias AS [Exp. Extra],
        de.Total_a_Pagar AS [Total a Pagar]
    FROM dbo.Detalle_Expensa de
    JOIN dbo.Unidad_Funcional uf ON de.ID_Unidad_Funcional = uf.ID_Unidad_Funcional
    JOIN dbo.Propietario p ON uf.ID_Propietario = p.ID_Propietario
    WHERE de.ID_Expensa = @ID_Expensa_Nueva
    ORDER BY uf.ID_Unidad_Funcional;

    COMMIT TRANSACTION;
    PRINT '==================================================';
    PRINT 'TESTING FINALIZADO CON ÉXITO';
    PRINT '==================================================';

END TRY
BEGIN CATCH
    ROLLBACK TRANSACTION;
    PRINT 'ERROR: ' + ERROR_MESSAGE();
END CATCH
GO

/*SELECT 
    p.Nombre, 
    COUNT(uf.ID_Unidad_Funcional) AS Cantidad_Deptos
FROM 
    dbo.Propietario p
JOIN 
    dbo.Unidad_Funcional uf ON p.ID_Propietario = uf.ID_Propietario
GROUP BY 
    p.Nombre, p.ID_Propietario
HAVING 
    COUNT(uf.ID_Unidad_Funcional) > 1;

SELECT de.ID_Expensa, co.Nombre, uf.piso, uf.numero, uf.Porcentaje, P.Nombre, de.Saldo_Anterior, de.Pagos_Recibidos, de.Deuda, de.Interes_por_Mora, de.Monto_Expensas_Ordinarias, de.Monto_Expensas_Extraordinarias, de.Total_a_Pagar
FROM dbo.Detalle_Expensa de, dbo.Unidad_Funcional uf, dbo.Propietario P, dbo.Consorcio co
    WHERE uf.ID_Unidad_Funcional = de.ID_Unidad_Funcional
    AND uf.ID_Propietario = P.ID_Propietario
    AND uf.ID_Consorcio = co.ID_Consorcio
    AND co.Nombre = 'Azcuenaga'

SELECT P.*, uf.*
FROM dbo.Unidad_Funcional uf, dbo.Propietario P, dbo.Consorcio co
    WHERE uf.ID_Propietario = P.ID_Propietario
    AND uf.ID_Consorcio = co.ID_Consorcio
    AND co.Nombre = 'Azcuenaga'

SELECT extra.*
FROM dbo.Expensa ex, dbo.Expensa_Ordinaria extra
    WHERE ex.ID_Expensa = extra.ID_Expensa_Ordinaria
    AND ex.ID_Expensa = 18

SELECT *
FROM dbo.Expensa_Ordinaria */