/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 10_TestingFinal.sql
Descripción: Script de testing final para Auditoría (Triggers), Funciones y Vistas Indexadas (Entrega 7).
*/

USE [Com2900G15];
GO

PRINT '==================================================';
PRINT 'INICIANDO SCRIPT DE TESTING FINAL (ENTREGA 7)';
PRINT '==================================================';

BEGIN TRY
    BEGIN TRANSACTION;

    -- TRIGGERS DE AUDITORÍA (PAGOS)
    PRINT '--- 1. Probando Auditoría de PAGOS ---';
    
    PRINT 'Insertando un pago de prueba...';
    DECLARE @ID_Pago_Test INT;
    
    INSERT INTO dbo.Pago (ID_Unidad_Funcional, Fecha, Importe, Cuenta_Origen, Medio, Estado)
    VALUES (1, GETDATE(), 5000.00, 'CBU-TEST-AUDITORIA', 'Transferencia', 'Recibido');
    
    SET @ID_Pago_Test = SCOPE_IDENTITY();

    PRINT 'Modificando el pago (Simulando cambio de estado)...';
    UPDATE dbo.Pago 
    SET Estado = 'Asociado', Importe = 5500.00 
    WHERE ID_Pago = @ID_Pago_Test;

    PRINT 'Verificando dbo.Audit_Pagos...';
    SELECT 
        ID_Audit, Operacion, ID_Pago, Importe_Anterior, Importe_Nuevo, Estado_Anterior, Estado_Nuevo, Usuario
    FROM dbo.Audit_Pagos
    WHERE ID_Pago = @ID_Pago_Test;

    -- TRIGGERS DE AUDITORÍA (GASTOS)
    PRINT '--- 2. Probando Auditoría de GASTOS ---';

    -- Buscamos un gasto existente para modificar
    DECLARE @ID_Gasto_Test INT;
    SELECT TOP 1 @ID_Gasto_Test = ID_Expensa_Ordinaria 
    FROM dbo.Expensa_Ordinaria;

    IF @ID_Gasto_Test IS NOT NULL
    BEGIN
        PRINT 'Modificando Gasto Ordinario ID: ' + CAST(@ID_Gasto_Test AS VARCHAR);
        
        -- Guardamos valor original para restaurar
        DECLARE @ImporteOriginal DECIMAL(12,2);
        SELECT @ImporteOriginal = Importe FROM dbo.Expensa_Ordinaria WHERE ID_Expensa_Ordinaria = @ID_Gasto_Test;

        -- Modificamos
        UPDATE dbo.Expensa_Ordinaria
        SET Importe = Importe + 1000.00
        WHERE ID_Expensa_Ordinaria = @ID_Gasto_Test;

        -- Verificamos Auditoría
        PRINT 'Verificando dbo.Audit_Gastos...';
        SELECT 
            ID_Audit, Operacion, ID_Gasto, TipoGasto, Importe_Anterior, Importe_Nuevo, Usuario
        FROM dbo.Audit_Gastos
        WHERE ID_Gasto = @ID_Gasto_Test AND TipoGasto = 'Ordinario';
    END
    ELSE
    BEGIN
        PRINT 'No se encontraron gastos para probar la auditoría.';
    END

    -- FUNCIONES
    PRINT '--- 3. Probando FUNCIONES ---';

    -- Función Escalar: Deuda de una UF
    DECLARE @DeudaUF DECIMAL(12, 2);
    SET @DeudaUF = dbo.FN_Obtener_Deuda_UF(1);
    PRINT 'Resultado de FN_Obtener_Deuda_UF(1): $' + CAST(@DeudaUF AS VARCHAR);

    -- Función de Tabla: Expensas del Consorcio
    PRINT 'Resultado de FN_Listar_Expensas_Consorcio(1):';
    SELECT * FROM dbo.FN_Listar_Expensas_Consorcio(1);

    -- VISTA INDEXADA
    PRINT '--- 4. Probando VISTA INDEXADA (Pagos Agrupados) ---';
    
    SELECT TOP 5 
        ID_Unidad_Funcional, 
        Total_Pagado, 
        Cantidad_Pagos
    FROM dbo.v_Pagos_Agrupados_Por_UF WITH (NOEXPAND)
    ORDER BY Total_Pagado DESC;
    
    PRINT 'Consulta a la vista indexada exitosa.';

    ROLLBACK TRANSACTION;
    PRINT '==================================================';
    PRINT 'TESTING FINAL (E7) COMPLETADO EXITOSAMENTE';
    PRINT '==================================================';
    PRINT '(Los cambios de prueba fueron revertidos por ROLLBACK)';

END TRY
BEGIN CATCH
    ROLLBACK TRANSACTION;
    PRINT '==================================================';
    PRINT '¡ERROR EN EL TESTING FINAL!';
    PRINT 'Error: ' + ERROR_MESSAGE();
    PRINT '==================================================';
END CATCH
GO