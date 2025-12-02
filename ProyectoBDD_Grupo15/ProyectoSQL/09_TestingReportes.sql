/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 09_TestingReportes.sql
Descripción: Ejecución y validación de los 6 reportes (Entrega 6).
*/

USE [Com2900G15];
GO

PRINT '==================================================';
PRINT 'INICIANDO SCRIPT DE PRUEBA';
PRINT '==================================================';

DECLARE @Prueba_ID_Consorcio INT = 1;
DECLARE @Prueba_Piso VARCHAR(10) = '1';
DECLARE @Prueba_ID_UF INT = 1;

BEGIN TRY
    
    PRINT '--- Ejecutando Reporte 1: Flujo de Caja Semanal ---';
    EXEC sp_reporte_flujo_caja_semanal
        @FechaDesde = '2025-04-01',
        @FechaHasta = '2025-06-15',
        @ID_Consorcio = @Prueba_ID_Consorcio;

    PRINT '--- Ejecutando Reporte 2: Tabla Cruzada Mes/Depto ---';
    EXEC sp_reporte_cruzado_mes_depto
        @Anio = 2025,
        @ID_Consorcio = @Prueba_ID_Consorcio,
        @Piso = @Prueba_Piso;

    PRINT '--- Ejecutando Reporte 3: Recaudación por Procedencia (XML) ---';
    EXEC sp_reporte_cruzado_procedencia
        @Anio = 2025,
        @ID_Consorcio = @Prueba_ID_Consorcio,
        @ID_Unidad_Funcional = NULL;

    PRINT '--- Ejecutando Reporte 4: Top 5 Meses (Ingresos y Gastos) ---';
    EXEC sp_reporte_top5_meses
        @Anio = 2025,
        @ID_Consorcio = @Prueba_ID_Consorcio,
        @TipoReporte = 'Ambos';

    PRINT '--- Ejecutando Reporte 5: Top 3 Propietarios Morosos (XML) ---';
    EXEC sp_reporte_top3_morosos
        @ID_Consorcio = NULL,
        @FechaHasta = '2025-05-30', 
        @MontoMinimoDeuda = 1; 

    PRINT '--- Ejecutando Reporte 6: Días entre Pagos por UF ---';
    EXEC sp_reporte_dias_entre_pagos
        @ID_Unidad_Funcional = @Prueba_ID_UF,
        @FechaDesde = '2025-04-01',
        @FechaHasta = '2025-06-15';

END TRY
BEGIN CATCH
    PRINT '==================================================';
    PRINT 'SE PRODUJO UN ERROR EN EL SCRIPT DE TESTING DE REPORTES';
    PRINT 'Error: ' + ERROR_MESSAGE();
    PRINT 'Línea: ' + CAST(ERROR_LINE() AS VARCHAR);
    PRINT '==================================================';
END CATCH

PRINT '==================================================';
PRINT 'SCRIPT DE PRUEBA FINALIZADO.';
PRINT '==================================================';
GO