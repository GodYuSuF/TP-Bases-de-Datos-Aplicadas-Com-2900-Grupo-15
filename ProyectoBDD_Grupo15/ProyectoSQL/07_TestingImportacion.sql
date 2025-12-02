/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 07_TestingImportacion.sql
Descripción: Script de ejecución para la importación de datos maestros y transaccionales (Entrega 5).
*/

USE [Com2900G15];
GO

PRINT '==================================================';
PRINT 'INICIANDO SCRIPT DE CARGA';
PRINT '==================================================';

--===========================================================
DECLARE @RutaBase VARCHAR(MAX) = 'C:\BDD_TEMP\Datos_Fuente\';
--===========================================================
DECLARE @RutaServicios VARCHAR(MAX) = @RutaBase + 'Servicios.Servicios.json';
DECLARE @RutaExcel VARCHAR(MAX) = @RutaBase + 'datos varios.xlsx';
DECLARE @RutaPersonas VARCHAR(MAX) = @RutaBase + 'Inquilino-propietarios-datos.csv';
DECLARE @RutaUfDatos VARCHAR(MAX) = @RutaBase + 'UF por consorcio.txt';
DECLARE @RutaUfVinculos VARCHAR(MAX) = @RutaBase + 'Inquilino-propietarios-UF.csv';
DECLARE @RutaPagos VARCHAR(MAX) = @RutaBase + 'pagos_consorcios.csv';

DECLARE @Conteo INT;

BEGIN TRY
    
    PRINT 'Ejecutando sp_ImportarServicios...';
    EXEC sp_ImportarServicios @RutaServicios;
    SELECT @Conteo = COUNT(*) FROM dbo.Servicio;
    PRINT 'Verificando datos en dbo.Servicio: ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';

    PRINT 'Ejecutando sp_ImportarConsorcios...';
    EXEC sp_ImportarConsorcios @RutaExcel, 'Consorcios$';
    SELECT @Conteo = COUNT(*) FROM dbo.Consorcio;
    PRINT 'Verificando datos en dbo.Consorcio: ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';

    PRINT 'Ejecutando sp_ImportarPersonas...';
    EXEC sp_ImportarPersonas @RutaPersonas;
    SELECT @Conteo = COUNT(*) FROM dbo.Propietario;
    PRINT 'Verificando datos en dbo.Propietario: ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';
    SELECT @Conteo = COUNT(*) FROM dbo.Inquilino;
    PRINT 'Verificando datos en dbo.Inquilino: ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';

    PRINT 'Ejecutando sp_ImportarProveedores...';
    EXEC sp_ImportarProveedores @RutaExcel, 'Proveedores$';
    SELECT @Conteo = COUNT(*) FROM dbo.Proveedor;
    PRINT 'Verificando datos en dbo.Proveedor: ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';

    PRINT 'Ejecutando sp_ImportarUnidadesFuncionales...';
    EXEC sp_ImportarUnidadesFuncionales @RutaUfDatos, @RutaUfVinculos, @RutaPersonas;
    SELECT @Conteo = COUNT(*) FROM dbo.Unidad_Funcional;
    PRINT 'Verificando datos en dbo.Unidad_Funcional: ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';

    PRINT 'Ejecutando sp_ImportarPagos...';
    EXEC sp_ImportarPagos @RutaPagos;
    SELECT @Conteo = COUNT(*) FROM dbo.Pago;
    PRINT 'Verificando datos en dbo.Pago (Incluyendo No Asociados): ---> ' + CAST(@Conteo AS VARCHAR) + ' filas';

END TRY
BEGIN CATCH
    PRINT '==================================================';
    PRINT '¡¡¡ SE PRODUJO UN ERROR EN EL SCRIPT DE IMPORTACIÓN !!!';
    PRINT 'Error: ' + ERROR_MESSAGE();
    PRINT 'Línea: ' + CAST(ERROR_LINE() AS VARCHAR);
    PRINT '==================================================';
END CATCH

PRINT '==================================================';
PRINT 'SCRIPT DE CARGA DE DATOS FINALIZADO.';
PRINT '==================================================';
GO