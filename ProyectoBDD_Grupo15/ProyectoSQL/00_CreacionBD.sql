/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 00_CreacionBD.sql
Descripción: Script de reinicio. Borra la base de datos si existe y la crea nuevamente (Entrega 5).
*/

USE master;
GO

PRINT '--- INICIANDO RESETEO MANUAL ---';

IF DB_ID('Com2900G15') IS NOT NULL
BEGIN
    PRINT 'Base de datos [Com2900G15] encontrada. Forzando cierre de conexiones...';
    ALTER DATABASE [Com2900G15] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    PRINT 'Conexiones cerradas.';

    PRINT 'Eliminando base de datos...';
    DROP DATABASE [Com2900G15];
    PRINT 'Base de datos [Com2900G15] eliminada.';
END
ELSE
BEGIN
    PRINT 'Base de datos [Com2900G15] no encontrada. Se procederá a crearla.';
END
GO

PRINT 'Creando base de datos [Com2900G15]...';
CREATE DATABASE [Com2900G15];
PRINT 'Base de datos [Com2900G15] creada con éxito.';
GO