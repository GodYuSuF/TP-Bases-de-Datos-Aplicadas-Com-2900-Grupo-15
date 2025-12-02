/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 02_CreacionIndices.sql
Descripción: Creación de índices no agrupados para optimización de reportes (Entrega 6).
*/

USE [Com2900G15];
GO

PRINT '--- Iniciando creación de Índices para optimización de reportes ---';

-- Índices en la tabla de Pagos (para reportes de flujo de caja y días entre pagos)
IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_Pago_Fecha_UF')
BEGIN
    PRINT 'Creando Índice en dbo.Pago (ID_Unidad_Funcional, Fecha)...';
    CREATE NONCLUSTERED INDEX IX_Pago_Fecha_UF
    ON dbo.Pago (ID_Unidad_Funcional, Fecha);
END
GO

-- Índices en la tabla de Detalle de Expensas (para reportes de morosos y PIVOTs)
IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_DetalleExpensa_Deudores')
BEGIN
    PRINT 'Creando Índice en dbo.Detalle_Expensa (Deuda)...';
    -- Este índice es clave para el Reporte 5 (Top Morosos)
    CREATE NONCLUSTERED INDEX IX_DetalleExpensa_Deudores
    ON dbo.Detalle_Expensa (Deuda)
    INCLUDE (ID_Expensa, ID_Unidad_Funcional, Total_a_Pagar, Pagos_Recibidos);
END
GO

IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_DetalleExpensa_Expensa_UF')
BEGIN
    PRINT 'Creando Índice en dbo.Detalle_Expensa (ID_Expensa, ID_Unidad_Funcional)...';
    -- Índice para JOINS y filtros por expensa
    CREATE NONCLUSTERED INDEX IX_DetalleExpensa_Expensa_UF
    ON dbo.Detalle_Expensa (ID_Expensa, ID_Unidad_Funcional);
END
GO

-- Índices en la tabla de Unidades Funcionales (para joins y filtros en reportes)
IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_UnidadFuncional_Consorcio')
BEGIN
    PRINT 'Creando Índice en dbo.Unidad_Funcional (ID_Consorcio)...';
    CREATE NONCLUSTERED INDEX IX_UnidadFuncional_Consorcio
    ON dbo.Unidad_Funcional (ID_Consorcio);
END
GO

IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_UnidadFuncional_Propietario')
BEGIN
    PRINT 'Creando Índice en dbo.Unidad_Funcional (ID_Propietario)...';
    CREATE NONCLUSTERED INDEX IX_UnidadFuncional_Propietario
    ON dbo.Unidad_Funcional (ID_Propietario);
END
GO

-- Índice en la tabla de Expensas (para filtrar por fecha y consorcio)
IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_Expensa_Consorcio_Fecha')
BEGIN
    PRINT 'Creando Índice en dbo.Expensa (ID_Consorcio, Fecha_Generacion)...';
    CREATE NONCLUSTERED INDEX IX_Expensa_Consorcio_Fecha
    ON dbo.Expensa (ID_Consorcio, Fecha_Generacion);
END
GO

-- Índices en las tablas de Gastos (para SP de liquidación)
IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_ExpensaOrdinaria_Expensa')
BEGIN
    PRINT 'Creando Índice en dbo.Expensa_Ordinaria (ID_Expensa)...';
    CREATE NONCLUSTERED INDEX IX_ExpensaOrdinaria_Expensa
    ON dbo.Expensa_Ordinaria (ID_Expensa)
    INCLUDE (Importe);
END
GO

IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_ExpensaExtraordinaria_Expensa')
BEGIN
    PRINT 'Creando Índice en dbo.Expensa_Extraordinaria (ID_Expensa)...';
    CREATE NONCLUSTERED INDEX IX_ExpensaExtraordinaria_Expensa
    ON dbo.Expensa_Extraordinaria (ID_Expensa)
    INCLUDE (Importe);
END
GO

PRINT '--- Creación de Índices finalizada ---';
GO