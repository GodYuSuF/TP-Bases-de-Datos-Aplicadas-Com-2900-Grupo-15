/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 06_CrearObjetosAvanzados.sql
Descripción: Objetos avanzados (Entrega 6 y 7): API de Feriados, Triggers de Auditoría, Funciones y Vistas Indexadas.
*/

USE [Com2900G15];
GO

-- Habilitar OLE Automation para poder llamar APIs

PRINT 'Habilitando OLE Automation Procedures...';
GO

sp_configure 'show advanced options', 1;
GO
RECONFIGURE;
GO
sp_configure 'Ole Automation Procedures', 1;
GO
RECONFIGURE;
GO

PRINT 'OLE Automation habilitado.';
GO

-- Crear el SP que consume la API de Feriados

IF OBJECT_ID('sp_obtener_feriados_api', 'P') IS NOT NULL
    DROP PROCEDURE sp_obtener_feriados_api;
GO

CREATE PROCEDURE sp_obtener_feriados_api
    @Anio INT,
    @OutputFeriadosTable VARCHAR(100) OUTPUT -- Devuelve el nombre de la #Tabla
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @Object AS INT;
    DECLARE @ResponseText AS VARCHAR(8000);
    DECLARE @Status AS INT;
    DECLARE @Url VARCHAR(1000);

    -- API pública de Nager.Date 
    SET @Url = 'https://date.nager.at/api/v3/PublicHolidays/' + CAST(@Anio AS VARCHAR(4)) + '/AR';

    -- Crear la tabla temporal GLOBAL (##) para que la vea el SP que llama
    -- (GLOBAL ya que una tabla # normal moriría al terminar este SP)
    SET @OutputFeriadosTable = '##TempFeriados_' + CAST(@@SPID AS VARCHAR(10));
    
    DECLARE @SqlCreateTable NVARCHAR(MAX);
    SET @SqlCreateTable = 'CREATE TABLE ' + @OutputFeriadosTable + ' (Fecha DATE, Nombre VARCHAR(255));';
    EXEC sp_executesql @SqlCreateTable;

    BEGIN TRY
        PRINT 'Conectando a la API de Feriados...';
        
        -- Crear el objeto de conexión
        EXEC sp_OACreate 'MSXML2.ServerXMLHTTP', @Object OUT;
        
        -- Abrir la conexión (GET)
        EXEC sp_OAMethod @Object, 'open', NULL, 'GET', @Url, 'false';
        
        -- Enviar la solicitud
        EXEC sp_OAMethod @Object, 'send';
        
        -- Obtener el status
        EXEC sp_OAGetProperty @Object, 'status', @Status OUT;

        IF @Status = 200 -- 200 = OK
        BEGIN
            PRINT 'API conectada. Parseando JSON de feriados...';
            EXEC sp_OAGetProperty @Object, 'responseText', @ResponseText OUTPUT;

            -- Insertar el JSON en la tabla temporal
            DECLARE @SqlInsert NVARCHAR(MAX);
            SET @SqlInsert = '
                INSERT INTO ' + @OutputFeriadosTable + ' (Fecha, Nombre)
                SELECT
                    date,
                    localName
                FROM OPENJSON(@JsonData)
                WITH (
                    date DATE ''$.date'',
                    localName VARCHAR(255) ''$.localName''
                );';
            
            EXEC sp_executesql @SqlInsert, N'@JsonData VARCHAR(8000)', @JsonData = @ResponseText;

            PRINT 'Feriados cargados en ' + @OutputFeriadosTable;
        END
        ELSE
        BEGIN
            PRINT 'Error de API. Status: ' + CAST(@Status AS VARCHAR(10));
        END

        -- Destruir el objeto
        EXEC sp_OADestroy @Object;

    END TRY
    BEGIN CATCH
        PRINT 'Error al llamar a la API: ' + ERROR_MESSAGE();
        IF @Object <> 0 EXEC sp_OADestroy @Object;
    END CATCH
END;
GO

PRINT 'SP [sp_obtener_feriados_api] (API) creado con éxito.';
GO

-- EJECUCIÓN DE PRUEBA

USE [Com2900G15];
GO
DECLARE @TablaResultado VARCHAR(100);
EXEC sp_obtener_feriados_api @Anio = 2025, @OutputFeriadosTable = @TablaResultado OUTPUT;

-- Verifica los resultados
DECLARE @SqlSelect NVARCHAR(MAX) = 'SELECT * FROM ' + @TablaResultado;
EXEC sp_executesql @SqlSelect;

DECLARE @SqlDrop NVARCHAR(MAX) = 'DROP TABLE ' + @TablaResultado;
EXEC sp_executesql @SqlDrop;
GO

--=========================================================--

PRINT '--- Creando Tablas y Triggers de Auditoría ---';
GO

IF OBJECT_ID('dbo.Audit_Pagos', 'U') IS NOT NULL
    DROP TABLE dbo.Audit_Pagos;
GO

CREATE TABLE dbo.Audit_Pagos (
    ID_Audit INT IDENTITY(1,1) PRIMARY KEY,
    Fecha DATETIME DEFAULT GETDATE(),
    Usuario VARCHAR(100) DEFAULT SUSER_NAME(),
    Operacion VARCHAR(10) NOT NULL, -- Que puede ser: 'INSERT', 'UPDATE', 'DELETE'
    ID_Pago INT NOT NULL,
    Importe_Anterior DECIMAL(12, 2) NULL,
    Importe_Nuevo DECIMAL(12, 2) NULL,
    Estado_Anterior VARCHAR(20) NULL,
    Estado_Nuevo VARCHAR(20) NULL
);
GO

-- 2. Trigger para la tabla Pagos
IF OBJECT_ID('TR_Audit_Pagos', 'TR') IS NOT NULL
    DROP TRIGGER TR_Audit_Pagos;
GO

CREATE TRIGGER TR_Audit_Pagos
ON dbo.Pago
AFTER INSERT, UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;

    -- Auditoría para INSERT
    IF EXISTS (SELECT * FROM inserted) AND NOT EXISTS (SELECT * FROM deleted)
    BEGIN
        INSERT INTO dbo.Audit_Pagos (Operacion, ID_Pago, Importe_Nuevo, Estado_Nuevo)
        SELECT 'INSERT', i.ID_Pago, i.Importe, i.Estado
        FROM inserted i;
    END

    -- Auditoría para DELETE
    IF EXISTS (SELECT * FROM deleted) AND NOT EXISTS (SELECT * FROM inserted)
    BEGIN
        INSERT INTO dbo.Audit_Pagos (Operacion, ID_Pago, Importe_Anterior, Estado_Anterior)
        SELECT 'DELETE', d.ID_Pago, d.Importe, d.Estado
        FROM deleted d;
    END

    -- Auditoría para UPDATE
    IF EXISTS (SELECT * FROM inserted) AND EXISTS (SELECT * FROM deleted)
    BEGIN
        INSERT INTO dbo.Audit_Pagos (Operacion, ID_Pago, Importe_Anterior, Importe_Nuevo, Estado_Anterior, Estado_Nuevo)
        SELECT 
            'UPDATE', 
            i.ID_Pago, 
            d.Importe, i.Importe,
            d.Estado, i.Estado
        FROM inserted i
        JOIN deleted d ON i.ID_Pago = d.ID_Pago;
    END
END;
GO

-- Tabla de Auditoría para Gastos (unifica ambos tipos)
IF OBJECT_ID('dbo.Audit_Gastos', 'U') IS NOT NULL
    DROP TABLE dbo.Audit_Gastos;
GO

CREATE TABLE dbo.Audit_Gastos (
    ID_Audit INT IDENTITY(1,1) PRIMARY KEY,
    Fecha DATETIME DEFAULT GETDATE(),
    Usuario VARCHAR(100) DEFAULT SUSER_NAME(),
    Operacion VARCHAR(10) NOT NULL,
    ID_Gasto INT NOT NULL, -- ID_Expensa_Ordinaria o ID_Expensa_Extraordinaria
    TipoGasto VARCHAR(20) NOT NULL, -- 'Ordinario' o 'Extraordinario'
    Importe_Anterior DECIMAL(12, 2) NULL,
    Importe_Nuevo DECIMAL(12, 2) NULL
);
GO

-- Trigger para la Expensa Ordinaria
IF OBJECT_ID('TR_Audit_Gastos_Ord', 'TR') IS NOT NULL
    DROP TRIGGER TR_Audit_Gastos_Ord;
GO

CREATE TRIGGER TR_Audit_Gastos_Ord
ON dbo.Expensa_Ordinaria
AFTER INSERT, UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;

    IF EXISTS (SELECT * FROM inserted) AND NOT EXISTS (SELECT * FROM deleted)
    BEGIN
        INSERT INTO dbo.Audit_Gastos (Operacion, ID_Gasto, TipoGasto, Importe_Nuevo)
        SELECT 'INSERT', i.ID_Expensa_Ordinaria, 'Ordinario', i.Importe
        FROM inserted i;
    END

    IF EXISTS (SELECT * FROM deleted) AND NOT EXISTS (SELECT * FROM inserted)
    BEGIN
        INSERT INTO dbo.Audit_Gastos (Operacion, ID_Gasto, TipoGasto, Importe_Anterior)
        SELECT 'DELETE', d.ID_Expensa_Ordinaria, 'Ordinario', d.Importe
        FROM deleted d;
    END

    IF EXISTS (SELECT * FROM inserted) AND EXISTS (SELECT * FROM deleted)
    BEGIN
        INSERT INTO dbo.Audit_Gastos (Operacion, ID_Gasto, TipoGasto, Importe_Anterior, Importe_Nuevo)
        SELECT 'UPDATE', i.ID_Expensa_Ordinaria, 'Ordinario', d.Importe, i.Importe
        FROM inserted i
        JOIN deleted d ON i.ID_Expensa_Ordinaria = d.ID_Expensa_Ordinaria;
    END
END;
GO

-- Trigger para la Expensa Extraordinaria
IF OBJECT_ID('TR_Audit_Gastos_Ext', 'TR') IS NOT NULL
    DROP TRIGGER TR_Audit_Gastos_Ext;
GO

CREATE TRIGGER TR_Audit_Gastos_Ext
ON dbo.Expensa_Extraordinaria
AFTER INSERT, UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;

    IF EXISTS (SELECT * FROM inserted) AND NOT EXISTS (SELECT * FROM deleted)
    BEGIN
        INSERT INTO dbo.Audit_Gastos (Operacion, ID_Gasto, TipoGasto, Importe_Nuevo)
        SELECT 'INSERT', i.ID_Expensa_Extraordinaria, 'Extraordinario', i.Importe
        FROM inserted i;
    END

    IF EXISTS (SELECT * FROM deleted) AND NOT EXISTS (SELECT * FROM inserted)
    BEGIN
        INSERT INTO dbo.Audit_Gastos (Operacion, ID_Gasto, TipoGasto, Importe_Anterior)
        SELECT 'DELETE', d.ID_Expensa_Extraordinaria, 'Extraordinario', d.Importe
        FROM deleted d;
    END

    IF EXISTS (SELECT * FROM inserted) AND EXISTS (SELECT * FROM deleted)
    BEGIN
        INSERT INTO dbo.Audit_Gastos (Operacion, ID_Gasto, TipoGasto, Importe_Anterior, Importe_Nuevo)
        SELECT 'UPDATE', i.ID_Expensa_Extraordinaria, 'Extraordinario', d.Importe, i.Importe
        FROM inserted i
        JOIN deleted d ON i.ID_Expensa_Extraordinaria = d.ID_Expensa_Extraordinaria;
    END
END;
GO

PRINT 'Estructura de Auditoría (Tablas y Triggers) creada con éxito.';
GO

PRINT '--- Creando Funciones y Vistas Indexadas ---';
GO

IF OBJECT_ID('dbo.FN_Obtener_Deuda_UF', 'FN') IS NOT NULL
    DROP FUNCTION dbo.FN_Obtener_Deuda_UF;
GO
-- Obtener Deuda Total de una UF
CREATE FUNCTION dbo.FN_Obtener_Deuda_UF (@ID_Unidad_Funcional INT)
RETURNS DECIMAL(12, 2)
AS
BEGIN
    DECLARE @DeudaTotal DECIMAL(12, 2);

    SELECT @DeudaTotal = ISNULL(SUM(Deuda), 0.00)
    FROM dbo.Detalle_Expensa
    WHERE ID_Unidad_Funcional = @ID_Unidad_Funcional;

    RETURN @DeudaTotal;
END;
GO

PRINT 'Función [FN_Obtener_Deuda_UF] creada.';
GO

-- Listar Expensas de un Consorcio
IF OBJECT_ID('dbo.FN_Listar_Expensas_Consorcio', 'IF') IS NOT NULL
    DROP FUNCTION dbo.FN_Listar_Expensas_Consorcio;
GO

CREATE FUNCTION dbo.FN_Listar_Expensas_Consorcio (@ID_Consorcio INT)
RETURNS TABLE
AS
RETURN
(
    SELECT 
        ID_Expensa,
        Fecha_Generacion,
        Fecha_Vencimiento,
        Total_a_Pagar,
        Estado
    FROM dbo.Expensa
    WHERE ID_Consorcio = @ID_Consorcio
);
GO

PRINT 'Función [FN_Listar_Expensas_Consorcio] creada.';
GO

-- VISTA INDEXADA: Total Pagado por UF
IF OBJECT_ID('dbo.v_Pagos_Agrupados_Por_UF', 'V') IS NOT NULL
    DROP VIEW dbo.v_Pagos_Agrupados_Por_UF;
GO

-- Cabe aclarar que la vista debe crearse con SCHEMABINDING para poder ser indexada
CREATE VIEW dbo.v_Pagos_Agrupados_Por_UF
WITH SCHEMABINDING
AS
SELECT
    ID_Unidad_Funcional,
    SUM(Importe) AS Total_Pagado,
    COUNT_BIG(*) AS Cantidad_Pagos
FROM
    dbo.Pago
WHERE
    ID_Unidad_Funcional IS NOT NULL
GROUP BY
    ID_Unidad_Funcional;
GO

-- Crear el Índice Clustered Único para materializar la vista
IF NOT EXISTS (SELECT * FROM sys.indexes WHERE name = 'IX_Pagos_Agrupados_Clustered')
BEGIN
    CREATE UNIQUE CLUSTERED INDEX IX_Pagos_Agrupados_Clustered
    ON dbo.v_Pagos_Agrupados_Por_UF (ID_Unidad_Funcional);
    PRINT 'Vista Indexada [v_Pagos_Agrupados_Por_UF] optimizada con éxito.';
END
GO