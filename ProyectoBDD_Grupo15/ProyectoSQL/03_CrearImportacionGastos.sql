/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936)
Archivo: 03_CreaImportacionGastos.sql
Descripción: Importación FINAL. Uso el Driver 16.0 + Excel 12.0 Xml para el xlsx (Entrega 5).
*/

USE [Com2900G15];
GO

IF NOT EXISTS (SELECT * FROM sys.sequences WHERE name = 'Seq_NroFactura')
    CREATE SEQUENCE Seq_NroFactura
    START WITH 1000
    INCREMENT BY 1;
GO

IF OBJECT_ID('dbo.NormalizarNumero', 'FN') IS NOT NULL DROP FUNCTION dbo.NormalizarNumero;
GO
CREATE FUNCTION dbo.NormalizarNumero (@num NVARCHAR(50))
RETURNS DECIMAL(18,2)
AS
BEGIN
    DECLARE @str NVARCHAR(50) = LTRIM(RTRIM(@num));
    
    -- Si es nulo o vacío, devolver 0
    IF @str IS NULL OR @str = '' RETURN 0.00;

    -- Invertimos la cadena para encontrar el PRIMER separador desde la derecha (que sería el decimal)
    DECLARE @rev NVARCHAR(50) = REVERSE(@str);
    DECLARE @posPunto INT = CHARINDEX('.', @rev);
    DECLARE @posComa INT = CHARINDEX(',', @rev);
    
    -- Caso 1: No hay separadores (ej: "120000")
    IF @posPunto = 0 AND @posComa = 0
        RETURN TRY_CAST(@str AS DECIMAL(18,2));

    -- Caso 2: Hay separadores. Decidimos cuál es el decimal (el que aparezca primero en la reversa)
    DECLARE @esPuntoDecimal BIT = 0;
    
    IF @posPunto > 0 AND (@posComa = 0 OR @posPunto < @posComa)
        SET @esPuntoDecimal = 1; -- El punto está más cerca del final (ej: 120.000,00 -> NO, 120,000.00 -> SI)
    ELSE
        SET @esPuntoDecimal = 0; -- La coma está más cerca del final (ej: 127,080,00)

    DECLARE @limpio NVARCHAR(50);

    IF @esPuntoDecimal = 1
    BEGIN
        -- Formato USA (120,000.50) o Simple (120.50)
        -- Eliminamos todas las comas y dejamos el punto
        SET @limpio = REPLACE(@str, ',', '');
    END
    ELSE
    BEGIN
        -- Formato EU (120.000,50) o Sucio (127,080,00)
        -- Eliminamos todos los puntos
        SET @limpio = REPLACE(@str, '.', '');
        
        DECLARE @enteros NVARCHAR(50) = LEFT(@str, LEN(@str) - @posComa);
        DECLARE @decimales NVARCHAR(50) = RIGHT(@str, @posComa - 1);
        
        -- Limpiamos basura de la parte entera (puntos o comas de miles)
        SET @enteros = REPLACE(REPLACE(@enteros, '.', ''), ',', '');
        
        SET @limpio = @enteros + '.' + @decimales;
    END

    RETURN TRY_CAST(@limpio AS DECIMAL(18,2));
END;
GO

-- 1. IMPORTAR SERVICIOS (JSON)
IF OBJECT_ID('sp_ImportarServicios', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarServicios;
GO
CREATE PROCEDURE sp_ImportarServicios
    @RutaArchivo VARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;
        PRINT 'Iniciando carga manual de Servicios...';
        CREATE TABLE #TempServicios (Descripcion VARCHAR(100));
        INSERT INTO #TempServicios (Descripcion) VALUES
            ('BANCARIOS'), ('LIMPIEZA'), ('ADMINISTRACION'), ('SEGUROS'),
            ('GASTOS GENERALES'), ('SERVICIOS PUBLICOS-Agua'), ('SERVICIOS PUBLICOS-Luz');
        
        INSERT INTO dbo.Servicio (Descripcion)
        SELECT t.Descripcion FROM #TempServicios t
        WHERE NOT EXISTS (SELECT 1 FROM dbo.Servicio s WHERE s.Descripcion = t.Descripcion);

        PRINT 'Servicios cargados correctamente.';
        DROP TABLE #TempServicios;
        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarServicios: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 2. IMPORTAR CONSORCIOS (XLSX)
IF OBJECT_ID('sp_ImportarConsorcios', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarConsorcios;
GO
CREATE PROCEDURE sp_ImportarConsorcios
    @RutaArchivo VARCHAR(MAX),
    @NombreHoja VARCHAR(100)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;

        CREATE TABLE #TempConsorcios (
            CodigoExterno VARCHAR(20),
            Nombre VARCHAR(100),
            Direccion VARCHAR(255),
            Cant_Unidades_Funcionales INT,
            m2_totales INT
        );

        DECLARE @Sql NVARCHAR(MAX);
        
        SET @Sql = N'
            INSERT INTO #TempConsorcios
            SELECT 
                [Consorcio], 
                [Nombre del consorcio], 
                [Domicilio], 
                [Cant unidades funcionales], 
                [m2 totales]
            FROM OPENROWSET(
                ''Microsoft.ACE.OLEDB.16.0'',
                ''Excel 12.0 Xml;Database=' + @RutaArchivo + ';HDR=YES;IMEX=1'',
                ''SELECT * FROM [' + @NombreHoja + ']''
            );';

        EXEC sp_executesql @Sql;

        PRINT 'Vaciando tabla dbo.Consorcio...';
        DELETE FROM dbo.Consorcio;

        PRINT 'Insertando Consorcios...';
        INSERT INTO dbo.Consorcio (CodigoExterno, Nombre, Direccion)
        SELECT TRIM(CodigoExterno), TRIM(Nombre), TRIM(Direccion)
        FROM #TempConsorcios
        WHERE Nombre IS NOT NULL;
        
        DROP TABLE #TempConsorcios;
        COMMIT TRANSACTION;
        PRINT 'Importación de Consorcios finalizada con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarConsorcios: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 3. IMPORTAR PERSONAS (CSV)
IF OBJECT_ID('sp_ImportarPersonas', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarPersonas;
GO
CREATE PROCEDURE sp_ImportarPersonas
    @RutaArchivo VARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;
        CREATE TABLE #TempPersonas (
            Nombre VARCHAR(100), Apellido VARCHAR(100), DNI VARCHAR(11),
            Email VARCHAR(100), Telefono VARCHAR(20), CVU_CBU_Ignorado CHAR(22), EsInquilino TINYINT
        );
        DECLARE @Sql NVARCHAR(MAX);
        SET @Sql = N'BULK INSERT #TempPersonas FROM ''' + @RutaArchivo + ''' WITH (FIRSTROW = 2, FIELDTERMINATOR = '';'', ROWTERMINATOR = ''\n'', CODEPAGE = ''ACP'');';
        EXEC sp_executesql @Sql;

        PRINT 'Vaciando tablas dbo.Propietario y dbo.Inquilino...';
        DELETE FROM dbo.Propietario;
        DELETE FROM dbo.Inquilino;

        PRINT 'Insertando Propietarios (Universo Completo)...';
        WITH PersonasUnicas AS (
            SELECT 
                TRIM(DNI) AS DNI_Limpio, 
                RTRIM(LTRIM(Nombre + ' ' + Apellido)) AS NombreCompleto, 
                TRIM(Email) AS Email, 
                TRIM(Telefono) AS Telefono, 
                ROW_NUMBER() OVER(PARTITION BY TRIM(DNI) ORDER BY TRIM(DNI)) AS rn
            FROM #TempPersonas 
            WHERE DNI IS NOT NULL AND DNI != '' -- Sin filtro de Inquilino
        )
        INSERT INTO dbo.Propietario (DNI, Nombre, Email, Telefono) 
        SELECT DNI_Limpio, NombreCompleto, Email, Telefono 
        FROM PersonasUnicas WHERE rn = 1;

        PRINT 'Insertando Inquilinos...';
        WITH PersonasFiltradas AS (
            SELECT TRIM(DNI) AS DNI_Limpio, RTRIM(LTRIM(Nombre + ' ' + Apellido)) AS NombreCompleto, TRIM(Email) AS Email, TRIM(Telefono) AS Telefono, ROW_NUMBER() OVER(PARTITION BY TRIM(DNI) ORDER BY TRIM(DNI)) AS rn
            FROM #TempPersonas 
            WHERE EsInquilino = 1 AND DNI IS NOT NULL AND DNI != ''
        )
        INSERT INTO dbo.Inquilino (DNI, Nombre, Email, Telefono) 
        SELECT DNI_Limpio, NombreCompleto, Email, Telefono 
        FROM PersonasFiltradas WHERE rn = 1;
        
        DROP TABLE #TempPersonas;
        COMMIT TRANSACTION;
        PRINT 'Importación de Personas finalizada con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarPersonas: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 4. IMPORTAR PROVEEDORES (XLSX)
IF OBJECT_ID('sp_ImportarProveedores', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarProveedores;
GO
CREATE PROCEDURE sp_ImportarProveedores
    @RutaArchivo VARCHAR(MAX),
    @NombreHoja VARCHAR(100)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;

        CREATE TABLE #TempGastos (
            TipoGasto VARCHAR(MAX),
            ProveedorDescripcion VARCHAR(MAX),
            Cuenta VARCHAR(MAX),
            NombreConsorcio VARCHAR(MAX)
        );

        DECLARE @Sql NVARCHAR(MAX);
             
        SET @Sql = N'
            INSERT INTO #TempGastos (TipoGasto, ProveedorDescripcion, Cuenta, NombreConsorcio)
            SELECT 
                CAST(F1 AS VARCHAR(MAX)), 
                CAST(F2 AS VARCHAR(MAX)), 
                CAST(F3 AS VARCHAR(MAX)), 
                CAST(F4 AS VARCHAR(MAX))
            FROM OPENROWSET(
                ''Microsoft.ACE.OLEDB.16.0'',
                ''Excel 12.0 Xml;Database=' + @RutaArchivo + ';HDR=NO;IMEX=1'',
                ''SELECT * FROM [' + @NombreHoja + ']''
            )
            WHERE F1 IS NOT NULL AND F4 <> ''Nombre del consorcio'';'; 

        EXEC sp_executesql @Sql;

        CREATE TABLE #TempProveedores (Nombre VARCHAR(100));
        DECLARE @Separador VARCHAR(5) = ' - ';

        INSERT INTO #TempProveedores (Nombre)
        SELECT DISTINCT
            LTRIM(RTRIM(
                CASE 
                    WHEN CHARINDEX(@Separador, ProveedorDescripcion) > 0 
                    THEN SUBSTRING(ProveedorDescripcion, 1, CHARINDEX(@Separador, ProveedorDescripcion) - 1)
                    ELSE ProveedorDescripcion 
                END
            ))
        FROM #TempGastos
        WHERE ProveedorDescripcion IS NOT NULL AND ProveedorDescripcion != '';

        INSERT INTO dbo.Proveedor (Nombre)
        SELECT Source.Nombre FROM #TempProveedores AS Source
        WHERE NOT EXISTS (SELECT 1 FROM dbo.Proveedor AS Target WHERE Target.Nombre = Source.Nombre);
        
        DROP TABLE #TempGastos;
        DROP TABLE #TempProveedores;
        COMMIT TRANSACTION;
        PRINT 'Importación de Proveedores finalizada con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarProveedores: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 5. IMPORTAR UNIDADES FUNCIONALES (TXT/CSV)
IF OBJECT_ID('sp_ImportarUnidadesFuncionales', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarUnidadesFuncionales;
GO
CREATE PROCEDURE sp_ImportarUnidadesFuncionales
    @RutaArchivoDatosUF VARCHAR(MAX),
    @RutaArchivoVinculos VARCHAR(MAX),
    @RutaArchivoPersonas VARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;
        DECLARE @Sql NVARCHAR(MAX);
        
        PRINT 'Cargando datos crudos...';
        CREATE TABLE #TempUF_Datos (C1 VARCHAR(MAX), C2 VARCHAR(MAX), C3 VARCHAR(MAX), C4 VARCHAR(MAX), C5 VARCHAR(MAX), C6 VARCHAR(MAX), C7 VARCHAR(MAX), C8 VARCHAR(MAX), C9 VARCHAR(MAX), C10 VARCHAR(MAX));
        SET @Sql = N'BULK INSERT #TempUF_Datos FROM ''' + @RutaArchivoDatosUF + ''' WITH (FIRSTROW=2, FIELDTERMINATOR=''\t'', ROWTERMINATOR=''\n'', CODEPAGE=''ACP'');';
        EXEC sp_executesql @Sql;

        CREATE TABLE #TempUF_Vinculos (C1 VARCHAR(MAX), C2 VARCHAR(MAX), C3 VARCHAR(MAX), C4 VARCHAR(MAX), C5 VARCHAR(MAX));
        SET @Sql = N'BULK INSERT #TempUF_Vinculos FROM ''' + @RutaArchivoVinculos + ''' WITH (FIRSTROW=2, FIELDTERMINATOR=''|'', ROWTERMINATOR=''\n'', CODEPAGE=''ACP'');';
        EXEC sp_executesql @Sql;

        CREATE TABLE #TempPersonas (C1 VARCHAR(MAX), C2 VARCHAR(MAX), C3 VARCHAR(MAX), C4 VARCHAR(MAX), C5 VARCHAR(MAX), C6 VARCHAR(MAX), C7 VARCHAR(MAX));
        SET @Sql = N'BULK INSERT #TempPersonas FROM ''' + @RutaArchivoPersonas + ''' WITH (FIRSTROW=2, FIELDTERMINATOR='';'', ROWTERMINATOR=''\n'', CODEPAGE=''ACP'');';
        EXEC sp_executesql @Sql;

        PRINT 'Ensamblando UF...';
        INSERT INTO dbo.Unidad_Funcional (ID_Consorcio, ID_Propietario, ID_Inquilino, Porcentaje, CBU, Piso, Numero)
        SELECT DISTINCT
            c.ID_Consorcio,
            prop.ID_Propietario,
            inq.ID_Inquilino,
            TRY_CAST(REPLACE(TRIM(d.C5), ',', '.') AS DECIMAL(5, 2)),
            TRIM(v.C1), -- CBU
            TRIM(d.C3), -- Piso
            TRIM(d.C4)  -- Depto
        FROM #TempUF_Datos d
        JOIN #TempUF_Vinculos v 
            ON UPPER(TRIM(d.C1)) = UPPER(TRIM(v.C2)) AND TRIM(d.C2) = TRIM(v.C3)
        JOIN dbo.Consorcio c 
            ON UPPER(TRIM(d.C1)) = UPPER(TRIM(c.Nombre))
        -- Unimos con la tabla temporal de personas para obtener el DNI desde el CBU
        LEFT JOIN #TempPersonas p 
            ON UPPER(TRIM(v.C1)) = UPPER(TRIM(p.C6))
        -- Buscamos ese DNI en la tabla REAL de Propietarios (donde ahora están todos)
        LEFT JOIN dbo.Propietario prop 
            ON UPPER(TRIM(p.C3)) = UPPER(TRIM(prop.DNI))
        -- Buscamos ese DNI en la tabla REAL de Inquilinos (si corresponde)
        LEFT JOIN dbo.Inquilino inq 
            ON UPPER(TRIM(p.C3)) = UPPER(TRIM(inq.DNI))
        WHERE LEN(TRIM(d.C1)) > 0;

        -- Carga de Cocheras y Bauleras
        INSERT INTO dbo.Cochera (ID_Unidad_Funcional) 
        SELECT UF.ID_Unidad_Funcional FROM #TempUF_Datos d JOIN dbo.Consorcio C ON UPPER(TRIM(d.C1))=UPPER(TRIM(C.Nombre)) JOIN dbo.Unidad_Funcional UF ON UF.ID_Consorcio=C.ID_Consorcio AND UF.Piso=TRIM(d.C3) AND UF.Numero=TRIM(d.C4) WHERE UPPER(TRIM(d.C8))='SI';
        
        INSERT INTO dbo.Baulera (ID_Unidad_Funcional) 
        SELECT UF.ID_Unidad_Funcional FROM #TempUF_Datos d JOIN dbo.Consorcio C ON UPPER(TRIM(d.C1))=UPPER(TRIM(C.Nombre)) JOIN dbo.Unidad_Funcional UF ON UF.ID_Consorcio=C.ID_Consorcio AND UF.Piso=TRIM(d.C3) AND UF.Numero=TRIM(d.C4) WHERE UPPER(TRIM(d.C7))='SI';

        DROP TABLE #TempUF_Datos; DROP TABLE #TempUF_Vinculos; DROP TABLE #TempPersonas;
        COMMIT TRANSACTION;
        PRINT 'Importación de Unidades Funcionales finalizada con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarUnidadesFuncionales: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 6. IMPORTAR PAGOS (CSV)
IF OBJECT_ID('sp_ImportarPagos', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarPagos;
GO
CREATE PROCEDURE sp_ImportarPagos
    @RutaArchivo VARCHAR(MAX)
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;
        CREATE TABLE #TempPagos (ID_Pago_Externo INT, Fecha VARCHAR(10), CBU_Origen VARCHAR(22), Importe_Sucio VARCHAR(50));
        DECLARE @Sql NVARCHAR(MAX);
        SET @Sql = N'BULK INSERT #TempPagos FROM ''' + @RutaArchivo + ''' WITH (FIRSTROW = 2, FIELDTERMINATOR = '','', ROWTERMINATOR = ''\n'', CODEPAGE = ''ACP'');';
        EXEC sp_executesql @Sql;

        CREATE TABLE #TempPagos_Limpios (ID_Pago_Externo INT, ID_Unidad_Funcional INT NULL, Fecha DATE, Importe DECIMAL(12, 2), CBU_Origen VARCHAR(22), Medio VARCHAR(50), Estado VARCHAR(20));
        INSERT INTO #TempPagos_Limpios (ID_Pago_Externo, ID_Unidad_Funcional, Fecha, Importe, CBU_Origen, Medio, Estado)
        SELECT tp.ID_Pago_Externo, uf.ID_Unidad_Funcional, CONVERT(DATE, tp.Fecha, 103), TRY_CAST(REPLACE(REPLACE(LTRIM(RTRIM(tp.Importe_Sucio)), '$', ''), '.', '') AS DECIMAL(12, 2)), tp.CBU_Origen, 'Transferencia', CASE WHEN uf.ID_Unidad_Funcional IS NOT NULL THEN 'Asociado' ELSE 'No Asociado' END
        FROM #TempPagos tp LEFT JOIN dbo.Unidad_Funcional uf ON tp.CBU_Origen = uf.CBU
        WHERE tp.Fecha IS NOT NULL AND tp.Fecha != '' AND tp.Importe_Sucio IS NOT NULL AND tp.Importe_Sucio != '';

        INSERT INTO dbo.Pago (ID_Unidad_Funcional, Fecha, Importe, Cuenta_Origen, Medio, Estado)
        SELECT Source.ID_Unidad_Funcional, Source.Fecha, Source.Importe, Source.CBU_Origen, Source.Medio, Source.Estado
        FROM #TempPagos_Limpios AS Source
        WHERE NOT EXISTS (SELECT 1 FROM dbo.Pago AS Target WHERE Target.Cuenta_Origen = Source.CBU_Origen AND Target.Fecha = Source.Fecha AND Target.Importe = Source.Importe);
        
        DROP TABLE #TempPagos; DROP TABLE #TempPagos_Limpios;
        COMMIT TRANSACTION;
        PRINT 'Importación de Pagos finalizada con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarPagos: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 7. IMPORTAR GASTOS ORDINARIOS (JSON)
IF OBJECT_ID('sp_ImportarGastosOrdinarios', 'P') IS NOT NULL DROP PROCEDURE sp_ImportarGastosOrdinarios;
GO
CREATE PROCEDURE sp_ImportarGastosOrdinarios
    @RutaArchivoJSON VARCHAR(MAX),
    @ID_Expensa INT,
    @Mes_A_Importar INT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        BEGIN TRANSACTION;
        
        DECLARE @JsonData VARCHAR(MAX); 
        DECLARE @Sql NVARCHAR(MAX); 
        DECLARE @Params NVARCHAR(MAX);
        
        SET @Sql = N'SELECT @JsonDataOUT = BulkColumn FROM OPENROWSET(BULK ''' + @RutaArchivoJSON + ''', SINGLE_CLOB) AS j;';
        SET @Params = N'@JsonDataOUT VARCHAR(MAX) OUTPUT';
        EXEC sp_executesql @Sql, @Params, @JsonDataOUT = @JsonData OUTPUT;

        IF LEN(@JsonData) < 10 
        BEGIN 
            RAISERROR('No se pudo leer el archivo JSON de gastos o está vacío.', 16, 1); 
            RETURN; 
        END

        -- Tabla temporal para el JSON
        CREATE TABLE #TempGastosJSON (
            NombreConsorcio NVARCHAR(100), Mes NVARCHAR(20), 
            BANCARIOS NVARCHAR(50), LIMPIEZA NVARCHAR(50), ADMINISTRACION NVARCHAR(50), 
            SEGUROS NVARCHAR(50), [GASTOS GENERALES] NVARCHAR(50), 
            [SERVICIOS PUBLICOS-Agua] NVARCHAR(50), [SERVICIOS PUBLICOS-Luz] NVARCHAR(50)
        );

        INSERT INTO #TempGastosJSON
        SELECT NombreConsorcio, Mes, BANCARIOS, LIMPIEZA, ADMINISTRACION, SEGUROS, [GASTOS GENERALES], [SERVICIOS PUBLICOS-Agua], [SERVICIOS PUBLICOS-Luz]
        FROM OPENJSON(@JsonData, '$') WITH (
            NombreConsorcio NVARCHAR(100) '$."Nombre del consorcio"', 
            Mes NVARCHAR(20) '$.Mes', 
            BANCARIOS NVARCHAR(50) '$.BANCARIOS', 
            LIMPIEZA NVARCHAR(50) '$.LIMPIEZA', 
            ADMINISTRACION NVARCHAR(50) '$.ADMINISTRACION', 
            SEGUROS NVARCHAR(50) '$.SEGUROS', 
            [GASTOS GENERALES] NVARCHAR(50) '$."GASTOS GENERALES"', 
            [SERVICIOS PUBLICOS-Agua] NVARCHAR(50) '$."SERVICIOS PUBLICOS-Agua"', 
            [SERVICIOS PUBLICOS-Luz] NVARCHAR(50) '$."SERVICIOS PUBLICOS-Luz"'
        );

        CREATE TABLE #Meses (NombreMes VARCHAR(20), NumeroMes INT);
        INSERT INTO #Meses (NombreMes, NumeroMes) VALUES ('abril', 4), ('mayo', 5), ('junio', 6);

        INSERT INTO dbo.Expensa_Ordinaria (
            ID_Expensa, ID_Servicio, Importe, ID_Proveedor, Nro_Factura, Tipo
        )
        SELECT 
            @ID_Expensa, 
            s.ID_Servicio, 
            v.Importe_Limpio, 
            (SELECT TOP 1 ID_Proveedor FROM dbo.Proveedor ORDER BY NEWID()), 
            'A-0001-' + RIGHT('00000000' + CAST(NEXT VALUE FOR Seq_NroFactura AS VARCHAR), 8), 
            g.NombreServicio AS Tipo
        FROM #TempGastosJSON t
        JOIN dbo.Consorcio c ON t.NombreConsorcio = c.Nombre
        CROSS APPLY (VALUES 
            ('BANCARIOS', t.BANCARIOS), ('LIMPIEZA', t.LIMPIEZA), 
            ('ADMINISTRACION', t.ADMINISTRACION), ('SEGUROS', t.SEGUROS), 
            ('GASTOS GENERALES', t.[GASTOS GENERALES]), 
            ('SERVICIOS PUBLICOS-Agua', t.[SERVICIOS PUBLICOS-Agua]), 
            ('SERVICIOS PUBLICOS-Luz', t.[SERVICIOS PUBLICOS-Luz])
        ) AS g(NombreServicio, Importe_Sucio)
        CROSS APPLY (VALUES (ISNULL(dbo.NormalizarNumero(g.Importe_Sucio), 0.00))) AS v(Importe_Limpio)
        JOIN dbo.Servicio s ON g.NombreServicio = s.Descripcion
        JOIN #Meses m ON TRIM(t.Mes) = m.NombreMes
        WHERE c.ID_Consorcio = (SELECT ID_Consorcio FROM dbo.Expensa WHERE ID_Expensa = @ID_Expensa) 
          AND v.Importe_Limpio >= 0
          AND m.NumeroMes = @Mes_A_Importar;
        
        DROP TABLE #TempGastosJSON; 
        DROP TABLE #Meses;
        
        COMMIT TRANSACTION;
        PRINT 'Importación de Gastos Ordinarios (JSON) finalizada con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_ImportarGastosOrdinarios: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 8. CREAR GASTO EXTRAORDINARIO (MANUAL)
IF OBJECT_ID('sp_CrearGastoExtraordinario', 'P') IS NOT NULL DROP PROCEDURE sp_CrearGastoExtraordinario;
GO
CREATE PROCEDURE sp_CrearGastoExtraordinario
    @ID_Expensa INT, @ID_Proveedor INT, @ID_Servicio INT, @Detalle VARCHAR(255), @ImporteTotal DECIMAL(12, 2), @TotalCuotas INT
AS
BEGIN
    SET NOCOUNT ON;
    BEGIN TRY
        IF @ID_Expensa IS NULL OR @ID_Proveedor IS NULL OR @ID_Servicio IS NULL OR @ImporteTotal <= 0 OR @TotalCuotas <= 0 BEGIN RAISERROR('Parámetros inválidos.', 16, 1); RETURN; END
        BEGIN TRANSACTION;
        DECLARE @ImportePorCuota DECIMAL(12, 2); SET @ImportePorCuota = @ImporteTotal / @TotalCuotas;
        DECLARE @NroCuota VARCHAR(10); SET @NroCuota = '1/' + CAST(@TotalCuotas AS VARCHAR);
        INSERT INTO dbo.Expensa_Extraordinaria (ID_Expensa, ID_Proveedor, ID_Servicio, Detalle, Importe, Nro_Cuota, Total_Cuotas)
        VALUES (@ID_Expensa, @ID_Proveedor, @ID_Servicio, @Detalle, @ImportePorCuota, @NroCuota, @TotalCuotas);
        COMMIT TRANSACTION;
        PRINT 'Gasto Extraordinario creado con éxito.';
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;
        PRINT 'Error en sp_CrearGastoExtraordinario: ' + ERROR_MESSAGE();
    END CATCH
END;
GO

-- 9. CREAR GASTO ORDINARIO (MANUAL)
IF OBJECT_ID('sp_CrearGastoOrdinario', 'P') IS NOT NULL DROP PROCEDURE sp_CrearGastoOrdinario;
GO
CREATE PROCEDURE sp_CrearGastoOrdinario
    @id_expensa INT,
    @id_servicio INT,
    @importe DECIMAL(12,2),
    @tipo VARCHAR(50),
    @nro_factura VARCHAR(50),
    @id_proveedor INT
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (SELECT 1 FROM dbo.Expensa WHERE ID_Expensa = @id_expensa)
        THROW 51000, 'No existe una expensa con ese ID', 1;
    
    IF NOT EXISTS (SELECT 1 FROM dbo.Proveedor WHERE ID_Proveedor = @id_proveedor)
        THROW 51000, 'No existe un proveedor con ese ID', 1;
    
    IF EXISTS (SELECT 1 FROM dbo.Expensa_Ordinaria 
               WHERE Nro_Factura = @nro_factura 
               AND ID_Proveedor = @id_proveedor)
        THROW 51000, 'Ya existe una factura con ese número para el mismo proveedor', 1;
    
    IF @importe <= 0
        THROW 51000, 'El importe debe ser mayor a 0', 1;
    
    -- Inserción
    INSERT INTO dbo.Expensa_Ordinaria (
        ID_Expensa, ID_Proveedor, ID_Servicio, 
        Nro_Factura, Tipo, Importe
    )
    VALUES (
        @id_expensa, @id_proveedor, @id_servicio, 
        @nro_factura, @tipo, @importe
    );
    
    PRINT 'Gasto Ordinario manual creado con éxito.';
END
GO

-- MODIFICAR GASTOS ORDINARIOS
IF OBJECT_ID('sp_ModificarGastoOrdinario', 'P') IS NOT NULL DROP PROCEDURE sp_ModificarGastoOrdinario;
GO
CREATE PROCEDURE sp_ModificarGastoOrdinario
    @id_gasto INT,
    @tipo VARCHAR(50),
    @importe DECIMAL(12,2),
    @nro_factura VARCHAR(50),
    @id_proveedor INT
AS
BEGIN
    SET NOCOUNT ON;
    
    -- Validar existencia
    IF NOT EXISTS (SELECT 1 FROM dbo.Expensa_Ordinaria WHERE ID_Expensa_Ordinaria = @id_gasto)
        THROW 51000, 'No existe un gasto ordinario con ese ID', 1;
        
    -- Validar duplicidad (excepto el actual)
    IF EXISTS (SELECT 1 FROM dbo.Expensa_Ordinaria 
               WHERE Nro_Factura = @nro_factura 
               AND ID_Proveedor = @id_proveedor
               AND ID_Expensa_Ordinaria <> @id_gasto)
        THROW 51000, 'Ya existe otra factura con ese número para el mismo proveedor', 1;
    
    -- Actualización
    UPDATE dbo.Expensa_Ordinaria
    SET
        Tipo = @tipo,
        Importe = @importe,
        Nro_Factura = @nro_factura,
        ID_Proveedor = @id_proveedor
    WHERE ID_Expensa_Ordinaria = @id_gasto;
    
    PRINT 'Gasto Ordinario modificado con éxito.';
END
GO

-- ELIMINAR GASTOS ORDINARIOS
IF OBJECT_ID('sp_EliminarGastoOrdinario', 'P') IS NOT NULL DROP PROCEDURE sp_EliminarGastoOrdinario;
GO
CREATE PROCEDURE sp_EliminarGastoOrdinario
    @id_gasto INT
AS
BEGIN
    SET NOCOUNT ON;
    
    IF NOT EXISTS (SELECT 1 FROM dbo.Expensa_Ordinaria WHERE ID_Expensa_Ordinaria = @id_gasto)
        THROW 51000, 'No existe un gasto ordinario con ese ID', 1;
    
    DELETE FROM dbo.Expensa_Ordinaria
    WHERE ID_Expensa_Ordinaria = @id_gasto;
    
    PRINT 'Gasto Ordinario eliminado con éxito.';
END
GO