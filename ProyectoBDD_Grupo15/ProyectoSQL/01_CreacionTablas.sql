/*
Materia: 3641 - Bases de Datos Aplicada
Comisión: 2900
Grupo: 15
Entrega: Final (Código Fuente Completo)
Fecha: 25/11/2025
Integrantes:
    - Agustin Lorenzana (DNI: 46418936) - Usuario GitHub: GodYuSuF
Archivo: 01_CreacionTablas.sql
Descripción: Creación de tablas maestras, transaccionales y restricciones (PK/FK) respetando el DER (Entrega 5).
*/

USE [Com2900G15];
GO

-- ========= 1. Tablas Maestras (Personas y Proveedores) =========

CREATE TABLE Propietario (
    ID_Propietario INT IDENTITY(1,1) PRIMARY KEY,
    DNI VARCHAR(11) NOT NULL UNIQUE,
    Nombre VARCHAR(100) NOT NULL,
    Email VARCHAR(100),
    Telefono VARCHAR(20)
);

CREATE TABLE Inquilino (
    ID_Inquilino INT IDENTITY(1,1) PRIMARY KEY,
    DNI VARCHAR(11) NOT NULL UNIQUE,
    Nombre VARCHAR(100) NOT NULL,
    Email VARCHAR(100),
    Telefono VARCHAR(20)
);

CREATE TABLE Proveedor (
    ID_Proveedor INT IDENTITY(1,1) PRIMARY KEY,
    CodigoExterno VARCHAR(20),
    Nombre VARCHAR(100) NOT NULL,
    CONSTRAINT UQ_Proveedor_Nombre UNIQUE (Nombre)
);

CREATE TABLE Servicio (
    ID_Servicio INT IDENTITY(1,1) PRIMARY KEY,
    CodigoExterno INT NULL,
    Descripcion VARCHAR(100) NOT NULL UNIQUE
);

-- ========= 2. Tablas Centrales (Consorcio y UF) =========

CREATE TABLE Consorcio (
    ID_Consorcio INT IDENTITY(1,1) PRIMARY KEY,
    CodigoExterno VARCHAR(20),
    Nombre VARCHAR(100) NOT NULL,
    Direccion VARCHAR(255),
    Datos_de_contacto VARCHAR(255)
);

CREATE TABLE Unidad_Funcional (
    ID_Unidad_Funcional INT IDENTITY(1,1) PRIMARY KEY,
    ID_Consorcio INT NOT NULL,
    ID_Propietario INT NOT NULL,
    ID_Inquilino INT NULL,
    Porcentaje DECIMAL(5, 2) NOT NULL,
    CBU CHAR(22) NULL,
    Piso VARCHAR(10) NOT NULL,
    Numero VARCHAR(10) NOT NULL,
    
    CONSTRAINT FK_UnidadFuncional_Consorcio FOREIGN KEY (ID_Consorcio) REFERENCES Consorcio(ID_Consorcio),
    CONSTRAINT FK_UnidadFuncional_Propietario FOREIGN KEY (ID_Propietario) REFERENCES Propietario(ID_Propietario),
    CONSTRAINT FK_UnidadFuncional_Inquilino FOREIGN KEY (ID_Inquilino) REFERENCES Inquilino(ID_Inquilino),
    CONSTRAINT UQ_UnidadFuncional_Ubicacion UNIQUE (ID_Consorcio, Piso, Numero)
);

CREATE TABLE Cochera (
    ID_Cochera INT IDENTITY(1,1) PRIMARY KEY,
    ID_Unidad_Funcional INT NOT NULL,
    CONSTRAINT FK_Cochera_UnidadFuncional FOREIGN KEY (ID_Unidad_Funcional) REFERENCES Unidad_Funcional(ID_Unidad_Funcional)
);

CREATE TABLE Baulera (
    ID_Baulera INT IDENTITY(1,1) PRIMARY KEY,
    ID_Unidad_Funcional INT NOT NULL,
    CONSTRAINT FK_Baulera_UnidadFuncional FOREIGN KEY (ID_Unidad_Funcional) REFERENCES Unidad_Funcional(ID_Unidad_Funcional)
);

-- ========= 3. Tablas Transaccionales (Expensas, Gastos, Pagos) =========

CREATE TABLE Expensa (
    ID_Expensa INT IDENTITY(1,1) PRIMARY KEY,
    ID_Consorcio INT NOT NULL,
    Fecha_Generacion DATE NOT NULL,
    Fecha_Vencimiento DATE NOT NULL,
    Estado VARCHAR(20) NOT NULL,
    Total_a_Pagar DECIMAL(14, 2) NOT NULL,
    
    CONSTRAINT FK_Expensa_Consorcio FOREIGN KEY (ID_Consorcio) REFERENCES Consorcio(ID_Consorcio)
);

CREATE TABLE Estado_Financiero (
    ID_Estado_Financiero INT IDENTITY(1,1) PRIMARY KEY,
    ID_Expensa INT NOT NULL UNIQUE,
    Saldo_Anterior DECIMAL(12, 2) NOT NULL,
    Ingresos DECIMAL(12, 2) NOT NULL,
    Egresos DECIMAL(12, 2) NOT NULL,
    Saldo_Cierre DECIMAL(12, 2) NOT NULL,
    
    CONSTRAINT FK_EstadoFinanciero_Expensa FOREIGN KEY (ID_Expensa) REFERENCES Expensa(ID_Expensa)
);

CREATE TABLE Detalle_Expensa (
    ID_Detalle_Expensa INT IDENTITY(1,1) PRIMARY KEY,
    ID_Expensa INT NOT NULL,
    ID_Unidad_Funcional INT NOT NULL,
    Saldo_Anterior DECIMAL(12, 2) NOT NULL,
    Pagos_Recibidos DECIMAL(12, 2) NOT NULL,
    Deuda DECIMAL(12, 2) NOT NULL,
    Interes_por_Mora DECIMAL(12, 2) NOT NULL,
    Monto_Expensas_Ordinarias DECIMAL(12, 2) NOT NULL,
    Monto_Expensas_Extraordinarias DECIMAL(12, 2) NOT NULL,
    Total_a_Pagar DECIMAL(12, 2) NOT NULL,
    
    CONSTRAINT FK_DetalleExpensa_Expensa FOREIGN KEY (ID_Expensa) REFERENCES Expensa(ID_Expensa),
    CONSTRAINT FK_DetalleExpensa_UnidadFuncional FOREIGN KEY (ID_Unidad_Funcional) REFERENCES Unidad_Funcional(ID_Unidad_Funcional),
    CONSTRAINT UQ_DetalleExpensa_MesUF UNIQUE (ID_Expensa, ID_Unidad_Funcional)
);

CREATE TABLE Expensa_Ordinaria (
    ID_Expensa_Ordinaria INT IDENTITY(1,1) PRIMARY KEY,
    ID_Expensa INT NOT NULL,
    ID_Proveedor INT NOT NULL,
    ID_Servicio INT NOT NULL,
    Nro_Factura VARCHAR(50) NOT NULL,
    Tipo VARCHAR(50),
    Importe DECIMAL(12, 2) NOT NULL,
    
    CONSTRAINT FK_ExpensaOrd_Expensa FOREIGN KEY (ID_Expensa) REFERENCES Expensa(ID_Expensa),
    CONSTRAINT FK_ExpensaOrd_Proveedor FOREIGN KEY (ID_Proveedor) REFERENCES Proveedor(ID_Proveedor),
    CONSTRAINT FK_ExpensaOrd_Servicio FOREIGN KEY (ID_Servicio) REFERENCES Servicio(ID_Servicio),
    CONSTRAINT UQ_ExpensaOrd_FacturaProveedor UNIQUE (ID_Proveedor, Nro_Factura)
);

CREATE TABLE Expensa_Extraordinaria (
    ID_Expensa_Extraordinaria INT IDENTITY(1,1) PRIMARY KEY,
    ID_Expensa INT NOT NULL,
    ID_Proveedor INT NOT NULL,
    ID_Servicio INT NOT NULL,
    Detalle VARCHAR(255) NOT NULL,
    Importe DECIMAL(12, 2) NOT NULL,
    Nro_Cuota VARCHAR(10),
    Total_Cuotas INT,
    
    CONSTRAINT FK_ExpensaExt_Expensa FOREIGN KEY (ID_Expensa) REFERENCES Expensa(ID_Expensa),
    CONSTRAINT FK_ExpensaExt_Proveedor FOREIGN KEY (ID_Proveedor) REFERENCES Proveedor(ID_Proveedor),
    CONSTRAINT FK_ExpensaExt_Servicio FOREIGN KEY (ID_Servicio) REFERENCES Servicio(ID_Servicio)
);

CREATE TABLE Pago (
    ID_Pago INT IDENTITY(1,1) PRIMARY KEY,
    ID_Unidad_Funcional INT NULL,
    Fecha DATE NOT NULL,
    Importe DECIMAL(12, 2) NOT NULL,
    Cuenta_Origen VARCHAR(22) NOT NULL,
    Medio VARCHAR(50) NOT NULL,
    Estado VARCHAR(20) NOT NULL,
    
    CONSTRAINT FK_Pago_UnidadFuncional FOREIGN KEY (ID_Unidad_Funcional) REFERENCES Unidad_Funcional(ID_Unidad_Funcional)
);

CREATE TABLE Forma_Emision (
    ID_Forma_Emision INT IDENTITY(1,1) PRIMARY KEY,
    ID_Detalle_Expensa INT NOT NULL,
    Descripcion VARCHAR(50) NOT NULL,
    
    CONSTRAINT FK_FormaEmision_Detalle FOREIGN KEY (ID_Detalle_Expensa) REFERENCES Detalle_Expensa(ID_Detalle_Expensa)
);