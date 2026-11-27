-- ============================================================
--  Nómina BI · esquema de apoyo
--  La base operativa es `nomina_octavo` (provincia, canton,
--  estudiante). Estas tablas agregan trazabilidad y control
--  de sincronización con el Excel espejo.
-- ============================================================

CREATE DATABASE IF NOT EXISTS nomina_octavo
  CHARACTER SET utf8mb4 COLLATE utf8mb4_0900_ai_ci;

USE nomina_octavo;

-- Modelo base (idempotente: no borra datos existentes)
CREATE TABLE IF NOT EXISTS provincia (
    id_prov SERIAL PRIMARY KEY,
    nombre_prov VARCHAR(150) NOT NULL UNIQUE
);

CREATE TABLE IF NOT EXISTS canton (
    id_can SERIAL PRIMARY KEY,
    nombre_can VARCHAR(150) NOT NULL,
    id_prov INT NOT NULL,
    UNIQUE (nombre_can, id_prov),
    CONSTRAINT fk_canton_provincia FOREIGN KEY (id_prov) REFERENCES provincia(id_prov)
);

CREATE TABLE IF NOT EXISTS estudiante (
    id_est SERIAL PRIMARY KEY,
    apellido_est VARCHAR(100) NOT NULL,
    nombre_est VARCHAR(100) NOT NULL,
    cedula_est VARCHAR(10) UNIQUE,
    direccion_est TEXT,
    id_can INT,
    fecha_nacimiento_est DATE,
    fecha_creacion_est TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    fecha_actualizacion_est TIMESTAMP NULL DEFAULT NULL,
    estado_est VARCHAR(25) DEFAULT 'ACTIVO',
    CONSTRAINT fk_estudiante_canton FOREIGN KEY (id_can) REFERENCES canton(id_can)
);

-- Bitácora de cambios (auditoría del sistema y de Excel)
CREATE TABLE IF NOT EXISTS bitacora (
    id_bitacora BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    entidad VARCHAR(30) NOT NULL,
    accion VARCHAR(20) NOT NULL,
    id_registro VARCHAR(40) NULL,
    detalle VARCHAR(500) NULL,
    origen VARCHAR(20) NOT NULL DEFAULT 'WEB',
    usuario VARCHAR(60) NOT NULL DEFAULT 'sistema',
    fecha DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    INDEX idx_bitacora_fecha (fecha),
    INDEX idx_bitacora_entidad (entidad, accion)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- Historial de sincronizaciones con Excel
CREATE TABLE IF NOT EXISTS sincronizacion (
    id_sync BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    origen VARCHAR(20) NOT NULL,
    archivo VARCHAR(255) NULL,
    insertados INT NOT NULL DEFAULT 0,
    actualizados INT NOT NULL DEFAULT 0,
    omitidos INT NOT NULL DEFAULT 0,
    errores INT NOT NULL DEFAULT 0,
    mensaje TEXT NULL,
    fecha DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    INDEX idx_sync_fecha (fecha)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
