CREATE TABLE IF NOT EXISTS app_estado (
    clave VARCHAR(32) PRIMARY KEY,
    contenido LONGTEXT NOT NULL
);

INSERT IGNORE INTO app_estado (clave, contenido) VALUES ('escritura', '');

CREATE TABLE IF NOT EXISTS ajustes_consecutivo (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    numero VARCHAR(48) NOT NULL,
    formato_libre TINYINT NOT NULL DEFAULT 0,
    registrado_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
) AUTO_ID_CACHE 1;

CREATE TABLE IF NOT EXISTS certificados (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    consecutivo VARCHAR(64) NOT NULL UNIQUE,
    created_at VARCHAR(19) NOT NULL,
    fecha_emision VARCHAR(10) NOT NULL,
    cliente_nombre VARCHAR(512) NOT NULL,
    cliente_nit VARCHAR(80) NOT NULL DEFAULT '',
    correo_destino VARCHAR(2048) NOT NULL DEFAULT '',
    correo_cc VARCHAR(2048) NOT NULL DEFAULT '',
    metodo VARCHAR(16) NOT NULL,
    equipo VARCHAR(512) NOT NULL DEFAULT '',
    ciclo VARCHAR(128) NOT NULL DEFAULT '',
    fecha_esterilizacion VARCHAR(10) NOT NULL,
    fecha_vencimiento VARCHAR(10) NOT NULL,
    estado_certificado VARCHAR(16) NOT NULL DEFAULT 'EMITIDO',
    estado_correo VARCHAR(24) NOT NULL DEFAULT 'PENDIENTE',
    enviado_at VARCHAR(19) NOT NULL DEFAULT '',
    detalle_correo VARCHAR(2048) NOT NULL DEFAULT '',
    pdf_path VARCHAR(1) NOT NULL DEFAULT '',
    sha256_pdf CHAR(64) NOT NULL,
    motivo_anulacion VARCHAR(2048) NOT NULL DEFAULT '',
    codigo_formato VARCHAR(40) NOT NULL DEFAULT '',
    version_formato VARCHAR(20) NOT NULL DEFAULT '',
    fecha_version_formato VARCHAR(10) NOT NULL DEFAULT '',
    snapshot_json LONGTEXT NOT NULL
) DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci AUTO_ID_CACHE 1;

CREATE TABLE IF NOT EXISTS control_formato_revisiones (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    codigo VARCHAR(40) NOT NULL,
    version VARCHAR(20) NOT NULL,
    fecha_version VARCHAR(10) NOT NULL,
    registrado_at VARCHAR(19) NOT NULL,
    vigente TINYINT NOT NULL DEFAULT 0
) DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci AUTO_ID_CACHE 1;

INSERT IGNORE INTO control_formato_revisiones
    (id, codigo, version, fecha_version, registrado_at, vigente)
    VALUES (1, 'R-AQ-09', '05', '2024-11-25', '2024-11-25 00:00:00', 1);

CREATE TABLE IF NOT EXISTS clientes_locales (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    razon_social VARCHAR(180) NOT NULL,
    nit VARCHAR(40) NOT NULL DEFAULT '',
    nit_unico VARCHAR(40) GENERATED ALWAYS AS (CASE WHEN TRIM(nit) = '' THEN NULL ELSE TRIM(nit) END) STORED,
    correo_principal VARCHAR(2048) NOT NULL DEFAULT '',
    correos_cc VARCHAR(2048) NOT NULL DEFAULT '',
    created_at VARCHAR(19) NOT NULL,
    UNIQUE KEY idx_clientes_locales_nit (nit_unico)
) DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci AUTO_ID_CACHE 1;

CREATE TABLE IF NOT EXISTS firmas_config (
    rol VARCHAR(32) PRIMARY KEY,
    nombre_archivo VARCHAR(68) NOT NULL,
    sha256 CHAR(64) NOT NULL,
    uploaded_at VARCHAR(19) NOT NULL
) DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
