-- ====================================================================
-- Esquema Base para Pipeline ETL en SQLite
-- ====================================================================

-- Habilitar claves foráneas (Buena práctica en SQLite)
PRAGMA foreign_keys = ON;


-- --------------------------------------------------------------------
-- 2. Tabla de Negocio / Destino (Ejemplo de Datos Procesados)
-- --------------------------------------------------------------------
CREATE TABLE IF NOT EXISTS etl_tareas (
    id INTEGER PRIMARY KEY,

    fecha INTEGER NOT NULL,
    nombre_serie TEXT NOT NULL,

    posicion INTEGER NOT NULL,
    ruta_carpeta_destino TEXT NOT NULL,
    ruta_archivo_excel TEXT NOT NULL,

    estado TEXT NOT NULL DEFAULT 'PENDING'
        CHECK (estado IN (
            'PENDIENTE',
            'EN_PROGRESO',
            'EXITOSO',
            'FALLIDO'
        )),

    fecha_creacion TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    fecha_actualizacion TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,

    UNIQUE (fecha, nombre_serie)
);



CREATE TABLE IF NOT EXISTS etl_intentos (
    id INTEGER PRIMARY KEY,

    tarea_id INTEGER NOT NULL,
    numero_intento INTEGER NOT NULL,

    estado TEXT NOT NULL DEFAULT 'IN_PROGRESS'
        CHECK (estado IN (
            'IN_PROGRESS',
            'SUCCESS',
            'FAILED'
        )),

    inicio_procesamiento TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    fin_procesamiento TIMESTAMP,

    mensaje_error TEXT,

    FOREIGN KEY (tarea_id)
        REFERENCES etl_tareas(id),

    UNIQUE (tarea_id, numero_intento),

    CHECK (
        (estado = 'IN_PROGRESS' AND fin_procesamiento IS NULL)
        OR
        (estado IN ('SUCCESS', 'FAILED')
            AND fin_procesamiento IS NOT NULL)
    )
);

