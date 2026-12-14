-- Esquema inicial: maestros, turnos, cargas, reglas y auditoría.

CREATE TABLE usuarios (
  email        TEXT PRIMARY KEY,
  nombre       TEXT,
  rol          TEXT NOT NULL DEFAULT 'funcionario' CHECK (rol IN ('funcionario', 'supervisor', 'admin')),
  registro     TEXT,                      -- vínculo opcional con funcionarios.registro
  creado_en    TEXT NOT NULL DEFAULT (datetime('now')),
  ultimo_acceso TEXT
);

CREATE TABLE grupos (
  nombre        TEXT PRIMARY KEY,
  total_semanal REAL                       -- horas semanales pactadas (se usa el menor con el tope legal)
);

CREATE TABLE jornadas (
  grupo           TEXT NOT NULL REFERENCES grupos(nombre) ON UPDATE CASCADE ON DELETE CASCADE,
  dia             TEXT NOT NULL CHECK (dia IN ('Lunes','Martes','Miércoles','Jueves','Viernes','Sábado','Domingo')),
  horas           REAL NOT NULL DEFAULT 0,
  hora_inicio     TEXT,
  hora_fin        TEXT,
  almuerzo_inicio TEXT,
  almuerzo_fin    TEXT,
  PRIMARY KEY (grupo, dia)
);

CREATE TABLE funcionarios (
  registro          TEXT PRIMARY KEY,
  nombre            TEXT NOT NULL,
  especialidad      TEXT,
  equipo            TEXT,
  grupo             TEXT REFERENCES grupos(nombre) ON UPDATE CASCADE,
  excluido_extras   INTEGER NOT NULL DEFAULT 0,  -- directivos niveles 0–6 (Convención SINPRO cl. 6ª/7ª)
  activo            INTEGER NOT NULL DEFAULT 1,
  actualizado_en    TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX idx_funcionarios_grupo ON funcionarios(grupo);

CREATE TABLE cargas (
  id          TEXT PRIMARY KEY,
  archivo     TEXT,
  filas       INTEGER NOT NULL,
  creado_por  TEXT NOT NULL,
  creado_en   TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE turnos (
  id                 TEXT PRIMARY KEY,
  registro           TEXT NOT NULL REFERENCES funcionarios(registro) ON UPDATE CASCADE,
  inicio             TEXT NOT NULL,           -- YYYY-MM-DDTHH:mm (hora local Colombia)
  fin                TEXT NOT NULL,
  descontar_almuerzo INTEGER NOT NULL DEFAULT 1,
  festivo_manual     INTEGER NOT NULL DEFAULT 0,
  actividad          TEXT,
  observacion        TEXT,
  carga_id           TEXT REFERENCES cargas(id) ON DELETE CASCADE,
  creado_por         TEXT NOT NULL,
  creado_en          TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX idx_turnos_registro_inicio ON turnos(registro, inicio);
CREATE INDEX idx_turnos_inicio ON turnos(inicio);
CREATE INDEX idx_turnos_carga ON turnos(carga_id);

-- Ajustes de reglas de la empresa con vigencia (p. ej. inicio de nocturna 18:00 desde una fecha)
CREATE TABLE ajustes_reglas (
  id        INTEGER PRIMARY KEY AUTOINCREMENT,
  desde     TEXT NOT NULL,
  nombre    TEXT NOT NULL,
  cambios   TEXT NOT NULL,                    -- JSON con claves de Reglas
  creado_por TEXT NOT NULL,
  creado_en TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE festivos_extra (
  fecha  TEXT PRIMARY KEY,
  nombre TEXT NOT NULL                        -- p. ej. Miércoles Santo (jornada familiar), días cívicos
);

CREATE TABLE auditoria (
  id         INTEGER PRIMARY KEY AUTOINCREMENT,
  email      TEXT NOT NULL,
  accion     TEXT NOT NULL,
  detalle    TEXT,
  creado_en  TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX idx_auditoria_fecha ON auditoria(creado_en);
