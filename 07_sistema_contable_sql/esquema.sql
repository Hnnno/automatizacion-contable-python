-- 07 · Sistema contable — datos de ejemplo
-- Todos los importes se guardan como centavos enteros para evitar errores de redondeo.
PRAGMA foreign_keys = ON;

CREATE TABLE plan_cuentas (
    codigo TEXT PRIMARY KEY,
    nombre TEXT NOT NULL UNIQUE,
    rubro TEXT NOT NULL CHECK (rubro IN ('Activo','Pasivo','Patrimonio neto','Ingreso','Egreso')),
    naturaleza TEXT NOT NULL CHECK (naturaleza IN ('Deudora','Acreedora'))
);

CREATE TABLE terceros (
    id INTEGER PRIMARY KEY,
    nombre TEXT NOT NULL,
    tipo TEXT NOT NULL CHECK (tipo IN ('Cliente','Proveedor')),
    cuit TEXT NOT NULL UNIQUE
);

CREATE TABLE asientos (
    id INTEGER PRIMARY KEY,
    fecha TEXT NOT NULL CHECK (date(fecha) IS NOT NULL AND date(fecha) = fecha),
    descripcion TEXT NOT NULL
);

CREATE TABLE renglones (
    id INTEGER PRIMARY KEY,
    asiento_id INTEGER NOT NULL REFERENCES asientos(id),
    cuenta TEXT NOT NULL REFERENCES plan_cuentas(codigo),
    tercero_id INTEGER REFERENCES terceros(id),
    debe_centavos INTEGER NOT NULL DEFAULT 0 CHECK (typeof(debe_centavos)='integer' AND debe_centavos >= 0),
    haber_centavos INTEGER NOT NULL DEFAULT 0 CHECK (typeof(haber_centavos)='integer' AND haber_centavos >= 0),
    origen TEXT NOT NULL DEFAULT 'datos de ejemplo',
    CHECK ((debe_centavos > 0 AND haber_centavos = 0) OR (haber_centavos > 0 AND debe_centavos = 0))
);

CREATE INDEX idx_renglones_asiento ON renglones(asiento_id);
CREATE INDEX idx_renglones_cuenta ON renglones(cuenta);
CREATE INDEX idx_renglones_tercero ON renglones(tercero_id);

CREATE TRIGGER controlar_tercero_insercion
BEFORE INSERT ON renglones
BEGIN
    SELECT RAISE(ABORT, 'Deudores por ventas requiere un cliente')
    WHERE NEW.cuenta = '1.1.03'
      AND NOT EXISTS (SELECT 1 FROM terceros WHERE id = NEW.tercero_id AND tipo = 'Cliente');
    SELECT RAISE(ABORT, 'Proveedores requiere un proveedor')
    WHERE NEW.cuenta = '2.1.01'
      AND NOT EXISTS (SELECT 1 FROM terceros WHERE id = NEW.tercero_id AND tipo = 'Proveedor');
    SELECT RAISE(ABORT, 'El tercero solo se informa en Deudores por ventas o Proveedores')
    WHERE NEW.tercero_id IS NOT NULL AND NEW.cuenta NOT IN ('1.1.03','2.1.01');
END;

CREATE TRIGGER controlar_tercero_actualizacion
BEFORE UPDATE ON renglones
BEGIN
    SELECT RAISE(ABORT, 'Deudores por ventas requiere un cliente')
    WHERE NEW.cuenta = '1.1.03'
      AND NOT EXISTS (SELECT 1 FROM terceros WHERE id = NEW.tercero_id AND tipo = 'Cliente');
    SELECT RAISE(ABORT, 'Proveedores requiere un proveedor')
    WHERE NEW.cuenta = '2.1.01'
      AND NOT EXISTS (SELECT 1 FROM terceros WHERE id = NEW.tercero_id AND tipo = 'Proveedor');
    SELECT RAISE(ABORT, 'El tercero solo se informa en Deudores por ventas o Proveedores')
    WHERE NEW.tercero_id IS NOT NULL AND NEW.cuenta NOT IN ('1.1.03','2.1.01');
END;

CREATE VIEW v_control_asientos AS
SELECT a.id AS asiento, a.fecha,
       COALESCE(SUM(r.debe_centavos),0) AS debe_centavos,
       COALESCE(SUM(r.haber_centavos),0) AS haber_centavos,
       COUNT(r.id) AS cantidad_renglones
FROM asientos a LEFT JOIN renglones r ON r.asiento_id = a.id
GROUP BY a.id, a.fecha;
