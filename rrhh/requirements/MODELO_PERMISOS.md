# Modelo de Permisos — Intranet + RRHH

## Arquitectura General

```
                          EMP_Empleados (TH)
                               │
                               │ 1:1
                               ▼
                        SEG_Usuarios
                     (email, password, activo)
                               │
                               │ contrato vigente
                               ▼
                         EMP_Contratos
                       WHERE vigente = 1
                               │
                               │ id_cargo
                               ▼
                          CAT_Cargos
                               │
                               │ M:M via SEG_CargoPerfil (perfiles BASE)
                               ▼
    ┌─────────────────── SEG_Perfiles ────────────────────┐
    │                     (roles/perfiles)                  │
    │                                                       │
    │  ┌────────────────────────────────────────────────┐   │
    │  │  Los perfiles vienen de 2 fuentes:              │   │
    │  │                                                 │   │
    │  │  1. SEG_CargoPerfil → perfiles BASE del cargo   │   │
    │  │     (lo heredan todos con ese cargo)            │   │
    │  │                                                 │   │
    │  │  2. SEG_UsuarioPerfil → perfiles EXTRA          │   │
    │  │     (asignados manualmente a un usuario)        │   │
    │  └────────────────────────────────────────────────┘   │
    │                                                       │
                               │ M:M via SEG_PerfilPermiso
                               ▼
                         SEG_Permisos
```

## Tablas del Sistema

### Tablas existentes (rrhhdb)

```sql
EMP_Empleados    -- Ficha completa del empleado (TH)
EMP_Contratos    -- Contratos laborales, incluye id_cargo, vigente
CAT_Cargos       -- Catálogo de cargos (TH)
```

### Tablas nuevas (prefijo SEG_)

| Tabla | Descripción |
|-------|-------------|
| `SEG_Usuarios` | Usuarios del sistema (login, auth). FK → EMP_Empleados |
| `SEG_Perfiles` | Perfiles/roles de acceso (ej: "Sistemas_Acceso", "Desarrollo_CRUD") |
| `SEG_Permisos` | Permisos individuales (ej: "rrhh.empleados.ver", "usuarios.crear") |
| `SEG_CargoPerfil` | M:M CAT_Cargos → SEG_Perfiles (perfiles BASE que hereda el cargo) |
| `SEG_PerfilPermiso` | M:M SEG_Perfiles → SEG_Permisos |
| `SEG_UsuarioPerfil` | M:M SEG_Usuarios → SEG_Perfiles (perfiles EXTRA manuales) |

## Flujo de Login y Verificación de Permisos

### 1. Inicio de sesión

```
Usuario ingresa email + password
        │
        ▼
Valida contra SEG_Usuarios
        │
        ▼
Obtiene id_empleado → datos de EMP_Empleados
```

### 2. Resolución de permisos (cada request)

```
SEG_Usuarios
  │ id_empleado = 123
  ▼
EMP_Empleados
  │
  ▼
EMP_Contratos WHERE vigente = 1
  │ id_cargo = 42
  ▼
CAT_Cargos (id_cargo = 42, nombre = "Auxiliar Sistemas")
  │
  ├──→ SEG_CargoPerfil → SEG_Perfiles BASE:
  │     [Sistemas_Acceso, Documentos_Ver]
  │     (todos con cargo Auxiliar Sistemas los tienen)
  │
  ├──→ SEG_UsuarioPerfil → SEG_Perfiles EXTRA:
  │     [Desarrollo_CRUD, Admin_Repo]
  │     (solo usuarios específicos)
  │
  ▼
PERFILES FINALES = BASE + EXTRA
  [Sistemas_Acceso, Documentos_Ver, Desarrollo_CRUD, Admin_Repo]
  │
  ▼
SEG_PerfilPermiso → SEG_Permisos
  [view_dashboard, usuarios.ver, desarrollos.crud, repositorio.admin]
```

### 3. Validación en backend

```php
$user->puede('usuarios.ver'); // true/false

// Middleware en ruta:
Route::middleware('permiso:usuarios.ver')->get('/api/users', ...);
```

## Ejemplo Práctico

### Mismo cargo, distintos perfiles

```
CARGO: "Auxiliar Sistemas"
         │
         ├── SEG_CargoPerfil (perfiles BASE del cargo):
         │   Sistemas_Acceso
         │   Documentos_Ver
         │
         ├───────────────────────────────────────────
         │                                           │
         ▼                                           ▼
  Tú (Aux Sist. + Desarrollo)           Compañero (Aux Sist. solo)
         │                                           │
         ├── BASE: Sistemas_Acceso                   ├── BASE: Sistemas_Acceso
         ├── BASE: Documentos_Ver                    ├── BASE: Documentos_Ver
         ├── EXTRA: Desarrollo_CRUD                  │
         ├── EXTRA: Admin_Repo                       │
         │      (via SEG_UsuarioPerfil)              │
         │                                           │
         ▼                                           ▼
  PERFILES FINALES:                          PERFILES FINALES:
  [Sistemas_Acceso]                          [Sistemas_Acceso]
  [Documentos_Ver]                           [Documentos_Ver]
  [Desarrollo_CRUD]
  [Admin_Repo]
         │                                           │
         └─────── SEG_PerfilPermiso ─────────────────┘
                              │
                              ▼
  Tú ves:                              Compañero ve:
  - Gestión de usuarios                - Gestión de usuarios
  - CRUD desarrollos                   - (no ve desarrollo)
  - Repositorio código
```

### Coordinador con más permisos por su cargo

```
CARGO: "Coordinador Sistemas"
         │
         ├── SEG_CargoPerfil (perfiles BASE):
         │   Sistemas_Acceso
         │   Documentos_Ver
         │   Desarrollo_CRUD
         │   Admin_Repo
         │   Gestion_Usuarios
         │   Reportes_Sistemas
         │
         └── Ya tiene casi todo por el cargo
             Si necesita algo extra → SEG_UsuarioPerfil
```

## Reglas de Negocio

| Regla | Descripción |
|-------|-------------|
| Empleado ≠ Usuario | Un empleado existe en TH. Un usuario existe SOLO si se le da acceso al sistema |
| 1 empleado → 1 usuario | Máximo un usuario por empleado |
| 0 usuario ≠ error | Empleados sin usuario existen en TH pero no ingresan al sistema |
| Cargo desde contrato | El cargo se obtiene del contrato vigente, no se guarda en SEG_Usuarios |
| Perfiles base | Vienen del cargo vía SEG_CargoPerfil (todos lo heredan) |
| Perfiles extra | Se asignan directo vía SEG_UsuarioPerfil (solo ese usuario) |
| Sin contrato vigente | Si el empleado no tiene contrato activo → 0 permisos |
| Super admin | Perfil especial que bypassa todas las verificaciones |

## Diagrama de Tablas y Relaciones

```
┌─────────────────┐     ┌──────────────────┐     ┌──────────────────────┐
│   EMP_Empleados │     │  EMP_Contratos   │     │     CAT_Cargos       │
│─────────────────│     │──────────────────│     │──────────────────────│
│ id_empleado (PK)│────→│ id_empleado      │     │ id_cargo (PK)         │
│ numero_doc      │     │ id_cargo         │────→│ codigo_cargo          │
│ primer_nombre   │     │ vigente (1/0)    │     │ nombre_cargo          │
│ ...datos TH...  │     │ fecha_ingreso    │     │ ...                   │
└────────┬────────┘     └──────────────────┘     └──────────┬───────────┘
         │ 1:1                                                │ M:M
         ▼                                                    ▼
┌──────────────────┐                                ┌──────────────────────┐
│  SEG_Usuarios   │                                │   SEG_CargoPerfil    │
│──────────────────│                                │──────────────────────│
│ id_usuario (PK)  │                                │ id_cargo (PK,FK)     │
│ id_empleado (FK) │                                │ id_perfil (PK,FK)    │
│ email            │                                └──────────┬───────────┘
│ password         │                                           │ M:M
│ activo           │                                           ▼
│ ultimo_acceso    │                                ┌──────────────────────┐
└────────┬─────────┘                                │    SEG_Perfiles      │
         │ M:M (via SEG_UsuarioPerfil)              │──────────────────────│
         ▼                                          │ id_perfil (PK)       │
┌──────────────────────┐                            │ nombre               │
│  SEG_UsuarioPerfil   │                            │ es_super_admin       │
│──────────────────────│                            │ activo               │
│ id_usuario (PK,FK)   │──┐                         └──────────┬───────────┘
│ id_perfil (PK,FK)    │  │                                    │ M:M
└──────────────────────┘  │                                    ▼
                          │                          ┌──────────────────────┐
                          │                          │  SEG_PerfilPermiso   │
                          │                          │──────────────────────│
                          ├─────────────────────────→│ id_perfil (PK,FK)    │
                                                     │ id_permiso (PK,FK)   │
                                                     └──────────┬───────────┘
                                                                │ M:M
                                                                ▼
                                                     ┌──────────────────────┐
                                                     │    SEG_Permisos      │
                                                     │──────────────────────│
                                                     │ id_permiso (PK)      │
                                                     │ nombre               │
                                                     │ modulo               │
                                                     │ activo               │
                                                     └──────────────────────┘
```

## DDL — Nuevas Tablas

```sql
-- ============================================================
-- TABLAS DE SEGURIDAD Y PERMISOS (prefijo SEG_)
-- ============================================================

-- Usuarios del sistema (solo autenticacion y autorizacion)
CREATE TABLE `SEG_Usuarios` (
    `id_usuario` BIGINT NOT NULL AUTO_INCREMENT,
    `id_empleado` INT NOT NULL,
    `email` VARCHAR(100) NOT NULL,
    `password` VARCHAR(255) NOT NULL,
    `activo` BOOLEAN NOT NULL DEFAULT true,
    `email_verified_at` TIMESTAMP NULL,
    `ultimo_acceso` TIMESTAMP NULL,
    `remember_token` VARCHAR(100) NULL,
    `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    `modificado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    PRIMARY KEY (`id_usuario`),
    UNIQUE INDEX `idx_usuarios_email` (`email`),
    UNIQUE INDEX `idx_usuarios_empleado` (`id_empleado`),
    INDEX `idx_usuarios_activo` (`activo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- Perfiles de acceso (roles funcionales)
CREATE TABLE `SEG_Perfiles` (
    `id_perfil` BIGINT NOT NULL AUTO_INCREMENT,
    `nombre` VARCHAR(100) NOT NULL,
    `descripcion` VARCHAR(255) NULL,
    `es_super_admin` BOOLEAN NOT NULL DEFAULT false,
    `activo` BOOLEAN NOT NULL DEFAULT true,
    `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    `modificado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    PRIMARY KEY (`id_perfil`),
    UNIQUE INDEX `idx_perfiles_nombre` (`nombre`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- Permisos individuales (cada uno protege un endpoint o accion)
CREATE TABLE `SEG_Permisos` (
    `id_permiso` BIGINT NOT NULL AUTO_INCREMENT,
    `nombre` VARCHAR(100) NOT NULL,
    `descripcion` VARCHAR(255) NULL,
    `modulo` VARCHAR(60) NOT NULL COMMENT 'Agrupacion funcional: rrhh, sic, admin, reportes',
    `activo` BOOLEAN NOT NULL DEFAULT true,
    `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    `modificado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
    PRIMARY KEY (`id_permiso`),
    UNIQUE INDEX `idx_permisos_nombre` (`nombre`),
    INDEX `idx_permisos_modulo` (`modulo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- M:M CAT_Cargos → SEG_Perfiles (perfiles BASE que hereda el cargo)
CREATE TABLE `SEG_CargoPerfil` (
    `id_cargo` INT NOT NULL,
    `id_perfil` BIGINT NOT NULL,
    PRIMARY KEY (`id_cargo`, `id_perfil`),
    CONSTRAINT `fk_cargoperf_cargo`
        FOREIGN KEY (`id_cargo`) REFERENCES `CAT_Cargos` (`id_cargo`)
        ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT `fk_cargoperf_perfil`
        FOREIGN KEY (`id_perfil`) REFERENCES `SEG_Perfiles` (`id_perfil`)
        ON DELETE CASCADE ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- M:M SEG_Perfiles → SEG_Permisos
CREATE TABLE `SEG_PerfilPermiso` (
    `id_perfil` BIGINT NOT NULL,
    `id_permiso` BIGINT NOT NULL,
    PRIMARY KEY (`id_perfil`, `id_permiso`),
    CONSTRAINT `fk_perfperm_perfil`
        FOREIGN KEY (`id_perfil`) REFERENCES `SEG_Perfiles` (`id_perfil`)
        ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT `fk_perfperm_permiso`
        FOREIGN KEY (`id_permiso`) REFERENCES `SEG_Permisos` (`id_permiso`)
        ON DELETE CASCADE ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- M:M SEG_Usuarios → SEG_Perfiles (perfiles EXTRA asignados manualmente)
CREATE TABLE `SEG_UsuarioPerfil` (
    `id_usuario` BIGINT NOT NULL,
    `id_perfil` BIGINT NOT NULL,
    `asignado_por` VARCHAR(60) NULL,
    `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (`id_usuario`, `id_perfil`),
    CONSTRAINT `fk_usuarioperf_usuario`
        FOREIGN KEY (`id_usuario`) REFERENCES `SEG_Usuarios` (`id_usuario`)
        ON DELETE CASCADE ON UPDATE CASCADE,
    CONSTRAINT `fk_usuarioperf_perfil`
        FOREIGN KEY (`id_perfil`) REFERENCES `SEG_Perfiles` (`id_perfil`)
        ON DELETE CASCADE ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
```

## Datos de Ejemplo

### SEG_Perfiles

```sql
INSERT INTO SEG_Perfiles (nombre, descripcion) VALUES
('Sistemas_Acceso',      'Acceso basico al modulo de sistemas'),
('Desarrollo_CRUD',      'CRUD completo sobre desarrollos y repositorio'),
('Admin_Repo',           'Administracion del repositorio de codigo'),
('RRHH_Consulta',        'Consulta de datos de empleados RRHH'),
('RRHH_Nominas',         'Gestion de nominas y liquidaciones'),
('SIC_Calidad',          'Gestion documentos de calidad'),
('Super_Admin',          'Acceso total al sistema');
```

### SEG_Permisos

```sql
INSERT INTO SEG_Permisos (nombre, modulo) VALUES
-- Admin General
('view_dashboard',        'admin'),
('view_users',            'admin'),
('create_users',          'admin'),
('update_users',          'admin'),
('delete_users',          'admin'),

-- RRHH
('rrhh.empleados.ver',    'rrhh'),
('rrhh.empleados.crear',  'rrhh'),
('rrhh.empleados.editar', 'rrhh'),
('rrhh.contratos.ver',    'rrhh'),
('rrhh.contratos.crear',  'rrhh'),
('rrhh.novedades.ver',    'rrhh'),
('rrhh.catalogos.admin',  'rrhh'),

-- SIC
('sic.ver.propio',        'sic'),
('sic.ver.todo',          'sic'),
('sic.crear',             'sic'),
('sic.aprobar',           'sic');
```
