CREATE DATABASE IF NOT EXISTS `rrhhdb` DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
USE `rrhhdb`;

-- ============================================================
-- CATÁLOGOS Y TABLAS BASE
-- ============================================================

CREATE TABLE `CAT_Catalogos` (
  `id_catalogo` INT NOT NULL AUTO_INCREMENT,
  `tipo_catalogo` VARCHAR(60) NOT NULL,
  `codigo` VARCHAR(20) NOT NULL,
  `descripcion` VARCHAR(120) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  `orden` SMALLINT,
  PRIMARY KEY (`id_catalogo`),
  UNIQUE INDEX `CAT_Catalogos_idx_tipo_codigo` (`tipo_catalogo`, `codigo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Paises` (
  `id_pais` INT NOT NULL AUTO_INCREMENT,
  `codigo_pais` VARCHAR(5) UNIQUE NOT NULL,
  `nombre_pais` VARCHAR(80) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_pais`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Departamentos` (
  `id_departamento` INT NOT NULL AUTO_INCREMENT,
  `id_pais` INT NOT NULL,
  `codigo_dpto` VARCHAR(10) NOT NULL,
  `nombre_dpto` VARCHAR(80) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_departamento`),
  INDEX `idx_departamentos_pais` (`id_pais`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Ciudades` (
  `id_ciudad` INT NOT NULL AUTO_INCREMENT,
  `id_departamento` INT NOT NULL,
  `codigo_ciudad` VARCHAR(10) NOT NULL,
  `nombre_ciudad` VARCHAR(80) NOT NULL,
  `zona_postal` VARCHAR(10),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_ciudad`),
  INDEX `idx_ciudades_dpto` (`id_departamento`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Barrios` (
  `id_barrio` INT NOT NULL AUTO_INCREMENT,
  `id_ciudad` INT NOT NULL,
  `codigo` VARCHAR(10),
  `nombre` VARCHAR(80) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_barrio`),
  INDEX `idx_barrios_ciudad` (`id_ciudad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Veredas` (
  `id_vereda` INT NOT NULL AUTO_INCREMENT,
  `id_ciudad` INT NOT NULL,
  `codigo` VARCHAR(10),
  `nombre` VARCHAR(80) NOT NULL,
  `zona_postal` VARCHAR(10),
  `codigo_postal` VARCHAR(10),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_vereda`),
  INDEX `idx_veredas_ciudad` (`id_ciudad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Territorios` (
  `id_territorio` INT NOT NULL AUTO_INCREMENT,
  `id_ciudad` INT NOT NULL,
  `codigo` VARCHAR(10),
  `nombre` VARCHAR(80) NOT NULL,
  `zona_postal` VARCHAR(10),
  `codigo_postal` VARCHAR(10),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_territorio`),
  INDEX `idx_territorios_ciudad` (`id_ciudad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Areas` (
  `id_area` INT NOT NULL AUTO_INCREMENT,
  `codigo_area` VARCHAR(20) UNIQUE NOT NULL,
  `nombre_area` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_area`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_CentrosCostos` (
  `id_centro` INT NOT NULL AUTO_INCREMENT,
  `codigo_centro` VARCHAR(20) UNIQUE NOT NULL,
  `nombre_centro` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_centro`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_CiiuClaseRiesgos` (
  `id_ciiu` INT NOT NULL AUTO_INCREMENT,
  `clase_riesgo` VARCHAR(200),
  `codigo_ciiu` VARCHAR(200),
  `digitos_adicionales` VARCHAR(200),
  `actividad_economica` TEXT,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_ciiu`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Cargos` (
  `id_cargo` INT NOT NULL AUTO_INCREMENT,
  `id_ciiu` INT NOT NULL,
  `codigo_cargo` VARCHAR(30) UNIQUE NOT NULL,
  `nombre_cargo` VARCHAR(100) NOT NULL,
  `id_area` INT,
  `id_nivel_riesgo` INT,
  `id_estructura_ficha` INT COMMENT "FK al template de documentos de seleccion",
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_cargo`),
  INDEX `idx_cargos_ciiu` (`id_ciiu`),
  INDEX `idx_cargos_area` (`id_area`),
  INDEX `idx_cargos_nivel_riesgo` (`id_nivel_riesgo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Empresas` (
  `id_empresa` INT NOT NULL AUTO_INCREMENT,
  `nit` VARCHAR(20) UNIQUE NOT NULL,
  `nombre_empresa` VARCHAR(150) NOT NULL,
  `actividad_eco` VARCHAR(200),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_empresa`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Entidades` (
  `id_entidad` INT NOT NULL AUTO_INCREMENT,
  `tipo_entidad` VARCHAR(20) NOT NULL,
  `codigo_entidad` VARCHAR(20) NOT NULL,
  `nombre_entidad` VARCHAR(150) NOT NULL,
  `aplica_banco` BOOLEAN NOT NULL DEFAULT false,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_entidad`),
  UNIQUE INDEX `CAT_Entidades_idx_tipo_codigo` (`tipo_entidad`, `codigo_entidad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Bancos` (
  `id_banco` INT NOT NULL AUTO_INCREMENT,
  `codigo_banco` VARCHAR(10) UNIQUE NOT NULL,
  `nombre_banco` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_banco`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_CentrosTrabajo` (
  `id_centro_trabajo` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_centro_trabajo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_NomenclaturaDIAN` (
  `id_nomenclatura` INT NOT NULL AUTO_INCREMENT,
  `alias` VARCHAR(50) UNIQUE NOT NULL,
  `abreviatura` VARCHAR(20),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_nomenclatura`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TipoContrato` (
  `id_tipo_contrato` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `maneja_vencimiento` BOOLEAN NOT NULL DEFAULT false,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_contrato`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_FormasPago` (
  `id_forma_pago` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `maneja_banco` BOOLEAN NOT NULL DEFAULT false,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_forma_pago`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TipoReporte` (
  `id_tipo_reporte` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(30) UNIQUE NOT NULL,
  `modulo` VARCHAR(30) NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `where_sql` TEXT,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_reporte`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TiposSalario` (
  `id_tipo_salario` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_salario`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TiposVinculacion` (
  `id_tipo_vinculacion` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `cotizacion` BOOLEAN NOT NULL DEFAULT false COMMENT 'Genera cotización a seguridad social',
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_vinculacion`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TiposCotizante` (
  `id_tipo_cotizante` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_cotizante`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_EstadosContrato` (
  `id_estado_contrato` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_estado_contrato`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_EstadosEmpleado` (
  `id_estado_empleado` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_estado_empleado`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_NivelesRiesgo` (
  `id_nivel_riesgo` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `clase_riesgo` VARCHAR(50),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_nivel_riesgo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Jornadas` (
  `id_jornada` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_jornada`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_EstadosAfiliacion` (
  `id_estado_afiliacion` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_estado_afiliacion`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_CategoriasDocumento` (
  `id_categoria_doc` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `id_tipo_novedad` INT COMMENT 'Filtrar por módulo de novedad (opcional)',
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_categoria_doc`),
  INDEX `idx_catdoc_tipo_novedad` (`id_tipo_novedad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_EstructuraCarpetas` (
  `id_estructura` INT NOT NULL AUTO_INCREMENT,
  `id_padre` INT COMMENT 'Auto-referencia para jerarquia',
  `nivel` SMALLINT DEFAULT 0 COMMENT 'Profundidad en el arbol',
  `nombre_carpeta` VARCHAR(100) NOT NULL,
  `ruta_base` VARCHAR(300),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_estructura`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TiposFichaSeleccion` (
  `id_tipo_ficha` INT NOT NULL AUTO_INCREMENT,
  `codigo` VARCHAR(20) UNIQUE NOT NULL,
  `nombre` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_ficha`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_EstructuraFichaSeleccion` (
  `id_estructura` INT NOT NULL AUTO_INCREMENT,
  `id_tipo_ficha` INT NOT NULL,
  `id_categoria_doc` INT,
  `grupo_documento` VARCHAR(100),
  `orden` SMALLINT,
  `obligatorio` BOOLEAN NOT NULL DEFAULT true,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_estructura`),
  INDEX `idx_estficha_tipo` (`id_tipo_ficha`),
  INDEX `idx_estficha_categoria` (`id_categoria_doc`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Diagnosticos` (
  `cod_diagnostico` VARCHAR(10) NOT NULL,
  `nombre_diag` TEXT NOT NULL,
  `grupo_diag` TEXT,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`cod_diagnostico`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_TiposNovedad` (
  `id_tipo_novedad` INT NOT NULL AUTO_INCREMENT,
  `codigo_novedad` VARCHAR(20) NOT NULL,
  `consecutivo` VARCHAR(20) NOT NULL,
  `modulo` VARCHAR(30),
  `nombre_novedad` VARCHAR(100) NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_tipo_novedad`),
  UNIQUE INDEX `CAT_TiposNovedad_idx_modulo_codigo` (`modulo`, `codigo_novedad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `CAT_Periodos` (
  `id_periodo` INT NOT NULL AUTO_INCREMENT,
  `anio` SMALLINT NOT NULL COMMENT 'Año del periodo',
  `mes` SMALLINT NOT NULL COMMENT '1 a 12',
  `descripcion` VARCHAR(100) NOT NULL COMMENT 'Ej: ENERO 2025',
  `fecha_inicio` DATE NOT NULL,
  `fecha_fin` DATE NOT NULL,
  `estado` VARCHAR(10) NOT NULL DEFAULT 'ABIERTO' COMMENT 'ABIERTO | CERRADO',
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_periodo`),
  UNIQUE INDEX `CAT_Periodos_idx_anio_mes` (`anio`, `mes`),
  CONSTRAINT `ck_periodos_mes` CHECK (`mes` BETWEEN 1 AND 12),
  CONSTRAINT `ck_periodos_estado` CHECK (`estado` IN ('ABIERTO', 'CERRADO'))
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ============================================================
-- EMPLEADOS
-- ============================================================

CREATE TABLE `EMP_Empleados` (
  `id_empleado` INT NOT NULL AUTO_INCREMENT,
  `numero_doc` VARCHAR(20) UNIQUE NOT NULL,
  `id_tipo_doc` INT,
  `primer_nombre` VARCHAR(60) NOT NULL,
  `segundo_nombre` VARCHAR(60),
  `primer_apellido` VARCHAR(60) NOT NULL,
  `segundo_apellido` VARCHAR(60),
  `fecha_nacimiento` DATE,
  `id_ciudad_nacimiento` INT,
  `fecha_expedicion` DATE,
  `id_lugar_expedicion` INT,
  `id_genero` INT,
  `id_estado_civil` INT,
  `id_tipo_sangre` INT,
  `id_nivel_educativo` INT,
  `numero_hijos` SMALLINT NOT NULL DEFAULT 0,
  `estrato` TINYINT COMMENT 'Estrato socioeconomico 1-6',
  `notas` TEXT COMMENT 'Notas u observaciones del empleado',
  `imagen_empleado` LONGBLOB,
  `id_forma_pago` INT,
  `id_banco` INT,
  `id_tipo_cuenta` INT,
  `numero_cuenta` VARCHAR(30),
  `id_eps` INT,
  `id_afp` INT,
  `id_arl` INT,
  `id_ccf` INT,
  `id_cesantias` INT,
  `id_estado_empleado` INT,
  `id_periodo` INT NOT NULL,
  `fecha_pago` DATE,
  `valor_patrono` DECIMAL(15,2),
  `valor_entidad` DECIMAL(15,2),
  `valor_pago_entidad` DECIMAL(15,2),
  `nota_cruce` VARCHAR(500),
  `nota_pago` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_empleado`),
  INDEX `idx_empleado_tipo_doc` (`id_tipo_doc`),
  INDEX `idx_empleado_ciudad_nac` (`id_ciudad_nacimiento`),
  INDEX `idx_empleado_lugar_exp` (`id_lugar_expedicion`),
  INDEX `idx_empleado_banco` (`id_banco`),
  INDEX `idx_empleado_eps` (`id_eps`),
  INDEX `idx_empleado_afp` (`id_afp`),
  INDEX `idx_empleado_arl` (`id_arl`),
  INDEX `idx_empleado_ccf` (`id_ccf`),
  INDEX `idx_empleado_cesantias` (`id_cesantias`),
  INDEX `idx_empleado_estado` (`id_estado_empleado`),
  INDEX `idx_empleado_periodo` (`id_periodo`),
  CONSTRAINT `ck_empleado_hijos` CHECK (`numero_hijos` >= 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_DatosContacto` (
  `id_contacto` INT NOT NULL AUTO_INCREMENT,
  `id_empleado` INT NOT NULL,
  `direccion_residencia` VARCHAR(200),
  `id_ciudad_residencia` INT,
  `barrio_residencia` VARCHAR(100),
  `codigo_postal` VARCHAR(10),
  `telefono_1` VARCHAR(20),
  `telefono_2` VARCHAR(20),
  `movil` VARCHAR(20),
  `email` VARCHAR(100),
  `nombre_contacto_emer` VARCHAR(100),
  `parentezco_contacto` VARCHAR(50),
  `telefono_contacto_emer` VARCHAR(20),
  `num_doc_contacto` VARCHAR(20),
  PRIMARY KEY (`id_contacto`),
  UNIQUE INDEX `idx_datoscontacto_empleado` (`id_empleado`),
  INDEX `idx_datoscontacto_ciudad` (`id_ciudad_residencia`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_DatosFisicos` (
  `id_fisico` INT NOT NULL AUTO_INCREMENT,
  `id_empleado` INT NOT NULL,
  `estatura_mts` DECIMAL(4,2),
  `peso_kg` DECIMAL(5,2),
  `talla_calzado` INT,
  `talla_camisa` VARCHAR(5),
  `talla_pantalon` VARCHAR(5),
  PRIMARY KEY (`id_fisico`),
  UNIQUE INDEX `idx_datosfisicos_empleado` (`id_empleado`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_Contratos` (
  `id_contrato` INT NOT NULL AUTO_INCREMENT,
  `id_empleado` INT NOT NULL,
  `numero_contrato` VARCHAR(30) UNIQUE NOT NULL,
  `id_tipo_contrato` INT NOT NULL,
  `id_cargo` INT NOT NULL,
  `id_area` INT NOT NULL,
  `fecha_ingreso` DATE NOT NULL,
  `fecha_retiro` DATE,
  `indefinido` BOOLEAN NOT NULL DEFAULT false,
  `salario_base` DECIMAL(15,2) NOT NULL,
  `auxilio_transporte` BOOLEAN NOT NULL DEFAULT false,
  `dias_vacaciones` SMALLINT NOT NULL DEFAULT 15,
  `vigente` BOOLEAN NOT NULL DEFAULT true,
  `id_tipo_salario` INT,
  `id_tipo_vinculacion` INT,
  `id_tipo_cotizante` INT,
  `id_estado_contrato` INT,
  `id_centro_trabajo` INT,
  `id_centro_costo` INT,
  `id_empresa` INT,
  `id_jornada` INT,
  `fecha_vencimiento` DATE,
  `id_periodo` INT NOT NULL,
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  PRIMARY KEY (`id_contrato`),
  INDEX `idx_contratos_empleado` (`id_empleado`),
  INDEX `idx_contratos_tipo` (`id_tipo_contrato`),
  INDEX `idx_contratos_cargo` (`id_cargo`),
  INDEX `idx_contratos_area` (`id_area`),
  INDEX `idx_contratos_tipo_salario` (`id_tipo_salario`),
  INDEX `idx_contratos_tipo_vinculacion` (`id_tipo_vinculacion`),
  INDEX `idx_contratos_tipo_cotizante` (`id_tipo_cotizante`),
  INDEX `idx_contratos_estado` (`id_estado_contrato`),
  INDEX `idx_contratos_centro_trabajo` (`id_centro_trabajo`),
  INDEX `idx_contratos_empresa` (`id_empresa`),
  INDEX `idx_contratos_centro_costo` (`id_centro_costo`),
  INDEX `idx_contratos_jornada` (`id_jornada`),
  INDEX `idx_contratos_periodo` (`id_periodo`),
  CONSTRAINT `ck_contratos_salario` CHECK (`salario_base` >= 0),
  CONSTRAINT `ck_contratos_vacaciones` CHECK (`dias_vacaciones` >= 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_Carpetas` (
  `id_carpeta` INT NOT NULL AUTO_INCREMENT,
  `id_empleado` INT NOT NULL,
  `id_estructura` INT,
  `nombre_carpeta` VARCHAR(100) NOT NULL,
  `id_padre` INT COMMENT "Auto-referencia para jerarquia",
  `nivel` SMALLINT DEFAULT 0 COMMENT "Profundidad en el arbol",
  `ruta_base` VARCHAR(300),
  `activo` BOOLEAN NOT NULL DEFAULT true,
  PRIMARY KEY (`id_carpeta`),
  INDEX `idx_carpetas_empleado` (`id_empleado`),
  INDEX `idx_carpetas_estructura` (`id_estructura`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_FichasSeleccion` (
  `id_ficha` INT NOT NULL AUTO_INCREMENT,
  `id_empleado` INT NOT NULL,
  `id_tipo_ficha` INT NOT NULL,
  `id_area` INT,
  `id_centro_trabajo` INT,
  `fecha_ingreso` DATE,
  `fecha_inicio` DATE,
  `fecha_fin` DATE,
  `id_cargo` INT COMMENT 'FK opcional: cargo al que aplica',
  `id_estado_ficha` INT COMMENT 'FK → CAT_Catalogos (ESTADO_FICHA)',
  `observaciones` TEXT,
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_ficha`),
  INDEX `idx_fichas_empleado` (`id_empleado`),
  INDEX `idx_fichas_tipo` (`id_tipo_ficha`),
  INDEX `idx_fichas_area` (`id_area`),
  INDEX `idx_fichas_centro` (`id_centro_trabajo`),
  INDEX `idx_fichas_cargo` (`id_cargo`),
  INDEX `idx_fichas_estado` (`id_estado_ficha`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_DocumentosFicha` (
  `id_documento_ficha` INT NOT NULL AUTO_INCREMENT,
  `id_ficha` INT NOT NULL,
  `id_estructura` INT,
  `nombre_archivo` VARCHAR(200) NOT NULL,
  `ruta_archivo` VARCHAR(500) NOT NULL,
  `grupo_documento` VARCHAR(100),
  `equivalencia` VARCHAR(100),
  `fecha_cargue` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `usuario_cargue` VARCHAR(60) NOT NULL,
  PRIMARY KEY (`id_documento_ficha`),
  INDEX `idx_docficha_ficha` (`id_ficha`),
  INDEX `idx_docficha_estructura` (`id_estructura`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_Documentos` (
  `id_documento` INT NOT NULL AUTO_INCREMENT,
  `id_empleado` INT NOT NULL,
  `id_categoria_doc` INT NOT NULL,
  `id_carpeta` INT,
  `nombre_archivo` VARCHAR(200) NOT NULL,
  `ruta_archivo` VARCHAR(500) NOT NULL,
  `tipo_archivo` VARCHAR(20),
  `estado_documento` VARCHAR(20) NOT NULL DEFAULT 'ACTIVO',
  `id_periodo` INT NOT NULL,
  `fecha_cargue` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `usuario_cargue` VARCHAR(60) NOT NULL,
  PRIMARY KEY (`id_documento`),
  INDEX `idx_documentos_empleado` (`id_empleado`),
  INDEX `idx_documentos_categoria` (`id_categoria_doc`),
  INDEX `idx_documentos_carpeta` (`id_carpeta`),
  INDEX `idx_documentos_periodo` (`id_periodo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `EMP_HistorialContratos` (
  `id_historial` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `id_empleado` INT NOT NULL,
  `id_periodo` INT NOT NULL,
  `tipo_cambio` VARCHAR(60) NOT NULL COMMENT 'Ej: SALARIO, CARGO, AREA, ESTADO',
  `campo_modificado` VARCHAR(60) NOT NULL,
  `valor_anterior` TEXT,
  `valor_nuevo` TEXT,
  `observacion` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  PRIMARY KEY (`id_historial`),
  INDEX `idx_historial_contrato` (`id_contrato`),
  INDEX `idx_historial_empleado` (`id_empleado`),
  INDEX `idx_historial_periodo` (`id_periodo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ============================================================
-- NOVEDADES
-- ============================================================

CREATE TABLE `NOV_Ingresos` (
  `id_ingreso` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_tipo_novedad` INT NOT NULL,
  `id_estado_novedad` INT,
  `id_estado_afiliacion` INT,
  `id_periodo` INT NOT NULL,
  `fecha_ingreso` DATE NOT NULL,
  `salario` DECIMAL(15,2),
  `codigo_asesor` VARCHAR(30),
  `observaciones` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_ingreso`),
  INDEX `idx_ingresos_contrato` (`id_contrato`),
  INDEX `idx_ingresos_novedad` (`id_tipo_novedad`),
  INDEX `idx_ingresos_estado_nov` (`id_estado_novedad`),
  INDEX `idx_ingresos_estado_afil` (`id_estado_afiliacion`),
  INDEX `idx_ingresos_periodo` (`id_periodo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_Retiros` (
  `id_retiro` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_tipo_novedad` INT NOT NULL,
  `id_tipo_retiro` INT NOT NULL,
  `id_motivo_retiro` INT NOT NULL,
  `id_estado_retiro` INT NOT NULL,
  `id_estado_pago` INT NOT NULL,
  `id_estado_paz_salvo` INT NOT NULL,
  `id_estado_novedad` INT NOT NULL,
  `id_periodo` INT NOT NULL,
  `fecha_retiro` DATE NOT NULL,
  `fecha_limite` DATE,
  `nom_novedad` VARCHAR(200),
  `nom_liquidacion` VARCHAR(200),
  `observaciones` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  `fecha_actualiza` TIMESTAMP NULL,
  `usuario_cargue` VARCHAR(60),
  PRIMARY KEY (`id_retiro`),
  INDEX `idx_retiros_contrato` (`id_contrato`),
  INDEX `idx_retiros_novedad` (`id_tipo_novedad`),
  INDEX `idx_retiros_periodo` (`id_periodo`),
  INDEX `idx_retiros_estado_nov` (`id_estado_novedad`),
  INDEX `idx_retiros_tipo` (`id_tipo_retiro`),
  INDEX `idx_retiros_estado_ret` (`id_estado_retiro`),
  INDEX `idx_retiros_pago` (`id_estado_pago`),
  INDEX `idx_retiros_paz_salvo` (`id_estado_paz_salvo`),
  INDEX `idx_retiros_motivo` (`id_motivo_retiro`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_Incapacidades` (
  `id_incapacidad` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_tipo_novedad` INT NOT NULL,
  `id_tipo_incapacidad` INT NOT NULL,
  `cod_diagnostico` VARCHAR(10),
  `id_estado_incapacidad` INT NOT NULL,
  `id_estado_novedad` INT NOT NULL,
  `id_periodo` INT NOT NULL,
  `fecha_inicial` DATE NOT NULL,
  `fecha_final` DATE NOT NULL,
  `fecha_radicado` DATE,
  `radicado` VARCHAR(50),
  `prorroga` BOOLEAN NOT NULL DEFAULT false,
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_incapacidad`),
  INDEX `idx_incapacidades_contrato` (`id_contrato`),
  INDEX `idx_incapacidades_novedad` (`id_tipo_novedad`),
  INDEX `idx_incapacidades_periodo` (`id_periodo`),
  INDEX `idx_incapacidades_diag` (`cod_diagnostico`),
  INDEX `idx_incapacidades_estado_inc` (`id_estado_incapacidad`),
  INDEX `idx_incapacidades_estado_nov` (`id_estado_novedad`),
  INDEX `idx_incapacidades_tipo` (`id_tipo_incapacidad`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_AmortizacionIncapacidades` (
  `id_amortizacion` INT NOT NULL AUTO_INCREMENT,
  `id_incapacidad` INT NOT NULL,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_periodo` INT NOT NULL,
  `fecha_pago` DATE,
  `valor_patrono` DECIMAL(15,2),
  `valor_entidad` DECIMAL(15,2),
  `valor_pago_entidad` DECIMAL(15,2),
  `nota_cruce` VARCHAR(500),
  `nota_pago` VARCHAR(500),
  `nom_liquidacion` VARCHAR(200),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_amortizacion`),
  INDEX `idx_amortizacion_incapacidad` (`id_incapacidad`),
  INDEX `idx_amortizacion_contrato` (`id_contrato`),
  INDEX `idx_amortizacion_periodo` (`id_periodo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_Licencias` (
  `id_licencia` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_tipo_novedad` INT NOT NULL,
  `id_tipo_licencia` INT NOT NULL,
  `id_estado_novedad` INT NOT NULL,
  `id_periodo` INT NOT NULL,
  `fecha_inicial` DATE NOT NULL,
  `fecha_final` DATE NOT NULL,
  `dias` SMALLINT NOT NULL,
  `observaciones` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_licencia`),
  INDEX `idx_licencias_contrato` (`id_contrato`),
  INDEX `idx_licencias_novedad` (`id_tipo_novedad`),
  INDEX `idx_licencias_periodo` (`id_periodo`),
  INDEX `idx_licencias_estado_nov` (`id_estado_novedad`),
  INDEX `idx_licencias_tipo` (`id_tipo_licencia`),
  CONSTRAINT `ck_licencias_dias` CHECK (`dias` > 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_Suspensiones` (
  `id_suspension` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_tipo_novedad` INT NOT NULL,
  `id_estado_novedad` INT NOT NULL,
  `id_periodo` INT NOT NULL,
  `fecha_inicial` DATE NOT NULL,
  `fecha_final` DATE NOT NULL,
  `dias` SMALLINT NOT NULL,
  `observaciones` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_suspension`),
  INDEX `idx_suspensiones_contrato` (`id_contrato`),
  INDEX `idx_suspensiones_novedad` (`id_tipo_novedad`),
  INDEX `idx_suspensiones_periodo` (`id_periodo`),
  INDEX `idx_suspensiones_estado_nov` (`id_estado_novedad`),
  CONSTRAINT `ck_suspensiones_dias` CHECK (`dias` > 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_Vacaciones` (
  `id_vacacion` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_tipo_novedad` INT NOT NULL,
  `id_estado_vacaciones` INT NOT NULL,
  `id_estado_novedad` INT NOT NULL,
  `id_periodo` INT NOT NULL,
  `fecha_inicial` DATE NOT NULL,
  `fecha_final` DATE NOT NULL,
  `dias_disfrutar` SMALLINT NOT NULL DEFAULT 0,
  `dias_compensar` SMALLINT NOT NULL DEFAULT 0,
  `nom_nomina` VARCHAR(200),
  `observaciones` VARCHAR(500),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  `fecha_actualiza` TIMESTAMP NULL,
  `usuario_cargue` VARCHAR(60),
  PRIMARY KEY (`id_vacacion`),
  INDEX `idx_vacaciones_contrato` (`id_contrato`),
  INDEX `idx_vacaciones_novedad` (`id_tipo_novedad`),
  INDEX `idx_vacaciones_periodo` (`id_periodo`),
  INDEX `idx_vacaciones_estado_vac` (`id_estado_vacaciones`),
  INDEX `idx_vacaciones_estado_nov` (`id_estado_novedad`),
  CONSTRAINT `ck_vacaciones_disfrutar` CHECK (`dias_disfrutar` >= 0),
  CONSTRAINT `ck_vacaciones_compensar` CHECK (`dias_compensar` >= 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_AmortizacionVacaciones` (
  `id_liquidacion` INT NOT NULL AUTO_INCREMENT,
  `id_vacacion` INT NOT NULL,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_periodo` INT NOT NULL,
  `id_estado_vacaciones` INT,
  `detalle` TEXT,
  `nom_nomina` VARCHAR(200),
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_liquidacion`),
  INDEX `idx_liqvac_vacacion` (`id_vacacion`),
  INDEX `idx_liqvac_contrato` (`id_contrato`),
  INDEX `idx_liqvac_periodo` (`id_periodo`),
  INDEX `idx_liqvac_estado` (`id_estado_vacaciones`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE `NOV_AmortizacionRetiros` (
  `id_liquidacion` INT NOT NULL AUTO_INCREMENT,
  `id_retiro` INT NOT NULL,
  `id_contrato` INT NOT NULL,
  `codigo_novedad` VARCHAR(20),
  `id_periodo` INT NOT NULL,
  `id_estado_paz_salvo` INT,
  `id_estado_pago` INT,
  `id_estado_retiro` INT,
  `nom_liquidacion` VARCHAR(200),
  `fecha_actualiza` DATE,
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_liquidacion`),
  INDEX `idx_liqret_retiro` (`id_retiro`),
  INDEX `idx_liqret_contrato` (`id_contrato`),
  INDEX `idx_liqret_periodo` (`id_periodo`),
  INDEX `idx_liqret_estado_paz` (`id_estado_paz_salvo`),
  INDEX `idx_liqret_estado_pago` (`id_estado_pago`),
  INDEX `idx_liqret_estado_ret` (`id_estado_retiro`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- NOTA: NOV_Documentos eliminada. Docs de novedades se manejan desde EMP_Documentos
-- con referencia a la novedad por modulo_novedad + id_novedad.

-- ============================================================
-- NOTAS DE CONTRATO
-- ============================================================

CREATE TABLE `CON_NotasContrato` (
  `id_nota` INT NOT NULL AUTO_INCREMENT,
  `id_contrato` INT NOT NULL,
  `id_tipo_nota` INT NOT NULL COMMENT 'CAT_Catalogos: tipo_nota',
  `nota` TEXT NOT NULL,
  `activo` BOOLEAN NOT NULL DEFAULT true,
  `id_periodo` INT NOT NULL,
  `creado_en` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `creado_por` VARCHAR(60) NOT NULL,
  `modificado_en` TIMESTAMP NULL,
  `modificado_por` VARCHAR(60),
  PRIMARY KEY (`id_nota`),
  INDEX `idx_notas_contrato` (`id_contrato`),
  INDEX `idx_notas_tipo` (`id_tipo_nota`),
  INDEX `idx_notas_periodo` (`id_periodo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ============================================================
-- AUDITORÍA
-- ============================================================

CREATE TABLE `AUD_Movimientos` (
  `id_auditoria` BIGINT NOT NULL AUTO_INCREMENT,
  `tabla_origen` VARCHAR(60) NOT NULL,
  `id_registro` BIGINT NOT NULL,
  `numero_doc` VARCHAR(20),
  `tipo_operacion` VARCHAR(20) NOT NULL,
  `campo_modificado` VARCHAR(60),
  `valor_anterior` TEXT,
  `valor_nuevo` TEXT,
  `id_periodo` INT NOT NULL,
  `fecha_operacion` TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
  `usuario_operacion` VARCHAR(60) NOT NULL,
  `ip_operacion` VARCHAR(45),
  `observacion` VARCHAR(500),
  PRIMARY KEY (`id_auditoria`),
  INDEX `idx_aud_tabla_registro` (`tabla_origen`, `id_registro`),
  INDEX `idx_aud_numero_doc` (`numero_doc`),
  INDEX `idx_aud_fecha` (`fecha_operacion`),
  INDEX `idx_aud_periodo` (`id_periodo`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

-- ============================================================
-- FOREIGN KEYS
-- ============================================================

-- CAT_Departamentos → CAT_Paises
ALTER TABLE `CAT_Departamentos` ADD CONSTRAINT `fk_dpto_pais`
  FOREIGN KEY (`id_pais`) REFERENCES `CAT_Paises` (`id_pais`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Ciudades → CAT_Departamentos
ALTER TABLE `CAT_Ciudades` ADD CONSTRAINT `fk_ciudad_dpto`
  FOREIGN KEY (`id_departamento`) REFERENCES `CAT_Departamentos` (`id_departamento`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Barrios → CAT_Ciudades
ALTER TABLE `CAT_Barrios` ADD CONSTRAINT `fk_barrio_ciudad`
  FOREIGN KEY (`id_ciudad`) REFERENCES `CAT_Ciudades` (`id_ciudad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Veredas → CAT_Ciudades
ALTER TABLE `CAT_Veredas` ADD CONSTRAINT `fk_vereda_ciudad`
  FOREIGN KEY (`id_ciudad`) REFERENCES `CAT_Ciudades` (`id_ciudad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Territorios → CAT_Ciudades
ALTER TABLE `CAT_Territorios` ADD CONSTRAINT `fk_territorio_ciudad`
  FOREIGN KEY (`id_ciudad`) REFERENCES `CAT_Ciudades` (`id_ciudad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Cargos → CAT_Areas
ALTER TABLE `CAT_Cargos` ADD CONSTRAINT `fk_cargo_area`
  FOREIGN KEY (`id_area`) REFERENCES `CAT_Areas` (`id_area`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Cargos → CAT_EstructuraFichaSeleccion
ALTER TABLE `CAT_Cargos` ADD CONSTRAINT `fk_cargo_estructura_ficha`
  FOREIGN KEY (`id_estructura_ficha`) REFERENCES `CAT_EstructuraFichaSeleccion` (`id_estructura`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Cargos → CAT_CiiuClaseRiesgos
ALTER TABLE `CAT_Cargos` ADD CONSTRAINT `fk_cargo_ciiu`
  FOREIGN KEY (`id_ciiu`) REFERENCES `CAT_CiiuClaseRiesgos` (`id_ciiu`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_Cargos → CAT_NivelesRiesgo
ALTER TABLE `CAT_Cargos` ADD CONSTRAINT `fk_cargo_nivel_riesgo`
  FOREIGN KEY (`id_nivel_riesgo`) REFERENCES `CAT_NivelesRiesgo` (`id_nivel_riesgo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Catalogos
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_tipo_doc`
  FOREIGN KEY (`id_tipo_doc`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Ciudades (nacimiento)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_ciudad_nac`
  FOREIGN KEY (`id_ciudad_nacimiento`) REFERENCES `CAT_Ciudades` (`id_ciudad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Ciudades (expedición)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_lugar_exp`
  FOREIGN KEY (`id_lugar_expedicion`) REFERENCES `CAT_Ciudades` (`id_ciudad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Catalogos (género)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_genero`
  FOREIGN KEY (`id_genero`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Catalogos (estado civil)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_estado_civil`
  FOREIGN KEY (`id_estado_civil`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Catalogos (tipo sangre)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_tipo_sangre`
  FOREIGN KEY (`id_tipo_sangre`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Catalogos (nivel educativo)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_nivel_educ`
  FOREIGN KEY (`id_nivel_educativo`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_FormasPago
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_forma_pago`
  FOREIGN KEY (`id_forma_pago`) REFERENCES `CAT_FormasPago` (`id_forma_pago`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Catalogos (tipo cuenta)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_tipo_cuenta`
  FOREIGN KEY (`id_tipo_cuenta`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Bancos
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_banco`
  FOREIGN KEY (`id_banco`) REFERENCES `CAT_Bancos` (`id_banco`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Entidades (EPS)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_eps`
  FOREIGN KEY (`id_eps`) REFERENCES `CAT_Entidades` (`id_entidad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Entidades (AFP)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_afp`
  FOREIGN KEY (`id_afp`) REFERENCES `CAT_Entidades` (`id_entidad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Entidades (ARL)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_arl`
  FOREIGN KEY (`id_arl`) REFERENCES `CAT_Entidades` (`id_entidad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Entidades (CCF)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_ccf`
  FOREIGN KEY (`id_ccf`) REFERENCES `CAT_Entidades` (`id_entidad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Entidades (Cesantías)
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_cesantias`
  FOREIGN KEY (`id_cesantias`) REFERENCES `CAT_Entidades` (`id_entidad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_EstadosEmpleado
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_estado`
  FOREIGN KEY (`id_estado_empleado`) REFERENCES `CAT_EstadosEmpleado` (`id_estado_empleado`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Empleados → CAT_Periodos
ALTER TABLE `EMP_Empleados` ADD CONSTRAINT `fk_empleado_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_DatosContacto → EMP_Empleados
ALTER TABLE `EMP_DatosContacto` ADD CONSTRAINT `fk_datoscontacto_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE CASCADE ON UPDATE CASCADE;

-- EMP_DatosContacto → CAT_Ciudades
ALTER TABLE `EMP_DatosContacto` ADD CONSTRAINT `fk_datoscontacto_ciudad`
  FOREIGN KEY (`id_ciudad_residencia`) REFERENCES `CAT_Ciudades` (`id_ciudad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_DatosFisicos → EMP_Empleados
ALTER TABLE `EMP_DatosFisicos` ADD CONSTRAINT `fk_datosfisicos_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE CASCADE ON UPDATE CASCADE;

-- EMP_Contratos → EMP_Empleados
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_TipoContrato
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_tipo`
  FOREIGN KEY (`id_tipo_contrato`) REFERENCES `CAT_TipoContrato` (`id_tipo_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_Cargos
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_cargo`
  FOREIGN KEY (`id_cargo`) REFERENCES `CAT_Cargos` (`id_cargo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_Areas
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_area`
  FOREIGN KEY (`id_area`) REFERENCES `CAT_Areas` (`id_area`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_TiposSalario
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_tipo_salario`
  FOREIGN KEY (`id_tipo_salario`) REFERENCES `CAT_TiposSalario` (`id_tipo_salario`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_TiposVinculacion
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_tipo_vinculacion`
  FOREIGN KEY (`id_tipo_vinculacion`) REFERENCES `CAT_TiposVinculacion` (`id_tipo_vinculacion`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_TiposCotizante
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_tipo_cotizante`
  FOREIGN KEY (`id_tipo_cotizante`) REFERENCES `CAT_TiposCotizante` (`id_tipo_cotizante`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_EstadosContrato
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_estado`
  FOREIGN KEY (`id_estado_contrato`) REFERENCES `CAT_EstadosContrato` (`id_estado_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_CentrosTrabajo
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_centro_trabajo`
  FOREIGN KEY (`id_centro_trabajo`) REFERENCES `CAT_CentrosTrabajo` (`id_centro_trabajo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_CentrosCostos
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_centro_costo`
  FOREIGN KEY (`id_centro_costo`) REFERENCES `CAT_CentrosCostos` (`id_centro`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_Empresas
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_empresa`
  FOREIGN KEY (`id_empresa`) REFERENCES `CAT_Empresas` (`id_empresa`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_Jornadas
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_jornada`
  FOREIGN KEY (`id_jornada`) REFERENCES `CAT_Jornadas` (`id_jornada`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Contratos → CAT_Periodos
ALTER TABLE `EMP_Contratos` ADD CONSTRAINT `fk_contratos_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Documentos → EMP_Empleados
ALTER TABLE `EMP_Documentos` ADD CONSTRAINT `fk_documentos_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_EstructuraFichaSeleccion → CAT_TiposFichaSeleccion
ALTER TABLE `CAT_EstructuraFichaSeleccion` ADD CONSTRAINT `fk_estficha_tipo`
  FOREIGN KEY (`id_tipo_ficha`) REFERENCES `CAT_TiposFichaSeleccion` (`id_tipo_ficha`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_FichasSeleccion → CAT_Cargos
ALTER TABLE `EMP_FichasSeleccion` ADD CONSTRAINT `fk_fichas_cargo`
  FOREIGN KEY (`id_cargo`) REFERENCES `CAT_Cargos` (`id_cargo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_FichasSeleccion → CAT_Catalogos (estado ficha)
ALTER TABLE `EMP_FichasSeleccion` ADD CONSTRAINT `fk_fichas_estado`
  FOREIGN KEY (`id_estado_ficha`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_EstructuraFichaSeleccion → CAT_CategoriasDocumento
ALTER TABLE `CAT_EstructuraFichaSeleccion` ADD CONSTRAINT `fk_estficha_categoria`
  FOREIGN KEY (`id_categoria_doc`) REFERENCES `CAT_CategoriasDocumento` (`id_categoria_doc`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_FichasSeleccion → EMP_Empleados
ALTER TABLE `EMP_FichasSeleccion` ADD CONSTRAINT `fk_fichas_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_FichasSeleccion → CAT_TiposFichaSeleccion
ALTER TABLE `EMP_FichasSeleccion` ADD CONSTRAINT `fk_fichas_tipo`
  FOREIGN KEY (`id_tipo_ficha`) REFERENCES `CAT_TiposFichaSeleccion` (`id_tipo_ficha`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_FichasSeleccion → CAT_Areas
ALTER TABLE `EMP_FichasSeleccion` ADD CONSTRAINT `fk_fichas_area`
  FOREIGN KEY (`id_area`) REFERENCES `CAT_Areas` (`id_area`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_FichasSeleccion → CAT_CentrosTrabajo
ALTER TABLE `EMP_FichasSeleccion` ADD CONSTRAINT `fk_fichas_centro`
  FOREIGN KEY (`id_centro_trabajo`) REFERENCES `CAT_CentrosTrabajo` (`id_centro_trabajo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_DocumentosFicha → EMP_FichasSeleccion
ALTER TABLE `EMP_DocumentosFicha` ADD CONSTRAINT `fk_docficha_ficha`
  FOREIGN KEY (`id_ficha`) REFERENCES `EMP_FichasSeleccion` (`id_ficha`)
  ON DELETE CASCADE ON UPDATE CASCADE;

-- EMP_DocumentosFicha → CAT_EstructuraFichaSeleccion
ALTER TABLE `EMP_DocumentosFicha` ADD CONSTRAINT `fk_docficha_estructura`
  FOREIGN KEY (`id_estructura`) REFERENCES `CAT_EstructuraFichaSeleccion` (`id_estructura`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Carpetas → EMP_Empleados
ALTER TABLE `EMP_Carpetas` ADD CONSTRAINT `fk_carpetas_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE CASCADE ON UPDATE CASCADE;

-- EMP_Carpetas → CAT_EstructuraCarpetas
ALTER TABLE `EMP_Carpetas` ADD CONSTRAINT `fk_carpetas_estructura`
  FOREIGN KEY (`id_estructura`) REFERENCES `CAT_EstructuraCarpetas` (`id_estructura`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Documentos → EMP_Carpetas
ALTER TABLE `EMP_Documentos` ADD CONSTRAINT `fk_documentos_carpeta`
  FOREIGN KEY (`id_carpeta`) REFERENCES `EMP_Carpetas` (`id_carpeta`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Documentos → CAT_CategoriasDocumento
ALTER TABLE `EMP_Documentos` ADD CONSTRAINT `fk_documentos_categoria`
  FOREIGN KEY (`id_categoria_doc`) REFERENCES `CAT_CategoriasDocumento` (`id_categoria_doc`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_Documentos → CAT_Periodos
ALTER TABLE `EMP_Documentos` ADD CONSTRAINT `fk_documentos_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_HistorialContratos → EMP_Contratos
ALTER TABLE `EMP_HistorialContratos` ADD CONSTRAINT `fk_historial_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_HistorialContratos → EMP_Empleados
ALTER TABLE `EMP_HistorialContratos` ADD CONSTRAINT `fk_historial_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- EMP_HistorialContratos → CAT_Periodos
ALTER TABLE `EMP_HistorialContratos` ADD CONSTRAINT `fk_historial_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Ingresos → EMP_Contratos
ALTER TABLE `NOV_Ingresos` ADD CONSTRAINT `fk_ingresos_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Ingresos → CAT_TiposNovedad
ALTER TABLE `NOV_Ingresos` ADD CONSTRAINT `fk_ingresos_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Ingresos → CAT_Catalogos (estado novedad)
ALTER TABLE `NOV_Ingresos` ADD CONSTRAINT `fk_ingresos_estado_nov`
  FOREIGN KEY (`id_estado_novedad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Ingresos → CAT_EstadosAfiliacion
ALTER TABLE `NOV_Ingresos` ADD CONSTRAINT `fk_ingresos_estado_afil`
  FOREIGN KEY (`id_estado_afiliacion`) REFERENCES `CAT_EstadosAfiliacion` (`id_estado_afiliacion`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Ingresos → CAT_Periodos
ALTER TABLE `NOV_Ingresos` ADD CONSTRAINT `fk_ingresos_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Retiros → EMP_Contratos
ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Retiros → CAT_TiposNovedad
ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Retiros → CAT_Catalogos (FK múltiples)
ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_tipo`
  FOREIGN KEY (`id_tipo_retiro`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_estado_retiro`
  FOREIGN KEY (`id_estado_retiro`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_estado_pago`
  FOREIGN KEY (`id_estado_pago`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_paz_salvo`
  FOREIGN KEY (`id_estado_paz_salvo`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_estado_novedad`
  FOREIGN KEY (`id_estado_novedad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_motivo`
  FOREIGN KEY (`id_motivo_retiro`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Retiros → CAT_Periodos
ALTER TABLE `NOV_Retiros` ADD CONSTRAINT `fk_retiros_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → EMP_Contratos
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → CAT_TiposNovedad
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → CAT_Catalogos (tipo incapacidad)
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_tipo`
  FOREIGN KEY (`id_tipo_incapacidad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → CAT_Diagnosticos
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_diag`
  FOREIGN KEY (`cod_diagnostico`) REFERENCES `CAT_Diagnosticos` (`cod_diagnostico`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → CAT_Catalogos (estado incapacidad)
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_estado_inc`
  FOREIGN KEY (`id_estado_incapacidad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → CAT_Catalogos (estado novedad)
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_estado_nov`
  FOREIGN KEY (`id_estado_novedad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Incapacidades → CAT_Periodos
ALTER TABLE `NOV_Incapacidades` ADD CONSTRAINT `fk_incapacidades_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionIncapacidades → NOV_Incapacidades
ALTER TABLE `NOV_AmortizacionIncapacidades` ADD CONSTRAINT `fk_amort_incapacidad`
  FOREIGN KEY (`id_incapacidad`) REFERENCES `NOV_Incapacidades` (`id_incapacidad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionIncapacidades → EMP_Contratos
ALTER TABLE `NOV_AmortizacionIncapacidades` ADD CONSTRAINT `fk_amort_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionIncapacidades → CAT_Periodos
ALTER TABLE `NOV_AmortizacionIncapacidades` ADD CONSTRAINT `fk_amort_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Licencias → EMP_Contratos
ALTER TABLE `NOV_Licencias` ADD CONSTRAINT `fk_licencias_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Licencias → CAT_TiposNovedad
ALTER TABLE `NOV_Licencias` ADD CONSTRAINT `fk_licencias_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Licencias → CAT_Catalogos (tipo licencia)
ALTER TABLE `NOV_Licencias` ADD CONSTRAINT `fk_licencias_tipo`
  FOREIGN KEY (`id_tipo_licencia`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Licencias → CAT_Catalogos (estado novedad)
ALTER TABLE `NOV_Licencias` ADD CONSTRAINT `fk_licencias_estado_nov`
  FOREIGN KEY (`id_estado_novedad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Licencias → CAT_Periodos
ALTER TABLE `NOV_Licencias` ADD CONSTRAINT `fk_licencias_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Suspensiones → EMP_Contratos
ALTER TABLE `NOV_Suspensiones` ADD CONSTRAINT `fk_suspensiones_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Suspensiones → CAT_TiposNovedad
ALTER TABLE `NOV_Suspensiones` ADD CONSTRAINT `fk_suspensiones_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Suspensiones → CAT_Catalogos (estado novedad)
ALTER TABLE `NOV_Suspensiones` ADD CONSTRAINT `fk_suspensiones_estado_nov`
  FOREIGN KEY (`id_estado_novedad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Suspensiones → CAT_Periodos
ALTER TABLE `NOV_Suspensiones` ADD CONSTRAINT `fk_suspensiones_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Vacaciones → EMP_Contratos
ALTER TABLE `NOV_Vacaciones` ADD CONSTRAINT `fk_vacaciones_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Vacaciones → CAT_TiposNovedad
ALTER TABLE `NOV_Vacaciones` ADD CONSTRAINT `fk_vacaciones_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Vacaciones → CAT_Catalogos (estado vacaciones)
ALTER TABLE `NOV_Vacaciones` ADD CONSTRAINT `fk_vacaciones_estado_vac`
  FOREIGN KEY (`id_estado_vacaciones`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Vacaciones → CAT_Catalogos (estado novedad)
ALTER TABLE `NOV_Vacaciones` ADD CONSTRAINT `fk_vacaciones_estado_nov`
  FOREIGN KEY (`id_estado_novedad`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_Vacaciones → CAT_Periodos
ALTER TABLE `NOV_Vacaciones` ADD CONSTRAINT `fk_vacaciones_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionVacaciones → NOV_Vacaciones
ALTER TABLE `NOV_AmortizacionVacaciones` ADD CONSTRAINT `fk_liqvac_vacacion`
  FOREIGN KEY (`id_vacacion`) REFERENCES `NOV_Vacaciones` (`id_vacacion`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionVacaciones → EMP_Contratos
ALTER TABLE `NOV_AmortizacionVacaciones` ADD CONSTRAINT `fk_liqvac_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionVacaciones → CAT_Periodos
ALTER TABLE `NOV_AmortizacionVacaciones` ADD CONSTRAINT `fk_liqvac_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionVacaciones → CAT_Catalogos (estado vacaciones)
ALTER TABLE `NOV_AmortizacionVacaciones` ADD CONSTRAINT `fk_liqvac_estado`
  FOREIGN KEY (`id_estado_vacaciones`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CON_NotasContrato → EMP_Contratos
ALTER TABLE `CON_NotasContrato` ADD CONSTRAINT `fk_notas_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CON_NotasContrato → CAT_Catalogos (tipo nota)
ALTER TABLE `CON_NotasContrato` ADD CONSTRAINT `fk_notas_tipo`
  FOREIGN KEY (`id_tipo_nota`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CON_NotasContrato → CAT_Periodos
ALTER TABLE `CON_NotasContrato` ADD CONSTRAINT `fk_notas_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_EstructuraCarpetas → auto-referencia (id_padre)
ALTER TABLE `CAT_EstructuraCarpetas` ADD CONSTRAINT `fk_estcarpetas_padre`
  FOREIGN KEY (`id_padre`) REFERENCES `CAT_EstructuraCarpetas` (`id_estructura`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- CAT_CategoriasDocumento → CAT_TiposNovedad
ALTER TABLE `CAT_CategoriasDocumento` ADD CONSTRAINT `fk_catdoc_tipo_novedad`
  FOREIGN KEY (`id_tipo_novedad`) REFERENCES `CAT_TiposNovedad` (`id_tipo_novedad`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionRetiros → NOV_Retiros
ALTER TABLE `NOV_AmortizacionRetiros` ADD CONSTRAINT `fk_liqret_retiro`
  FOREIGN KEY (`id_retiro`) REFERENCES `NOV_Retiros` (`id_retiro`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionRetiros → EMP_Contratos
ALTER TABLE `NOV_AmortizacionRetiros` ADD CONSTRAINT `fk_liqret_contrato`
  FOREIGN KEY (`id_contrato`) REFERENCES `EMP_Contratos` (`id_contrato`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionRetiros → CAT_Periodos
ALTER TABLE `NOV_AmortizacionRetiros` ADD CONSTRAINT `fk_liqret_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionRetiros → CAT_Catalogos (estado paz salvo)
ALTER TABLE `NOV_AmortizacionRetiros` ADD CONSTRAINT `fk_liqret_estado_paz`
  FOREIGN KEY (`id_estado_paz_salvo`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionRetiros → CAT_Catalogos (estado pago)
ALTER TABLE `NOV_AmortizacionRetiros` ADD CONSTRAINT `fk_liqret_estado_pago`
  FOREIGN KEY (`id_estado_pago`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- NOV_AmortizacionRetiros → CAT_Catalogos (estado retiro)
ALTER TABLE `NOV_AmortizacionRetiros` ADD CONSTRAINT `fk_liqret_estado_ret`
  FOREIGN KEY (`id_estado_retiro`) REFERENCES `CAT_Catalogos` (`id_catalogo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- AUD_Movimientos → CAT_Periodos
ALTER TABLE `AUD_Movimientos` ADD CONSTRAINT `fk_aud_periodo`
  FOREIGN KEY (`id_periodo`) REFERENCES `CAT_Periodos` (`id_periodo`)
  ON DELETE RESTRICT ON UPDATE CASCADE;

-- ============================================================
-- TABLAS DE SEGURIDAD Y PERMISOS (MODELO PROPIO)
-- ============================================================
-- Basado en: rrhh/requirements/MODELO_PERMISOS.md
-- Esquema: CAT_Cargos → SEG_CargoPerfil → SEG_Perfiles → SEG_PerfilPermiso → SEG_Permisos
--          SEG_Usuarios → SEG_UsuarioPerfil → SEG_Perfiles (perfiles extra)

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

-- ============================================================
-- FOREIGN KEYS TABLAS DE SEGURIDAD
-- ============================================================

-- SEG_Usuarios → EMP_Empleados
ALTER TABLE `SEG_Usuarios` ADD CONSTRAINT `fk_usuarios_empleado`
  FOREIGN KEY (`id_empleado`) REFERENCES `EMP_Empleados` (`id_empleado`)
  ON DELETE RESTRICT ON UPDATE CASCADE;
