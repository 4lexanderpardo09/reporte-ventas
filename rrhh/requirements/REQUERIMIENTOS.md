# RRHH — Levantamiento de Requerimientos Funcionales y No Funcionales

Basado en análisis del sistema VBA original (TH_CONTROL + 8 BDs .accdb) y BD MySQL migrada.

---

## 1. MÓDULO DE SEGURIDAD Y ACCESO

### Login de Usuario
- Inicio de sesión con usuario y contraseña
- Validación contra tabla de usuarios
- Roles/perfiles de usuario (Administrador, Operador, Consulta)
- Permisos por módulo (quién puede crear, modificar, eliminar en cada módulo)

### Gestion de Sesion
- Inicio de sesion con usuario y contrasena
- Cambio de contrasena
- Validacion contra tabla de usuarios
- Roles/perfiles de usuario (Administrador, Operador, Consulta)
- Permisos por modulo (quien puede crear, modificar, eliminar en cada modulo)
- Cierre de sesion manual
- Tiempo de inactividad configurable (logout automatico)
- Registro de usuario activo para auditoria

### Gestion de Usuarios (Admin)
- ⏳ Pendiente de definir con el equipo (Usuarios, Perfiles, Permisos)
- Almacenados en tabla `Usuarios` (pendiente crear)
- Permisos en tabla `Perfiles_Permisos` (pendiente crear)

---

## 2. MÓDULO DE EMPLEADOS

### 2.1 Ficha Principal — Registro de Empleado (CRUD completo)

#### 2.1.0 Flujo de Registro (wizard)
El registro de empleado sigue un flujo paso a paso:
1. **Paso 1 - Básicos**: tipo/número documento, nombres, apellidos, fechas, datos personales
2. **Paso 2 - Contacto**: dirección, teléfonos, email, emergencia
3. **Paso 3 - Físicos**: estatura, peso, tallas
4. **Paso 4 - Afiliación**: EPS, AFP, ARL, CCF, Cesantías
5. **Paso 5 - Pago**: forma pago, banco, cuenta
6. **Guardar**: los datos se guardan primero en registro temporal (TB_TempReg)
7. **Consolidar**: un paso separado mueve los datos temporales a las tablas reales definitivas

**Opción web recomendada:** Reemplazar wizard por formulario único con pestañas, guardar directo a tablas reales. El TempReg solo si se necesita flujo de aprobación.

#### 2.1.1 Datos Personales — Tabla `EMP_Empleados` (BD actual)
| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `numero_doc` | VARCHAR(20) | Sí | UNIQUE |
| `id_tipo_doc` | INT | No | → CAT_Catalogos (TIPO_DOC) |
| `primer_nombre` | VARCHAR(60) | Sí | |
| `segundo_nombre` | VARCHAR(60) | No | |
| `primer_apellido` | VARCHAR(60) | Sí | |
| `segundo_apellido` | VARCHAR(60) | No | |
| `fecha_nacimiento` | DATE | No | |
| `id_ciudad_nacimiento` | INT | No | → CAT_Ciudades |
| `fecha_expedicion` | DATE | No | |
| `id_lugar_expedicion` | INT | No | → CAT_Ciudades |
| `id_genero` | INT | No | → CAT_Catalogos (GENERO) |
| `id_estado_civil` | INT | No | → CAT_Catalogos (ESTADO_CIVIL) |
| `id_tipo_sangre` | INT | No | → CAT_Catalogos (TIPO_SANGRE) |
| `id_nivel_educativo` | INT | No | → CAT_Catalogos (NIVEL_EDUCATIVO) |
| `estrato` | TINYINT | No | Rango 1-6 |
| `numero_hijos` | SMALLINT | No | >= 0, default 0 |
| `notas` | TEXT | No | Observaciones |

**Reglas:**
- Tipo doc + Número doc = único en el sistema
- Si tipo doc = CEDULA CIUDADANIA, validar formato numérico de 8-10 dígitos
- Fecha expedición no puede ser anterior a fecha nacimiento

#### 2.1.2 Datos Físicos — Tabla `EMP_DatosFisicos`
| Columna MySQL | Tipo | FK |
|---------------|------|-----|
| `id_empleado` | INT | → EMP_Empleados (UNIQUE) |
| `estatura_mts` | DECIMAL(4,2) | |
| `peso_kg` | DECIMAL(5,2) | |
| `talla_calzado` | INT | |
| `talla_camisa` | VARCHAR(5) | |
| `talla_pantalon` | VARCHAR(5) | |

#### 2.1.3 Datos de Contacto — Tabla `EMP_DatosContacto`
| Columna MySQL | Tipo | FK |
|---------------|------|-----|
| `id_empleado` | INT | → EMP_Empleados (UNIQUE) |
| `direccion_residencia` | VARCHAR(200) | |
| `barrio_residencia` | VARCHAR(100) | |
| `id_ciudad_residencia` | INT | → CAT_Ciudades |
| `codigo_postal` | VARCHAR(10) | |
| `telefono_1` | VARCHAR(20) | |
| `telefono_2` | VARCHAR(20) | |
| `movil` | VARCHAR(20) | |
| `email` | VARCHAR(100) | |
| `nombre_contacto_emer` | VARCHAR(100) | Contacto emergencia |
| `parentezco_contacto` | VARCHAR(50) | |
| `telefono_contacto_emer` | VARCHAR(20) | |
| `num_doc_contacto` | VARCHAR(20) | |

#### 2.1.4 Afiliación a Seguridad Social — Columnas en `EMP_Empleados`
| Columna MySQL | FK |
|---------------|-----|
| `id_eps` | → CAT_Entidades (tipo_entidad='EPS') |
| `id_afp` | → CAT_Entidades (tipo_entidad='AFP') |
| `id_arl` | → CAT_Entidades (tipo_entidad='ARL') |
| `id_ccf` | → CAT_Entidades (tipo_entidad='CCF') |
| `id_cesantias` | → CAT_Entidades (tipo_entidad='CESANTIAS') |

#### 2.1.5 Datos de Pago — Columnas en `EMP_Empleados`
| Columna MySQL | FK |
|---------------|-----|
| `id_forma_pago` | → CAT_FormasPago |
| `id_banco` | → CAT_Bancos |
| `id_tipo_cuenta` | → CAT_Catalogos (TIPO_CUENTA) |
| `numero_cuenta` | VARCHAR(30) |

#### 2.1.6 Estado — Columna en `EMP_Empleados`
| Columna MySQL | FK |
|---------------|-----|
| `id_estado_empleado` | → CAT_EstadosEmpleado |
| `id_periodo` | → CAT_Periodos |

#### 2.1.7 Imagen / Foto
- Foto del empleado (formato JPG/PNG, max 2MB)
- Almacenada como referencia a archivo (ruta) o BLOB en BD

#### 2.1.8 Estado del Empleado
| Estado | Significado |
|--------|-------------|
| ACTIVO | Empleado actual, con contrato vigente |
| RETIRADO | Empleado que ya no trabaja en la empresa |
| HISTORICO | Empleado del sistema anterior (migrado desde novedades sin datos completos) |

### 2.2 Ficha del Empleado (Vista Consolidada)

Pantalla única que consolida toda la información del empleado en pestañas:

| Pestaña | Contenido |
|---------|-----------|
| Básicos | Datos personales + físicos (solo lectura después de creado) |
| Contacto | Dirección, teléfonos, email, emergencia |
| Contrato | Contrato actual + historial de contratos |
| Afiliación | EPS, AFP, ARL, CCF, Cesantías |
| Pago | Forma de pago, datos bancarios |
| Documentos | Árbol de carpetas + documentos |
| Novedades | Lista de TODAS las novedades del empleado (ingresos, vacaciones, incapacidades, etc.) |
| Fichas Selección | Fichas de selección asociadas |
| Auditoría | Historial de cambios del empleado |

**Reglas de navegación:**
- Búsqueda rápida por cédula o nombre (autocompletar)
- Doble clic en listado → abre ficha completa
- Desde ficha se puede ir a crear nueva novedad para ese empleado

### 2.3 Documentos por Empleado

#### 2.3.1 Estructura de Carpetas

**CAT_EstructuraCarpetas** (plantilla):
| Columna | Tipo | FK |
|---------|------|-----|
| `id_estructura` | INT PK | |
| `nombre_carpeta` | VARCHAR(100) | |
| `ruta_base` | VARCHAR(300) | |

**EMP_Carpetas** (por empleado):
| Columna | Tipo | FK |
|---------|------|-----|
| `id_carpeta` | INT PK | |
| `id_empleado` | INT | → EMP_Empleados |
| `id_estructura` | INT | → CAT_EstructuraCarpetas |
| `nombre_carpeta` | VARCHAR(100) | |
- Plantilla de árbol de carpetas configurable (CAT_EstructuraCarpetas)
- Al crear empleado, se genera árbol de carpetas basado en plantilla
- Carpetas personalizables por empleado (cambiar nombre, agregar subcarpetas)

#### 2.3.2 Gestión de Documentos
\
**Filtro de documentos (explorador de archivos):**\
- Vista de documentos en arbol de carpetas (navegacion jerarquica)\
- Filtro en tiempo real por nombre de archivo (mientras se escribe)\
- Filtro por categoria de documento (DOC_RETIRO, LIQ_CONTRATO, etc.)\
- Filtro por tipo de archivo (PDF, imagen, DOC, XLS)\
- Filtro por rango de fechas de carga\
- Vista combinada: carpeta seleccionada + filtro activo\
- Doble click en archivo → abrir/visualizar\
- Click derecho → menu contextual (Abrir, Descargar, Eliminar, Ver detalles)
| Acción | Descripción |
|--------|-------------|
| Subir | Arrastrar o seleccionar archivo, se ubica en carpeta seleccionada |
| Visualizar | Abrir PDF/imagen en visor interno |
| Descargar | Descargar archivo original |
| Eliminar | Eliminar documento (confirmación requerida) |
| Clasificar | Asignar categoría de documento (DOC_RETIRO, LIQ_CONTRATO, etc.) |

**Formatos soportados:** PDF, JPG, PNG, DOC, DOCX, XLS, XLSX

### 2.4 Fichas de Selección (Reclutamiento)

#### 2.4.1 Tipos de Ficha
| Tipo | Uso |
|------|-----|
| INICIAL | Proceso de selección para nuevo ingreso o re-ingreso |
| ~~PROMOCION~~ | Eliminado — se maneja en HistorialContratos |
| ~~TRASLADO~~ | Eliminado — se maneja en HistorialContratos |

#### 2.4.2 Estructura de Ficha
**Nota:** Promociones y traslados van a EMP_HistorialContratos (tipo_cambio), no a fichas.
- Configurable por tipo de ficha (qué documentos se requieren)
- Cada documento requerido puede ser obligatorio u opcional
- Orden de presentación configurable

#### 2.4.3 Flujo de Selección

**Flujo real:**
1. Se crea empleado (datos basicos)
2. Se crea contrato → se asigna cargo (EMP_Contratos.id_cargo)
3. Automaticamente: sistema lee CAT_Cargos.id_estructura_ficha → genera ficha de seleccion
4. Promociones y traslados se registran en EMP_HistorialContratos, no en fichas
1. Crear ficha → seleccionar empleado + tipo

**EMP_DocumentosFicha** (documentos por ficha):
| Columna | Tipo | FK |
|---------|------|-----|
| `id_documento_ficha` | INT PK | |
| `id_ficha` | INT | → EMP_FichasSeleccion |
| `id_estructura` | INT | → CAT_EstructuraFichaSeleccion |
| `nombre_archivo` | VARCHAR(200) | |
| `ruta_archivo` | VARCHAR(500) | |
2. Sistema presenta lista de documentos requeridos
3. Operador carga cada documento
4. Ficha puede estar en estado: PENDIENTE, EN PROCESO, COMPLETO
5. Ficha completada = todos los documentos obligatorios cargados

### 2.5 Listado General de Empleados

**Vista principal del módulo:**
- Tabla paginada con: documento, nombre completo, tipo doc, cargo, empresa, centro trabajo, estado
- Filtros: por cédula, nombre, estado, empresa, cargo, área
- Ordenamiento por cualquier columna
- Exportar listado a Excel
- Acciones: Nuevo, Editar, Ver ficha, Eliminar (soft delete)

---

## 3. MÓDULO DE CONTRATOS

### 3.1 Registro de Contrato — Tabla `EMP_Contratos` (BD actual)

| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_empleado` | INT | Sí | → EMP_Empleados |
| `numero_contrato` | VARCHAR(30) | Sí | UNIQUE |
| `id_tipo_contrato` | INT | Sí | → CAT_TipoContrato |
| `id_cargo` | INT | Sí | → CAT_Cargos |
| `id_area` | INT | Sí | → CAT_Areas |
| `id_centro_trabajo` | INT | No | → CAT_CentrosTrabajo |
| `id_empresa` | INT | No | → CAT_Empresas |
| `fecha_ingreso` | DATE | Sí | |
| `fecha_retiro` | DATE | No | |
| `indefinido` | BOOLEAN | No | Si true, no requiere vencimiento |
| `fecha_vencimiento` | DATE | No | |
| `salario_base` | DECIMAL(15,2) | Sí | |
| `id_tipo_salario` | INT | No | → CAT_TiposSalario |
| `id_tipo_vinculacion` | INT | No | → CAT_TiposVinculacion |
| `id_tipo_cotizante` | INT | No | → CAT_TiposCotizante |
| `id_jornada` | INT | No | → CAT_Jornadas |
| `auxilio_transporte` | BOOLEAN | No | Default false |
| `dias_vacaciones` | SMALLINT | No | Default 15 |
| `id_estado_contrato` | INT | No | → CAT_EstadosContrato |
| `vigente` | BOOLEAN | Sí | Default true. Solo 1 vigente/empleado |
| `id_periodo` | INT | Sí | → CAT_Periodos |

**Reglas de negocio:**
- Un empleado puede tener SOLO UN contrato vigente a la vez
- Para crear un nuevo contrato, el anterior debe estar TERMINADO (vigente=false, fecha_retiro asignada)
- Si se crea un nuevo contrato vigente, el anterior pasa a vigente=false
- Contrato indefinido: no requiere fecha de vencimiento
- Contrato término fijo: fecha vencimiento obligatoria
- Al cambiar estado a TERMINADO, fecha retiro obligatoria
- Si hay contrato próximo a vencer (15 días), mostrar alerta

#### Estados del Contrato
| Estado | Significado |
|--------|-------------|
| ACTIVO | Contrato vigente y en ejecución |
| VENCIDO | Fecha de vencimiento superada |
| TERMINADO | Contrato finalizado antes de vencimiento |
| SUSPENDIDO | Contrato suspendido temporalmente |

### 3.2 Historial de Contratos — Tabla `EMP_HistorialContratos`
| Columna | Tipo | FK |
|---------|------|-----|
| `id_historial` | INT | PK |
| `id_contrato` | INT | → EMP_Contratos |
| `id_empleado` | INT | → EMP_Empleados |
| `tipo_cambio` | VARCHAR(60) | SALARIO, CARGO, AREA, ESTADO |
| `campo_modificado` | VARCHAR(60) | |
| `valor_anterior` | TEXT | |
| `valor_nuevo` | TEXT | |
| `creado_por` | VARCHAR(60) | |

Registro automático de cambios sobre el contrato:
- **Eventos capturados**: cambio de salario, cargo, área, estado, fecha retiro, tipo contrato
- **Datos registrados**: campo modificado, valor anterior, valor nuevo, usuario, fecha, observación
- **Consulta**: tabla cronológica desde la ficha del contrato
- **Visualización**: quién cambió qué y cuándo

### 3.3 Notas de Contrato — Tabla `CON_NotasContrato`
| Columna | Tipo | FK |
|---------|------|-----|
| `id_nota` | INT | PK |
| `id_contrato` | INT | → EMP_Contratos |
| `id_tipo_nota` | INT | → CAT_Catalogos |
| `nota` | TEXT | |
| `activo` | BOOLEAN | |
| `creado_por` | VARCHAR(60) | |

### 3.4 Listado de Contratos
- Tabla con: empleado, número contrato, tipo, cargo, empresa, fechas, salario, estado
- Filtros: por empleado, tipo, estado, empresa, fechas
- Ordenamiento por columnas
- Alerta visual de contratos próximos a vencer

---

## 4. MÓDULO DE NOVEDADES

### 4.1 Ingresos — Tabla `NOV_Ingresos` (BD actual)
| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_ingreso` | INT | PK | Auto-increment |
| `id_contrato` | INT | Sí | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | No | Formato ING_00001 |
| `id_tipo_novedad` | INT | Sí | → CAT_TiposNovedad |
| `id_estado_novedad` | INT | No | → CAT_Catalogos |
| `id_estado_afiliacion` | INT | No | → CAT_EstadosAfiliacion |
| `id_periodo` | INT | Sí | → CAT_Periodos |
| `fecha_ingreso` | DATE | Sí | |
| `salario` | DECIMAL(15,2) | No | |
| `codigo_asesor` | VARCHAR(30) | No | |
| `observaciones` | VARCHAR(500) | No | |
| `creado_en` | TIMESTAMP | Auto | |
| `creado_por` | VARCHAR(60) | Sí | |
| `modificado_en` | TIMESTAMP | No | |
| `modificado_por` | VARCHAR(60) | No | |

**Reglas:**
- `codigo_novedad` auto-generado secuencial
- `id_estado_afiliacion` default PENDIENTE
- FK a EMP_Contratos (no directo a empleado)

### 4.2 Vacaciones — Tabla `NOV_Vacaciones` (BD actual)

| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_vacacion` | INT | PK | Auto-increment |
| `id_contrato` | INT | Sí | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | No | Formato VAC_00001 |
| `id_tipo_novedad` | INT | Sí | → CAT_TiposNovedad |
| `id_estado_vacaciones` | INT | Sí | → CAT_Catalogos (ESTADO_VACACIONES) |
| `id_estado_novedad` | INT | Sí | → CAT_Catalogos |
| `id_periodo` | INT | Sí | → CAT_Periodos |
| `fecha_inicial` | DATE | Sí | |
| `fecha_final` | DATE | Sí | Se calcula: inicial + dias_disfrutar - 1 |
| `dias_disfrutar` | SMALLINT | Sí | > 0 |
| `dias_compensar` | SMALLINT | Sí | >= 0 |
| `nom_nomina` | VARCHAR(200) | No | |
| `observaciones` | VARCHAR(500) | No | |
| `creado_en` | TIMESTAMP | Auto | |
| `creado_por` | VARCHAR(60) | Sí | |

#### Amortización — Tabla `NOV_AmortizacionVacaciones`
| Columna MySQL | Tipo | FK |
|---------------|------|-----|
| `id_liquidacion` | INT | PK |
| `id_vacacion` | INT | → NOV_Vacaciones |
| `id_contrato` | INT | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | |
| `fecha_pago` | DATE | |
| `valor_patrono` | DECIMAL(15,2) | |
| `valor_entidad` | DECIMAL(15,2) | |
| `valor_pago_entidad` | DECIMAL(15,2) | |
| `nota_cruce` | VARCHAR(500) | |
| `nota_pago` | VARCHAR(500) | |
| `nom_liquidacion` | VARCHAR(200) | |
| `id_estado_vacaciones` | INT | → CAT_Catalogos |
| `detalle` | TEXT | |
| `nom_nomina` | VARCHAR(200) | |

**Regla:** No solapar vacaciones del mismo empleado en las mismas fechas.

### 4.3 Incapacidades — Tabla `NOV_Incapacidades` (BD actual)

| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_incapacidad` | INT | PK | Auto-increment |
| `id_contrato` | INT | Sí | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | No | Formato INC_00001 |
| `id_tipo_novedad` | INT | Sí | → CAT_TiposNovedad |
| `id_tipo_incapacidad` | INT | Sí | → CAT_Catalogos (TIPO_INCAPACIDAD) |
| `cod_diagnostico` | VARCHAR(10) | No | → CAT_Diagnosticos (CIE-10) |
| `id_estado_incapacidad` | INT | Sí | → CAT_Catalogos |
| `id_estado_novedad` | INT | Sí | → CAT_Catalogos |
| `id_periodo` | INT | Sí | → CAT_Periodos |
| `fecha_inicial` | DATE | Sí | |
| `fecha_final` | DATE | Sí | |
| `fecha_radicado` | DATE | No | |
| `radicado` | VARCHAR(50) | No | |
| `prorroga` | BOOLEAN | No | Default false |

#### Amortización — Tabla `NOV_AmortizacionIncapacidades`
| Columna MySQL | Tipo | FK |
|---------------|------|-----|
| `id_amortizacion` | INT | PK |
| `id_incapacidad` | INT | → NOV_Incapacidades |
| `id_contrato` | INT | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | |
| `fecha_pago` | DATE | |
| `valor_patrono` | DECIMAL(15,2) | |
| `valor_entidad` | DECIMAL(15,2) | |
| `valor_pago_entidad` | DECIMAL(15,2) | |
| `nota_cruce` | VARCHAR(500) | |
| `nota_pago` | VARCHAR(500) | |
| `nom_liquidacion` | VARCHAR(200) | |

**Regla:** Suma amortizaciones ≤ valor total incapacidad.

### 4.4 Licencias — Tabla `NOV_Licencias`

| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_licencia` | INT | PK | Auto-increment |
| `id_contrato` | INT | Sí | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | No | LIC_00001 |
| `id_tipo_novedad` | INT | Sí | → CAT_TiposNovedad |
| `id_tipo_licencia` | INT | Sí | → CAT_Catalogos (TIPO_LICENCIA) |
| `id_estado_novedad` | INT | Sí | → CAT_Catalogos |
| `id_periodo` | INT | Sí | → CAT_Periodos |
| `fecha_inicial` | DATE | Sí | |
| `fecha_final` | DATE | Sí | |
| `dias` | SMALLINT | Sí | CHECK > 0 |
| `observaciones` | VARCHAR(500) | No | |

### 4.5 Suspensiones — Tabla `NOV_Suspensiones`

| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_suspension` | INT | PK | Auto-increment |
| `id_contrato` | INT | Sí | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | No | SUS_00001 |
| `id_tipo_novedad` | INT | Sí | → CAT_TiposNovedad |
| `id_estado_novedad` | INT | Sí | → CAT_Catalogos |
| `id_periodo` | INT | Sí | → CAT_Periodos |
| `fecha_inicial` | DATE | Sí | |
| `fecha_final` | DATE | Sí | |
| `dias` | SMALLINT | Sí | CHECK > 0 |
| `observaciones` | VARCHAR(500) | No | |

### 4.6 Retiros — Tabla `NOV_Retiros` (BD actual)

| Columna MySQL | Tipo | Obligatorio | FK |
|---------------|------|-------------|-----|
| `id_retiro` | INT | PK | Auto-increment |
| `id_contrato` | INT | Sí | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | No | RET_00001 |
| `id_tipo_novedad` | INT | Sí | → CAT_TiposNovedad |
| `id_tipo_retiro` | INT | Sí | → CAT_Catalogos (TIPO_RETIRO) |
| `id_motivo_retiro` | INT | Sí | → CAT_Catalogos |
| `id_estado_retiro` | INT | Sí | → CAT_Catalogos (ESTADO_RETIRO) |
| `id_estado_pago` | INT | Sí | → CAT_Catalogos (ESTADO_PAGO_RETIRO) |
| `id_estado_paz_salvo` | INT | Sí | → CAT_Catalogos (ESTADO_PAZ_SALVO) |
| `id_estado_novedad` | INT | Sí | → CAT_Catalogos |
| `id_periodo` | INT | Sí | → CAT_Periodos |
| `fecha_retiro` | DATE | Sí | |
| `fecha_limite` | DATE | No | |
| `nom_novedad` | VARCHAR(200) | No | |
| `nom_liquidacion` | VARCHAR(200) | No | |
| `observaciones` | VARCHAR(500) | No | |

#### Amortización — Tabla `NOV_AmortizacionRetiros`
| Columna MySQL | Tipo | FK |
|---------------|------|-----|
| `id_liquidacion` | INT | PK |
| `id_retiro` | INT | → NOV_Retiros |
| `id_contrato` | INT | → EMP_Contratos |
| `codigo_novedad` | VARCHAR(20) | |
| `fecha_pago` | DATE | |
| `valor_patrono` | DECIMAL(15,2) | |
| `valor_entidad` | DECIMAL(15,2) | |
| `valor_pago_entidad` | DECIMAL(15,2) | |
| `nota_cruce` | VARCHAR(500) | |
| `nota_pago` | VARCHAR(500) | |
| `nom_liquidacion` | VARCHAR(200) | |
| `id_estado_paz_salvo` | INT | → CAT_Catalogos |
| `id_estado_pago` | INT | → CAT_Catalogos |
| `id_estado_retiro` | INT | → CAT_Catalogos |
| `nom_liquidacion` | VARCHAR(200) | |

#### Papelera
- Retiros eliminados van a papelera (TB_PapeleraRetiros VBA, pendiente MySQL)
- Restaurar o eliminar definitivamente

---

## 5. MÓDULO DE CONSOLIDADO / REPORTES

### Vista Consolidada General
- Tabla resumen con todas las novedades (ingresos, vacaciones, incapacidades, licencias, suspensiones, retiros)
- Filtros combinados: por rango de fechas, tipo de novedad, empresa, regional, estado
- Exportar a Excel
- Reportes predefinidos con filtros SQL configurables

### Reportes por Módulo
- Cada módulo (ingresos, vacaciones, etc.) tiene su propia vista con filtros
- Doble clic en registro → abre detalle completo
- Impresión de pantalla

---

## 6. MÓDULO DE AUDITORÍA — Tabla `AUD_Movimientos` (BD actual)

| Columna MySQL | Tipo | Descripción |
|---------------|------|-------------|
| `id_auditoria` | BIGINT | PK, auto-increment |
| `tabla_origen` | VARCHAR(60) | Tabla donde ocurrió el cambio |
| `id_registro` | BIGINT | ID del registro modificado |
| `numero_doc` | VARCHAR(20) | Documento empleado (opcional) |
| `tipo_operacion` | VARCHAR(20) | CREATE, UPDATE, DELETE |
| `campo_modificado` | VARCHAR(60) | Solo en UPDATE |
| `valor_anterior` | TEXT | Valor antes del cambio |
| `valor_nuevo` | TEXT | Valor después del cambio |
| `id_periodo` | INT | → CAT_Periodos |
| `fecha_operacion` | TIMESTAMP | Auto |
| `usuario_operacion` | VARCHAR(60) | Usuario logueado |
| `ip_operacion` | VARCHAR(45) | Dirección IP |
| `observacion` | VARCHAR(500) | Nota opcional |

**Cobertura:** CREATE/UPDATE/DELETE en EMP_Empleados, EMP_Contratos, EMP_Documentos, NOV_*, EMP_FichasSeleccion.
**Consulta:** Desde detalle de cada registro (GET /api/{modulo}/:id/auditoria).

---

## 7. MÓDULO DE CATÁLOGOS (MANTENIMIENTO)

### 7.1 Catálogos con tabla dedicada (CRUD completo desde interfaz)
| Tabla | Columnas editables |
|-------|-------------------|
| CAT_Paises | código, nombre, activo |
| CAT_Departamentos | código, nombre, país, activo |
| CAT_Ciudades | código, nombre, departamento, zona postal, activo |
| CAT_Barrios | codigo, nombre, ciudad, activo |
| CAT_Veredas | codigo, nombre, ciudad, zona_postal, activo |
| CAT_Territorios | codigo, nombre, ciudad, zona_postal, activo |
| CAT_Areas | código, nombre, activo |
| CAT_CentrosCostos | código, nombre, activo |
| CAT_Cargos | codigo, nombre, CIIU, area, nivel_riesgo, estructura_ficha, activo |
| CAT_Empresas | NIT, nombre, actividad_eco, activo |
| CAT_Entidades | tipo (EPS/AFP/ARL/CCF/CESANTIAS), codigo, nombre, activo |
| CAT_Bancos | codigo, nombre, activo |
| CAT_Diagnosticos | codigo CIE-10, nombre, grupo, activo |
| CAT_CiiuClaseRiesgos | clase_riesgo, codigo_ciiu, actividad_economica, activo |
| CAT_TiposNovedad | codigo, consecutivo, modulo, nombre, activo |
| CAT_Periodos | año, mes, fecha inicio, fecha fin, estado |
| CAT_TipoContrato | codigo, nombre, maneja vencimiento, activo |
| CAT_FormasPago | codigo, nombre, maneja banco, activo |
| CAT_TiposSalario | codigo, nombre, activo |
| CAT_TiposVinculacion | codigo, nombre, cotizacion, activo |
| CAT_TiposCotizante | codigo, nombre, activo |
| CAT_NivelesRiesgo | codigo, nombre, clase, activo |
| CAT_Jornadas | codigo, nombre, activo |
| CAT_CentrosTrabajo | codigo, nombre, activo |
| CAT_EstadosEmpleado | codigo, nombre, activo |
| CAT_EstadosContrato | codigo, nombre, activo |
| CAT_EstadosAfiliacion | codigo, nombre, activo |
| CAT_NomenclaturaDIAN | alias, abreviatura, activo |
| CAT_CategoriasDocumento | codigo, nombre, tipo novedad, activo |
| CAT_TipoReporte | codigo, modulo, nombre, where_sql, activo |
| CAT_EstructuraCarpetas | nombre_carpeta, ruta_base, activo |
| CAT_TiposFichaSeleccion | codigo, nombre, activo |
| CAT_EstructuraFichaSeleccion | tipo_ficha, categoria_doc, grupo, orden, obligatorio |

### 7.2 Catálogos en CAT_Catalogos (tabla generica)
Administrables desde interfaz unificada por tipo_catalogo:
TIPO_DOC, GENERO, ESTADO_CIVIL, TIPO_SANGRE, NIVEL_EDUCATIVO, TIPO_CUENTA, TIPO_LICENCIA, TIPO_INCAPACIDAD, TIPO_RETIRO, ESTADO_INCAPACIDAD, ESTADO_VACACIONES, ESTADO_PAGO_RETIRO, ESTADO_PAZ_SALVO, ESTADO_RETIRO, AUXILIO_TRANSPORTE, DOC_INCAPACIDAD

**Funcionalidad del modulo:**
- CRUD completo para cada catalogo
- Activar/desactivar registros (soft delete)
- Busqueda y filtros por nombre/codigo
- Validacion de unicidad por tipo + codigo


---

## 8. REQUERIMIENTOS DE INFRAESTRUCTURA (desde modulos de clase VBA)

Basado en el analisis de las clases VBA: CDataAccess, CAdvancedGrid, CGridFilter, CGridHeader, CPopupMenu, clsPermisos.

### 8.1 Capa de Datos / API (CDataAccess)

Equivalente funcional del backend REST:

| Operacion VBA | Endpoint REST | Descripcion |
|---------------|---------------|-------------|
| SelectQuery(campo, valor) | GET /api/{modulo}?campo=valor | Listar con filtros |
| InsertRecord(campos, valores) | POST /api/{modulo} | Crear registro |
| UpdateRecord(campos, valores, where) | PUT /api/{modulo}/:id | Actualizar |
| DeleteRecord(where, valor) | DELETE /api/{modulo}/:id | Eliminar (soft delete) |
| BeginTrans / CommitTrans | Transactions | Transacciones multi-tabla |

**Endpoints requeridos por modulo:**
- GET /api/{modulo} — listar (paginacion, filtros, ordenamiento)
- GET /api/{modulo}/:id — detalle
- POST /api/{modulo} — crear
- PUT /api/{modulo}/:id — actualizar
- DELETE /api/{modulo}/:id — eliminar (logico)
- GET /api/{modulo}/:id/auditoria — historial cambios

### 8.2 Grid de Datos (CAdvancedGrid + CGridFilter + CGridHeader + CPopupMenu)

Requerimiento para componente frontend de tabla:

| Funcionalidad VBA | Requerimiento Frontend |
|-------------------|------------------------|
| CAdvancedGrid | Tabla con columnas, datos, seleccion de filas |
| Ordenamiento por columna | Click en header → ordenar ASC/DESC |
| Redimensionar columnas | Drag en borde de header |
| CGridFilter | Filtro en tiempo real mientras se escribe |
| CPopupMenu | Menu contextual (click derecho): Editar, Eliminar, Auditoria |
| Paginacion | Navegacion entre paginas |
| Exportar | Boton para exportar a Excel/CSV |
| Doble click | Abrir detalle del registro |

### 8.3 Modulo de Seguridad (clsPermisos + Login)

| Funcionalidad VBA | Requerimiento |
|-------------------|---------------|
| Login usuario/contraseña | Autenticacion JWT/session |
| Perfiles de usuario | Roles: Administrador, Operador, Consulta |
| clsPermisos.ActivoPermiso | Middleware que valida permiso antes de cada operacion |
| Permisos por (Modulo, Categoria, Subcategoria) | Tabla roles_permisos con CRUD desde interfaz |
| Usuario activo en cada registro | Todo CREATE/UPDATE registra creado_por/modificado_por |

---

## REQUERIMIENTOS NO FUNCIONALES

### Rendimiento
- Carga inicial de listados < 3 segundos
- Busqueda por cedula/nombre < 1 segundo
- Soporte para ~600 empleados activos + historico
- Novedades estimadas: ~2,000 registros anuales por modulo

### Seguridad
- Autenticacion obligatoria
- Roles: Administrador (todo), Operador (CRUD modulos asignados), Consulta (solo lectura)
- Registro de auditoria obligatorio para Create/Update/Delete
- Las contraseñas deben almacenarse cifradas

### Integridad de Datos
- Codigo de novedad unico auto-generado (ING_00001, VAC_00001, etc.)
- Un empleado no puede tener dos contratos activos simultaneos
- Fecha final >= fecha inicial en todas las novedades
- No eliminar fisicamente registros de novedades (soft delete o papelera)
- Backup automatico de la base de datos

### UX/UI
- Interfaz web responsive (diseñada para desktop principalmente)
- Navegacion por pestañas/menu lateral
- Formularios con validacion en tiempo real
- Tablas con ordenamiento por columnas, filtros, paginacion
- Calendario para seleccion de fechas
- Autocompletar busqueda de empleados por cedula o nombre
- Confirmacion antes de eliminar registros

### Despliegue (AWS)
- Frontend: React + Vite + TailwindCSS → AWS Amplify
- Backend: Laravel → AWS EC2
- Base de datos: MySQL 8.0 migrada → AWS RDS
- Almacenamiento archivos: AWS S3 (documentos, imagenes)
- ORM: Eloquent ORM
