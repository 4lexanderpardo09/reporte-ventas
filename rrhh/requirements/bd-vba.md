# RRHH — Contexto de Base de Datos

## Proyecto
Migración de sistema VBA (Access .accdb) a MySQL unificado. 
BD origen: 8 archivos .accdb en `/bd-vba/`.
BD destino: `rrhhdb-v1.sql` → MySQL 8.0 en localhost.

## VBA: BD_Catalogos.accdb (14MB)
Versión Access 2007+ (formato ACE v2).
Base de datos de catálogos/maestros.

### Tablas geográficas
| Tabla | Columnas |
|-------|----------|
| `Paises` | Id, Codigo_Pais, Nombre_Pais |
| `Departamentos` | Id, Codigo_Pais, Nombre_Pais, Codigo_Departamento, Nombre_Departamento |
| `Ciudades` | Id, Codigo_Pais, Nombre_Pais, Codigo_Departamento, Nombre_Departamento, cmpCodigo_Ciudad, Codigo_Ciudad, Nombre_Ciudad |
| `Barrios` | Id, Codigo_Pais, Nombre_Pais, Codigo_Departamento, Nombre_Departamento, cmpCodigo_Ciudad, Codigo_Ciudad, Nombre_Ciudad, Tipo, Barrio |
| `Veredas` | Id, Codigo_Pais, Nombre_Pais, Codigo_Departamento, Nombre_Departamento, cmpCodigo_Ciudad, Codigo_Ciudad, Nombre_Ciudad, Zona_Postal, Codigo_Postal, Tipo, Vereda |
| `Territorios` | Id, Codigo_Pais, Nombre_Pais, Codigo_Departamento, Nombre_Departamento, cmpCodigo_Ciudad, Codigo_Ciudad, Nombre_Ciudad, Zona_Postal, Codigo_Postal, Tipo, Ubicacion |

### Tablas de catálogo (maestros)
| Tabla | Columnas |
|-------|----------|
| `TBcat_Cargos` | Id, Cargo |
| `TBcat_AreaTrabajo` | Id, Codigo_Area, Area_Trabajo, Activo |
| `TBcat_Empresas` | Id, Nombre_Empresa |
| `TBcat_CentroCostos` | Id, Centro_Costos, Nombre_cCostos, Activo |
| `TBcat_TipDocIdentificacion` | Id, Doc_Identificacion |
| `TBcat_Genero` | Id, Sexo |
| `TBcat_EstadoCivil` | Id, Estado_Civil |
| `TBcat_TipoSangre` | Id, Tipo_Sangre |
| `TBcat_NivelEducativo` | Id, Nivel_Educativo |
| `TBcat_FormasPago` | Id, Forma_Pago, Maneja_Banco |
| `TBcat_Bancos` | Id, Codigo_Banco, Nombre_Banco, Activo |
| `TBcat_TipoCuentaBancaria` | Id, Tipo_Cuenta |
| `TBcat_TipoContrato` | Id, Tipo_Contrato, Maneja_Vencimiento |
| `TBcat_TipoSalario` | Id, Tipo_Salario |
| `TBcat_TipoVinculacion` | Id, Tipo_Vinculacion, Cotizacion |
| `TBcat_TipoCotizante` | Id, Tipo_Cotizante |
| `TBcat_NivelRiesgo` | Id, Nivel_Riesgo, Clase_Riesgo |
| `TBcat_Jornada` | Id, Jornada |
| `TBcat_Regional` | Id, Regional, Activo |
| `TBCat_EPS` | Id, Entidad_Salud, Activo |
| `TBcat_AFP` | Id, Entidad_Pension, Activo |
| `TBcat_ARL` | Id, Entidad_Riesgos, Activo |
| `TBcat_CCF` | Id, Entidad_Caja_Compensacion, Activo |
| `TBcat_CS` | Id, Entidad_Cesantias, Activo |
| `TBcat_EstadoEmpleado` | Id, Estado_Empleado |
| `TBcat_EstadoIncapacidad` | Id, Estado_Incapacidad |
| `TBcat_EstadoVacaciones` | Id, Estado_Vacaciones |
| `TBcat_EstadoPagoRetiro` | Id, Estado_Pago_Retiro |
| `TBcat_EstadoPazySalvo` | Id, Estado_Paz_Salvo, Orden_Flujo |
| `Tbcat_EstadoRetiro` | Id, Estado_Retiro |
| `Tbcat_EstadoAfiliacion` | Id, Estado_Afiliacion |
| `TBcat_DiagnosticosINC` | Id, Codigo_Diagnostico, Nombre_Diagnostico, Descripcion |
| `TBcat_CIIUClaseRiesgos` | Id, Clase_Riesgo, Codigo_CIIU, Digitos_Adicionales, Actividad_Economica |
| `TBcat_TipNovedad` | Id, Tipo_Novedad, Codigo_Novedad |
| `TBcat_TipLicencia` | Id, Tipo_Licencia |
| `TBcat_TipIncapacidad` | Id, Tipo_Incapacidad |
| `TBcat_TipRetiro` | Id, Tipo_Retiro |
| `TBcat_CategoriaDocumentos` | Id, Categoria_Documento, Tipo_Novedad |
| `TBcat_AuxilioTransporte` | Id, Auxilio_Transporte |
| `TBcat_DireccionDIAN` | Id, Alias, Abreviatura, Activo |
| `TBcat_DocIncapacidad` | Id, Doc_Incapacidad |
| `TBcat_Pendientes` | Id, Pendientes, Case |
| `TBcat_AudTipoMovimiento` | Id, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento |
| `TBcat_TipoReporte` | Id, Modulo, Reporte, Activo, Where_SQL |
| `TBcat_FiltroPor` | Id, Filtro_Por, Aplica |

## VBA: BD_Empleados.accdb (25MB)
⚠️ ACE v6 — access-parser no soportado. Extraído mediante análisis de strings UTF-16LE.

### Tablas encontradas
| Tabla | Descripción probable |
|-------|---------------------|
| `TB_Empleados` | Principal — datos de empleado |
| `TB_BasicosEmpleados` | Datos básicos (nombres, docs, fechas) |
| `TB_ContactoEmpleados` | Dirección, teléfonos, email |
| `TB_PerContactoEmpleados` | Contacto de emergencia |
| `TB_ContratosEmpleados` | Contratos del empleado |
| `TB_DocumentosEmpleados` | Documentos adjuntos |
| `TB_CarpetasEmpleados` | Carpetas de documentos |
| `TB_EstructuraCarpetasEmpleados` | Estructura de árbol de carpetas |
| `TB_AfiliacionEmpleados` | Afiliación a EPS, AFP, ARL, CCF, Cesantías |
| `TB_PagoEmpleados` | Datos de pago (banco, cuenta) |
| `TB_FichasSeleccion` | Fichas de selección/reclutamiento |
| `TB_DetalleFichaSeleccion` | Detalle de fichas |
| `TB_EstructuraFichaSeleccion` | Estructura/formulario de fichas |
| `TB_SistemaEmpleados` | Configuración del sistema |
| `TB_SistemaEmpleadosAA` | Archivo/copia del sistema |
| `TB_FormatVersions` | Versiones de formatos |
| `TB_TempReg` | Registros temporales |
| `TB_VesionEstructuraCarpetas` | Versiones de estructura de carpetas |
| `Auditoria_Empleados` | Auditoría |

### Columnas por tabla (extraídas de contexto cercano a cada TB_)

**TB_BasicosEmpleados** (datos personales + físicos):
Numero_Documento, Tipo_Documento, Primer_Nombre, Segundo_Nombre, Primer_Apellido, Segundo_Apellido, Fecha_Nacimiento, Fecha_Expedicion, Lugar_Expedicion, Ciudad_Nacimiento, Estado_Civil, Tipo_Sangre, Nivel_Educativo, Numero_Hijos, Estatura_Mts, Talla_Calzado, Talla_Camisa, Talla_Pantalon, Auditoria_Empleados

**TB_ContactoEmpleados** (dirección + teléfonos):
Numero_Documento, Direccion_Residencia, Barrio_Residencia, Ciudad_Residencia, Codigo_Postal, Email, Movil, Telefono_1, Telefono_2, IdBarrio_Residencia, IdCiudad_Residencia

**TB_PerContactoEmpleados** (emergencia):
Numero_Documento, Nombres_Contacto, Parentezco_Contacto, Movil_Contacto, NumDoc_Contacto

**TB_AfiliacionEmpleados** (seguridad social):
Numero_Documento, Entidad_Salud, Fondo_Pension, Entidad_Riesgos, Caja_Compensacion, Fondo_Cesantias, Nivel_Riesgo

**TB_ContratosEmpleados**:
Numero_Documento, Numero_Contrato, Tipo_Contrato, Tipo_Salario, Tipo_Vinculacion, Tipo_Cotizante, Fecha_Ingreso, Fecha_Retiro, Contrato_Vence, Area_Trabajo, Centro_Trabajo, Centro_Costos, Auxilio_Transporte, Estado_Contrato, Estado_Empleado, Motivo_Retiro, Auditoria_Empleados

**TB_PagoEmpleados** (datos bancarios):
Numero_Documento, Banco_Empleado, Forma_Pago, Tipo_Cuenta, Numero_Cuenta, Auditoria_Empleados

**TB_DocumentosEmpleados**:
Numero_Documento, Nombre_Carpeta, Nombre_Archivo, Ruta_Archivo, Tipo_Archivo, Fecha_Cargue

**TB_CarpetasEmpleados**:
Numero_Documento, Nombre_Carpeta, Ruta_Base, Auditoria_Empleados

**TB_EstructuraCarpetasEmpleados**:
Nombre_Carpeta, Ruta_Base, Auditoria_Empleados

**TB_SistemaEmpleados** (config):
Numero_Documento, Imagen_Empleado, Fecha_Creacion, Fecha_Modifica, Usuario_Registra

**TB_FichasSeleccion** (reclutamiento):
Numero_Documento, Area_Trabajo, Centro_Trabajo, Fecha_Ingreso, Fecha_Inicio, Fecha_Fin, Auditoria_Empleados

**TB_DetalleFichaSeleccion**:
Numero_Documento, Color_Documento, Equivalencia_DIR, Grupo_Documento, Ruta_Base, Auditoria_Empleados

**TB_TempReg** (temporal — tiene copia de datos de empleado):
Numero_Documento, Tipo_Documento, Primer_Nombre, Segundo_Nombre, Primer_Apellido, Segundo_Apellido, Fecha_Nacimiento, Fecha_Expedicion, Lugar_Expedicion, Ciudad_Nacimiento, Ciudad_Residencia, Direccion_Residencia, Codigo_Postal, Direccion_DIAN, Estado_Civil, Tipo_Sangre, Nivel_Educativo, Numero_Hijos, Estatura_Mts, Talla_Calzado, Talla_Camisa, Talla_Pantalon

**Auditoria_Empleados**:
Numero_Documento, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario

### Campos adicionales identificados (frecuencia global)
- `Sexo` (7), `Peso` (8), `RH` (20), `IdBanco` (7), `Activo` (7)
- `Imagen` (4), `Fecha_Creacion` (4)

## VBA: BD_Incapacidades.accdb (2MB)
| Tabla | Columnas |
|-------|----------|
| `TB_Incapacidades` | Id, Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Tipo_Incapacidad, Dias, Fecha_Inicial, Fecha_Final, Prorroga, Regional, Empresa, Cargo, Cod_Diagnostico, Detalle_Diagnostico, Observacion, Documentacion, Radicado, Fecha_Radicado, Estado_Incapacidad, Nom_Novedad, Nom_Documento_Liq, Fecha_Pago, Valor_Pago_Entidad, Nota_Pago, Nota_Cruce, Tipo_Novedad, Estado_Novedad, Mes_Año, EPS, Valor_Entidad, Valor_Patrono, Usuario_Registro, Fecha_Modifica, Usuario_Modifica |
| `TB_ContIncapacidades` | Id, Cedula, Nombres, Codigo_Novedad, Fecha_Registro, Nom_Novedad, Nom_Documento_Liq, Valor_Patrono, Valor_Entidad, Fecha_Pago, Valor_Pago_Entidad, Nota_Pago, Nota_Cruce, Regional, Empresa, Tipo_Incapacidad, Usuario_Registro |
| `TB_DocIncapacidades` | Id, Cedula, Nombres, Codigo_Novedad, Fecha_Registro, Documentacion, Radicado, Estado_Incapacidad, Regional, Empresa, Tipo_Incapacidad, Usuario_Registro |
| `Auditoria_Incapacidades` | Id, Codigo_Novedad, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario |

## VBA: BD_Ingresos.accdb (1.3MB)
| Tabla | Columnas |
|-------|----------|
| `TB_Ingresos` | Id, Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Empresa, Cargo, Fecha_Ingreso, Regional, Codigo_Asesor, Observacion, Entidad_Salud, Entidad_Pension, Entidad_Cesantias, Entidad_Caja_Compesacion, Nom_Novedad, Tipo_Novedad, Estado_Afiliacion, Estado_Novedad, Mes_Año, Salario, Fecha_Modifica, Usuario_Modifica, Usuario_Registro |
| `TB_AfiliacionIngresos` | Id, Cedula, Nombres, Codigo_Novedad, Fecha_Registro, Entidad_Salud, Entidad_Pension, Entidad_Cesantias, Entidad_Caja_Compesacion, Estado_Afiliacion, Regional, Empresa, Usuario_Registro |
| `Auditoria_Ingresos` | Id, Codigo_Novedad, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario |

## VBA: BD_Licencias.accdb (644KB)
| Tabla | Columnas |
|-------|----------|
| `TB_Licencias` | Id, Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Dias, Fecha_Inicial, Fecha_Final, Tipo_Licencia, Observacion, Nom_Novedad, Cargo, Regional, Empresa, Tipo_Novedad, Estado_Novedad, Mes_Año, Fecha_Modifica, Usuario_Registro, Usuario_Modifica |
| `Auditoria_Licencias` | Id, Codigo_Novedad, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario |

## VBA: BD_Retiros.accdb (3.2MB)
| Tabla | Columnas |
|-------|----------|
| `TB_Retiros` | Id, Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Cargo, Fecha_Retiro, Tipo_Retiro, Nom_Novedad, Nom_Liquidacion, Estado_Retiro, Regional, Empresa, Fecha_Limite, Tipo_Novedad, Mes_Año, Fecha_Actualiza, Estado_Paz_Salvo, Estado_Pago, Fecha_Modifica, Estado_Novedad, Observacion, Usuario_Modifica, Usuario_Registro |
| `TB_LiquidacionRetiros` | Id, Cedula, Nombres, Codigo_Novedad, Fecha_Registro, Estado_Paz_Salvo, Estado_Pago, Estado_Retiro, Nom_Liquidacion, Regional, Empresa, Usuario_Registro, Fecha_Actualiza |
| `TB_PapeleraRetiros` | (mismas columnas que TB_Retiros + Usuario_Elimina) |
| `RET_Documentacion` | Id, Tipo_Novedad, Codigo_Novedad, Categoria_Documento, Codigo_Documento, Ruta_Documento, Usuario_Cargue, Fecha_Cargue |
| `Auditoria_Retiros` | Id, Codigo_Novedad, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario |

## VBA: BD_Suspensiones.accdb (548KB)
| Tabla | Columnas |
|-------|----------|
| `TB_Suspensiones` | Id, Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Cargo, Dias, Fecha_Inicial, Fecha_Final, Observacion, Regional, Empresa, Nom_Novedad, Tipo_Novedad, Estado_Novedad, Mes_Año, Fecha_Modifica, Usuario_Modifica, Usuario_Registro |
| `Auditoria_Suspensiones` | Id, Codigo_Novedad, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario |

## VBA: BD_Vacaciones.accdb (1.7MB)
| Tabla | Columnas |
|-------|----------|
| `TB_Vacaciones` | Id, Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Fecha_Inicial, Dias_Disfrutar, Dias_Compensar, Fecha_Final, Periodo, Observacion, Estado_Vacaciones, Nom_Nomina, Regional, Cargo, Empresa, Tipo_Novedad, Estado_Novedad, Mes_Año, Fecha_Modifica, Usuario_Modifica, Usuario_Registro |
| `TB_LiqVacaciones` | Id, Cedula, Nombres, Codigo_Novedad, Fecha_Registro, Detalle, Fecha_Actualiza, Estado_Vacaciones, Nom_Nomina, Regional, Empresa, Usuario_Registro |
| `Doc_Vacaciones` | Id, Tipo_Novedad, Codigo_Novedad, Categoria_Documento, Codigo_Documento, Ruta_Documento, Usuario_Cargue, Fecha_Cargue |
| `Auditoria_Vacaciones` | Id, Codigo_Novedad, Usuario_Movimiento, Fecha_Movimiento, Clase_Movimiento, Tipo_Movimiento, Detalle_Movimiento, Nombres_Usuario |

## Pendientes
- [x] Inspeccionar BD_Empleados.accdb (extraído mediante análisis de strings UTF-16LE)
- [x] Extraer columnas de tabla(s) de empleados
- [x] Documentar todas las BDs VBA en este archivo
- [ ] Comparar esquemas VBA vs MySQL para identificar tablas/columnas faltantes
- [ ] Actualizar rrhhdb-v1.sql con tablas/columnas faltantes identificadas
