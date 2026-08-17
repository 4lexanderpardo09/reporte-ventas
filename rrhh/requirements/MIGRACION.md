# RRHH — Migración VBA → MySQL

## Orden de carga de datos

Respetar este orden exacto. Cada nivel depende de niveles anteriores.

### NIVEL 0 — Tablas independientes (sin FKs)
Cargar en cualquier orden.

| Orden | Tabla VBA | MySQL | Data desde |
|-------|-----------|-------|------------|
| 1 | `Paises` | `CAT_Paises` | BD_Catalogos |
| 2 | `TBcat_Genero` | `CAT_Catalogos` (tipo_catalogo='GENERO') | BD_Catalogos |
| 3 | `TBcat_TipDocIdentificacion` | `CAT_Catalogos` (tipo_catalogo='TIPO_DOC') | BD_Catalogos |
| 4 | `TBcat_EstadoCivil` | `CAT_Catalogos` (tipo_catalogo='ESTADO_CIVIL') | BD_Catalogos |
| 5 | `TBcat_TipoSangre` | `CAT_Catalogos` (tipo_catalogo='TIPO_SANGRE') | BD_Catalogos |
| 6 | `TBcat_NivelEducativo` | `CAT_Catalogos` (tipo_catalogo='NIVEL_EDUCATIVO') | BD_Catalogos |
| 7 | `TBcat_FormasPago` | `CAT_FormasPago` | BD_Catalogos |
| 8 | `TBcat_Bancos` | `CAT_Bancos` | BD_Catalogos |
| 9 | `TBcat_TipoCuentaBancaria` | `CAT_Catalogos` (tipo_catalogo='TIPO_CUENTA') | BD_Catalogos |
| 10 | `TBcat_TipoContrato` | `CAT_TipoContrato` | BD_Catalogos |
| 11 | `TBcat_TipoSalario` | `CAT_TiposSalario` | BD_Catalogos |
| 12 | `TBcat_TipoVinculacion` | `CAT_TiposVinculacion` | BD_Catalogos |
| 13 | `TBcat_TipoCotizante` | `CAT_TiposCotizante` | BD_Catalogos |
| 14 | `TBcat_NivelRiesgo` | `CAT_NivelesRiesgo` | BD_Catalogos |
| 15 | `TBcat_Jornada` | `CAT_Jornadas` | BD_Catalogos |
| 16 | `TBcat_EstadoEmpleado` | `CAT_EstadosEmpleado` | BD_Catalogos |
| 17 | `Tbcat_EstadoAfiliacion` | `CAT_EstadosAfiliacion` | BD_Catalogos |
| 18 | `TBcat_CIIUClaseRiesgos` | `CAT_CiiuClaseRiesgos` | BD_Catalogos |
| 19 | `TBcat_Empresas` | `CAT_Empresas` | BD_Catalogos |
| 20 | `TBcat_CentrosTrabajo` | `CAT_CentrosTrabajo` | BD_Catalogos (*) |
| 21 | `TBcat_Regional` | `CAT_NomenclaturaDIAN` | BD_Catalogos |
| 22 | `TBCat_EPS` | `CAT_Entidades` (tipo_entidad='EPS') | BD_Catalogos |
| 23 | `TBcat_AFP` | `CAT_Entidades` (tipo_entidad='AFP') | BD_Catalogos |
| 24 | `TBcat_ARL` | `CAT_Entidades` (tipo_entidad='ARL') | BD_Catalogos |
| 25 | `TBcat_CCF` | `CAT_Entidades` (tipo_entidad='CCF') | BD_Catalogos |
| 26 | `TBcat_CS` | `CAT_Entidades` (tipo_entidad='CESANTIAS') | BD_Catalogos |
| 27 | `TBcat_TipNovedad` | `CAT_TiposNovedad` | BD_Catalogos |
| 28 | `TBcat_TipLicencia` | `CAT_Catalogos` (tipo_catalogo='TIPO_LICENCIA') | BD_Catalogos |
| 29 | `TBcat_TipIncapacidad` | `CAT_Catalogos` (tipo_catalogo='TIPO_INCAPACIDAD') | BD_Catalogos |
| 30 | `TBcat_TipRetiro` | `CAT_Catalogos` (tipo_catalogo='TIPO_RETIRO') | BD_Catalogos |
| 31 | `TBcat_EstadoIncapacidad` | `CAT_Catalogos` (tipo_catalogo='ESTADO_INCAPACIDAD') | BD_Catalogos |
| 32 | `TBcat_EstadoVacaciones` | `CAT_Catalogos` (tipo_catalogo='ESTADO_VACACIONES') | BD_Catalogos |
| 33 | `TBcat_EstadoPagoRetiro` | `CAT_Catalogos` (tipo_catalogo='ESTADO_PAGO_RETIRO') | BD_Catalogos |
| 34 | `TBcat_EstadoPazySalvo` | `CAT_Catalogos` (tipo_catalogo='ESTADO_PAZ_SALVO') | BD_Catalogos |
| 35 | `Tbcat_EstadoRetiro` | `CAT_Catalogos` (tipo_catalogo='ESTADO_RETIRO') | BD_Catalogos |
| 36 | `TBcat_CategoriaDocumentos` | `CAT_CategoriasDocumento` | BD_Catalogos |
| 37 | `TBcat_DiagnosticosINC` | `CAT_Diagnosticos` | BD_Catalogos |
| 38 | `TBcat_AuxilioTransporte` | `CAT_Catalogos` (tipo_catalogo='AUXILIO_TRANSPORTE') | BD_Catalogos |
| 39 | `TBcat_DireccionDIAN` | `CAT_NomenclaturaDIAN` | BD_Catalogos |
| 40 | `TBcat_DocIncapacidad` | `CAT_Catalogos` (tipo_catalogo='DOC_INCAPACIDAD') | BD_Catalogos |
| 41 | `TBcat_TipoReporte` | `CAT_TipoReporte` | BD_Catalogos |
| 42 | — | `CAT_TiposFichaSeleccion` | Manual |
| 43 | — | `CAT_EstructuraCarpetas` | Manual |
| 44 | `CAT_Periodos` | `CAT_Periodos` | Manual o desde novedades |

> (*) CAT_CentrosTrabajo se creó de TBcat_Regional

### NIVEL 1 — Dependencia simple (1 FK)
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 45 | `Departamentos` | `CAT_Departamentos` | CAT_Paises |

### NIVEL 2 — Dependencias geográficas y cargos
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 46 | `Ciudades` | `CAT_Ciudades` | CAT_Departamentos |
| 47 | `TBcat_AreaTrabajo` | `CAT_Areas` | — (ya nivel 0) |
| 48 | `TBcat_CentroCostos` | `CAT_CentrosCostos` | — (ya nivel 0) |
| 49 | `TBcat_Cargos` | `CAT_Cargos` | CAT_Areas, CAT_CiiuClaseRiesgos, CAT_NivelesRiesgo |

### NIVEL 3 — Divisiones geográficas finas
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 50 | `Barrios` | `CAT_Barrios` | CAT_Ciudades |
| 51 | `Veredas` | `CAT_Veredas` | CAT_Ciudades |
| 52 | `Territorios` | `CAT_Territorios` | CAT_Ciudades |

### NIVEL 4 — Empleados
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 53 | `TB_BasicosEmpleados` | `EMP_Empleados` + `EMP_DatosFisicos` | CAT_Catalogos (5), CAT_Ciudades (2), CAT_Bancos, CAT_Entidades (5), CAT_FormasPago, CAT_Periodos, CAT_EstadosEmpleado |
| 54 | `TB_ContactoEmpleados` | `EMP_DatosContacto` | EMP_Empleados, CAT_Ciudades |
| 55 | `TB_PerContactoEmpleados` | (datos emergencia → EMP_DatosContacto) | EMP_Empleados |
| 56 | `TB_AfiliacionEmpleados` | (datos afiliación → EMP_Empleados) | CAT_Entidades |
| 57 | `TB_PagoEmpleados` | (datos pago → EMP_Empleados) | CAT_Bancos, CAT_FormasPago |
| 58 | `TB_ContratosEmpleados` | `EMP_Contratos` | EMP_Empleados + 12 catálogos |
| 59 | `TB_SistemaEmpleados` | (imagen → EMP_Empleados) | EMP_Empleados |

### NIVEL 5 — Carpetas, Documentos, Fichas
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 60 | `TB_CarpetasEmpleados` | `EMP_Carpetas` | EMP_Empleados, CAT_EstructuraCarpetas |
| 61 | `TB_DocumentosEmpleados` | `EMP_Documentos` | EMP_Empleados, CAT_CategoriasDocumento, EMP_Carpetas |
| 62 | `TB_FichasSeleccion` | `EMP_FichasSeleccion` | EMP_Empleados, CAT_Areas, CAT_CentrosTrabajo, CAT_TiposFichaSeleccion |
| 63 | `TB_DetalleFichaSeleccion` | `EMP_DocumentosFicha` | EMP_FichasSeleccion, CAT_EstructuraFichaSeleccion |
| 64 | `EMP_HistorialContratos` | `EMP_HistorialContratos` | EMP_Contratos, EMP_Empleados |

### NIVEL 6 — Novedades
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 65 | `TB_Ingresos` | `NOV_Ingresos` | EMP_Contratos, CAT_TiposNovedad, CAT_EstadosAfiliacion, CAT_Catalogos |
| 66 | `TB_Vacaciones` | `NOV_Vacaciones` | EMP_Contratos, CAT_TiposNovedad, CAT_Catalogos |
| 67 | `TB_Licencias` | `NOV_Licencias` | EMP_Contratos, CAT_TiposNovedad, CAT_Catalogos |
| 68 | `TB_Suspensiones` | `NOV_Suspensiones` | EMP_Contratos, CAT_TiposNovedad, CAT_Catalogos |
| 69 | `TB_Incapacidades` | `NOV_Incapacidades` | EMP_Contratos, CAT_TiposNovedad, CAT_Catalogos, CAT_Diagnosticos |
| 70 | `TB_Retiros` | `NOV_Retiros` | EMP_Contratos, CAT_TiposNovedad, CAT_Catalogos |

### NIVEL 7 — Amortizaciones, Liquidaciones, Notas
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 71 | `TB_ContIncapacidades` | `NOV_AmortizacionIncapacidades` | EMP_Contratos, NOV_Incapacidades |
| 72 | `TB_LiqVacaciones` | `NOV_LiquidacionVacaciones` | NOV_Vacaciones, EMP_Contratos, CAT_Catalogos |
| 73 | `CON_NotasContrato` | `CON_NotasContrato` | EMP_Contratos, CAT_Catalogos |

### NIVEL 8 — Auditoría (al final)
| Orden | Tabla VBA | MySQL | Depende de |
|-------|-----------|-------|------------|
| 74 | `Auditoria_*` | `AUD_Movimientos` | CAT_Periodos |

## BD_Empleados — Mapeo detallado VBA → MySQL

### TB_BasicosEmpleados → EMP_Empleados + EMP_DatosFisicos
```
VBA → MySQL
Numero_Documento → numero_doc
Tipo_Documento → id_tipo_doc (buscar en CAT_Catalogos tipo='TIPO_DOC')
Primer_Nombre → primer_nombre
Segundo_Nombre → segundo_nombre
Primer_Apellido → primer_apellido
Segundo_Apellido → segundo_apellido
Fecha_Nacimiento → fecha_nacimiento
Fecha_Expedicion → fecha_expedicion
Lugar_Expedicion → id_lugar_expedicion (CAT_Ciudades)
Ciudad_Nacimiento → id_ciudad_nacimiento (CAT_Ciudades)
Sexo → id_genero (traducir MASCULINO/FEMENINO → CAT_Catalogos)
Estado_Civil → id_estado_civil (traducir → CAT_Catalogos)
Tipo_Sangre → id_tipo_sangre (traducir → CAT_Catalogos)
Nivel_Educativo → id_nivel_educativo (traducir → CAT_Catalogos)
Numero_Hijos → numero_hijos
Estatura_Mts → EMP_DatosFisicos.estatura_mts
Talla_Calzado → EMP_DatosFisicos.talla_calzado
Talla_Camisa → EMP_DatosFisicos.talla_camisa
Talla_Pantalon → EMP_DatosFisicos.talla_pantalon
Peso_Kg → EMP_DatosFisicos.peso_kg (no está en tabla básicos, viene de strings)
```

### TB_ContactoEmpleados → EMP_DatosContacto
```
Numero_Documento → (buscar id_empleado)
Direccion_Residencia → direccion_residencia
Ciudad_Residencia → id_ciudad_residencia (CAT_Ciudades)
Barrio_Residencia → barrio_residencia
Codigo_Postal → codigo_postal
Email → email
Movil → movil
Telefono_1 → telefono_1
Telefono_2 → telefono_2
```

### TB_PerContactoEmpleados → EMP_DatosContacto (contacto emergencia)
```
Numero_Documento → (buscar id_empleado)
Nombres_Contacto → nombre_contacto_emer
Parentezco_Contacto → parentezco_contacto
Movil_Contacto → telefono_contacto_emer
NumDoc_Contacto → num_doc_contacto
```

### TB_ContratosEmpleados → EMP_Contratos
```
Numero_Documento → (buscar id_empleado)
Numero_Contrato → numero_contrato
Tipo_Contrato → id_tipo_contrato (traducir → CAT_TipoContrato)
Tipo_Salario → id_tipo_salario (→ CAT_TiposSalario)
Tipo_Vinculacion → id_tipo_vinculacion (→ CAT_TiposVinculacion)
Tipo_Cotizante → id_tipo_cotizante (→ CAT_TiposCotizante)
Fecha_Ingreso → fecha_ingreso
Fecha_Retiro → fecha_retiro
Contrato_Vence → fecha_vencimiento
Area_Trabajo → id_area (→ CAT_Areas)
Centro_Trabajo → id_centro_trabajo (→ CAT_CentrosTrabajo)
Centro_Costos → (→ CAT_CentrosCostos - no existe FK directa)
Auxilio_Transporte → auxilio_transporte
Estado_Contrato → id_estado_contrato (→ CAT_EstadosContrato)
Estado_Empleado → (se refleja en EMP_Empleados)
Motivo_Retiro → (se refleja en NOV_Retiros)
```

## Script de migración

Scripts en `/scripts/`:
- `migrar_catalogos.py` — extrae BD_Catalogos → CAT_*
- `migrar_empleados.py` — extrae BD_Empleados → EMP_*
- `migrar_novedades.py` — extrae BD_* → NOV_*

Cada script:
1. Lee .accdb con `mdb-export`
2. Mapea columnas
3. Traduce valores (ej: "MASCULINO" → id)
4. Genera INSERTs SQL
5. Ejecuta contra MySQL
