-- Consultas definidas por el usuario

-- Consulta: ANA
SELECT trabajador.codigoTrabajador, trabajador.nombreCompleto, trabajador.dni, empresa.nombreEmpresa, departamento.descripcion AS descripcionDepartamento, zona.descripcion AS descripcionZona, contrato.fechaContrato, contrato.fechaFinContrato, nombrePuesto.descripcion AS descripcionPuesto, IIf(eventual.codigoEventual Is Not Null,'Eventual','Anual') AS TipoTrabajador
FROM ((((((trabajador INNER JOIN interno ON trabajador.codigoTrabajador = interno.codigoTrabajador) LEFT JOIN eventual ON trabajador.codigoTrabajador = eventual.codigoEventual) INNER JOIN contrato ON interno.codigoInterno = contrato.codInterno) INNER JOIN empresa ON contrato.codEmpresa = empresa.codigoEmpresa) INNER JOIN departamento ON contrato.codDepartamento = departamento.codDepartamento) INNER JOIN zona ON interno.codigoZona = zona.codigoZona) INNER JOIN nombrePuesto ON contrato.codPuesto = nombrePuesto.codigoPuesto;
;

-- Consulta: ConsultaListaEmpresas
PARAMETERS [Escriba o elija el nombre de la empresa:] LongText;
SELECT DISTINCT empresa.nombreEmpresa
FROM empresa;
;

-- Consulta: ConsultaTrabajadoresEventualesPorFechaAltaYFechaBaja
SELECT trabajador.codigoTrabajador, interno.codigoInterno, eventual.codigoEventual, trabajador.nombreCompleto, trabajador.dni, interno.fechaAlta, interno.fechaBaja, nombreCuadrilla.descripcion
FROM (((trabajador INNER JOIN interno ON trabajador.codigoTrabajador = interno.codigoTrabajador) INNER JOIN eventual ON interno.codigoInterno = eventual.codigoInterno) INNER JOIN contrato ON interno.codigoInterno = contrato.codInterno) INNER JOIN nombreCuadrilla ON eventual.codigoCuadrilla = nombreCuadrilla.codigoCuadrilla;
;

-- Consulta: ConsultaTrabajadoresExtranjerosDelCampo
SELECT 
    trabajador.[codigoTrabajador],
    trabajador.[nombreCompleto],
    trabajador.[dni],
    extranjeros.[fechaExpedicionDni],
    extranjeros.[fechaExpiracionDni],
    extranjeros.[proteccionDeDatos]
FROM 
    (((extranjeros
    INNER JOIN trabajador ON extranjeros.[codigoTrabajador] = trabajador.[codigoTrabajador])
    INNER JOIN externo ON trabajador.[codigoTrabajador] = externo.[codigoTrabajador])
    LEFT JOIN cpd ON externo.[codigoExterno] = cpd.[codigoExterno])
    INNER JOIN zona ON externo.[codigoZona] = zona.[codigoZona]
WHERE 
    zona.[codigoZona] = 1

UNION SELECT 
    trabajador.[codigoTrabajador],
    trabajador.[nombreCompleto],
    trabajador.[dni],
    extranjeros.[fechaExpedicionDni],
    extranjeros.[fechaExpiracionDni],
    extranjeros.[proteccionDeDatos]
FROM 
    (((extranjeros
    INNER JOIN trabajador ON extranjeros.[codigoTrabajador] = trabajador.[codigoTrabajador])
    INNER JOIN interno ON trabajador.[codigoTrabajador] = interno.[codigoTrabajador])
    INNER JOIN contrato ON interno.[codigoInterno] = contrato.[codInterno])
    INNER JOIN zona ON interno.[codigoZona] = zona.[codigoZona]
WHERE 
    zona.[codigoZona] = 1;
;

-- Consulta: ConsultaTrabajadoresInternosEnBaja
SELECT trabajador.nombreCompleto, baja.fechaInicioBaja, baja.fechaFinEstimada, baja.motivo
FROM trabajador INNER JOIN bajaTrabajador AS baja ON trabajador.codigoTrabajador = baja.codigoTrabajador
ORDER BY trabajador.nombreCompleto;
;

-- Consulta: ConsultaTrabajadoresPorParteDeAsistencia
PARAMETERS [Introduce la fecha] DateTime, [Introduce el nombre de la empresa] Text ( 255 ), [Introduce el nombre de la ETT] Text ( 255 );
SELECT partesAsistencia.fechaParte, empresa.nombreEmpresa, externo.codigoExterno, trabajador.nombreCompleto, trabajador.dni, cpd.fechaCpd, itaTrabajador.fechaAltaTrabajador, itaTrabajador.numAfiliacionSS, ett.nombreEtt
FROM (((((partesAsistencia INNER JOIN externo ON partesAsistencia.codigoTrabajador = externo.codigoTrabajador) INNER JOIN trabajador ON externo.codigoTrabajador = trabajador.codigoTrabajador) INNER JOIN empresa ON partesAsistencia.codigoEmpresa = empresa.codigoEmpresa) LEFT JOIN cpd ON externo.codigoExterno = cpd.codigoExterno) LEFT JOIN itaTrabajador ON cpd.numAfiliacionSS = itaTrabajador.numAfiliacionSS) LEFT JOIN ett ON externo.codigoEtt = ett.codigoEtt
WHERE partesAsistencia.fechaParte = [Introduce la fecha]
    AND empresa.nombreEmpresa = [Introduce el nombre de la empresa]
    AND ett.nombreEtt = [Introduce el nombre de la ETT]
    AND externo.codigoTipo = 2
    AND cpd.codigoEmpresa = empresa.codigoEmpresa;
;

-- Consulta: ConsultaTrabajadoresPorParteDeTrabajo
PARAMETERS [Introduce la fecha] DateTime, [Introduce el nombre de la empresa] Text ( 255 ), [Introduce el nombre de la ETT] Text ( 255 );
SELECT partesTrabajo.fechaParte, empresa.nombreEmpresa, externo.codigoExterno, trabajador.nombreCompleto, trabajador.dni, cpd.fechaCpd, itaTrabajador.fechaAltaTrabajador, itaTrabajador.numAfiliacionSS, ett.nombreEtt
FROM (((((partesTrabajo INNER JOIN externo ON partesTrabajo.codigoTrabajador = externo.codigoTrabajador) INNER JOIN trabajador ON externo.codigoTrabajador = trabajador.codigoTrabajador) INNER JOIN empresa ON partesTrabajo.codigoEmpresa = empresa.codigoEmpresa) LEFT JOIN cpd ON externo.codigoExterno = cpd.codigoExterno) LEFT JOIN itaTrabajador ON cpd.numAfiliacionSS = itaTrabajador.numAfiliacionSS) LEFT JOIN ett ON externo.codigoEtt = ett.codigoEtt
WHERE partesTrabajo.fechaParte = [Introduce la fecha]
    AND empresa.nombreEmpresa = [Introduce el nombre de la empresa]
    AND ett.nombreEtt = [Introduce el nombre de la ETT]
    AND externo.codigoTipo = 2
    AND cpd.codigoEmpresa = empresa.codigoEmpresa;
;

-- Consulta: frmConsultaEmpresa
SELECT externo.codigoExterno, trabajador.nombreCompleto, trabajador.dni, trabajador.fechaNacimiento, cpd.fechaCpd, empresa.nombreEmpresa, tipoTrabajador.descripcion AS tipoTrabajador
FROM (((externo INNER JOIN trabajador ON externo.codigoTrabajador = trabajador.codigoTrabajador) INNER JOIN cpd ON externo.codigoExterno = cpd.codigoExterno) INNER JOIN empresa ON cpd.codigoEmpresa = empresa.codigoEmpresa) INNER JOIN tipoTrabajador ON trabajador.codigoTipo = tipoTrabajador.codigoTipo
WHERE trabajador.codigoEstado = 1 AND empresa.codigoEmpresa = [Forms]![frmConsultaEmpresa]![cboEmpresa];
;

-- Consulta: frmConsultaEmpresaInternos
SELECT trabajador.codigoTrabajador, trabajador.nombreCompleto, trabajador.dni, empresa.nombreEmpresa, departamento.descripcion AS descripcionDepartamento, zona.descripcion AS descripcionZona, contrato.fechaContrato, contrato.fechaFinContrato, nombrePuesto.descripcion AS descripcionPuesto
FROM (((((trabajador INNER JOIN interno ON trabajador.codigoTrabajador = interno.codigoTrabajador) INNER JOIN contrato ON interno.codigoInterno = contrato.codInterno) INNER JOIN empresa ON contrato.codEmpresa = empresa.codigoEmpresa) INNER JOIN departamento ON contrato.codDepartamento = departamento.codDepartamento) INNER JOIN zona ON interno.codigoZona = zona.codigoZona) INNER JOIN nombrePuesto ON contrato.codPuesto = nombrePuesto.codigoPuesto
WHERE empresa.codigoEmpresa = [Forms]![frmConsultaTrabajadoresInternos]![cboEmpresaInternos] 
      AND trabajador.codigoEstado <> 2;
;

-- Consulta: frmConsultaPartesTrabajo
PARAMETERS [Introduce la fecha] DateTime, [Introduce el nombre de la empresa] Text ( 255 ), [Introduce el nombre de la ETT] Text ( 255 );
SELECT partesTrabajo.fechaParte, empresa.nombreEmpresa, trabajador.nombreCompleto, trabajador.dni, cpd.fechaCpd, itaTrabajador.fechaAltaTrabajador, itaTrabajador.numAfiliacionSS, ett.nombreEtt
FROM (((((partesTrabajo INNER JOIN trabajador ON partesTrabajo.codigoTrabajador = trabajador.codigoTrabajador) INNER JOIN empresa ON partesTrabajo.codigoEmpresa = empresa.codigoEmpresa) LEFT JOIN cpd ON partesTrabajo.codigoTrabajador = cpd.codigoTrabajador) LEFT JOIN itaTrabajador ON cpd.numAfiliacionSS = itaTrabajador.numAfiliacionSS) LEFT JOIN externo ON trabajador.codigoTrabajador = externo.codigoTrabajador) LEFT JOIN ett ON externo.codigoEtt = ett.codigoEtt
WHERE partesTrabajo.fechaParte = [Forms]![frmConsultaPartesTrabajo]![cboFecha]
    AND empresa.nombreEmpresa = [Forms]![frmConsultaPartesTrabajo]![cboEmpresa]
    AND ett.nombreEtt = [Forms]![frmConsultaPartesTrabajo]![cboETT]
    AND trabajador.codigoTipo = 2
    AND cpd.codigoEmpresa = empresa.codigoEmpresa;
;

-- Consulta: frmConsultaTrabajadoresInternosYExternos
SELECT trabajador.nombreCompleto, empresa.nombreEmpresa, IIf(Not IsNull(interno.codigoInterno),"INTERNO","EXTERNO") AS tipoTrabajador
FROM (((((trabajador LEFT JOIN interno ON trabajador.codigoTrabajador = interno.codigoTrabajador) LEFT JOIN contrato ON interno.codigoInterno = contrato.codInterno) LEFT JOIN empresa ON contrato.codEmpresa = empresa.codigoEmpresa) LEFT JOIN externo ON trabajador.codigoTrabajador = externo.codigoTrabajador) LEFT JOIN cpd ON externo.codigoExterno = cpd.codigoExterno) LEFT JOIN empresa AS empresa_externo ON cpd.codigoEmpresa = empresa_externo.codigoEmpresa
WHERE Nz(empresa.codigoEmpresa,empresa_externo.codigoEmpresa)=Forms!frmConsultaInternosYExternos!cmbEmpresa;
;

-- Consulta: frmTrabajadoresPorCuadrilla
SELECT trabajador.nombreCompleto, interno.fechaAlta, interno.fechaBaja, nombreCuadrilla.descripcion AS nombreCuadrilla
FROM (((eventual INNER JOIN interno ON eventual.codigoInterno = interno.codigoInterno) INNER JOIN trabajador ON interno.codigoTrabajador = trabajador.codigoTrabajador) INNER JOIN contrato ON interno.codigoInterno = contrato.codInterno) INNER JOIN nombreCuadrilla ON eventual.codigoCuadrilla = nombreCuadrilla.codigoCuadrilla
WHERE trabajador.codigoEstado = 1 AND nombreCuadrilla.codigoCuadrilla = [Forms]![frmConsultaCuadrilla]![cmbCuadrilla];
;

-- Consulta: frmTrabajadoresPorETT
SELECT trabajador.codigoTrabajador, trabajador.nombreCompleto, trabajador.dni, trabajador.fechaNacimiento, ett.nombreEtt
FROM (trabajador INNER JOIN externo ON trabajador.codigoTrabajador = externo.codigoTrabajador) INNER JOIN ett ON externo.codigoEtt = ett.codigoEtt
WHERE ett.codigoEtt = [Forms]![frmConsultaETT]![cboETT];
;

