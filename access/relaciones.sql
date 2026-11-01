ALTER TABLE [contrato] ADD CONSTRAINT [departamentocontrato] FOREIGN KEY ([codDepartamento]) REFERENCES [departamento] ([codDepartamento]);

ALTER TABLE [contrato] ADD CONSTRAINT [empresacontrato] FOREIGN KEY ([codEmpresa]) REFERENCES [empresa] ([codigoEmpresa]);

ALTER TABLE [ita] ADD CONSTRAINT [ettita] FOREIGN KEY ([codigoEtt]) REFERENCES [ett] ([codigoEtt]);

ALTER TABLE [cpd] ADD CONSTRAINT [externocpd] FOREIGN KEY ([codigoExterno]) REFERENCES [externo] ([codigoExterno]);

ALTER TABLE [itaTrabajador] ADD CONSTRAINT [externoitaTrabajador] FOREIGN KEY ([codigoExterno]) REFERENCES [externo] ([codigoExterno]);

ALTER TABLE [trabajador] ADD CONSTRAINT [externotrabajador] FOREIGN KEY ([codigoTrabajador]) REFERENCES [externo] ([codigoTrabajador]);

ALTER TABLE [extranjeros] ADD CONSTRAINT [FK_extranjeros_nacionalidad] FOREIGN KEY ([codigoNacionalidad]) REFERENCES [nacionalidadTrabajador] ([codigoNacionalidad]);

ALTER TABLE [contrato] ADD CONSTRAINT [internocontrato] FOREIGN KEY ([codInterno]) REFERENCES [interno] ([codigoInterno]);

ALTER TABLE [eventual] ADD CONSTRAINT [internoeventual] FOREIGN KEY ([codigointerno]) REFERENCES [interno] ([codigoInterno]);

ALTER TABLE [trabajador] ADD CONSTRAINT [internotrabajador] FOREIGN KEY ([codigoTrabajador]) REFERENCES [interno] ([codigoTrabajador]);

ALTER TABLE [trabajador] ADD CONSTRAINT [nacionalidadTrabajadortrabajador] FOREIGN KEY ([codigoNacionalidad]) REFERENCES [nacionalidadTrabajador] ([codigoNacionalidad]);

ALTER TABLE [eventual] ADD CONSTRAINT [nombreCuadrillaeventual] FOREIGN KEY ([codigoCuadrilla]) REFERENCES [nombreCuadrilla] ([codigoCuadrilla]);

ALTER TABLE [contrato] ADD CONSTRAINT [nombrePuestocontrato] FOREIGN KEY ([codPuesto]) REFERENCES [nombrePuesto] ([codigoPuesto]);

ALTER TABLE [trabajador] ADD CONSTRAINT [partesAsistenciatrabajador] FOREIGN KEY ([codigoTrabajador]) REFERENCES [partesAsistencia] ([codigoTrabajador]);

ALTER TABLE [interno] ADD CONSTRAINT [Rel_3570E6CA_CBF2_4A7C] FOREIGN KEY ([codigoZona]) REFERENCES [zona] ([codigoZona]);

ALTER TABLE [externo] ADD CONSTRAINT [Rel_6BE399A6_4CE3_4031] FOREIGN KEY ([codigoZona]) REFERENCES [zona] ([codigoZona]);

ALTER TABLE [externo] ADD CONSTRAINT [Rel_70E7D209_842E_40F4] FOREIGN KEY ([codigoEtt]) REFERENCES [ett] ([codigoEtt]);

ALTER TABLE [trabajador] ADD CONSTRAINT [Rel_97C158F1_2D9C_4917] FOREIGN KEY ([codigoTipo]) REFERENCES [tipoTrabajador] ([codigoTipo]);

ALTER TABLE [partesAsistencia] ADD CONSTRAINT [Rel_9FD0940E_3A21_497B] FOREIGN KEY ([codigoEmpresa]) REFERENCES [empresa] ([codigoEmpresa]);

ALTER TABLE [cpd] ADD CONSTRAINT [Rel_A338022D_3647_467B] FOREIGN KEY ([numAfiliacionSS]) REFERENCES [itaTrabajador] ([numAfiliacionSS]);

ALTER TABLE [interno] ADD CONSTRAINT [Rel_A602E2F0_EE61_4C3E] FOREIGN KEY ([codigoTipo]) REFERENCES [tipoTrabajador] ([codigoTipo]);

ALTER TABLE [partesTrabajo] ADD CONSTRAINT [Rel_B967CB63_F52E_47FB] FOREIGN KEY ([codigoEmpresa]) REFERENCES [empresa] ([codigoEmpresa]);

ALTER TABLE [cpd] ADD CONSTRAINT [Rel_BA036048_0B1D_453F] FOREIGN KEY ([codigoEmpresa]) REFERENCES [empresa] ([codigoEmpresa]);

ALTER TABLE [externo] ADD CONSTRAINT [Rel_BA937DA6_2B5D_4B72] FOREIGN KEY ([codigoTipo]) REFERENCES [tipoTrabajador] ([codigoTipo]);

ALTER TABLE [itaTrabajador] ADD CONSTRAINT [Rel_E28FA37D_E047_469B] FOREIGN KEY ([codigoIta]) REFERENCES [ita] ([codigoIta]);

ALTER TABLE [bajaTrabajador] ADD CONSTRAINT [tipoEstadobajaTrabajador] FOREIGN KEY ([codigoEstado]) REFERENCES [tipoEstado] ([codigoEstado]);

ALTER TABLE [trabajador] ADD CONSTRAINT [tipoEstadotrabajador] FOREIGN KEY ([codigoEstado]) REFERENCES [tipoEstado] ([codigoEstado]);

ALTER TABLE [eventual] ADD CONSTRAINT [tipoFijoeventual] FOREIGN KEY ([tipoFijo]) REFERENCES [tipoFijo] ([tipoFijo]);

ALTER TABLE [interno] ADD CONSTRAINT [tipoFijointerno] FOREIGN KEY ([codigoFijo]) REFERENCES [tipoFijo] ([tipoFijo]);

ALTER TABLE [bajaTrabajador] ADD CONSTRAINT [trabajadorbajaTrabajador] FOREIGN KEY ([codigoTrabajador]) REFERENCES [trabajador] ([codigoTrabajador]);

ALTER TABLE [extranjeros] ADD CONSTRAINT [trabajadorextranjeros] FOREIGN KEY ([codigoTrabajador]) REFERENCES [trabajador] ([codigoTrabajador]);

ALTER TABLE [partesTrabajo] ADD CONSTRAINT [trabajadorpartesTrabajo] FOREIGN KEY ([codigoTrabajador]) REFERENCES [trabajador] ([codigoTrabajador]);
