// ============================================================
//  EPH – BASE PERSONAS | Script de transformación en M
//  Reemplazo de nombres de columnas y valores categóricos
//  Basado en: Diseño de Registros EPH – INDEC
// ============================================================
//
//  INSTRUCCIONES DE USO:
//  1. En Power Query, crear una consulta que refiera a un archivo de la EPH, o incluso a una carpeta (para combinar estos archivos y trabajar con una serie temporal)
//  2. Abrir el Editor Avanzado y pegar este código completo.
// ============================================================
//  PASO 1 – RENOMBRE DE COLUMNAS
//  Formato: {"NombreOriginal", "NombreDescriptivo"}
// ============================================================

    RenombreColumnas = Table.RenameColumns(
        EncabezadosOriginales,
        {
            // --- Identificación ---
            {"CODUSU",       "Codigo_Vivienda"},
            {"NRO_HOGAR",    "Nro_Hogar"},
            {"COMPONENTE",   "Nro_Componente"},
            {"H15",          "Entrevista_Individual_Realizada"},
            {"ANO4",         "Anio_Relevamiento"},
            {"TRIMESTRE",    "Trimestre"},
            {"REGION",       "Region"},
            {"MAS_500",      "Aglomerado_Tamaño"},
            {"AGLOMERADO",   "Aglomerado_Codigo"},
            {"PONDERA",      "Ponderacion"},

            // --- Características del hogar ---
            {"CH03",         "Parentesco"},
            {"CH04",         "Sexo"},
            {"CH05",         "Fecha_Nacimiento"},
            {"CH06",         "Edad"},
            {"CH07",         "Estado_Civil"},
            {"CH08",         "Cobertura_Medica"},
            {"CH09",         "Sabe_Leer_Escribir"},
            {"CH10",         "Asistencia_Educativa"},
            {"CH11",         "Tipo_Establecimiento_Educativo"},
            {"CH12",         "Nivel_Educativo_Cursa_Curso"},
            {"CH13",         "Finalizo_Nivel"},
            {"CH14",         "Ultimo_Anio_Aprobado"},
            {"CH15",         "Lugar_Nacimiento"},
            {"CH15_COD",     "Lugar_Nacimiento_Codigo"},
            {"CH16",         "Lugar_Residencia_Hace5Anios"},
            {"CH16_COD",     "Lugar_Residencia_Hace5Anios_Codigo"},
            {"NIVEL_ED",     "Nivel_Educativo"},

            // --- Condición de actividad ---
            {"ESTADO",       "Condicion_Actividad"},
            {"CAT_OCUP",     "Categoria_Ocupacional"},
            {"CAT_INAC",     "Categoria_Inactividad"},
            {"IMPUTA",       "Caso_Imputado"},

            // --- Búsqueda de trabajo ---
            {"PP02C1",       "Busqueda_Contactos_Entrevistas"},
            {"PP02C2",       "Busqueda_CV_Avisos"},
            {"PP02C3",       "Busqueda_Establecimientos"},
            {"PP02C4",       "Busqueda_Por_Cuenta_Propia"},
            {"PP02C5",       "Busqueda_Carteles_Barrio"},
            {"PP02C6",       "Busqueda_Parientes_Amigos"},
            {"PP02C7",       "Busqueda_Bolsas_Agencias"},
            {"PP02C8",       "Busqueda_Otra_Forma"},
            {"PP02E",        "Motivo_No_Busqueda_30dias"},
            {"PP02H",        "Busco_Trabajo_Ultimos12meses"},
            {"PP02I",        "Trabajo_Ultimos12meses"},

            // --- Ocupados semana de referencia ---
            {"PP03C",        "Cantidad_Empleos"},
            {"PP03D",        "Nro_Ocupaciones"},
            {"PP3E_TOT",     "Hs_Trabajadas_Ocup_Principal"},
            {"PP3F_TOT",     "Hs_Trabajadas_Otras_Ocup"},
            {"PP03G",        "Queria_Trabajar_Mas_Horas"},
            {"PP03H",        "Disponibilidad_Mas_Horas"},
            {"PP03I",        "Busco_Mas_Horas_30dias"},
            {"PP03J",        "Busco_Otro_Empleo"},
            {"INTENSI",      "Intensidad_Ocupacion"},

            // --- Ocupación principal ---
            {"PP04A",        "Sector_Empresa"},
            {"PP04B_COD",    "Rama_Actividad_Codigo"},
            {"PP04B1",       "Serv_Domestico_Casa_Familia"},
            {"PP04B2",       "Serv_Domestico_Cant_Casas"},
            {"PP04B3_MES",   "Ant_Empleo_Meses"},
            {"PP04B3_ANO",   "Ant_Empleo_Anios"},
            {"PP04B3_DIA",   "Ant_Empleo_Dias"},
            {"PP04C",        "Tamaño_Empresa"},
            {"PP04C99",      "Tamaño_Empresa_Agrupado"},
            {"PP04D_COD",    "Ocupacion_Codigo_CNO"},
            {"PP04G",        "Lugar_Tareas"},

            // --- Independientes ---
            {"PP05B2_MES",   "Indep_Antiguedad_Meses"},
            {"PP05B2_ANO",   "Indep_Antiguedad_Anios"},
            {"PP05B2_DIA",   "Indep_Antiguedad_Dias"},
            {"PP05C_1",      "Indep_Maquinarias"},
            {"PP05C_2",      "Indep_Local"},
            {"PP05C_3",      "Indep_Vehiculo"},
            {"PP05E",        "Indep_Gastos_3meses"},
            {"PP05F",        "Indep_Tipo_Clientes"},
            {"PP05H",        "Indep_Duracion_Empleo"},

            // --- Ingresos independientes ---
            {"PP06A",        "Indep_Tiene_Socios"},
            {"PP06C",        "Indep_Ingreso_Sin_Socios"},
            {"PP06D",        "Indep_Ingreso_Con_Socios"},
            {"PP06E",        "Indep_Tipo_Sociedad"},
            {"PP06H",        "Indep_Actividad_Familiar"},

            // --- Asalariados ---
            {"PP07A",        "Asal_Antiguedad_Empleo"},
            {"PP07C",        "Asal_Tiene_Finalizacion"},
            {"PP07D",        "Asal_Duracion_Contrato"},
            {"PP07E",        "Asal_Tipo_Contrato"},
            {"PP07F1",       "Asal_Beneficio_Comida"},
            {"PP07F2",       "Asal_Beneficio_Vivienda"},
            {"PP07F3",       "Asal_Beneficio_Producto"},
            {"PP07F4",       "Asal_Beneficio_Otro"},
            {"PP07F5",       "Asal_Sin_Beneficios"},
            {"PP07G1",       "Asal_Vacaciones_Pagas"},
            {"PP07G2",       "Asal_Aguinaldo"},
            {"PP07G3",       "Asal_Dias_Enfermedad_Pagos"},
            {"PP07G4",       "Asal_Obra_Social"},
            {"PP07G_59",     "Asal_Sin_Derechos_Laborales"},
            {"PP07H",        "Asal_Descuento_Jubilatorio"},
            {"PP07I",        "Asal_Aporte_Propio_Jubilacion"},
            {"PP07J",        "Asal_Turno_Trabajo"},
            {"PP07K",        "Asal_Tipo_Recibo"},

            // --- Ingresos asalariados ---
            {"PP08D1",       "Asal_Ingreso_Total_Mes"},
            {"PP08D4",       "Asal_Ingreso_Tickets"},
            {"PP08F1",       "Asal_Ingreso_Comisiones"},
            {"PP08F2",       "Asal_Ingreso_Propinas"},
            {"PP08J1",       "Asal_Ingreso_Aguinaldo"},
            {"PP08J2",       "Asal_Ingreso_Bonif_No_Hab"},
            {"PP08J3",       "Asal_Ingreso_Retroactivos"},

            // --- Movimientos interurbanos ---
            {"PP09A",        "Mov_GBA_CABA_Lugar_Trabajo"},
            {"PP09A_ESP",    "Mov_GBA_CABA_Descripcion"},
            {"PP09B",        "Mov_Interurb_Trabaja_Ciudad"},
            {"PP09C",        "Mov_Interurb_Otro_Lugar"},
            {"PP09C_ESP",    "Mov_Interurb_Descripcion"},

            // --- Desocupados ---
            {"PP10A",        "Desoc_Tiempo_Busqueda"},
            {"PP10C",        "Desoc_Changa_Durante_Busqueda"},
            {"PP10D",        "Desoc_Trabajo_Alguna_Vez"},
            {"PP10E",        "Desoc_Tiempo_Desde_Ultimo_Trabajo"},

            // --- Última ocupación desocupados ---
            {"PP11A",        "UltOcup_Sector_Empresa"},
            {"PP11B_COD",    "UltOcup_Rama_Actividad_Codigo"},
            {"PP11B1",       "UltOcup_Serv_Domestico"},
            {"PP11B2_MES",   "UltOcup_Duracion_Meses"},
            {"PP11B2_ANO",   "UltOcup_Duracion_Anios"},
            {"PP11B2_DIA",   "UltOcup_Duracion_Dias"},
            {"PP11C",        "UltOcup_Tamaño_Empresa"},
            {"PP11C99",      "UltOcup_Tamaño_Empresa_Agrupado"},
            {"PP11D_COD",    "UltOcup_Ocupacion_Codigo_CNO"},
            {"PP11G_ANO",    "UltOcup_Continuidad_Anios"},
            {"PP11G_MES",    "UltOcup_Continuidad_Meses"},
            {"PP11G_DIA",    "UltOcup_Continuidad_Dias"},
            {"PP11L",        "UltOcup_Motivo_Fin_Indep"},
            {"PP11L1",       "UltOcup_Tipo_Trabajo"},
            {"PP11M",        "UltOcup_Tipo_Contrato"},
            {"PP11N",        "UltOcup_Descuento_Jubilatorio"},
            {"PP11O",        "UltOcup_Motivo_Fin_Asal"},
            {"PP11P",        "UltOcup_Cerro_Empresa"},
            {"PP11Q",        "UltOcup_Unica_Persona_Desvinculada"},
            {"PP11R",        "UltOcup_Telegrama"},
            {"PP11S",        "UltOcup_Cobro_Indemnizacion"},
            {"PP11T",        "UltOcup_Seguro_Desempleo"},

            // --- Ingresos ---
            {"P21",          "Ingreso_Ocup_Principal"},
            {"DECOCUR",      "Decil_Ing_OcupPpal_TotalEPH"},
            {"IDECOCUR",     "Decil_Ing_OcupPpal_Interior"},
            {"RDECOCUR",     "Decil_Ing_OcupPpal_Region"},
            {"GDECOCUR",     "Decil_Ing_OcupPpal_Aglo500mas"},
            {"PDECOCUR",     "Decil_Ing_OcupPpal_AglomMenos500"},
            {"ADECOCUR",     "Decil_Ing_OcupPpal_Aglomerado"},
            {"PONDIIO",      "Ponderador_Ing_OcupPpal"},
            {"TOT_P12",      "Ingreso_Otras_Ocupaciones"},
            {"P47T",         "Ingreso_Total_Individual"},
            {"DECINDR",      "Decil_Ing_TotalInd_TotalEPH"},
            {"IDECINDR",     "Decil_Ing_TotalInd_Interior"},
            {"RDECINDR",     "Decil_Ing_TotalInd_Region"},
            {"GDECINDR",     "Decil_Ing_TotalInd_Aglo500mas"},
            {"PDECINDR",     "Decil_Ing_TotalInd_AglomMenos500"},
            {"ADECINDR",     "Decil_Ing_TotalInd_Aglomerado"},
            {"PONDII",       "Ponderador_Ing_TotalInd"},

            // --- Ingresos no laborales ---
            {"V2_M",         "Ing_Jubilacion_Pension"},
            {"V3_M",         "Ing_Indemnizacion_Despido"},
            {"V4_M",         "Ing_Seguro_Desempleo"},
            {"V5_M",         "Ing_Subsidio_Ayuda_Social"},
            {"V8_M",         "Ing_Alquiler"},
            {"V9_M",         "Ing_Ganancias_Negocio_NoTrabajado"},
            {"V10_M",        "Ing_Intereses_Inversiones"},
            {"V11_M",        "Ing_Beca_Estudio"},
            {"V12_M",        "Ing_Cuotas_Alimentos"},
            {"V18_M",        "Ing_Otros_No_Laborales"},
            {"V19_AM",       "Ing_Trabajo_Menores"},
            {"V21_M",        "Ing_Aguinaldo_No_Laboral"},
            {"T_VI",         "Total_Ingresos_No_Laborales"},

            // --- Ingreso familiar ---
            {"ITF",          "Ingreso_Total_Familiar"},
            {"DECIFR",       "Decil_ITF_TotalEPH"},
            {"IDECIFR",      "Decil_ITF_Interior"},
            {"RDECIFR",      "Decil_ITF_Region"},
            {"GDECIFR",      "Decil_ITF_Aglo500mas"},
            {"PDECIFR",      "Decil_ITF_AglomMenos500"},
            {"ADECIFR",      "Decil_ITF_Aglomerado"},
            {"IPCF",         "Ingreso_PerCapita_Familiar"},
            {"DECCFR",       "Decil_IPCF_TotalEPH"},
            {"IDECCFR",      "Decil_IPCF_Interior"},
            {"RDECCFR",      "Decil_IPCF_Region"},
            {"GDECCFR",      "Decil_IPCF_Aglo500mas"},
            {"PDECCFR",      "Decil_IPCF_AglomMenos500"},
            {"ADECCFR",      "Decil_IPCF_Aglomerado"},
            {"PONDIH",       "Ponderador_ITF_IPCF"}
        },
        MissingField.Ignore   // Ignora columnas ausentes sin romper la consulta
    ),

    // ============================================================
    //  PASO 2 – REEMPLAZO DE VALORES CATEGÓRICOS
    //  Se trabaja sobre los nombres ya renombrados del Paso 1
    // ============================================================

    // --- Trimestre ---
    Rep_Trimestre = Table.ReplaceValue(RenombreColumnas,
        each [Trimestre], each
            if [Trimestre] = "1" or [Trimestre] = 1 then "1er Trimestre"
            else if [Trimestre] = "2" or [Trimestre] = 2 then "2do Trimestre"
            else if [Trimestre] = "3" or [Trimestre] = 3 then "3er Trimestre"
            else if [Trimestre] = "4" or [Trimestre] = 4 then "4to Trimestre"
            else [Trimestre],
        Replacer.ReplaceValue, {"Trimestre"}),

    // --- Región ---
    Rep_Region = Table.ReplaceValue(Rep_Trimestre,
        each [Region], each
            if [Region] = "1"  or [Region] = 1  then "Gran Buenos Aires"
            else if [Region] = "40" or [Region] = 40 then "Noroeste"
            else if [Region] = "41" or [Region] = 41 then "Nordeste"
            else if [Region] = "42" or [Region] = 42 then "Cuyo"
            else if [Region] = "43" or [Region] = 43 then "Pampeana"
            else if [Region] = "44" or [Region] = 44 then "Patagónica"
            else [Region],
        Replacer.ReplaceValue, {"Region"}),

    // --- Aglomerado tamaño ---
    Rep_Aglo500 = Table.ReplaceValue(Rep_Region,
        each [Aglomerado_Tamaño], each
            if [Aglomerado_Tamaño] = "N" then "Menos de 500.000 hab."
            else if [Aglomerado_Tamaño] = "S" then "500.000 hab. y más"
            else [Aglomerado_Tamaño],
        Replacer.ReplaceValue, {"Aglomerado_Tamaño"}),

    // --- Aglomerado código ---
    Rep_Aglomerado = Table.ReplaceValue(Rep_Aglo500,
        each [Aglomerado_Codigo], each
            let v = [Aglomerado_Codigo]
            in if v = "2"  or v = 2  then "Gran La Plata"
            else if v = "3"  or v = 3  then "Bahía Blanca - Cerri"
            else if v = "4"  or v = 4  then "Gran Rosario"
            else if v = "5"  or v = 5  then "Gran Santa Fe"
            else if v = "6"  or v = 6  then "Gran Paraná"
            else if v = "7"  or v = 7  then "Posadas"
            else if v = "8"  or v = 8  then "Gran Resistencia"
            else if v = "9"  or v = 9  then "Cdro. Rivadavia - R.Tilly"
            else if v = "10" or v = 10 then "Gran Mendoza"
            else if v = "12" or v = 12 then "Corrientes"
            else if v = "13" or v = 13 then "Gran Córdoba"
            else if v = "14" or v = 14 then "Concordia"
            else if v = "15" or v = 15 then "Formosa"
            else if v = "17" or v = 17 then "Neuquén – Plottier"
            else if v = "18" or v = 18 then "S. del Estero - La Banda"
            else if v = "19" or v = 19 then "Jujuy - Palpalá"
            else if v = "20" or v = 20 then "Río Gallegos"
            else if v = "22" or v = 22 then "Gran Catamarca"
            else if v = "23" or v = 23 then "Salta"
            else if v = "25" or v = 25 then "La Rioja"
            else if v = "26" or v = 26 then "San Luis - El Chorrillo"
            else if v = "27" or v = 27 then "Gran San Juan"
            else if v = "29" or v = 29 then "Gran Tucumán - T. Viejo"
            else if v = "30" or v = 30 then "Santa Rosa - Toay"
            else if v = "31" or v = 31 then "Ushuaia - Río Grande"
            else if v = "32" or v = 32 then "Ciudad de Bs. As."
            else if v = "33" or v = 33 then "Partidos del GBA"
            else if v = "34" or v = 34 then "Mar del Plata - Batán"
            else if v = "36" or v = 36 then "Río Cuarto"
            else if v = "38" or v = 38 then "San Nicolás – Villa Constitución"
            else if v = "91" or v = 91 then "Rawson – Trelew"
            else if v = "93" or v = 93 then "Viedma – Carmen de Patagones"
            else v,
        Replacer.ReplaceValue, {"Aglomerado_Codigo"}),

    // --- Entrevista individual ---
    Rep_H15 = Table.ReplaceValue(Rep_Aglomerado,
        each [Entrevista_Individual_Realizada], each
            if [Entrevista_Individual_Realizada] = "1" or [Entrevista_Individual_Realizada] = 1 then "Sí"
            else if [Entrevista_Individual_Realizada] = "2" or [Entrevista_Individual_Realizada] = 2 then "No"
            else [Entrevista_Individual_Realizada],
        Replacer.ReplaceValue, {"Entrevista_Individual_Realizada"}),

    // --- Parentesco ---
    Rep_Parentesco = Table.ReplaceValue(Rep_H15,
        each [Parentesco], each
            let v = [Parentesco]
            in if v = "1"  or v = 1  then "Jefe/a"
            else if v = "2"  or v = 2  then "Cónyuge/Pareja"
            else if v = "3"  or v = 3  then "Hijo/Hijastro/a"
            else if v = "4"  or v = 4  then "Yerno/Nuera"
            else if v = "5"  or v = 5  then "Nieto/a"
            else if v = "6"  or v = 6  then "Madre/Padre"
            else if v = "7"  or v = 7  then "Suegro/a"
            else if v = "8"  or v = 8  then "Hermano/a"
            else if v = "9"  or v = 9  then "Otros Familiares"
            else if v = "10" or v = 10 then "No Familiares"
            else v,
        Replacer.ReplaceValue, {"Parentesco"}),

    // --- Sexo ---
    Rep_Sexo = Table.ReplaceValue(Rep_Parentesco,
        each [Sexo], each
            if [Sexo] = "1" or [Sexo] = 1 then "Varón"
            else if [Sexo] = "2" or [Sexo] = 2 then "Mujer"
            else [Sexo],
        Replacer.ReplaceValue, {"Sexo"}),

    // --- Estado civil ---
    Rep_EstCivil = Table.ReplaceValue(Rep_Sexo,
        each [Estado_Civil], each
            let v = [Estado_Civil]
            in if v = "1" or v = 1 then "Unido/a"
            else if v = "2" or v = 2 then "Casado/a"
            else if v = "3" or v = 3 then "Separado/a o Divorciado/a"
            else if v = "4" or v = 4 then "Viudo/a"
            else if v = "5" or v = 5 then "Soltero/a"
            else v,
        Replacer.ReplaceValue, {"Estado_Civil"}),

    // --- Cobertura médica ---
    Rep_Cobertura = Table.ReplaceValue(Rep_EstCivil,
        each [Cobertura_Medica], each
            let v = [Cobertura_Medica]
            in if v = "1"   or v = 1   then "Obra social (incluye PAMI)"
            else if v = "2"   or v = 2   then "Mutual/Prepaga/Servicio de emergencia"
            else if v = "3"   or v = 3   then "Planes y seguros públicos"
            else if v = "4"   or v = 4   then "No paga ni le descuentan"
            else if v = "9"   or v = 9   then "Ns./Nr."
            else if v = "12"  or v = 12  then "Obra social y Mutual/Prepaga"
            else if v = "13"  or v = 13  then "Obra social y Planes públicos"
            else if v = "23"  or v = 23  then "Mutual/Prepaga y Planes públicos"
            else if v = "123" or v = 123 then "Obra social, Mutual/Prepaga y Planes públicos"
            else v,
        Replacer.ReplaceValue, {"Cobertura_Medica"}),

    // --- Sabe leer y escribir ---
    Rep_Leer = Table.ReplaceValue(Rep_Cobertura,
        each [Sabe_Leer_Escribir], each
            if [Sabe_Leer_Escribir] = "1" or [Sabe_Leer_Escribir] = 1 then "Sí"
            else if [Sabe_Leer_Escribir] = "2" or [Sabe_Leer_Escribir] = 2 then "No"
            else if [Sabe_Leer_Escribir] = "3" or [Sabe_Leer_Escribir] = 3 then "Menor de 2 años"
            else [Sabe_Leer_Escribir],
        Replacer.ReplaceValue, {"Sabe_Leer_Escribir"}),

    // --- Asistencia educativa ---
    Rep_Asistencia = Table.ReplaceValue(Rep_Leer,
        each [Asistencia_Educativa], each
            if [Asistencia_Educativa] = "1" or [Asistencia_Educativa] = 1 then "Sí, asiste"
            else if [Asistencia_Educativa] = "2" or [Asistencia_Educativa] = 2 then "No asiste, pero asistió"
            else if [Asistencia_Educativa] = "3" or [Asistencia_Educativa] = 3 then "Nunca asistió"
            else [Asistencia_Educativa],
        Replacer.ReplaceValue, {"Asistencia_Educativa"}),

    // --- Tipo establecimiento educativo ---
    Rep_TipoEstab = Table.ReplaceValue(Rep_Asistencia,
        each [Tipo_Establecimiento_Educativo], each
            if [Tipo_Establecimiento_Educativo] = "1" or [Tipo_Establecimiento_Educativo] = 1 then "Público"
            else if [Tipo_Establecimiento_Educativo] = "2" or [Tipo_Establecimiento_Educativo] = 2 then "Privado"
            else if [Tipo_Establecimiento_Educativo] = "9" or [Tipo_Establecimiento_Educativo] = 9 then "Ns./Nr."
            else [Tipo_Establecimiento_Educativo],
        Replacer.ReplaceValue, {"Tipo_Establecimiento_Educativo"}),

    // --- Nivel educativo que cursa/cursó ---
    Rep_NivEdCursa = Table.ReplaceValue(Rep_TipoEstab,
        each [Nivel_Educativo_Cursa_Curso], each
            let v = [Nivel_Educativo_Cursa_Curso]
            in if v = "1" or v = 1 then "Jardín/Preescolar"
            else if v = "2" or v = 2 then "Primario"
            else if v = "3" or v = 3 then "EGB"
            else if v = "4" or v = 4 then "Secundario"
            else if v = "5" or v = 5 then "Polimodal"
            else if v = "6" or v = 6 then "Terciario"
            else if v = "7" or v = 7 then "Universitario"
            else if v = "8" or v = 8 then "Posgrado Universitario"
            else if v = "9" or v = 9 then "Educación especial (discapacitado)"
            else v,
        Replacer.ReplaceValue, {"Nivel_Educativo_Cursa_Curso"}),

    // --- Finalizó nivel ---
    Rep_FinNivel = Table.ReplaceValue(Rep_NivEdCursa,
        each [Finalizo_Nivel], each
            if [Finalizo_Nivel] = "1" or [Finalizo_Nivel] = 1 then "Sí"
            else if [Finalizo_Nivel] = "2" or [Finalizo_Nivel] = 2 then "No"
            else if [Finalizo_Nivel] = "9" or [Finalizo_Nivel] = 9 then "Ns./Nr."
            else [Finalizo_Nivel],
        Replacer.ReplaceValue, {"Finalizo_Nivel"}),

    // --- Lugar de nacimiento ---
    Rep_LugNac = Table.ReplaceValue(Rep_FinNivel,
        each [Lugar_Nacimiento], each
            let v = [Lugar_Nacimiento]
            in if v = "1" or v = 1 then "En esta localidad"
            else if v = "2" or v = 2 then "En otra localidad de esta provincia"
            else if v = "3" or v = 3 then "En otra provincia"
            else if v = "4" or v = 4 then "En un país limítrofe"
            else if v = "5" or v = 5 then "En otro país"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Lugar_Nacimiento"}),

    // --- Lugar de residencia hace 5 años ---
    Rep_LugRes5 = Table.ReplaceValue(Rep_LugNac,
        each [Lugar_Residencia_Hace5Anios], each
            let v = [Lugar_Residencia_Hace5Anios]
            in if v = "1" or v = 1 then "En esta localidad"
            else if v = "2" or v = 2 then "En otra localidad de esta provincia"
            else if v = "3" or v = 3 then "En otra provincia"
            else if v = "4" or v = 4 then "En un país limítrofe"
            else if v = "5" or v = 5 then "En otro país"
            else if v = "6" or v = 6 then "No había nacido"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Lugar_Residencia_Hace5Anios"}),

    // --- Nivel educativo (variable derivada) ---
    Rep_NivelEd = Table.ReplaceValue(Rep_LugRes5,
        each [Nivel_Educativo], each
            let v = [Nivel_Educativo]
            in if v = "1" or v = 1 then "Primaria Incompleta"
            else if v = "2" or v = 2 then "Primaria Completa"
            else if v = "3" or v = 3 then "Secundaria Incompleta"
            else if v = "4" or v = 4 then "Secundaria Completa"
            else if v = "5" or v = 5 then "Superior/Universitaria Incompleta"
            else if v = "6" or v = 6 then "Superior/Universitaria Completa"
            else if v = "7" or v = 7 then "Sin instrucción"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Nivel_Educativo"}),

    // --- Condición de actividad ---
    Rep_Estado = Table.ReplaceValue(Rep_NivelEd,
        each [Condicion_Actividad], each
            let v = [Condicion_Actividad]
            in if v = "0" or v = 0 then "No respuesta (cuestionario individual)"
            else if v = "1" or v = 1 then "Ocupado"
            else if v = "2" or v = 2 then "Desocupado"
            else if v = "3" or v = 3 then "Inactivo"
            else if v = "4" or v = 4 then "Menor de 10 años"
            else v,
        Replacer.ReplaceValue, {"Condicion_Actividad"}),

    // --- Categoría ocupacional ---
    Rep_CatOcup = Table.ReplaceValue(Rep_Estado,
        each [Categoria_Ocupacional], each
            let v = [Categoria_Ocupacional]
            in if v = "1" or v = 1 then "Patrón"
            else if v = "2" or v = 2 then "Cuenta propia"
            else if v = "3" or v = 3 then "Obrero o empleado"
            else if v = "4" or v = 4 then "Trabajador familiar sin remuneración"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Categoria_Ocupacional"}),

    // --- Categoría de inactividad ---
    Rep_CatInac = Table.ReplaceValue(Rep_CatOcup,
        each [Categoria_Inactividad], each
            let v = [Categoria_Inactividad]
            in if v = "1" or v = 1 then "Jubilado/Pensionado"
            else if v = "2" or v = 2 then "Rentista"
            else if v = "3" or v = 3 then "Estudiante"
            else if v = "4" or v = 4 then "Ama de casa"
            else if v = "5" or v = 5 then "Menor de 6 años"
            else if v = "6" or v = 6 then "Discapacitado"
            else if v = "7" or v = 7 then "Otros"
            else v,
        Replacer.ReplaceValue, {"Categoria_Inactividad"}),

    // --- Intensidad de ocupación ---
    Rep_Intensi = Table.ReplaceValue(Rep_CatInac,
        each [Intensidad_Ocupacion], each
            let v = [Intensidad_Ocupacion]
            in if v = "1" or v = 1 then "Subocupado por insuficiencia horaria"
            else if v = "2" or v = 2 then "Ocupado pleno"
            else if v = "3" or v = 3 then "Sobreocupado"
            else if v = "4" or v = 4 then "Ocupado que no trabajó en la semana"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Intensidad_Ocupacion"}),

    // --- Sector empresa (ocupación principal) ---
    Rep_SectorEmp = Table.ReplaceValue(Rep_Intensi,
        each [Sector_Empresa], each
            if [Sector_Empresa] = "1" or [Sector_Empresa] = 1 then "Estatal"
            else if [Sector_Empresa] = "2" or [Sector_Empresa] = 2 then "Privada"
            else if [Sector_Empresa] = "3" or [Sector_Empresa] = 3 then "Otro tipo"
            else [Sector_Empresa],
        Replacer.ReplaceValue, {"Sector_Empresa"}),

    // --- Tamaño empresa (agrupado) ---
    Rep_TamEmpAg = Table.ReplaceValue(Rep_SectorEmp,
        each [Tamaño_Empresa_Agrupado], each
            let v = [Tamaño_Empresa_Agrupado]
            in if v = "1" or v = 1 then "Hasta 5 personas"
            else if v = "2" or v = 2 then "De 6 a 40 personas"
            else if v = "3" or v = 3 then "Más de 40 personas"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Tamaño_Empresa_Agrupado"}),

    // --- Motivo no búsqueda (30 días) ---
    Rep_MotivoNoBusq = Table.ReplaceValue(Rep_TamEmpAg,
        each [Motivo_No_Busqueda_30dias], each
            let v = [Motivo_No_Busqueda_30dias]
            in if v = "1" or v = 1 then "Está suspendido"
            else if v = "2" or v = 2 then "Ya tiene trabajo asegurado"
            else if v = "3" or v = 3 then "Se cansó de buscar"
            else if v = "4" or v = 4 then "Hay poco trabajo en esta época"
            else if v = "5" or v = 5 then "Otras razones"
            else v,
        Replacer.ReplaceValue, {"Motivo_No_Busqueda_30dias"}),

    // --- Cantidad de empleos ---
    Rep_CantEmpleos = Table.ReplaceValue(Rep_MotivoNoBusq,
        each [Cantidad_Empleos], each
            if [Cantidad_Empleos] = "1" or [Cantidad_Empleos] = 1 then "Un solo empleo"
            else if [Cantidad_Empleos] = "2" or [Cantidad_Empleos] = 2 then "Más de un empleo"
            else [Cantidad_Empleos],
        Replacer.ReplaceValue, {"Cantidad_Empleos"}),

    // --- Quería trabajar más horas ---
    Rep_MasHoras = Table.ReplaceValue(Rep_CantEmpleos,
        each [Queria_Trabajar_Mas_Horas], each
            if [Queria_Trabajar_Mas_Horas] = "1" or [Queria_Trabajar_Mas_Horas] = 1 then "Sí"
            else if [Queria_Trabajar_Mas_Horas] = "2" or [Queria_Trabajar_Mas_Horas] = 2 then "No"
            else [Queria_Trabajar_Mas_Horas],
        Replacer.ReplaceValue, {"Queria_Trabajar_Mas_Horas"}),

    // --- Disponibilidad más horas ---
    Rep_DispHoras = Table.ReplaceValue(Rep_MasHoras,
        each [Disponibilidad_Mas_Horas], each
            let v = [Disponibilidad_Mas_Horas]
            in if v = "1" or v = 1 then "Podía trabajarlas esa semana"
            else if v = "2" or v = 2 then "Podía empezar en dos semanas"
            else if v = "3" or v = 3 then "No podía trabajar más horas"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Disponibilidad_Mas_Horas"}),

    // --- Lugar de tareas ---
    Rep_LugarTareas = Table.ReplaceValue(Rep_DispHoras,
        each [Lugar_Tareas], each
            let v = [Lugar_Tareas]
            in if v = "1"  or v = 1  then "Local/oficina/establecimiento/negocio/taller/chacra"
            else if v = "2"  or v = 2  then "Puesto o kiosco fijo callejero"
            else if v = "3"  or v = 3  then "Vehículo (bicicleta/moto/auto/barco)"
            else if v = "4"  or v = 4  then "Vehículo de transporte de personas/mercaderías"
            else if v = "5"  or v = 5  then "Obras de construcción/infraestructura/minería"
            else if v = "6"  or v = 6  then "En esta vivienda (sin lugar exclusivo)"
            else if v = "7"  or v = 7  then "En la vivienda del socio o patrón"
            else if v = "8"  or v = 8  then "En el domicilio/local de los clientes"
            else if v = "9"  or v = 9  then "En la calle/espacios públicos/ambulante"
            else if v = "10" or v = 10 then "En otro lugar"
            else v,
        Replacer.ReplaceValue, {"Lugar_Tareas"}),

    // --- Recursos independientes ---
    Rep_IndepRecursos = Table.ReplaceValue(
        Table.ReplaceValue(
            Table.ReplaceValue(Rep_LugarTareas,
                each [Indep_Maquinarias], each
                    if [Indep_Maquinarias] = "1" or [Indep_Maquinarias] = 1 then "Propio (del negocio)"
                    else if [Indep_Maquinarias] = "2" or [Indep_Maquinarias] = 2 then "Prestado/alquilado"
                    else if [Indep_Maquinarias] = "3" or [Indep_Maquinarias] = 3 then "No tiene"
                    else [Indep_Maquinarias],
                Replacer.ReplaceValue, {"Indep_Maquinarias"}),
            each [Indep_Local], each
                if [Indep_Local] = "1" or [Indep_Local] = 1 then "Propio (del negocio)"
                else if [Indep_Local] = "2" or [Indep_Local] = 2 then "Prestado/alquilado"
                else if [Indep_Local] = "3" or [Indep_Local] = 3 then "No tiene"
                else [Indep_Local],
            Replacer.ReplaceValue, {"Indep_Local"}),
        each [Indep_Vehiculo], each
            if [Indep_Vehiculo] = "1" or [Indep_Vehiculo] = 1 then "Propio (del negocio)"
            else if [Indep_Vehiculo] = "2" or [Indep_Vehiculo] = 2 then "Prestado/alquilado"
            else if [Indep_Vehiculo] = "3" or [Indep_Vehiculo] = 3 then "No tiene"
            else [Indep_Vehiculo],
        Replacer.ReplaceValue, {"Indep_Vehiculo"}),

    // --- Duración empleo independiente ---
    Rep_IndepDuracion = Table.ReplaceValue(Rep_IndepRecursos,
        each [Indep_Duracion_Empleo], each
            let v = [Indep_Duracion_Empleo]
            in if v = "1" or v = 1 then "Menos de 1 mes"
            else if v = "2" or v = 2 then "De 1 a 3 meses"
            else if v = "3" or v = 3 then "Más de 3 a 6 meses"
            else if v = "4" or v = 4 then "Más de 6 meses a 1 año"
            else if v = "5" or v = 5 then "Más de 1 a 5 años"
            else if v = "6" or v = 6 then "Más de 5 años"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Indep_Duracion_Empleo"}),

    // --- Tipo clientes independiente ---
    Rep_IndepClientes = Table.ReplaceValue(Rep_IndepDuracion,
        each [Indep_Tipo_Clientes], each
            if [Indep_Tipo_Clientes] = "6" or [Indep_Tipo_Clientes] = 6 then "Un solo cliente"
            else if [Indep_Tipo_Clientes] = "7" or [Indep_Tipo_Clientes] = 7 then "Distintos clientes (incluye público en general)"
            else [Indep_Tipo_Clientes],
        Replacer.ReplaceValue, {"Indep_Tipo_Clientes"}),

    // --- Tipo sociedad independiente ---
    Rep_IndepSociedad = Table.ReplaceValue(Rep_IndepClientes,
        each [Indep_Tipo_Sociedad], each
            let v = [Indep_Tipo_Sociedad]
            in if v = "1" or v = 1 then "Sociedad jurídicamente constituida (SA, SRL, etc.)"
            else if v = "2" or v = 2 then "Sociedad de otra forma legal"
            else if v = "3" or v = 3 then "Sociedad convenida de palabra"
            else v,
        Replacer.ReplaceValue, {"Indep_Tipo_Sociedad"}),

    // --- Antigüedad empleo asalariado ---
    Rep_AsalAntiguedad = Table.ReplaceValue(Rep_IndepSociedad,
        each [Asal_Antiguedad_Empleo], each
            let v = [Asal_Antiguedad_Empleo]
            in if v = "1" or v = 1 then "Menos de 1 mes"
            else if v = "2" or v = 2 then "1 a 3 meses"
            else if v = "3" or v = 3 then "Más de 3 a 6 meses"
            else if v = "4" or v = 4 then "Más de 6 a 12 meses"
            else if v = "5" or v = 5 then "Más de 1 a 5 años"
            else if v = "6" or v = 6 then "Más de 5 años"
            else if v = "9" or v = 9 then "Ns./Nr."
            else v,
        Replacer.ReplaceValue, {"Asal_Antiguedad_Empleo"}),

    // --- Tiene finalización / tipo contrato ---
    Rep_AsalContrato = Table.ReplaceValue(
        Table.ReplaceValue(Rep_AsalAntiguedad,
            each [Asal_Tiene_Finalizacion], each
                if [Asal_Tiene_Finalizacion] = "1" or [Asal_Tiene_Finalizacion] = 1 then "Sí (changa/transitorio/por tarea)"
                else if [Asal_Tiene_Finalizacion] = "2" or [Asal_Tiene_Finalizacion] = 2 then "No (permanente/fijo/estable)"
                else if [Asal_Tiene_Finalizacion] = "9" or [Asal_Tiene_Finalizacion] = 9 then "Ns./Nr."
                else [Asal_Tiene_Finalizacion],
            Replacer.ReplaceValue, {"Asal_Tiene_Finalizacion"}),
        each [Asal_Tipo_Contrato], each
            let v = [Asal_Tipo_Contrato]
            in if v = "1" or v = 1 then "Plan de empleo"
            else if v = "2" or v = 2 then "Período de prueba"
            else if v = "3" or v = 3 then "Beca/Pasantía/Aprendizaje"
            else if v = "4" or v = 4 then "Ninguno de estos"
            else v,
        Replacer.ReplaceValue, {"Asal_Tipo_Contrato"}),

    // --- Turno de trabajo ---
    Rep_Turno = Table.ReplaceValue(Rep_AsalContrato,
        each [Asal_Turno_Trabajo], each
            if [Asal_Turno_Trabajo] = "1" or [Asal_Turno_Trabajo] = 1 then "De día (mañana/tarde)"
            else if [Asal_Turno_Trabajo] = "2" or [Asal_Turno_Trabajo] = 2 then "De noche"
            else if [Asal_Turno_Trabajo] = "3" or [Asal_Turno_Trabajo] = 3 then "Otro (rotativo/guardias con franco)"
            else [Asal_Turno_Trabajo],
        Replacer.ReplaceValue, {"Asal_Turno_Trabajo"}),

    // --- Tipo de recibo ---
    Rep_Recibo = Table.ReplaceValue(Rep_Turno,
        each [Asal_Tipo_Recibo], each
            let v = [Asal_Tipo_Recibo]
            in if v = "1" or v = 1 then "Recibo con sello/membrete/firma del empleador"
            else if v = "2" or v = 2 then "Papel/recibo sin nada"
            else if v = "3" or v = 3 then "Entrega factura"
            else if v = "4" or v = 4 then "No da ni recibe nada"
            else if v = "5" or v = 5 then "No cobra (trabajador sin pago/ad-honorem)"
            else v,
        Replacer.ReplaceValue, {"Asal_Tipo_Recibo"}),

    // --- Sector empresa última ocupación (desocupados) ---
    Rep_UltSector = Table.ReplaceValue(Rep_Recibo,
        each [UltOcup_Sector_Empresa], each
            if [UltOcup_Sector_Empresa] = "1" or [UltOcup_Sector_Empresa] = 1 then "Estatal"
            else if [UltOcup_Sector_Empresa] = "2" or [UltOcup_Sector_Empresa] = 2 then "Privada"
            else if [UltOcup_Sector_Empresa] = "3" or [UltOcup_Sector_Empresa] = 3 then "Otro tipo"
            else [UltOcup_Sector_Empresa],
        Replacer.ReplaceValue, {"UltOcup_Sector_Empresa"}),

    // --- Motivo fin última ocupación (independientes) ---
    Rep_UltMotIndep = Table.ReplaceValue(Rep_UltSector,
        each [UltOcup_Motivo_Fin_Indep], each
            let v = [UltOcup_Motivo_Fin_Indep]
            in if v = "1" or v = 1 then "Falta de clientes/clientes que no pagan"
            else if v = "2" or v = 2 then "Falta de capital/equipamiento"
            else if v = "3" or v = 3 then "Trabajo estacional"
            else if v = "4" or v = 4 then "Gastos demasiado altos"
            else if v = "5" or v = 5 then "Otras causas laborales"
            else if v = "6" or v = 6 then "Jubilación/Retiro"
            else if v = "7" or v = 7 then "Causas personales (matrimonio/embarazo/estudio/enfermedad)"
            else v,
        Replacer.ReplaceValue, {"UltOcup_Motivo_Fin_Indep"}),

    // --- Motivo fin última ocupación (asalariados) ---
    Rep_UltMotAsal = Table.ReplaceValue(Rep_UltMotIndep,
        each [UltOcup_Motivo_Fin_Asal], each
            let v = [UltOcup_Motivo_Fin_Asal]
            in if v = "1"  or v = 1  then "Despido/cierre de empresa"
            else if v = "2"  or v = 2  then "Retiro voluntario sector público"
            else if v = "3"  or v = 3  then "Jubilación"
            else if v = "4"  or v = 4  then "Fin de trabajo temporario/estacional"
            else if v = "5"  or v = 5  then "Le pagaban poco/no le pagaban"
            else if v = "6"  or v = 6  then "Malas condiciones laborales"
            else if v = "7"  or v = 7  then "Renuncia obligada/pactada"
            else if v = "8"  or v = 8  then "Otras causas laborales"
            else if v = "9"  or v = 9  then "Razones personales"
            else v,
        Replacer.ReplaceValue, {"UltOcup_Motivo_Fin_Asal"}),

    // --- Tiempo de búsqueda (desocupados) ---
    Rep_TiempoBusq = Table.ReplaceValue(Rep_UltMotAsal,
        each [Desoc_Tiempo_Busqueda], each
            let v = [Desoc_Tiempo_Busqueda]
            in if v = "1" or v = 1 then "Menos de 1 mes"
            else if v = "2" or v = 2 then "De 1 a 3 meses"
            else if v = "3" or v = 3 then "Más de 3 a 6 meses"
            else if v = "4" or v = 4 then "Más de 6 a 12 meses"
            else if v = "5" or v = 5 then "Más de 1 año"
            else v,
        Replacer.ReplaceValue, {"Desoc_Tiempo_Busqueda"}),

    // --- Tiempo desde último trabajo (desocupados) ---
    Rep_TiempoUltTrab = Table.ReplaceValue(Rep_TiempoBusq,
        each [Desoc_Tiempo_Desde_Ultimo_Trabajo], each
            let v = [Desoc_Tiempo_Desde_Ultimo_Trabajo]
            in if v = "1" or v = 1 then "Menos de 1 mes"
            else if v = "2" or v = 2 then "De 1 a 3 meses"
            else if v = "3" or v = 3 then "Más de 3 a 6 meses"
            else if v = "4" or v = 4 then "Más de 6 a 12 meses"
            else if v = "5" or v = 5 then "Más de 1 a 3 años"
            else if v = "6" or v = 6 then "Más de 3 años"
            else v,
        Replacer.ReplaceValue, {"Desoc_Tiempo_Desde_Ultimo_Trabajo"}),

    // --- Mov. interurbanos GBA/CABA ---
    Rep_MovGBA = Table.ReplaceValue(Rep_TiempoUltTrab,
        each [Mov_GBA_CABA_Lugar_Trabajo], each
            let v = [Mov_GBA_CABA_Lugar_Trabajo]
            in if v = "1" or v = 1 then "Ciudad de Buenos Aires"
            else if v = "2" or v = 2 then "Partidos del GBA"
            else if v = "3" or v = 3 then "Ambos"
            else if v = "4" or v = 4 then "En otro lugar"
            else v,
        Replacer.ReplaceValue, {"Mov_GBA_CABA_Lugar_Trabajo"}),

    // ============================================================
    //  RESULTADO FINAL
    // ============================================================

    Resultado = Rep_MovGBA

in
    Resultado
