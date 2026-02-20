const DESTINATION_FOLDER_ID = '1bw3dw-ybDURaynz5ip2fh5cg39VLUQFU';
const LOG_SHEET_NAME = "RespuestasFormulario";
const TEMPLATE_PRINCIPAL_ID = '1SPbF7r_1VLBtgHdDTVb0tpvAdPsr3EcT2so5pl_JkQg';
const TEMPLATE_ANEXO_ID = '1gbe4IQtmDtfLB1hi5r-IqVlhU59cyrmUTDEuCicE1X4';
const TEMPLATE_ACTIVIDAD_ID = '1SKprIHvSMWORpfYQwK_YuBVjeVUbD_zJI0Kbm2BjAA8';
const PREVIEW_FOLDER_ID = '1jcp94REmn7RwVOmGjdxkr8vbmvSVS33r';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gestión de Programas')
    .addItem('📊 Abrir Formulario Web', 'abrirLinkDirecto')
    .addToUi();
}

function abrirLinkDirecto() {
  const url = 'https://script.google.com/a/macros/municoquimbo.cl/s/AKfycbxtqaWWM8BRS99jRWgDcf4jEq1emrcdb2rWu1Hrhgo81m8NDBo6FcxIr3mz4osZTMaF7w/exec';
  const html = `<script>window.open("${url}", "_blank"); google.script.host.close();</script>`;
  const htmlOutput = HtmlService.createHtmlOutput(html);
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Abriendo formulario...');
}

// === NUEVA FUNCIÓN DE PREVISUALIZACIÓN ===
function createPreviewDocument(formData) {
  try {
    // 1. Obtener la carpeta de previsualización
    const previewFolder = DriveApp.getFolderById(PREVIEW_FOLDER_ID);

    // 2. Crear un nombre de archivo único con fecha y hora
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const fileName = `[PREVISUALIZAR] ${timestamp} - ${formData.programName.substring(0, 50)}`;

    // 3. Copiar la plantilla principal a la carpeta de previsualización
    const newFileId = DriveApp.getFileById(TEMPLATE_PRINCIPAL_ID)
                             .makeCopy(fileName, previewFolder)
                             .getId();

    // 4. Obtener la URL del nuevo documento
    const docUrl = DocumentApp.openById(newFileId).getUrl();

    // 5. REUTILIZAR tu lógica existente para rellenar el documento
    editarDocumentoPrincipalYAnexos(newFileId, formData);

    // 6. Devolver la URL al JavaScript del frontend
    return { docUrl: docUrl };

  } catch (e) {
    Logger.log(`Error en createPreviewDocument: ${e}`);
    throw new Error(`No se pudo crear la previsualización: ${e.message}`);
  }
}

function doGet(e) {
  return HtmlService.createTemplateFromFile('formulario_programa_comunitario.html')
    .evaluate()
    .setTitle("Formulario Presupuesto 2025")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// === FUNCIÓN PRINCIPAL DE GUARDADO ===
function processAndSaveForm(formData) {
  const submissionId = formData.submissionId;
  if (!submissionId) {
    throw new Error("Falta el ID de envío. Por favor, actualice la página y reintente.");
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); 
  } catch (e) {
    throw new Error("El servidor está ocupado. Por favor, espere unos segundos y reintente.");
  }

  const scriptProperties = PropertiesService.getScriptProperties();
  const existingResult = scriptProperties.getProperty(submissionId);

  // Idempotencia
  if (existingResult) {
    const parsedResult = JSON.parse(existingResult);
    if (parsedResult.status !== 'PROCESSING') {
        lock.releaseLock();
        return parsedResult;
    }
  }

  scriptProperties.setProperty(submissionId, JSON.stringify({ status: 'PROCESSING' }));

  try {
    // 1. GESTIÓN DE CARPETAS
    const parentFolder = DriveApp.getFolderById(DESTINATION_FOLDER_ID);
    const nextId = getNextCorrelativeId(parentFolder);
    const folderName = `${nextId} - ${formData.programName.substring(0, 50)}`;
    const mainFolder = parentFolder.createFolder(folderName);
    
    // === NUEVO: FORZAR PERMISOS DE LECTURA (VIEW) ===
    // Esto asegura que quien tenga el link solo pueda VER, no editar.
    try {
        mainFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(permError) {
        console.warn("Advertencia: No se pudieron establecer permisos públicos explícitos (posible restricción de dominio). La carpeta heredará permisos.", permError);
    }
    
    // 2. GENERACIÓN DEL DOCUMENTO PRINCIPAL
    const newFilePrincipalId = DriveApp.getFileById(TEMPLATE_PRINCIPAL_ID)
                                    .makeCopy(`${nextId} - Resumen del Programa - ${formData.programName}`, mainFolder)
                                    .getId();
    
    const docUrl = DocumentApp.openById(newFilePrincipalId).getUrl();
    editarDocumentoPrincipalYAnexos(newFilePrincipalId, formData);
    
    // 3. GUARDAR ARCHIVOS ADJUNTOS
    if (formData.attachments && formData.attachments.length > 0) {
      const adjuntosFolder = mainFolder.createFolder("Archivos Adjuntos");
      formData.attachments.forEach(fileInfo => {
        const employeeName = fileInfo.employeeName || 'Sin Nombre Asignado';
        let employeeFolder;
        const existingFolders = adjuntosFolder.getFoldersByName(employeeName);
        if (existingFolders.hasNext()) {
          employeeFolder = existingFolders.next();
        } else {
          employeeFolder = adjuntosFolder.createFolder(employeeName);
        }
        const decoded = Utilities.base64Decode(fileInfo.data);
        const blob = Utilities.newBlob(decoded, fileInfo.mimeType, fileInfo.fileName);
        employeeFolder.createFile(blob);
      });
    }

    // 4. GUARDAR EN SHEET
    try {
      saveDataToSheet(formData, nextId, mainFolder.getUrl());
    } catch (sheetError) {
      console.error(`Error guardando en Sheet (ID ${nextId}): ${sheetError}`);
      throw new Error("Se generaron los documentos, pero falló el registro en la Planilla Excel. Contacte a soporte para comentar la incidencia Muchas Gracias.");
    }
    enviarNotificacionNuevoPrograma(formData, mainFolder.getUrl());
    const successResponse = { 
      id: nextId, 
      folderUrl: mainFolder.getUrl(), 
      docUrl: docUrl 
    };

    scriptProperties.setProperty(submissionId, JSON.stringify(successResponse));
    return successResponse;

  } catch (e) {
    Logger.log(`ERROR GRAVE (Submission ID: ${submissionId}): ${e.toString()}`);
    scriptProperties.deleteProperty(submissionId);
    throw new Error(`Error en el servidor: ${e.message}`);
  } finally {
    lock.releaseLock();
  }
}

function editarDocumentoPrincipalYAnexos(docId, formData) {
  const doc = DocumentApp.openById(docId);
  const body = doc.getBody();

  // 1. Rellenar datos generales
  // === CAMBIO CLAVE: Usamos 'programNameFormatted' para el DOC si existe, si no, el normal ===
  body.replaceText('{{NOMBRE_PROGRAMA}}', formData.programNameFormatted || formData.programName || '');
  body.replaceText('{{CC}}', formData.cc || '');
  body.replaceText('{{DIRECCION_RESPONSABLE}}', formData.responsibleDirection || '');
  body.replaceText('{{UNIDAD_EJECUTANTE}}', formData.executingUnit || '');
  body.replaceText('{{ANTECEDENTES}}', formData.background || '');
  body.replaceText('{{OBJETIVO_GENERAL}}', formData.generalObjective || '');
  body.replaceText('{{OBJETIVOS_ESPECIFICOS}}', formData.specificObjectives || '');
  body.replaceText('{{BENEFICIARIOS_DIRECTOS}}', formData.directBeneficiaries || '');
  body.replaceText('{{TOTAL_BRUTO_MENSUAL}}', formData.totalMonthly || '');
  body.replaceText('{{TOTAL_BRUTO_PROGRAMA}}', formData.totalAnnual || '');
  body.replaceText('{{DURACION}}', formatarPeriodo(formData.durationStart, formData.durationEnd));
  body.replaceText('{{inicio}}', formData.durationStart || '');
  body.replaceText('{{termino}}', formData.durationEnd || '');
  body.replaceText('{{cuadrilla}}', formData.lugarRealizacion || '');

  // Crear una lista de texto con solo los nombres de las actividades.
  let listaNombresActividades = '';
  if (formData.activities && formData.activities.length > 0) {
    listaNombresActividades = formData.activities.map(activity => activity.name).join('\n');
  }
  body.replaceText('{{actividades}}', listaNombresActividades);

  // Marcar el checkbox del Área de Gestión
  ['02', '03', '04', '05', '06'].forEach(area => {
    body.replaceText(`{{A${area}}}`, area === formData.gestionArea ? 'X' : ' ');
  });

  // 2. Insertar tablas de actividades completas
  const anclaActividades = body.findText("{{ACTIVIDADES_AQUI}}");
  if (anclaActividades) {
    const anclaElemento = anclaActividades.getElement().getParent();
    const puntoDeInsercionInicialAct = body.getChildIndex(anclaElemento);
    let elementosInsertadosAct = 0;

    if (formData.activities && formData.activities.length > 0) {
      const actividadTemplateDoc = DocumentApp.openById(TEMPLATE_ACTIVIDAD_ID);
      const actividadTableTemplate = actividadTemplateDoc.getBody().getTables()[0];

      formData.activities.forEach((activity, index) => {
        const newActivityTable = actividadTableTemplate.copy();
        newActivityTable.replaceText('{{ACTIVIDAD}}', activity.name || '');
        newActivityTable.replaceText('{{DURACIONACTIVIDAD}}', activity.months ? activity.months.join(', ') : 'No especificado');

        let indiceInsercionTabla = puntoDeInsercionInicialAct + elementosInsertadosAct;
        body.insertTable(indiceInsercionTabla, newActivityTable);
        elementosInsertadosAct++;

        body.insertParagraph(indiceInsercionTabla + 1, "");
        elementosInsertadosAct++;
      });
    }
    anclaElemento.removeFromParent();
  } else {
    Logger.log("Advertencia: No se encontró el marcador {{ACTIVIDADES_AQUI}}.");
  }


  // 3. Insertar tablas de anexos de personal (SIN SALTOS DE PÁGINA FORZADOS)
  const anclaAnexos = body.findText("{{ANEXOS_AQUI}}");
  if (anclaAnexos) {
    const anclaElemento = anclaAnexos.getElement().getParent();
    const puntoDeInsercionInicialAnx = body.getChildIndex(anclaElemento);
    let elementosInsertadosAnx = 0; 

    if (formData.personnel && formData.personnel.length > 0) {
      const anexoTemplateDoc = DocumentApp.openById(TEMPLATE_ANEXO_ID);
      const anexoTableTemplate = anexoTemplateDoc.getBody().getTables()[0];

      formData.personnel.forEach((person, index) => {
        const newTable = anexoTableTemplate.copy();
        newTable.replaceText('{{NOMBRE_COMPLETO}}', person.name || '');
        newTable.replaceText('{{RUN}}', person.run || '');
        newTable.replaceText('{{FECHA_NACIMIENTO}}', person.birth || '');
        newTable.replaceText('{{DIRECCION}}', person.address || '');
        newTable.replaceText('{{SUELDO}}', person.salary || '');
        newTable.replaceText('{{FUNCION}}', person.func || '');
        newTable.replaceText('{{JORNADA}}', person.workday || '');
        newTable.replaceText('{{HORARIO}}', person.schedule || '');

        let indiceInsercionTabla = puntoDeInsercionInicialAnx + elementosInsertadosAnx;
        body.insertTable(indiceInsercionTabla, newTable);
        elementosInsertadosAnx++; 

        if (index < formData.personnel.length - 1) {
          body.insertParagraph(indiceInsercionTabla + 1, ""); 
          elementosInsertadosAnx++; 
        }
      });
    }
    anclaElemento.removeFromParent();
  } else {
    Logger.log("Advertencia: No se encontró el marcador {{ANEXOS_AQUI}}.");
  }
  
  // Limpieza de párrafos vacíos
  try {
    let numChildren = body.getNumChildren();
    for (let i = numChildren - 1; i >= 0; i--) {
      let element = body.getChild(i);
      if (element.getType() == DocumentApp.ElementType.PARAGRAPH) {
        let paragraph = element.asParagraph();
        if (paragraph.getText().trim() === "" && paragraph.getNumChildren() === 0) {
          paragraph.removeFromParent();
        } else {
          break;
        }
      } else {
        break;
      }
    }
  } catch (cleanErr) {
    Logger.log(`Error durante la limpieza de párrafos: ${cleanErr}`);
  }
  doc.saveAndClose();
}

function getNextCorrelativeId(parentFolder) {
  const folders = parentFolder.getFolders();
  let maxId = 0;
  while (folders.hasNext()) {
    const match = folders.next().getName().match(/^(\d+)\s*-.*/);
    if (match) {
      const id = parseInt(match[1], 10);
      if (id > maxId) maxId = id;
    }
  }
  return maxId + 1;
}

function saveDataToSheet(formData, responseId, folderUrl) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(LOG_SHEET_NAME);
    
    const headers = [
      "ID Envío", "Fecha Envío", "Tipo Programa", "Área Gestión", "Dirección Responsable", 
      "Unidad Ejecutante", "Nombre Programa", "Fecha Inicio", "Fecha Término", 
      "Antecedentes", "Objetivo General", "Objetivos Específicos", "Beneficiarios", 
      "RUN Funcionario", "Nombre Funcionario", "Fecha Nacimiento", "Dirección Funcionario", 
      "Sueldo Bruto Mensual", "Función", "Jornada", "Horario", "Nombre Archivo Adjunto", 
      "Total Bruto Mensual (Programa)", "Total Bruto Anual (Programa)", "URL Carpeta", "CORREO"
    ];

    if (!sheet) {
        sheet = ss.insertSheet(LOG_SHEET_NAME);
        sheet.appendRow(headers);
    }

    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy HH:mm:ss");
    
    const baseRowData = {
        "ID Envío": responseId,
        "Fecha Envío": timestamp,
        "Tipo Programa": formData.programType,
        "Área Gestión": formData.gestionArea,
        "Dirección Responsable": formData.responsibleDirection,
        "Unidad Ejecutante": formData.executingUnit,
        "Nombre Programa": formData.programName,
        "Fecha Inicio": formData.durationStart,
        "Fecha Término": formData.durationEnd,
        "Antecedentes": formData.background,
        "Objetivo General": formData.generalObjective,
        "Objetivos Específicos": formData.specificObjectives,
        "Beneficiarios": formData.directBeneficiaries,
        "Total Bruto Mensual (Programa)": formData.totalMonthly,
        "Total Bruto Anual (Programa)": formData.totalAnnual,
        "URL Carpeta": folderUrl,
        "CORREO": formData.userEmail
    };

    const hasPersonnel = formData.personnel && formData.personnel.length > 0;
    let rowsToAdd = [];

    if (hasPersonnel) {
        formData.personnel.forEach(person => {
            const personData = {
                ...baseRowData, 
                "RUN Funcionario": person.run,
                "Nombre Funcionario": person.name,
                "Fecha Nacimiento": person.birth,
                "Dirección Funcionario": person.address,
                "Sueldo Bruto Mensual": person.salary,
                "Función": person.func,
                "Jornada": person.workday,
                "Horario": person.schedule,
                "Nombre Archivo Adjunto": person.fileName || ''
            };
            rowsToAdd.push(headers.map(header => personData[header] || ""));
        });
    } else {
        rowsToAdd.push(headers.map(header => baseRowData[header] || ""));
    }

    if (rowsToAdd.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, headers.length).setValues(rowsToAdd);
    }
    SpreadsheetApp.flush(); 
}

function getProgramsForSelect() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("RespuestasFormulario");
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    const headers = data.shift(); 

    const colIdEnvio = headers.indexOf("ID Envío"); 
    const colNombre = headers.indexOf("Nombre Programa");
    const colAntecedentes = headers.indexOf("Antecedentes");
    const colObjGen = headers.indexOf("Objetivo General");
    const colObjEsp = headers.indexOf("Objetivos Específicos");
    const colBeneficiarios = headers.indexOf("Beneficiarios");
    const colAreaGestion = headers.indexOf("Área Gestión");
    const colDireccion = headers.indexOf("Dirección Responsable");
    const colUnidad = headers.indexOf("Unidad Ejecutante");
    const colUrlCarpeta = headers.indexOf("URL Carpeta");
    
    if (colNombre === -1 || colIdEnvio === -1) return [];

    const programasMap = {};

    data.forEach(row => {
      const nombre = row[colNombre];
      const idEnvio = row[colIdEnvio]; 

      if (nombre && String(nombre).trim() !== "" && idEnvio) {
        const nombreClean = String(nombre).trim();
        
        const currentData = {
           antecedentes: row[colAntecedentes] || "",
           objetivoGeneral: row[colObjGen] || "",
           objetivosEspecificos: row[colObjEsp] || "",
           beneficiarios: row[colBeneficiarios] || "",
           areaGestion: row[colAreaGestion] || "",
           direccion: row[colDireccion] || "",
           unidad: row[colUnidad] || "",
           urlCarpeta: row[colUrlCarpeta] || "https://drive.google.com/drive/folders/1Ov1fsJ7yA7GKCqg5Jt6DdVWDkzIhO7hJ"
        };

        if (!programasMap[nombreClean]) {
          programasMap[nombreClean] = {
            uniqueIds: new Set(),
            latestData: currentData
          };
        }
        
        programasMap[nombreClean].uniqueIds.add(String(idEnvio));
        programasMap[nombreClean].latestData = currentData;
      }
    });

    const result = Object.keys(programasMap).map(nombre => {
      const countUnique = programasMap[nombre].uniqueIds.size;
      return {
        id: nombre,
        text: nombre,
        anexoNumber: countUnique + 1, 
        data: programasMap[nombre].latestData
      };
    });

    return result.sort((a, b) => a.text.localeCompare(b.text));

  } catch (e) {
    Logger.log("Error en getProgramsForSelect: " + e);
    return [];
  }
}

function getPersonnelDataByRUT(rutInput) {
  try {
    if (!rutInput) return null;
    const cleanRutInput = String(rutInput).replace(/[.-]/g, "").toLowerCase();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("PRESTADORES DE SERVICIOS");
    if (!sheet) throw new Error('La hoja "PRESTADORES DE SERVICIOS" no fue encontrada.');
    
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();
    const headerMap = {
      rut: headers.indexOf("RUT"),
      nombre: headers.indexOf("NOMBRE COMPLETO"),
      fechaNac: headers.indexOf("FECHA DE NACIMIENTO"),
      direccion: headers.indexOf("DIRECCCION PARTICULAR"),
      sueldo: headers.indexOf("MONTO BRUTO"),
      funcion: headers.indexOf("FUNCION 2° SEMESTRE"),
      jornada: headers.indexOf("JORNADA"),
      horario: headers.indexOf("HORARIO")
    };

    if (headerMap.rut === -1) throw new Error("La columna 'RUT' no se encontró.");

    for (const row of data) {
      const sheetRUTValue = row[headerMap.rut];
      if (!sheetRUTValue) continue;
      const cleanSheetRUT = String(sheetRUTValue).replace(/[.-]/g, "").toLowerCase();
      
      if (cleanSheetRUT === cleanRutInput) {
        let fechaNacimiento = row[headerMap.fechaNac];
        if (fechaNacimiento instanceof Date) {
          fechaNacimiento = Utilities.formatDate(fechaNacimiento, Session.getScriptTimeZone(), "yyyy-MM-dd")
        }
        return {
          nombreCompleto: row[headerMap.nombre],
          run: sheetRUTValue,
          fechaNacimiento: fechaNacimiento,
          direccion: row[headerMap.direccion],
          sueldo: row[headerMap.sueldo],
          funcion: row[""],
          jornada: row[headerMap.jornada],
          horario: row[headerMap.horario]
        };
      }
    }
    return null;
  } catch (error) {
    Logger.log("Error en getPersonnelDataByRUT: " + error.toString());
    return null;
  }
}

function getDictionaryData() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DICCIONARIO");
    if (!sheet) throw new Error('La hoja "DICCIONARIO" no fue encontrada.');

    const data = sheet.getDataRange().getValues();
    const headers = data.shift();
    const dirIndex = headers.indexOf("DIRECCION");
    const depIndex = headers.indexOf("DEPARTAMENTO");
    const secIndex = headers.indexOf("SECCION");
    
    const parseEntry = (text) => {
      if (!text || typeof text !== 'string') return null;
      text = text.trim(); 
      if (text === "") return null; 

      const match = text.match(/^\((\d+)\)\s*(.+)/);
      if (match) {
        return { id: match[1], text: match[2].trim() }; 
      } else {
        return { id: text, text: text };
      }
    };

    const direcciones = {};
    const unidadesPorDireccion = {};

    data.forEach(row => {
      const dirData = parseEntry(row[dirIndex]);
      if (!dirData) return; 

      if (!direcciones[dirData.id]) {
        direcciones[dirData.id] = dirData;
        unidadesPorDireccion[dirData.id] = [];
      }
      
      const currentUnits = unidadesPorDireccion[dirData.id];

      const depData = parseEntry(row[depIndex]);
      if (depData) {
        if (!currentUnits.some(u => u.id === depData.id)) {
          currentUnits.push(depData);
        }
      }

      const secData = parseEntry(row[secIndex]);
      if (secData) {
        if (!currentUnits.some(u => u.id === secData.id)) {
          currentUnits.push(secData);
        }
      }
    });
    
    const sortedDirecciones = Object.values(direcciones).sort((a, b) => a.text.localeCompare(b.text));

    for (const dirId in unidadesPorDireccion) {
      unidadesPorDireccion[dirId].sort((a, b) => a.text.localeCompare(b.text));
    }

    return {
      direcciones: sortedDirecciones,
      unidades: unidadesPorDireccion
    };

  } catch (error) {
    Logger.log("Error grave en getDictionaryData: " + error.toString());
    return { direcciones: [], unidades: {} }; 
  }
}

function formatarPeriodo(fechaInicioStr, fechaFinStr) {
  if (!fechaInicioStr || !fechaFinStr) return '';
  
  try {
    const opcionesMes = { month: 'long' };
    const locale = 'es-ES'; 

    const fechaInicio = new Date(fechaInicioStr + 'T12:00:00Z'); 
    const fechaFin = new Date(fechaFinStr + 'T12:00:00Z');

    const mesInicio = fechaInicio.toLocaleDateString(locale, opcionesMes).toUpperCase();
    const mesFin = fechaFin.toLocaleDateString(locale, opcionesMes).toUpperCase();
    const anio = fechaFin.getFullYear();

    if (mesInicio === mesFin) {
      return `${mesInicio} ${anio}`;
    } else {
      return `DE ${mesInicio} A ${mesFin} ${anio}`;
    }
  } catch (e) {
    Logger.log("Error al formatear fecha: " + e.toString());
    return `${fechaInicioStr} al ${fechaFinStr}`; 
  }
}

function getPersonnelDataFromBackupSheet(rut) {
  const SPREADSHEET_ID = '1Aw2Y8_JtRe-bypoirE78miml-OiSMxV-9Py-v8mNwUE';
  const SHEET_NAME = 'REGISTRO_MAESTRO'; 
  
  const CALIDADES_PERMITIDAS = [
    'PRESTADORES DE SERVICIO',
    'PRESTADORES DE SERVICIO - BANDA LOS MENAS',
    'PRESTADORES DE SERVICIO - SIN MARCAJE',
    'PRESTADORES DE SERVICIO - CAMPEONES PARA COQUIMBO',
    'PRESTADORES DE SERVICIO - GENÉRICO'
  ];

  const COLUMNAS = {
    RUT: 'RUT',
    NOMBRE_COMPLETO: 'NOMBRE COMPLETO',
    FECHA_NACIMIENTO: 'FECHA DE NACIMIENTO',
    DOMICILIO: 'DOMICILIO', 
    MONTO_BRUTO: 'MONTO BRUTO',
    CALIDAD_CONTRACTUAL: 'CALIDAD CONTRACTUAL',
    JORNADA: 'JORNADA',
    HORARIO: 'HORARIO',
    FUNCION_1: 'FUNCION',
    FUNCION_2: 'PROGRAMA PRIMER SEMESTRE',
    FUNCION_3: 'FUNCION PRIMER SEMESTRE',
    FUNCION_4: 'FUNCION SEGUNDO SEMESTRE'
  };

  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) {
      throw new Error(`No se encontró la hoja: ${SHEET_NAME}`);
    }
    
    const data = sheet.getDataRange().getValues();
    const headers = data.shift(); 

    const headerMap = {};
    headers.forEach((header, index) => {
      for (const key in COLUMNAS) {
        if (COLUMNAS[key] === header) {
          headerMap[key] = index;
          break;
        }
      }
    });

    const rutLimpioBuscado = String(rut).replace(/[.-]/g, "").toLowerCase();

    for (const row of data) {
      const rutEnFila = String(row[headerMap.RUT] || '');
      const rutLimpioEnFila = rutEnFila.replace(/[.-]/g, "").toLowerCase();

      if (rutLimpioEnFila === rutLimpioBuscado) {
        
    const calidad = String(row[headerMap.CALIDAD_CONTRACTUAL] || '')
                        .replace(/\u00A0/g, ' ') 
                        .trim();

        if (!CALIDADES_PERMITIDAS.includes(calidad)) {
          console.warn(`RUT ${rut} encontrado pero filtrado por Calidad: "${calidad}"`); 
          continue; 
        }

        let funcionFinal = '';
        const f1 = row[headerMap.FUNCION_1] ? String(row[headerMap.FUNCION_1]).trim() : '';
        const f2 = row[headerMap.FUNCION_2] ? String(row[headerMap.FUNCION_2]).trim() : '';
        const f3 = row[headerMap.FUNCION_3] ? String(row[headerMap.FUNCION_3]).trim() : '';
        const f4 = row[headerMap.FUNCION_4] ? String(row[headerMap.FUNCION_4]).trim() : '';

        if (f1 && f1 !== '-') funcionFinal = f1;
        else if (f2 && f2 !== '-') funcionFinal = f2;
        else if (f3 && f3 !== '-') funcionFinal = f3;
        else if (f4 && f4 !== '-') funcionFinal = f4;
        
        let fechaNacimientoISO = '';
        const fechaNac = row[headerMap.FECHA_NACIMIENTO];
        if (fechaNac && fechaNac instanceof Date) {
          fechaNacimientoISO = Utilities.formatDate(fechaNac, "GMT", "yyyy-MM-dd");
        }

        const dataObject = {
          run: rutEnFila, 
          nombreCompleto: row[headerMap.NOMBRE_COMPLETO] || '',
          fechaNacimiento: fechaNacimientoISO,
          direccion: row[headerMap.DOMICILIO] || '',
          sueldo: row[headerMap.MONTO_BRUTO] || 0,
          funcion: funcionFinal,
          jornada: row[headerMap.JORNADA] || '',
          horario: row[headerMap.HORARIO] || ''
        };
        return dataObject; 
      }
    }
    return null;
  } catch (e) {
    console.error(`Error en getPersonnelDataFromBackupSheet: ${e}`);
    return null; 
  }
}

function checkExistingRegistration(rutInput) {
  try {
    if (!rutInput) return null;
    
    const cleanRutInput = String(rutInput).replace(/[.-]/g, "").toLowerCase();
    
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET_NAME);
    if (!sheet) {
      throw new Error(`La hoja "${LOG_SHEET_NAME}" no fue encontrada.`);
    }
    
    const data = sheet.getDataRange().getValues();
    const headers = data.shift(); 
    
    const rutIndex = headers.indexOf("RUN Funcionario");
    const programIndex = headers.indexOf("Nombre Programa");

    if (rutIndex === -1) {
      throw new Error("La columna 'RUN Funcionario' no se encontró en RespuestasFormulario.");
    }
    if (programIndex === -1) {
      throw new Error("La columna 'Nombre Programa' no se encontró en RespuestasFormulario.");
    }

    for (let i = data.length - 1; i >= 0; i--) {
      const row = data[i];
      const sheetRUTValue = row[rutIndex];
      if (!sheetRUTValue) continue;
      
      const cleanSheetRUT = String(sheetRUTValue).replace(/[.-]/g, "").toLowerCase();
      
      if (cleanSheetRUT === cleanRutInput) {
        const programName = row[programIndex];
        Logger.log(`RUT ${rutInput} encontrado en el programa: ${programName}`);
        return programName; 
      }
    }
    
    Logger.log(`RUT ${rutInput} no encontrado en ${LOG_SHEET_NAME}.`);
    return null; 

  } catch (e) {
    Logger.log(`Error en checkExistingRegistration: ${e}`);
    return null; 
  }
}