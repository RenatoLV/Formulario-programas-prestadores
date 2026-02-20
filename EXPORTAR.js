/**
 * ID de la hoja de cálculo FUENTE MAESTRA
 */
const SOURCE_SPREADSHEET_ID = '1YO9yrSC7gtLnmUrcfcM39tJ_5BN_BCsyiWloKAzFlc8';

/**
 * Nombre de la hoja de destino en el archivo actual
 */
const DEST_SHEET_NAME = 'PRESTADORES DE SERVICIOS';

/**
 * Nombres de las hojas (pestañas) a leer en la Fuente Maestra.
 */
const SOURCE_SHEET_NAMES = [
  'PRESTADORES DE SERVICIO',
  'ESCUELA DE VERANO',
  'BANDA LOS MENAS',
  'CAMPEONES PARA COQUIMBO',
  'SIN MARCAJE'
];

/**
 * Mapeo de columnas: Clave = Nombre en tu Consolidado, Valor = Array de posibles nombres en la Fuente.
 * El script buscará la primera coincidencia en la hoja de origen.
 */
const COLUMN_MAPPING = {
  'RUT': ['RUT'],
  'FECHA DE NACIMIENTO': ['FECHA DE NACIMIENTO', 'FECHA NACIMIENTO'],
  'NOMBRE COMPLETO': ['NOMBRE COMPLETO', 'NOMBRE'],
  'JORNADA': ['JORNADA', 'JORNADA 2025', 'JORNADA 2026'],
  'HORARIO': ['HORARIO', 'HORARIO 2025', 'HORARIO 2026'],
  'MONTO BRUTO': ['MONTO BRUTO', 'HONORARIOS', 'MONTO'],
  'DIRECCCION PARTICULAR': ['DOMICILIO', 'DIRECCION PARTICULAR', 'DIRECCIÓN PARTICULAR'], // Dirección de casa
  'FUNCION 2° SEMESTRE': ['FUNCION', 'FUNCION 2026', 'FUNCION SEGUNDO SEMESTRE', 'FUNCION PRIMER SEMESTRE', 'DESCRIPCION DE FUNCIONES'], // Prioridad a "FUNCION" general
  'DIRECCION': ['DIRECCION', 'DIRECCIÓN'], // Dirección Municipal (Unidad de trabajo)
  'DEPARTAMENTO': ['DEPARTAMENTO'],
  'SECCION': ['OFICINA', 'SECCION', 'UNIDAD']
};

/**
 * Crea el menú en la hoja de cálculo al abrirla.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Gestión Prestadores')
    .addItem('Actualizar Consolidado', 'consolidarDatos')
    .addToUi();
}

/**
 * Función principal para extraer, transformar y cargar los datos.
 */
function consolidarDatos() {
  const ui = SpreadsheetApp.getUi();
  const destSS = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Obtener o crear la hoja de destino
  let destSheet = destSS.getSheetByName(DEST_SHEET_NAME);
  if (!destSheet) {
    destSheet = destSS.insertSheet(DEST_SHEET_NAME);
  }

  // 2. Abrir la hoja fuente
  let sourceSS;
  try {
    sourceSS = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
  } catch (e) {
    ui.alert('Error: No se pudo abrir la Fuente Maestra. Verifica el ID y los permisos.');
    console.error(e);
    return;
  }

  // Preparar encabezados de salida (las claves del mapeo)
  const outputHeaders = Object.keys(COLUMN_MAPPING);
  let allRows = [];

  // 3. Iterar sobre cada hoja definida en SOURCE_SHEET_NAMES
  SOURCE_SHEET_NAMES.forEach(sheetName => {
    const sheet = sourceSS.getSheetByName(sheetName);
    if (!sheet) {
      console.warn(`La hoja "${sheetName}" no se encontró en la fuente.`);
      return;
    }

    // Obtener todos los datos de la hoja
    const dataRange = sheet.getDataRange();
    const data = dataRange.getValues();
    if (data.length < 1) return; // Hoja vacía

    // Identificar fila de encabezados (fila 1, índice 0)
    // Convertimos a mayúsculas y quitamos espacios extra para asegurar coincidencia
    const headers = data[0].map(h => String(h).toUpperCase().trim());
    
    // Mapear índices de columnas encontrados para esta hoja específica
    const colIndices = {};
    outputHeaders.forEach(outHeader => {
      const possibleNames = COLUMN_MAPPING[outHeader];
      let index = -1;
      
      // Buscar el índice de la columna en la hoja fuente
      for (let name of possibleNames) {
        index = headers.indexOf(name.toUpperCase());
        if (index !== -1) break;
      }
      colIndices[outHeader] = index;
    });

    // Identificar índice clave para validar si la fila está vacía (usamos RUT o NOMBRE)
    const rutIndex = colIndices['RUT'];
    const nombreIndex = colIndices['NOMBRE COMPLETO'];

    // Extraer datos fila por fila (empezando desde la fila 2, índice 1)
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      
      // Lógica de validación mejorada:
      // Si tenemos índice de RUT, verificamos que tenga dato.
      // Si no, verificamos Nombre. Si ambos están vacíos, saltamos la fila.
      let hasData = false;
      if (rutIndex !== -1 && row[rutIndex]) hasData = true;
      else if (nombreIndex !== -1 && row[nombreIndex]) hasData = true;
      
      // Si no encontramos columna RUT ni Nombre, o las celdas están vacías, probamos si la fila tiene ALGO de contenido
      if (!hasData) {
         // Verificación de respaldo: si toda la fila está vacía, saltar
         if (row.every(cell => cell === '')) continue;
         // Si tiene datos pero no en RUT/Nombre, decidimos si importarla. 
         // Generalmente, sin RUT o Nombre es basura, así que forzamos que tenga al menos uno de los dos si las columnas existen.
         if ((rutIndex !== -1 || nombreIndex !== -1) && !row[rutIndex] && !row[nombreIndex]) continue;
      }

      let newRow = [];
      outputHeaders.forEach(header => {
        const index = colIndices[header];
        let val = (index !== -1) ? row[index] : ''; // Si no encuentra columna, deja vacío
        
        // Limpieza básica de datos (opcional)
        if (typeof val === 'string') val = val.trim();
        
        newRow.push(val);
      });
      allRows.push(newRow);
    }
  });

  // 4. Escribir en la hoja de destino
  destSheet.clearContents(); // Limpia todo
  
  // Escribir encabezados
  destSheet.getRange(1, 1, 1, outputHeaders.length).setValues([outputHeaders])
    .setFontWeight('bold')
    .setBackground('#d9d9d9')
    .setBorder(true, true, true, true, true, true);

  // Escribir datos
  if (allRows.length > 0) {
    destSheet.getRange(2, 1, allRows.length, outputHeaders.length).setValues(allRows);
    // Ajustar ancho de columnas automáticamente
    destSheet.autoResizeColumns(1, outputHeaders.length);
    ui.alert(`Proceso completado con éxito.\nSe importaron ${allRows.length} registros en total.`);
  } else {
    ui.alert('No se encontraron datos válidos para importar.');
  }
}