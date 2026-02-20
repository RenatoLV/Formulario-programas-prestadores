/**
 * Configuración de destinatarios para notificaciones
 */
const NOTIFICATION_RECIPIENTS = [
  "ymellador@municoquimbo.cl",
  "claudiaencalada@municoquimbo.cl",
  "mbarriosa@municoquimbo.cl",
  "bastian.figueroa@municoquimbo.cl",
  "nespinozav@municoquimbo.cl",
  "tdiazv@municoquimbo.cl"
];

/**
 * Mapeo de códigos de Área de Gestión a Texto legible
 */
const AREA_MAP = {
  '02': 'Servicio a La Comunidad',
  '03': 'Actividades Municipales',
  '04': 'Programas Sociales',
  '05': 'Programas Recreacionales',
  '06': 'Programas Culturales'
};

/**
 * Función principal para enviar la notificación de nuevo programa
 * @param {Object} formData - Datos del formulario
 * @param {String} folderUrl - URL de la carpeta generada en Drive (opcional)
 */
function enviarNotificacionNuevoPrograma(formData, folderUrl) {
  try {
    // Protección contra ejecución manual sin datos
    if (!formData) throw new Error("No se recibieron datos (formData es undefined). Usa 'probarNotificacionManual' para pruebas.");

    // 1. Preparar datos para el correo
    const nombrePrograma = formData.programNameFormatted || formData.programName || "Sin Nombre";
    const areaCodigo = formData.gestionArea || "00";
    const areaTexto = AREA_MAP[areaCodigo] || `Código ${areaCodigo}`;
    
    // === CORRECCIÓN: DEFINIMOS LAS VARIABLES FALTANTES ===
    const direccionResponsable = formData.responsibleDirection || "No especificada";
    const unidadEjecutante = formData.executingUnit || "No especificada";
    // =====================================================

    // Usamos explícitamente el campo userEmail del formulario como "correoResponsable"
    const correoResponsable = formData.userEmail || "no-reply@municoquimbo.cl";
    const urlCarpeta = folderUrl || "#";
    
    // 2. Asunto del correo
    const subject = `[NUEVO PROGRAMA] Se ha cargado: ${nombrePrograma}`;

    // 3. Cuerpo del correo en HTML
    const htmlBody = `
      <div style="font-family: Arial, sans-serif; color: #333; max-width: 600px; border: 1px solid #e0e0e0; border-radius: 8px; overflow: hidden;">
        <div style="background-color: #005A9C; padding: 20px; text-align: center;">
          <h2 style="color: #ffffff; margin: 0;">Nuevo Programa Recibido</h2>
        </div>
        <div style="padding: 20px;">
          <p>Estimados,</p>
          <p>Se ha registrado un nuevo programa o anexo en el sistema de Presupuestos 2026.</p>
          
          <table style="width: 100%; border-collapse: collapse; margin-top: 15px;">
            <tr>
              <td style="padding: 8px; border-bottom: 1px solid #eee; font-weight: bold; width: 40%;">Nombre Programa:</td>
              <td style="padding: 8px; border-bottom: 1px solid #eee;">${nombrePrograma}</td>
            </tr>
            <tr>
              <td style="padding: 8px; border-bottom: 1px solid #eee; font-weight: bold;">Área de Gestión:</td>
              <td style="padding: 8px; border-bottom: 1px solid #eee;">${areaCodigo} - ${areaTexto}</td>
            </tr>
            <tr>
              <td style="padding: 8px; border-bottom: 1px solid #eee; font-weight: bold;">Dirección Responsable:</td>
              <td style="padding: 8px; border-bottom: 1px solid #eee;">${direccionResponsable}</td>
            </tr>
            <tr>
              <td style="padding: 8px; border-bottom: 1px solid #eee; font-weight: bold;">Unidad Ejecutante:</td>
              <td style="padding: 8px; border-bottom: 1px solid #eee;">${unidadEjecutante}</td>
            </tr>
            <tr>
              <td style="padding: 8px; border-bottom: 1px solid #eee; font-weight: bold;">Correo Responsable:</td>
              <td style="padding: 8px; border-bottom: 1px solid #eee;">
                <a href="mailto:${correoResponsable}" style="color: #005A9C;">${correoResponsable}</a>
              </td>
            </tr>
             <tr>
              <td style="padding: 8px; border-bottom: 1px solid #eee; font-weight: bold;">Carpeta Drive:</td>
              <td style="padding: 8px; border-bottom: 1px solid #eee;">
                <a href="${urlCarpeta}" style="background-color: #28a745; color: white; padding: 5px 10px; text-decoration: none; border-radius: 4px; font-size: 12px;">Abrir Carpeta</a>
              </td>
            </tr>
          </table>

          <p style="margin-top: 20px; font-size: 12px; color: #777;">
            Este es un correo automático generado por el sistema de Gestión de Programas.
            <br>
            Responsable del envío (declarado en formulario): ${correoResponsable}
          </p>
        </div>
      </div>
    `;

    // 4. Enviar correo (Todos en un solo hilo)
    const destinatariosUnidos = NOTIFICATION_RECIPIENTS.join(',');

    MailApp.sendEmail({
      to: destinatariosUnidos,
      subject: subject,
      htmlBody: htmlBody,
      name: "Sistema Gestión Programas (Automático)",
      replyTo: correoResponsable
    });

    console.log(`Notificación enviada exitosamente a: ${destinatariosUnidos} para el programa: ${nombrePrograma}`);

  } catch (e) {
    console.error(`Error al enviar notificación de correo: ${e.message}`);
    // Importante: Si esto se llama desde el código manual, relanzamos el error para verlo en pantalla
    if (!formData) throw e;
  }
}

/**
 * FUNCIÓN PARA PRUEBAS MANUALES Y AUTORIZACIÓN
 */
function probarNotificacionManual() {
  const datosFalsos = {
    programName: "Programa de Prueba (Manual)",
    programNameFormatted: "Programa de Prueba (Manual) - ANEXO TEST",
    gestionArea: "02",
    userEmail: "ejemplo.responsable@municoquimbo.cl",
    responsibleDirection: "Dirección de Desarrollo Comunitario", // Datos de prueba
    executingUnit: "Departamento de Cultura" // Datos de prueba
  };
  
  const urlFalsa = "https://drive.google.com";
  
  console.log("Iniciando prueba de envío...");
  enviarNotificacionNuevoPrograma(datosFalsos, urlFalsa);
  console.log("Prueba finalizada. Revisa tu bandeja de salida o la de los destinatarios.");
}