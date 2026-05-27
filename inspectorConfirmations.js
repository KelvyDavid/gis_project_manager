/**
 * @fileoverview Sistema de Procesamiento de Confirmaciones de Fiscalización (Google Apps Script)
 * 
 * Este script automatiza la lectura y el registro de correos electrónicos enviados por los
 * fiscalizadores/inspectores de proyectos. Permite centralizar las aprobaciones y revisiones 
 * directamente en una hoja de cálculo sin necesidad de intervención manual.
 * 
 * Flujo Principal:
 * 1. Lee el directorio de fiscalizadores autorizados desde la pestaña "InspectorDirectory".
 * 2. Realiza una búsqueda en Gmail para recuperar hilos de conversación no leídos en la bandeja de entrada.
 * 3. Valida si el remitente de cada correo individual es un fiscalizador registrado en el directorio.
 * 4. Analiza el asunto del correo utilizando una expresión regular para corroborar que cumpla con el formato:
 *    "Proyecto [CódigoProyecto] - [NombreProyecto]".
 * 5. Si la validación es correcta:
 *    - Registra la confirmación en la pestaña "InspectorConfirmations" con el Código, Nombre,
 *      nombre del Fiscalizador y la Fecha de recepción del correo.
 *    - Marcar el correo electrónico como "Leído" para evitar procesamientos duplicados en futuras ejecuciones.
 *    - Clasifica el hilo de correo añadiendo la etiqueta "Revision de proyectos" y archivándolo del Inbox.
 * 
 * Requisitos y Configuración de Apps Script / Gmail:
 * - Debe existir una etiqueta llamada "Revision de proyectos" (o con la ortografía exacta sin tildes si así se creó)
 *   en la cuenta de Gmail del usuario que ejecuta el script.
 * - Se recomienda programar esta función mediante un activador por tiempo (Time-driven trigger)
 *   para ejecutarse periódicamente (ej. cada 10, 15 o 30 minutos).
 * 
 * @author Kelvy David / Equipo de Gestión de Proyectos
 * @version 1.1
 */

/**
 * Escanea la bandeja de entrada de Gmail en busca de correos de confirmación no leídos provenientes
 * de inspectores autorizados. Extrae el código del proyecto y registra la confirmación en la hoja de cálculo.
 */
function procesarCorreosFiscalizacion() {
    // ==========================================
    // 1. OBTENCIÓN DE CONTEXTO DE HOJAS
    // ==========================================
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Hoja que actúa como base de datos de inspectores autorizados y sus correos electrónicos
    const dirSheet = ss.getSheetByName("InspectorDirectory");
    
    // Hoja donde se guardarán las confirmaciones detectadas y validadas
    const confSheet = ss.getSheetByName("InspectorConfirmations");

    // ==========================================
    // 2. CREACIÓN DEL DIRECTORIO DE FISCALIZADORES
    // ==========================================
    const dirData = dirSheet.getDataRange().getValues();
    const directorio = {}; // Objeto de mapeo rápido { email: nombreCompleto }
    
    // Comenzamos en i = 1 para saltar la fila de encabezados
    for (let i = 1; i < dirData.length; i++) {
        const nombre = dirData[i][0]; // Columna A: Nombre del inspector
        const email = dirData[i][1];  // Columna B: Correo electrónico del inspector
        directorio[email] = nombre; 
    }

    // ==========================================
    // 3. BÚSQUEDA Y LECTURA DE CORREOS EN GMAIL
    // ==========================================
    // Busca únicamente hilos de conversación que contengan mensajes no leídos y estén en la bandeja de entrada (Inbox)
    const hilos = GmailApp.search("is:unread label:inbox");

    // Obtener la etiqueta de organización en Gmail para clasificar hilos procesados
    const etiqueta = GmailApp.getUserLabelByName("Revision de proyectos");

    // Procesar cada hilo de conversación recuperado
    hilos.forEach(hilo => {
        const mensajes = hilo.getMessages();
        let fueProcesado = false; // Bandera para determinar si el hilo requiere ser etiquetado/archivado

        // Evaluar cada mensaje dentro del hilo de forma individual
        mensajes.forEach(msg => {
            // Ignorar mensajes que ya hayan sido leídos
            if (!msg.isUnread()) return;

            // Extraer el correo del remitente limpiando el formato estándar de encabezado "Nombre <correo@dominio.com>"
            const remitenteRaw = msg.getFrom();
            const matchRemitente = remitenteRaw.match(/<([^>]+)>/);
            const remitente = matchRemitente ? matchRemitente[1] : remitenteRaw;
            
            const asunto = msg.getSubject();
            const fecha = msg.getDate();

            // ==========================================
            // 4. FILTROS Y VALIDACIONES DEL CORREO
            // ==========================================
            
            // Filtro A: Validar si el remitente pertenece al directorio de fiscalizadores autorizados
            if (directorio[remitente]) {
                
                // Filtro B: Validar formato del asunto: 'Proyecto XXXXXXXXX - *******************'
                // Sintaxis regex: Busca la palabra "Proyecto", seguida de uno o más espacios,
                // un código alfanumérico (Grupo 1), un guion medio con espacios a los lados,
                // y finalmente el nombre del proyecto hasta el fin de línea (Grupo 2).
                const regex = /Proyecto\s+([a-zA-Z0-9]+)\s+-\s+(.+)/i;
                const match = asunto.match(regex);
                Logger.log("Intento de coincidencia de asunto detectado: " + match);

                if (match) {
                    const codProyecto = match[1];     // Captura del primer grupo del regex
                    const nombreProyecto = match[2];  // Captura del segundo grupo del regex
                    const fiscalizador = directorio[remitente];

                    // ==========================================
                    // 5. REGISTRO Y ACTUALIZACIÓN EN GMAIL
                    // ==========================================
                    
                    // Añadir una nueva fila en InspectorConfirmations con los datos extraídos
                    confSheet.appendRow([codProyecto, nombreProyecto, fiscalizador, fecha]);

                    // Marcar el mensaje actual como leído para que no sea considerado en la siguiente ejecución
                    msg.markRead();
                    fueProcesado = true; // Activa la bandera para mover el hilo completo al final
                    Logger.log(`Confirmación registrada: ${codProyecto} por ${fiscalizador}`);
                }
            }
        });

        // ==========================================
        // 6. CLASIFICACIÓN Y ARCHIVADO DEL HILO
        // ==========================================
        // Si el hilo contenía al menos un mensaje procesado con éxito y la etiqueta existe en Gmail
        if (fueProcesado && etiqueta) {
            try {
                // Agregar etiqueta "Revision de proyectos" y quitar el hilo de la bandeja de entrada general
                hilo.addLabel(etiqueta);
                Logger.log("Hilo movido exitosamente a 'Revision de proyectos'");
            } catch (e) {
                Logger.log("Error al mover el hilo: " + e.message);
            }
        }
    });
}
