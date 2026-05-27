/**
 * @fileoverview Sistema de Recepción y Organización de Proyectos (Google Apps Script)
 * 
 * Este script se activa automáticamente mediante un activador "Al enviar el formulario" (On Form Submit)
 * vinculado a una hoja de cálculo de Google Sheets.
 * 
 * Flujo Principal:
 * 1. Valida si el correo electrónico del remitente está registrado e identificado como "Autorizado"
 *    en la pestaña "Auth_mails".
 * 2. Si el usuario no está autorizado:
 *    - Envía un correo electrónico notificando el rechazo.
 *    - Elimina de forma permanente los archivos adjuntos cargados a través del formulario para evitar fugas de información.
 *    - Elimina la fila de respuesta correspondiente en la hoja de cálculo.
 * 3. Si el usuario está autorizado:
 *    - Envía una notificación de recepción y confirmación del trámite.
 *    - Actualiza el estado ("Status") de la solicitud a "Pendiente".
 *    - Organiza un directorio estructurado en Google Drive:
 *        - Busca o crea una carpeta cronológica mensual (ej. "5. Mayo 2026") dentro de una carpeta raíz específica.
 *        - Crea una subcarpeta exclusiva para el proyecto nombrada con la Cédula del Proyecto.
 *    - Descarga y traslada los archivos adjuntos del formulario:
 *        - Copia los archivos a la carpeta del proyecto.
 *        - Detecta y remueve los archivos huérfanos/residuos que Google Forms suele almacenar en la raíz ("My Drive").
 *        - Purga el archivo temporal original de la carpeta por defecto de Forms.
 *    - Registra el enlace directo a la carpeta del proyecto en la columna correspondiente ("Link de la Carpeta") del Google Sheet.
 * 
 * Requisitos y Configuración de Apps Script:
 * - Requiere activar el Servicio Avanzado de Google Drive (Drive API v2) en la sección "Servicios" del editor de Apps Script.
 * - Requiere un activador instalable (Trigger) configurado para ejecutar `procesarEnvioFormulario` al enviar el formulario.
 * 
 * @author Kelvy David / Equipo de Gestión de Proyectos
 * @version 1.1
 */

/**
 * Procesa la solicitud enviada desde Google Forms. Realiza la validación de seguridad
 * por correo, organiza la estructura de almacenamiento y realiza la limpieza de archivos temporales.
 * 
 * @param {Object} e Evento de envío de formulario proporcionado por Google Sheets.
 * @param {Object} e.range Rango que representa la fila añadida con las respuestas.
 * @param {Object} e.namedValues Objeto llave-valor con las respuestas del formulario agrupadas por encabezado.
 */
function procesarEnvioFormulario(e) {
    try {
        // ==========================================
        // 1. OBTENCIÓN DE CONTEXTO DE HOJA Y FILA
        // ==========================================
        const answerSheet = e.range.getSheet();
        const filaActual = e.range.getRow();

        // Obtener la fila de encabezados dinámicamente para mapear columnas por nombre y evitar errores si el orden cambia
        const header = answerSheet.getRange(1, 1, 1, answerSheet.getLastColumn()).getValues()[0];

        // Extraer respuestas asociadas a los campos del formulario
        const respuestas = e.namedValues;

        // ==========================================
        // 2. VALIDACIÓN DE AUTORIZACIÓN DEL REMITENTE
        // ==========================================
        const emailUsuario = e.namedValues["Email Address"] ? e.namedValues["Email Address"][0] : null;

        if (!emailUsuario) {
            throw new Error("No se pudo obtener el correo del usuario.");
        }

        // Consultar la base de datos de correos autorizados en la pestaña "Auth_mails"
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const authSheet = ss.getSheetByName("Auth_mails");
        const authData = authSheet.getDataRange().getValues();

        let autorizado = false;
        // Bucle para buscar la coincidencia del correo y validar si posee el estado "Autorizado"
        for (let i = 1; i < authData.length; i++) {
            if (authData[i][1] === emailUsuario && authData[i][2] === "Autorizado") {
                autorizado = true;
                break;
            }
        }

        // ------------------------------------------
        // CASO A: USUARIO NO AUTORIZADO
        // ------------------------------------------
        if (!autorizado) {
            Logger.log(`Intento de registro no autorizado detectado de: ${emailUsuario}`);

            // A.1. Generar cuerpo HTML del correo de rechazo con los detalles del proyecto intentado
            const mensajeNoAuth =
                `<p>Buen día,</p><br>
      <p>Le informamos que su solicitud <b>NO</b> ha podido ser procesada debido a que su correo electrónico no se encuentra autorizado en nuestro sistema.</p>
      
      <b>Detalles del intento de registro:</b><br>
      <ul>
      <li> <b>Contratista:</b> ${respuestas["NomContratista/Constructorbre"] ? respuestas["Contratista/Constructor"][0] : "No especificado"}
      <li> <b>Cédula:</b> ${respuestas["Cedula Proyecto"] ? respuestas["Cedula Proyecto"][0] : "No especificado"}
      <li> <b>Proyecto:</b> ${respuestas["Nombre Proyecto"] ? respuestas["Nombre Proyecto"][0] : "No especificado"}
      </ul>
      
      <p>Si considera que esto es un error, por favor comuníquese con el administrador del sistema para verificar su estado de autorización.</p><br>
      
      <p>Atentamente,<br>
      <b>Equipo de Gestión de Proyectos</b></p>`;

            // Enviar notificación inmediata de rechazo de acceso
            MailApp.sendEmail({
                to: emailUsuario,
                subject: "Acceso No Autorizado",
                htmlBody: mensajeNoAuth
            });

            // A.2. Eliminación de archivos subidos por el usuario no autorizado para mitigar riesgos e impedir spam
            for (let columna in e.namedValues) {
                const valor = e.namedValues[columna][0];
                // Si el valor contiene una URL de Google Drive, asumimos que es un archivo subido
                if (valor && typeof valor === 'string' && valor.includes("drive.google.com")) {
                    const id = extraerIdDeEnlace(valor);
                    if (id) {
                        try {
                            // Remoción definitiva del archivo usando Drive API v2
                            Drive.Files.remove(id); 
                            Logger.log(`Archivo no autorizado eliminado de Drive: ${id}`);
                        } catch (err) { 
                            Logger.log(`Error al eliminar archivo no autorizado (${id}): ${err.message}`); 
                        }
                    }
                }
            }

            // A.3. Eliminar la fila entera de la hoja de respuestas para mantener el registro libre de solicitudes no válidas
            answerSheet.deleteRow(filaActual);

            Logger.log("Usuario no autorizado procesado correctamente y fila eliminada.");
            return; // Interrumpe el flujo de la función
        }

        // ------------------------------------------
        // CASO B: USUARIO AUTORIZADO
        // ------------------------------------------
        
        // B.1. Enviar correo de éxito confirmando la recepción de la solicitud
        const mensajeAuth = `
      <p>Buen día,</p><br>
      <p>Su registro ha sido recibido y procesado exitosamente en nuestro sistema, en el transcurso de los próximos 5 días laborables recibirá la aprobación de su proyecto o las novedades en el mismo.</p>
      <b>Detalles del proyecto:</b><br>
      <ul>
        <li><b>Cédula:</b> ${respuestas["Cedula Proyecto"] ? respuestas["Cedula Proyecto"][0] : "No especificado"}</li>
        <li><b>Proyecto:</b> ${respuestas["Nombre Proyecto"] ? respuestas["Nombre Proyecto"][0] : "No especificado"}</li>
        <li><b>Contratista:</b> ${respuestas["Contratista/Constructor"] ? respuestas["Contratista/Constructor"][0] : "No especificado"}
        <li><b>Fiscalizador</b> ${respuestas["Fiscalizador"] ? respuestas["Fiscalizador"][0] : "No especificado"}
      </ul>
      <p>Pronto nos pondremos en contacto con usted.</p>
      <p>Atentamente,<br><b>Equipo de Gestión de Proyectos</b></p>
    `;

        MailApp.sendEmail({
            to: emailUsuario,
            subject: "Registro Exitoso - Proyecto Recibido",
            htmlBody: mensajeAuth
        });

        // B.2. Actualizar el estado de la solicitud en la hoja a "Pendiente"
        const cedulaProyecto = respuestas["Cedula Proyecto"] ? respuestas["Cedula Proyecto"][0] : "Nombre Proyecto";
        const columnaStatus = header.indexOf("Status") + 1;

        if (columnaStatus > 0) {
            answerSheet.getRange(filaActual, columnaStatus).setValue("Pendiente");
            Logger.log("Status actualizado a Pendiente.");
        } else {
            Logger.log("No se pudo actualizar el estado: No existe la columna 'Status' en la hoja.");
        }

        // ==========================================
        // 3. ESTRUCTURACIÓN DE DIRECTORIOS EN DRIVE
        // ==========================================
        
        // ID de la Carpeta Contenedora Principal donde se organiza el archivo cronológico
        const carpetaContenedoraPrincipal = DriveApp.getFolderById("1VpwlyIiGY-rZIy2tK9Mli387d-5bYQDN");
        const nombreCarpetaMes = obtenerNombreCarpetaMes(); // Ejemplo: "5. Mayo 2026"

        let carpetaMes;
        const buscarCarpetaMes = carpetaContenedoraPrincipal.getFoldersByName(nombreCarpetaMes);

        // Control de redundancia para la carpeta mensual (si existe se reutiliza, si no, se crea)
        if (buscarCarpetaMes.hasNext()) {
            carpetaMes = buscarCarpetaMes.next();
        } else {
            carpetaMes = carpetaContenedoraPrincipal.createFolder(nombreCarpetaMes);
            Logger.log(`Nueva carpeta mensual creada: ${nombreCarpetaMes}`);
        }

        // Crear la carpeta del proyecto específico (nombrada con la Cédula del Proyecto)
        const nombreNuevaCarpeta = `${cedulaProyecto}`;
        const nuevaCarpeta = carpetaMes.createFolder(nombreNuevaCarpeta);
        const urlCarpeta = nuevaCarpeta.getUrl();

        Logger.log(`Carpeta del proyecto creada con éxito en [${nombreCarpetaMes}]: ${urlCarpeta}`);

        // ==========================================
        // 4. TRASLADO Y DEPURACIÓN DE ARCHIVOS
        // ==========================================
        
        // Iterar en los valores de respuestas para buscar los enlaces de archivos adjuntos
        for (let columna in respuestas) {
            const valor = respuestas[columna][0];

            // Google Forms agrupa los enlaces de subidas de archivos usando "drive.google.com" como patrón
            if (valor && valor.includes("drive.google.com")) {
                // En el caso de subidas múltiples, los enlaces vienen separados por una coma y un espacio
                const enlacesArchivos = valor.split(", ");

                enlacesArchivos.forEach(enlace => {
                    const archivoIdForm = extraerIdDeEnlace(enlace);
                    if (archivoIdForm) {
                        try {
                            const archivoRenombrado = DriveApp.getFileById(archivoIdForm);
                            const nombreConUsuario = archivoRenombrado.getName();
                            const tamanoArchivo = archivoRenombrado.getSize();

                            // A. Crear la copia definitiva del archivo dentro de la carpeta del proyecto
                            archivoRenombrado.makeCopy(nombreConUsuario, nuevaCarpeta);
                            Logger.log(`Copia guardada en carpeta del proyecto: ${nombreConUsuario}`);

                            // B. RASTREAR Y ELIMINAR RESIDUO ORIGINAL EN LA RAÍZ DE DRIVE
                            // Google Forms a veces duplica/deja un archivo huérfano en la raíz "My Drive" del dueño del formulario
                            const partesNombre = nombreConUsuario.split(" - ");
                            if (partesNombre.length > 1) {
                                const nombreOriginalBase = partesNombre[0];

                                // Buscar archivos en la raíz que coincidan parcialmente con el nombre y no estén eliminados
                                const archivosEnRaiz = DriveApp.getRootFolder().searchFiles(
                                    `title contains '${nombreOriginalBase}' and trashed = false`
                                );

                                while (archivosEnRaiz.hasNext()) {
                                    const posibleOriginal = archivosEnRaiz.next();

                                    // Validamos coincidencia exacta por peso en bytes para evitar borrar archivos distintos con nombres similares
                                    if (posibleOriginal.getSize() === tamanoArchivo) {
                                        const idRaizAEliminar = posibleOriginal.getId();
                                        // Eliminación permanente utilizando la API Avanzada de Drive (v2)
                                        Drive.Files.remove(idRaizAEliminar);
                                        Logger.log(`Archivo residuo original eliminado de la raíz: ${posibleOriginal.getName()}`);
                                    }
                                }
                            }

                            // C. Eliminar el archivo temporal en la carpeta por defecto creada por Forms
                            Drive.Files.remove(archivoIdForm);
                            Logger.log(`Archivo temporal de Google Forms eliminado.`);

                        } catch (err) {
                            Logger.log("Error al procesar el archivo o limpiar la raíz: " + err.message);
                        }
                    }
                });
            }
        }

        // ==========================================
        // 5. REGISTRO DEL LINK DE LA CARPETA EN HOJA
        // ==========================================
        const columnaLink = header.indexOf("Link de la Carpeta") + 1;

        if (columnaLink > 0) {
            answerSheet.getRange(filaActual, columnaLink).setValue(urlCarpeta);
            Logger.log("Enlace de la carpeta guardado en la celda correspondiente.");
        } else {
            // Si no existe la columna designada, se concatena al final del registro
            answerSheet.getRange(filaActual, answerSheet.getLastColumn() + 1).setValue(urlCarpeta);
            Logger.log("No se encontró la columna 'Link de la Carpeta'. Se guardó al final.");
        }

    } catch (error) {
        Logger.log("Error crítico en el flujo de procesamiento: " + error.toString());
    }
}

/**
 * Función utilitaria para construir dinámicamente un nombre de carpeta mensual.
 * Estructura resultante: "[Número de Mes]. [Nombre del Mes] [Año]" (Ej: "5. Mayo 2026").
 * 
 * @returns {string} Nombre formateado de la carpeta mensual cronológica.
 */
function obtenerNombreCarpetaMes() {
    const fechaActual = new Date();
    const anio = fechaActual.getFullYear();
    const numeroMes = fechaActual.getMonth() + 1; // getMonth() retorna de 0 (Enero) a 11 (Diciembre)

    const meses = [
        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
    ];
    const nombreMes = meses[fechaActual.getMonth()];

    return `${numeroMes}. ${nombreMes} ${anio}`;
}

/**
 * Función utilitaria para extraer el ID único de Google Drive de una URL utilizando expresiones regulares.
 * 
 * @param {string} url Enlace del archivo de Google Drive (ej: https://drive.google.com/file/d/ID_DEL_ARCHIVO/view).
 * @returns {string|null} ID alfanumérico del archivo si se encuentra coincidencia, de lo contrario null.
 */
function extraerIdDeEnlace(url) {
    // Busca cadenas alfanuméricas consecutivas de longitud superior o igual a 25 caracteres (estándar para IDs de Drive)
    const match = url.match(/[-\w]{25,}/);
    return match ? match[0] : null;
}