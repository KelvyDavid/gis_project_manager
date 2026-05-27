# Sistema de Gestión de Proyectos GIS

Esta solución integral de automatización está diseñada para optimizar y estandarizar el proceso de aprobación de proyectos GIS. El sistema actúa como una interfaz puente entre contratistas y la unidad de GIS a través de la integración de Google Forms, Google Sheets y Apps Script.

## Características Principales

*   **Automatización de Procesos**: Gestión completa del ciclo de vida del proyecto, desde la recepción hasta la aprobación.
*   **Organización Automática de Archivos**: Crea y organiza carpetas cronológicas para cada proyecto, facilitando el seguimiento y la administración de documentos.
*   **Notificaciones Inteligentes**: Envía correos electrónicos automáticos de confirmación a los contratistas y mantiene informados a los fiscalizadores.
*   **Gestión de Permisos**: Control de acceso basado en listas de correos autorizados para garantizar la seguridad y el orden en el sistema.

## Estructura del Proyecto

### Hojas de Cálculo Principales

*   **Respuestas de Formulario**: Centraliza todas las respuestas enviadas a través del formulario.
*   **Carpetas**: Base de datos de todas las carpetas generadas para los proyectos.
*   **InspectorDirectory**: Directorio de fiscalizadores con sus correos electrónicos.
*   **InspectorConfirmations**: Registro de confirmaciones de proyectos recibidas por los fiscalizadores.

### Scripts de Automatización

*   **constructorRequest.gs**: Gestiona la lógica principal de recepción y procesamiento de solicitudes, incluyendo la creación de carpetas y la gestión de notificaciones.
*   **InspectorConfirmations.gs**: Procesa correos electrónicos entrantes de los fiscalizadores para registrar confirmaciones de proyectos.

## Configuración

Para configurar el sistema:

1. Asegúrate de tener los servicios necesarios activados en los Servicios de Apps Script (Drive API v2 y Gmail API).
2. Completa las hojas de cálculo `InspectorDirectory` e `InspectorConfirmations` con los datos correspondientes.

## Ejecución

Los scripts se pueden ejecutar de forma manual desde el editor de Google Sheets o mediante disparadores de tiempo o eventos de formulario.
