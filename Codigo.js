
// ====================================================================
// FUNCIONES DE INTERFAZ Y CONEXIÓN
// ====================================================================


/**
 * Crea el menú personalizado en la hoja de cálculo.
 * Esta función será usada por el Disparador Instalable.
 */
function crearMenu() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('🚨 Libro Digital 🚨')
      .addItem('✍️ Abrir Formulario de Registro', 'mostrarFormularioRegistro')
      .addSeparator()
      .addItem('📦 Exportar Turno a PDF (Drive)', 'exportarLibroADrive')
      .addToUi();
}


/**
 * Muestra el formulario de registro HTML como una ventana modal (dialog).
 * Esto es más fiable para manejar los permisos de ejecución.
 */
function mostrarFormularioRegistro() {
  var html = HtmlService.createTemplateFromFile('FormularioRegistro');
 
  // Obtenemos el email del usuario para mostrarlo en el formulario HTML
  html.operadorEmail = Session.getActiveUser().getEmail();
 
  var htmlOutput = html.evaluate()
      .setWidth(400)
      .setHeight(400)
      .setTitle('✍️ Registrar Novedad Diaria');
 
  // Usamos un diálogo modal en lugar de una barra lateral
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, htmlOutput.getTitle());
}




// ====================================================================
// FUNCIÓN PRINCIPAL DE REGISTRO
// ====================================================================


/**
 * Función que registra la novedad.
 * Utiliza la protección del script para intentar revocar el permiso del Editor.
 * * @param {string} operadorNombre El nombre del operador.
 * @param {string} novedadText El detalle de la novedad.
 * @param {boolean} esUrgente Indica si la novedad debe ir en color rojo.
 * @returns {string} Mensaje de confirmación.
 */
function procesarRegistro(operadorNombre, novedadText, esUrgente, esEmergencia2) {
    var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Registro Diario');
    
    // Validación de datos
    if (!novedadText || novedadText.trim() === "" || !operadorNombre || operadorNombre.trim() === "") {
        throw new Error('Faltan datos de Operador o Novedad.');
    }
    
    var ultimaFila = hoja.getLastRow();
    var filaParaEscribir = ultimaFila + 1;
    
    var fechaHora = new Date();
    var zonaHoraria = Session.getScriptTimeZone();
    var fecha = Utilities.formatDate(fechaHora, zonaHoraria, "dd/MM/yyyy");
    var hora = Utilities.formatDate(fechaHora, zonaHoraria, "HH:mm:ss");
    
    // El array de registro ahora incluye el nuevo valor esEmergencia2 (Columna F)
    var nuevoRegistro = [fecha, hora, operadorNombre, novedadText, esUrgente, esEmergencia2];
    
    // 1. Escribe los datos (el rango debe ser de 6 columnas ahora)
    // El rango ahora es 1 fila por 6 columnas (hasta la F)
    var rangoRegistro = hoja.getRange(filaParaEscribir, 1, 1, nuevoRegistro.length);
    rangoRegistro.setValues([nuevoRegistro]);
    
    // 2. Aplicar formato (Solo a la Columna D: Novedad)
    var rangoNovedad = hoja.getRange(filaParaEscribir, 4);
    
    // 1. Prioridad: Urgente (Rojo)
    if (esUrgente) {
        rangoNovedad.setFontColor('#DC3545'); // Rojo
        rangoNovedad.setFontWeight('bold');
    // 2. Segunda Prioridad: Emergencia 2 (Azul)
    } else if (esEmergencia2) { 
        rangoNovedad.setFontColor('#007bff'); // Azul
        rangoNovedad.setFontWeight('bold'); // Dejamos en negrita también para destacar
    // 3. Por defecto: Normal (Negro)
    } else {
        rangoNovedad.setFontColor('#000000');
        rangoNovedad.setFontWeight('normal');
    }
    
    // ------------------------------------------------------------------
    // 3. PROTECCIÓN DE FILA (VERSIÓN FINAL Y ESTRICTA)
    // ------------------------------------------------------------------
    try {
        // 1. Identificar al Propietario
        var propietario = SpreadsheetApp.getActiveSpreadsheet().getOwner();
        
        // 2. Crear el objeto de protección
        // La protección se aplica al rango de las 6 columnas
        var proteccion = rangoRegistro.protect(); 
        proteccion.setDescription('Novedad registrada y Bloqueada');
        
        // 3. Establecer el único usuario permitido: el Propietario.
        proteccion.setEditors([propietario]);
        
    } catch (e) {
        Logger.log('Error al establecer la protección: ' + e.toString());
    }
    // ------------------------------------------------------------------
    
    return 'Registro exitoso. Se ha guardado la novedad.';
}

// ====================================================================
// FUNCIÓN DE EXPORTACIÓN Y LIMPIEZA
// ====================================================================


/**
/**
/**
 /**
 /**
 * Exporta la hoja 'Registro Diario' a un archivo PDF usando una plantilla HTML
 * para poder incluir estilos personalizados. Luego limpia el contenido.
 */
function exportarLibroADrive() {
    var libro = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = libro.getSheetByName('Registro Diario');
    
    // **CORRECCIÓN CLAVE 1: Definir zonaHoraria aquí**
    var zonaHoraria = Session.getScriptTimeZone(); 
    
    // Verificar si hay datos para exportar
    if (hoja.getLastRow() <= 1) {
        return '⚠️ No hay novedades para exportar. El registro está vacío.';
    }
    
    // ----------------------------------------------------
    // 1. OBTENER DATOS (Ahora lee 4 columnas: A, B, C, D)
    // ----------------------------------------------------
    var ultimaFila = hoja.getLastRow();
    // Leemos 6 columnas: [0]: Fecha | [1]: Hora | [2]: Operador | [3]: Novedad | [4]: Urgente
    var datos = hoja.getRange(2, 1, ultimaFila - 1, 6).getValues(); 
    
    var novedadesHtml = '';
    
    // Generar las filas de la tabla HTML
datos.forEach(function(fila) {
    
    // 1. Lectura de las 5 columnas de la hoja
    var fecha = (fila[0] instanceof Date) 
        ? Utilities.formatDate(fila[0], zonaHoraria, 'dd/MM/yyyy') 
        : String(fila[0]);
        
    var hora = (fila[1] instanceof Date) 
        ? Utilities.formatDate(fila[1], zonaHoraria, 'HH:mm:ss') 
        : String(fila[1]);
    
    var operadorNombre = String(fila[2]); // Columna C: Operador
    var novedadTexto = String(fila[3]); // Columna D: Novedad
    var esUrgente = fila[4]; // Columna E: Urgente (TRUE/FALSE)
    var esEmergencia2 = fila[5]; // Columna F: Emergencia 2 (TRUE/FALSE
    
    // ** LÓGICA DEL COLOR ROJO **
    var color = '#000000'; // Por defecto: Negro
if (esUrgente) {
    color = '#DC3545'; // Rojo si es Urgente
} else if (esEmergencia2) {
    color = '#007bff'; // Azul si es Emergencia 2
}
    
    // 2. Formateo de Fecha/Hora
    var fechaHoraFormateada = fecha + ' ' + hora;
    
    var clase = ''; 
    
    // 3. CONSTRUCCIÓN HTML
    novedadesHtml += '<tr class="' + clase + '">';
    novedadesHtml += '<td>' + fechaHoraFormateada + '</td>'; 
    novedadesHtml += '<td>' + operadorNombre + '</td>';      
    
    // Aplicamos el color basado en la variable 'color'
    novedadesHtml += '<td style="color:' + color + ';">' + novedadTexto.replace(/\n/g, '<br>') + '</td>';
    novedadesHtml += '</tr>';
});
    // ----------------------------------------------------
    // 2. GENERAR PDF DESDE PLANTILLA HTML (Incluye la traducción del mes)
    // ----------------------------------------------------
    
    var plantilla = HtmlService.createTemplateFromFile('PlantillaPDF');
    
    // GENERACIÓN DE FECHA TRADUCIDA A ESPAÑOL
    var fechaBase = Utilities.formatDate(new Date(), zonaHoraria, 'dd MMMM yyyy HH:mm');
    var mesesIngles = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    var mesesEspanol = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
    
    // Iterar y reemplazar el mes
    for (var i = 0; i < mesesIngles.length; i++) {
        fechaBase = fechaBase.replace(mesesIngles[i], mesesEspanol[i]);
    }
    plantilla.date = fechaBase; // Pasa la fecha traducida
    plantilla.novedadesHtml = novedadesHtml;
    
    var htmlOutput = plantilla.evaluate().setSandboxMode(HtmlService.SandboxMode.IFRAME);
    
    var blob = htmlOutput.getAs('application/pdf');
    blob.setName(fechaBase.substring(0, 10) + ' - Libro de Novedades.pdf');
    
    // ----------------------------------------------------
    // 3. CONFIGURACIÓN DE LA CARPETA Y GUARDADO (LÓGICA DOBLE CARPETA)
    // ----------------------------------------------------
    
    // === ⚠️ REEMPLACE ESTOS IDS CON LOS IDS REALES DE SUS CARPETAS ⚠️ ===
   const ID_CARPETA_SEGURA = "1DRH_uOtqN4jkUdjLgQzoISEbCpCi2hBB";
    const ID_CARPETA_VISIBILIDAD = "1en348klfjfpcAf90b9Ul5Bwg-xNOta2u";
    // ====================================================================

    var enlaceDirecto = "";
    var nombreCarpetaVisibilidad = "";
    
    try {
        // 1. OBTENER REFERENCIAS
        const carpetaSegura = DriveApp.getFolderById(ID_CARPETA_SEGURA);
        const carpetaVisibilidad = DriveApp.getFolderById(ID_CARPETA_VISIBILIDAD);

        // 2. GUARDAR EL ARCHIVO ORIGINAL (MAESTRO) en la Carpeta Segura (NO COMPARTIDA)
        // El método createFile consume los datos del blob y crea el archivo.
        const archivoMaestro = carpetaSegura.createFile(blob);

        // 3. GUARDAR LA COPIA (VISIBILIDAD) en la Carpeta Compartida (SOLO LECTURA)
        // Usamos el mismo BLOB (los datos del PDF) para crear un nuevo archivo.
        const archivoVisibilidad = carpetaVisibilidad.createFile(blob); 
        
        // Obtener datos para el mensaje de éxito
        enlaceDirecto = archivoVisibilidad.getUrl();
        nombreCarpetaVisibilidad = carpetaVisibilidad.getName();

    } catch(e) {
        Logger.log("Error al guardar en Drive: " + e.message);
        return '❌ Error crítico al guardar en Drive: ' + e.message + '\n\nVerifique que los IDs de las carpetas sean correctos y que el script tenga permisos de Drive.';
    }
    
    // ----------------------------------------------------
    // 4. LIMPIEZA AUTOMÁTICA
    // ----------------------------------------------------
    var ultimaFila = hoja.getLastRow();
    if (ultimaFila > 1) {
        var filaInicioLimpieza = 2;
        var filaFinLimpieza = ultimaFila;
        
        // A. ELIMINAR PROTECCIONES ANTIGUAS
        var protecciones = hoja.getProtections(SpreadsheetApp.ProtectionType.RANGE);
        for (var i = protecciones.length - 1; i >= 0; i--) {
            var proteccion = protecciones[i];
            var rangoProtegido = proteccion.getRange();
            var inicioProteccion = rangoProtegido.getRow();
            var finProteccion = rangoProtegido.getLastRow();
            
            if (inicioProteccion <= filaFinLimpieza && finProteccion >= filaInicioLimpieza) {
                 proteccion.remove();
            }
        }
        
        // B. Borrar Contenido y Resetear Formatos
        var rangoACubrir = hoja.getRange(filaInicioLimpieza, 1, ultimaFila - 1, 6); 
        
        // 1. Borrar textos
        rangoACubrir.clearContent();
        
        // 2. Resetear estilos uno por uno con los nombres correctos
        rangoACubrir.setFontWeight("normal");
        rangoACubrir.setFontStyle("normal");
        rangoACubrir.setFontLine("none"); // <--- Esta es la forma correcta en Apps Script
        rangoACubrir.setFontColor("#000000");

        // 3. Resetear altura de filas (evita que queden anchas)
        hoja.setRowHeights(filaInicioLimpieza, ultimaFila - 1, 21);
        
        // 4. Mantener ajuste de texto en Columna C
        hoja.getRange("C:C").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

        hoja.getRange('D2').activate();
    }
    
    
    // Retorna el mensaje de éxito para el HTML
    return '✅ ¡Proceso Completo!\n\nEl archivo ha sido guardado de forma segura (copia maestra).\n\nEl registro diario ha sido limpiado y está listo para el siguiente turno.\n\nAcceso para LECTURA (Carpeta "' + nombreCarpetaVisibilidad + '"):\n' + enlaceDirecto;
}

function registrarEmergenciaBD(datos) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = ss.getSheetByName("Base de Datos Emergencias");
    
    if (!hoja) return "❌ Error: Crea la pestaña 'Base de Datos Emergencias'";

    var anioActual = new Date().getFullYear();
    var ultimaFila = hoja.getLastRow();
    var numero = 1;

    // Lógica para el ID correlativo
    if (ultimaFila > 1) {
      var ultimoID = hoja.getRange(ultimaFila, 1).getValue(); 
      // Si el ID es "emergencia 005_2026", extraemos el 5 y sumamos 1
      var coincidencia = ultimoID.match(/emergencia (\d+)_/);
      if (coincidencia) {
        numero = parseInt(coincidencia[1]) + 1;
      }
    }

    // Formato: emergencia 001_2026
    var idCorrelativo = "emergencia " + numero.toString().padStart(3, '0') + "_" + anioActual;

    // Insertar los datos en la hoja
    hoja.appendRow([
      idCorrelativo,
      new Date(),
      datos.persona || "No indicado",
      datos.telefono || "No indicado",
      datos.ubicacion,
      datos.referencia || "Sin referencia",
      datos.claves || "Sin claves"
    ]);

    return "✅ Guardado en BD como: " + idCorrelativo;
  } catch (e) {
    return "❌ Error en el servidor: " + e.toString();
  }
}
// Crea la fila y devuelve el ID
function crearNuevaEmergencia(datos) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Base de Datos Emergencias");
  var anio = new Date().getFullYear();
  var num = hoja.getLastRow() > 0 ? (hoja.getLastRow()) : 1; 
  // Nota: Ajusta la lógica del número según prefieras
  
  var id = "emergencia " + num.toString().padStart(3, '0') + "_" + anio;
  
  hoja.appendRow([id, new Date(), datos.persona, datos.telefono, datos.ubicacion, datos.referencia, ""]);
  return id;
}

// Busca la emergencia por ID y le añade la clave nueva
// Función para registrar cada clic en una fila nueva (vertical)
function registrarHitoEmergencia(id, nuevaClave) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaBitacora = ss.getSheetByName("Bitacora Tiempos");
    
    if (!hojaBitacora) return "Error: No existe la hoja Bitacora Tiempos";

    // Insertamos una nueva fila con: ID, Hora actual, y la Clave presionada
    var ahora = new Date();
    var horaFormateada = ahora.getHours() + ":" + ahora.getMinutes().toString().padStart(2, '0') + ":" + ahora.getSeconds().toString().padStart(2, '0');
    
    hojaBitacora.appendRow([
      id,
      horaFormateada,
      nuevaClave
    ]);

    return "Hito registrado";
  } catch (e) {
    return "Error: " + e.toString();
  }
}
/**
 * Función de servicio requerida para que la URL de la Web App funcione.
 * Muestra el formulario HTML.
 */
function doGet() {
  var html = HtmlService.createTemplateFromFile('FormularioRegistro');
 
  // Obtenemos el email del usuario para mostrarlo en el formulario HTML
  html.operadorEmail = Session.getActiveUser().getEmail();
 
  // Establecemos las dimensiones. No usamos el setWidth/setHeight de showSidebar.
  var htmlOutput = html.evaluate();


  // El sistema de la Web App maneja el título
  htmlOutput.setTitle('✍️ Registrar Novedad Diaria');
 
  return htmlOutput;
}

