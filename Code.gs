/**
 * EXPORTACIÓN POR LOTES DE GOOGLE FORMS A MOODLE (GIFT) O A HOJA DE CÁLCULO
 * Hoja de control con selección de formularios.
 *
 * Autor: Joaquín Mesa (https://educaptic.wordpress.com/)
 * Licencia: GNU Affero General Public License v3 (AGPL v3)
 *
 * INSTALACIÓN
 *  1. Crea una hoja de cálculo nueva en Google Sheets.
 *  2. Ve a Extensiones -> Apps Script, borra el contenido, pega este código y guarda.
 *  3. Recarga la hoja de cálculo: aparecerá el menú "Formularios a Moodle".
 *     La primera vez, Google pedirá autorización (Formularios, Drive y Hojas de cálculo).
 *
 * USO
 *  1. Menú "Formularios a Moodle" -> "Listar mis formularios". Se rellena la hoja
 *     "Formularios" con todos tus formularios de Drive (búsqueda por tipo de archivo).
 *  2. Marca las casillas de la columna "Exportar" (puedes filtrar por nombre con el filtro
 *     de la hoja y usar "Marcar todos los visibles").
 *  3. Elige "Exportar marcados a GIFT (Moodle)" o "Exportar marcados a Hoja de cálculo".
 *  4. Los archivos se guardan en la carpeta de resultados y las columnas "Estado" y
 *     "Resultado" indican qué ha pasado con cada formulario.
 *
 * Si la ejecución se interrumpe por tiempo, los formularios sin procesar siguen marcados:
 * vuelve a ejecutar la exportación para continuar. Los exportados con éxito se desmarcan.
 *
 * Requisito: para leer las respuestas correctas, el formulario debe estar
 * configurado como cuestionario.
 *
 * Limitaciones de Apps Script: no se pueden leer las respuestas correctas de
 * las cuadrículas ni de las preguntas de texto (corto o párrafo).
 */

// Nombre de la hoja de control.
const HOJA = 'Formularios';

// Columnas de la hoja de control (empiezan en 1).
const COL = { MARCA: 1, NOMBRE: 2, ESTADO: 3, RESULTADO: 4, CARPETA: 5, MODIFICADO: 6, ENLACE: 7, ID: 8 };
const CABECERA = ['Exportar', 'Formulario', 'Estado', 'Resultado', 'Carpeta', 'Modificado', 'Abrir', 'ID'];

// Carpeta de Drive que se crea por defecto para guardar los resultados.
const CARPETA_POR_DEFECTO = 'Exportaciones Forms a Moodle';

// Tiempo máximo de trabajo en milisegundos antes de detenerse de forma ordenada
// (Apps Script corta las ejecuciones a los 6 minutos en las cuentas habituales).
const LIMITE_MS = 5 * 60 * 1000;

// Separador entre opciones (y entre respuestas correctas) en la hoja de cálculo exportada.
// Cámbialo por '\n' si prefieres ver cada opción en una línea distinta.
const SEPARADOR = ' ## ';

// Elementos del formulario que no son preguntas y se omiten.
const TIPOS_OMITIDOS = ['SECTION_HEADER', 'PAGE_BREAK', 'IMAGE', 'VIDEO'];


// =====================================================================
// MENÚ
// =====================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Formularios a Moodle')
    .addItem('Listar mis formularios', 'listarFormularios')
    .addSeparator()
    .addItem('Exportar marcados a GIFT (Moodle)', 'exportarMarcadosAGift')
    .addItem('Exportar marcados a Hoja de cálculo', 'exportarMarcadosAHoja')
    .addSeparator()
    .addItem('Marcar todos los visibles', 'marcarVisibles')
    .addItem('Desmarcar todos', 'desmarcarTodos')
    .addSeparator()
    .addItem('Elegir carpeta de resultados', 'elegirCarpetaSalida')
    .addToUi();
}


// =====================================================================
// HOJA DE CONTROL
// =====================================================================

// Busca todos los formularios de Drive (por tipo de archivo) y rellena la hoja de control.
// Conserva las marcas y los estados de los formularios que ya estaban en la lista.
function listarFormularios() {
  ejecutarSeguro_(function () {
    const hoja = obtenerHoja_(true);

    // Recuerda marcas y estados anteriores, indexados por ID de formulario
    const previo = {};
    const ultima = hoja.getLastRow();
    const cabeceraActual = ultima > 0 ? hoja.getRange(1, 1, 1, CABECERA.length).getValues()[0] : [];
    const mismaDisposicion = CABECERA.every(function (t, i) { return cabeceraActual[i] === t; });
    if (ultima > 1 && mismaDisposicion) {
      hoja.getRange(2, 1, ultima - 1, CABECERA.length).getValues().forEach(function (f) {
        const id = f[COL.ID - 1];
        if (id) previo[id] = { marca: f[COL.MARCA - 1] === true, estado: f[COL.ESTADO - 1], resultado: f[COL.RESULTADO - 1] };
      });
    }

    // Recorre todos los formularios de Drive que no estén en la papelera
    const lista = [];
    const archivos = DriveApp.getFilesByType(MimeType.GOOGLE_FORMS);
    while (archivos.hasNext()) {
      const f = archivos.next();
      if (f.isTrashed()) continue;
      const padres = f.getParents();
      lista.push({
        id: f.getId(),
        nombre: f.getName(),
        carpeta: padres.hasNext() ? padres.next().getName() : 'Mi unidad',
        modificado: f.getLastUpdated(),
        url: f.getUrl()
      });
    }

    if (lista.length === 0) {
      SpreadsheetApp.getUi().alert('No se ha encontrado ningún formulario en tu Drive.');
      return;
    }

    // Más recientes primero
    lista.sort(function (a, b) { return b.modificado - a.modificado; });

    // Limpia la hoja anterior (contenido, casillas y filtro) y escribe la lista nueva
    if (hoja.getFilter()) hoja.getFilter().remove();
    hoja.clearContents();
    hoja.getRange('A2:A').clearDataValidations();

    const filas = lista.map(function (f) {
      const p = previo[f.id] || { marca: false, estado: '', resultado: '' };
      return [p.marca, f.nombre, p.estado, p.resultado, f.carpeta, f.modificado, f.url, f.id];
    });

    hoja.getRange(1, 1, 1, CABECERA.length).setValues([CABECERA]).setFontWeight('bold');
    hoja.getRange(2, 1, filas.length, CABECERA.length).setValues(filas);
    hoja.getRange(2, COL.MARCA, filas.length, 1).insertCheckboxes();
    hoja.getRange(2, COL.MODIFICADO, filas.length, 1).setNumberFormat('dd/MM/yyyy HH:mm');

    // Presentación: fila fija, anchos, ID oculto (última columna) y filtro para buscar por nombre
    hoja.setFrozenRows(1);
    hoja.setColumnWidth(COL.MARCA, 70);
    hoja.setColumnWidth(COL.NOMBRE, 320);
    hoja.setColumnWidth(COL.ESTADO, 380);
    hoja.setColumnWidth(COL.RESULTADO, 260);
    hoja.setColumnWidth(COL.CARPETA, 160);
    hoja.setColumnWidth(COL.MODIFICADO, 130);
    hoja.setColumnWidth(COL.ENLACE, 90);
    hoja.hideColumns(COL.ID);
    hoja.getRange(1, 1, filas.length + 1, CABECERA.length).createFilter();

    SpreadsheetApp.getActive().setActiveSheet(hoja);
    SpreadsheetApp.getUi().alert('Formularios encontrados: ' + lista.length +
      '. Marca los que quieras exportar y elige la opción de exportación en el menú.');
  });
}

// Marca las casillas de las filas visibles (respeta el filtro de la hoja).
function marcarVisibles() {
  ejecutarSeguro_(function () { cambiarMarcas_(true, true); });
}

// Desmarca todas las casillas.
function desmarcarTodos() {
  ejecutarSeguro_(function () { cambiarMarcas_(false, false); });
}

function cambiarMarcas_(valor, soloVisibles) {
  const hoja = obtenerHoja_(false);
  const n = hoja.getLastRow() - 1;
  if (n < 1) return;
  const rango = hoja.getRange(2, COL.MARCA, n, 1);
  const marcas = rango.getValues();
  for (let i = 0; i < n; i++) {
    if (soloVisibles && hoja.isRowHiddenByFilter(i + 2)) continue;
    marcas[i][0] = valor;
  }
  rango.setValues(marcas);
}


// =====================================================================
// EXPORTACIÓN DE LOS FORMULARIOS MARCADOS
// =====================================================================
function exportarMarcadosAGift() {
  ejecutarSeguro_(function () { exportarMarcados_('gift'); });
}

function exportarMarcadosAHoja() {
  ejecutarSeguro_(function () { exportarMarcados_('hoja'); });
}

// Procesa uno a uno los formularios marcados. Un error en un formulario no detiene el resto:
// se anota en la columna "Estado" y se continúa.
function exportarMarcados_(modo) {
  const ui = SpreadsheetApp.getUi();
  const hoja = obtenerHoja_(false);
  const n = hoja.getLastRow() - 1;
  if (n < 1) throw new Error('La lista está vacía. Usa primero "Listar mis formularios".');

  const datos = hoja.getRange(2, 1, n, CABECERA.length).getValues();
  const marcados = [];
  datos.forEach(function (f, i) {
    if (f[COL.MARCA - 1] === true && f[COL.ID - 1]) marcados.push({ fila: i + 2, id: f[COL.ID - 1], nombre: f[COL.NOMBRE - 1] });
  });

  if (marcados.length === 0) {
    ui.alert('No hay formularios marcados. Marca la casilla "Exportar" de los que quieras procesar.');
    return;
  }

  const salida = obtenerCarpetaSalida_();
  const inicio = Date.now();
  let exportados = 0, errores = 0, pendientes = 0;

  for (const item of marcados) {
    // Parada ordenada al acercarse al límite de tiempo: los restantes siguen marcados
    if (Date.now() - inicio > LIMITE_MS) {
      pendientes++;
      continue;
    }

    try {
      const form = FormApp.openById(item.id);
      const r = modo === 'gift' ? generarGift_(form, salida) : generarHoja_(form, salida);
      const fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
      const detalle = modo === 'gift'
        ? 'GIFT OK · ' + r.total + ' preguntas · ' + r.pendientes + ' por revisar'
        : 'Hoja OK · ' + r.total + ' preguntas';
      const aviso = r.esCuestionario ? '' : ' · no es cuestionario';

      hoja.getRange(item.fila, COL.ESTADO, 1, 2).setValues([[detalle + aviso + ' · ' + fecha, r.url]]);
      hoja.getRange(item.fila, COL.MARCA).setValue(false);
      exportados++;
    } catch (e) {
      errores++;
      hoja.getRange(item.fila, COL.ESTADO).setValue('ERROR: ' + e.message);
    }
    SpreadsheetApp.flush();
  }

  let mensaje = 'Exportados: ' + exportados + ' | Con error: ' + errores + ' | Pendientes por tiempo: ' + pendientes +
                '.\nCarpeta de resultados: ' + salida.getName();
  if (pendientes > 0) mensaje += '\nVuelve a ejecutar la exportación para procesar los que siguen marcados.';
  ui.alert('Exportación terminada', mensaje, ui.ButtonSet.OK);
}


// =====================================================================
// CARPETA DE RESULTADOS
// =====================================================================

// Pide al usuario el ID o la URL de la carpeta donde guardar los resultados.
// Si se deja vacío, se vuelve a la carpeta por defecto.
function elegirCarpetaSalida() {
  ejecutarSeguro_(function () {
    const ui = SpreadsheetApp.getUi();
    const props = PropertiesService.getDocumentProperties();
    const resp = ui.prompt(
      'Carpeta de resultados',
      'Pega el ID o la URL de la carpeta de Drive. Déjalo vacío para usar la carpeta "' + CARPETA_POR_DEFECTO + '".',
      ui.ButtonSet.OK_CANCEL
    );
    if (resp.getSelectedButton() !== ui.Button.OK) return;

    const texto = resp.getResponseText().trim();
    if (!texto) {
      props.deleteProperty('CARPETA_SALIDA');
      ui.alert('Se usará la carpeta por defecto: ' + CARPETA_POR_DEFECTO + '.');
      return;
    }

    const carpeta = DriveApp.getFolderById(extraerIdCarpeta_(texto));
    props.setProperty('CARPETA_SALIDA', carpeta.getId());
    ui.alert('Carpeta de resultados: ' + carpeta.getName());
  });
}

// Devuelve la carpeta de resultados elegida o, si no hay ninguna válida, la crea por defecto.
function obtenerCarpetaSalida_() {
  const props = PropertiesService.getDocumentProperties();
  const id = props.getProperty('CARPETA_SALIDA');
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (e) {
      // La carpeta ya no existe o no es accesible: se crea la de por defecto.
    }
  }
  const carpeta = DriveApp.createFolder(CARPETA_POR_DEFECTO);
  props.setProperty('CARPETA_SALIDA', carpeta.getId());
  return carpeta;
}


// =====================================================================
// EXPORTACIÓN A HOJA DE CÁLCULO
// =====================================================================
// Recibe el formulario y, opcionalmente, la carpeta donde guardar la hoja creada.
// Devuelve { total, esCuestionario, url }.
function generarHoja_(form, carpetaSalida) {
  const esCuestionario = form.isQuiz();

  // Avisa si no es un cuestionario: en ese caso isCorrectAnswer() siempre devuelve false
  if (!esCuestionario) {
    Logger.log('Aviso: el formulario no está en modo cuestionario; ' +
               'no se podrán leer las respuestas correctas.');
  }

  // Acumulador de filas: se escriben todas de una vez al final (más rápido que appendRow)
  const filas = [
    ['Tipo de Pregunta', 'Pregunta', 'Opciones de Respuesta', 'Respuesta Correcta']
  ];

  // Recorre todos los elementos del formulario, en el orden en que aparecen
  form.getItems().forEach(function (item) {
    const tipo = item.getType().toString();

    // Omite los elementos de estructura o multimedia que no son preguntas
    if (TIPOS_OMITIDOS.includes(tipo)) return;

    // Valores por defecto: se sobrescriben según el tipo de pregunta
    let opciones = [];
    let correcta = 'No disponible';

    switch (tipo) {

      // Opción múltiple (un solo botón de radio)
      case 'MULTIPLE_CHOICE':
        ({ opciones, correcta } = procesarOpciones_(item.asMultipleChoiceItem().getChoices()));
        break;

      // Casillas de verificación (admiten varias respuestas correctas)
      case 'CHECKBOX':
        ({ opciones, correcta } = procesarOpciones_(item.asCheckboxItem().getChoices()));
        break;

      // Lista desplegable
      case 'LIST':
        ({ opciones, correcta } = procesarOpciones_(item.asListItem().getChoices()));
        break;

      // Cuadrícula de opción múltiple.
      // Apps Script no permite leer respuestas correctas en cuadrículas: se revisan a mano.
      case 'GRID': {
        const grid = item.asGridItem();
        opciones = describirCuadricula_(grid.getRows(), grid.getColumns());
        break;
      }

      // Cuadrícula de casillas de verificación (misma limitación que la anterior)
      case 'CHECKBOX_GRID': {
        const cbGrid = item.asCheckboxGridItem();
        opciones = describirCuadricula_(cbGrid.getRows(), cbGrid.getColumns());
        break;
      }

      // Respuesta corta y párrafo: no hay opciones y Apps Script no expone la clave de respuesta
      case 'TEXT':
      case 'PARAGRAPH_TEXT':
        opciones = ['Respuesta abierta'];
        break;

      // Cualquier otro tipo (escala, fecha, hora, archivo...) no se procesa
      default:
        opciones = ['N/A'];
    }

    // Añade una fila por pregunta
    filas.push([tipo, item.getTitle(), opciones.join(SEPARADOR), correcta]);
  });

  // Crea la hoja de cálculo usando el título del propio formulario como nombre
  const ss = SpreadsheetApp.create(nombreSalida_(form, 'hoja'));
  const hoja = ss.getActiveSheet();

  // Escribe todas las filas de una vez.
  // El formato '@' (texto) evita que Sheets convierta datos en números, fechas o fórmulas.
  const rango = hoja.getRange(1, 1, filas.length, filas[0].length);
  rango.setNumberFormat('@');
  rango.setValues(filas);
  rango.setWrap(true); // ajusta el texto para ver el contenido completo de cada celda

  // Presentación: cabecera en negrita y fija al desplazarse
  hoja.getRange(1, 1, 1, filas[0].length).setFontWeight('bold');
  hoja.setFrozenRows(1);

  // En el modo por lotes, mueve la hoja a la carpeta de resultados
  if (carpetaSalida) DriveApp.getFileById(ss.getId()).moveTo(carpetaSalida);

  // El total no cuenta la fila de cabecera
  return { total: filas.length - 1, esCuestionario: esCuestionario, url: ss.getUrl() };
}


// =====================================================================
// EXPORTACIÓN A FORMATO GIFT (MOODLE)
// =====================================================================
// Recibe el formulario y, opcionalmente, la carpeta donde guardar el .txt.
// Devuelve { total, pendientes, esCuestionario, url }.
function generarGift_(form, carpetaSalida) {
  const esCuestionario = form.isQuiz();
  const tituloForm = tituloGift_(form);

  if (!esCuestionario) {
    Logger.log('Aviso: el formulario no está en modo cuestionario; ' +
               'las preguntas de opción múltiple saldrán comentadas para revisión.');
  }

  // Cabecera de categoría de Moodle (evita '/' para no crear subcategorías por error)
  const categoria = tituloForm.replace(/\//g, '-');
  const bloques = [
    '// Exportado desde Google Forms: ' + tituloForm,
    '$CATEGORY: ' + categoria
  ];

  // Contador de preguntas (genera los códigos P01, P02...) y de las que requieren revisión manual
  let contador = 0;
  let pendientesRevision = 0;

  form.getItems().forEach(function (item) {
    const tipo = item.getType().toString();
    if (TIPOS_OMITIDOS.includes(tipo)) return;

    contador++;
    const codigo = 'P' + String(contador).padStart(2, '0');

    // Título + descripción de la pregunta, con los caracteres reservados de GIFT escapados
    const enunciado = escaparGift_(formatearEnunciado_(item));

    switch (tipo) {

      // Opción múltiple y lista desplegable: se tratan igual
      case 'MULTIPLE_CHOICE':
      case 'LIST': {
        const choices = tipo === 'MULTIPLE_CHOICE'
          ? item.asMultipleChoiceItem().getChoices()
          : item.asListItem().getChoices();
        const resultado = construirOpcionesGift_(codigo, enunciado, choices, false);
        bloques.push(resultado.bloque);
        if (resultado.revisar) pendientesRevision++;
        break;
      }

      // Casillas de verificación: admiten varias respuestas correctas
      case 'CHECKBOX': {
        const choices = item.asCheckboxItem().getChoices();
        const resultado = construirOpcionesGift_(codigo, enunciado, choices, true);
        bloques.push(resultado.bloque);
        if (resultado.revisar) pendientesRevision++;
        break;
      }

      // Párrafo: se exporta como ensayo ({} vacío), de corrección manual en Moodle
      case 'PARAGRAPH_TEXT':
        bloques.push('::' + codigo + ':: ' + enunciado + ' {}');
        break;

      // Respuesta corta: Apps Script no expone la clave, así que se exporta como ensayo
      case 'TEXT':
        pendientesRevision++;
        bloques.push(
          '// REVISAR (' + codigo + '): Pregunta de respuesta corta en Forms (Apps Script no expone la clave).\n' +
          '// Se exporta como ensayo; sustituye {} por {=respuesta correcta} si quieres autocorrección.\n' +
          '::' + codigo + ':: ' + enunciado + ' {}'
        );
        break;

      // Cuadrícula de opción múltiple: se deja una plantilla comentada de emparejamiento
      case 'GRID': {
        pendientesRevision++;
        const grid = item.asGridItem();
        const columnas = grid.getColumns().join(', ');

        // Una línea de emparejamiento por fila, con la columna correcta por rellenar
        const pares = grid.getRows().map(function (fila) {
          return '//   =' + escaparGift_(fila) + ' -> COLUMNA_CORRECTA';
        }).join('\n');

        bloques.push(
          '// REVISAR (' + codigo + '): Cuadrícula de opción múltiple (Apps Script no lee las respuestas correctas).\n' +
          '// Columnas disponibles: ' + columnas + '\n' +
          '// Rellena COLUMNA_CORRECTA y elimina las barras // para importar como emparejamiento:\n' +
          // comentarLineas_ evita que un enunciado de varias líneas deje texto sin comentar
          comentarLineas_('::' + codigo + ':: ' + enunciado + ' {') + '\n' +
          pares + '\n' +
          '// }'
        );
        break;
      }

      // Cuadrícula de casillas: no tiene equivalente directo en GIFT, solo se documenta
      case 'CHECKBOX_GRID': {
        pendientesRevision++;
        const cbGrid = item.asCheckboxGridItem();
        const detalle = describirCuadricula_(cbGrid.getRows(), cbGrid.getColumns())
          .map(function (linea) { return '//   ' + linea; })
          .join('\n');

        bloques.push(
          '// REVISAR (' + codigo + '): Cuadrícula de casillas (sin equivalente directo en GIFT).\n' +
          '// Enunciado: ' + item.getTitle() + '\n' +
          detalle
        );
        break;
      }

      // Otros tipos (escala, fecha, hora...): se deja constancia de que se han omitido
      default:
        pendientesRevision++;
        bloques.push(
          '// OMITIDA (' + codigo + ', tipo ' + tipo + '): ' + item.getTitle()
        );
    }
  });

  // Une todos los bloques con una línea en blanco entre preguntas y guarda el .txt en Drive
  const contenidoGift = bloques.join('\n\n') + '\n';
  const archivo = DriveApp.createFile(nombreSalida_(form, 'gift'), contenidoGift, MimeType.PLAIN_TEXT);

  // En el modo por lotes, mueve el archivo a la carpeta de resultados
  if (carpetaSalida) archivo.moveTo(carpetaSalida);

  return {
    total: contador,
    pendientes: pendientesRevision,
    esCuestionario: esCuestionario,
    url: archivo.getUrl()
  };
}


// =====================================================================
// FUNCIONES AUXILIARES PRIVADAS (no aparecen en el selector de ejecución)
// =====================================================================

// Devuelve la hoja de control. Si no existe, la crea (crear = true) o lanza un error.
function obtenerHoja_(crear) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = ss.getSheetByName(HOJA);
  if (!hoja) {
    if (!crear) throw new Error('No existe la hoja "' + HOJA + '". Usa primero "Listar mis formularios".');
    hoja = ss.insertSheet(HOJA);
  }
  return hoja;
}


// Ejecuta una acción y, si falla, muestra el error en una ventana en lugar de ocultarlo en el registro.
function ejecutarSeguro_(accion) {
  try {
    accion();
  } catch (e) {
    Logger.log('Error: ' + e.message);
    const ui = SpreadsheetApp.getUi();
    ui.alert('No se pudo completar la operación', e.message, ui.ButtonSet.OK);
  }
}


// Acepta el ID de una carpeta de Drive o su URL completa y devuelve solo el ID.
function extraerIdCarpeta_(valor) {
  const texto = String(valor || '').trim();
  if (!texto) throw new Error('Indica el ID o la URL de la carpeta de Drive.');
  const coincidencia = texto.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  return coincidencia ? coincidencia[1] : texto;
}


// Título del formulario preparado para GIFT (y para el nombre del .txt).
function tituloGift_(form) {
  return (form.getTitle() || 'Preguntas_Google_Forms').trim();
}


// Nombre del archivo de salida según el modo ('gift' o 'hoja'). Se usa tanto al crear
// el archivo como al comprobar si ya fue exportado.
function nombreSalida_(form, modo) {
  return modo === 'gift'
    ? tituloGift_(form) + '_Moodle.txt'
    : (form.getTitle() || 'Preguntas de Google Forms');
}


// Función auxiliar para extraer opciones y todas las respuestas correctas sin duplicar llamadas.
// Recibe la lista de opciones (choices) de una pregunta y devuelve:
//   opciones: array con el texto de cada opción
//   correcta: texto de todas las opciones correctas unidas con SEPARADOR
//             (o 'No disponible' si no hay ninguna marcada como correcta)
function procesarOpciones_(choices) {
  // Texto de todas las opciones, en orden
  const opciones = choices.map(function (c) {
    return c.getValue();
  });

  // Solo las opciones marcadas como correctas (puede haber varias en CHECKBOX)
  const correctas = choices
    .filter(function (c) { return c.isCorrectAnswer(); })
    .map(function (c) { return c.getValue(); });

  return {
    opciones: opciones,
    correcta: correctas.length ? correctas.join(SEPARADOR) : 'No disponible'
  };
}


// Convierte una cuadrícula en un texto legible: una entrada por fila,
// con las columnas (opciones comunes) separadas por comas.
// Ejemplo: 'Fila: Madrid, Opciones: Muy bien, Bien, Mal'
function describirCuadricula_(filas, columnas) {
  return filas.map(function (fila) {
    return 'Fila: ' + fila + ', Opciones: ' + columnas.join(', ');
  });
}


// Combina el título y la descripción (helpText) de la pregunta si esta existe.
function formatearEnunciado_(item) {
  const titulo = (item.getTitle() || 'Sin enunciado').trim();
  const descripcion = (item.getHelpText() || '').trim();
  return descripcion ? titulo + '\n' + descripcion : titulo;
}


// Escapa los caracteres reservados de GIFT (\ ~ = # { } :) y elimina líneas en blanco
// internas para que Moodle no parta la pregunta en dos.
function escaparGift_(texto) {
  if (!texto) return '';
  return String(texto)
    .replace(/\r\n?/g, '\n')          // unifica los saltos de línea
    .replace(/\n{2,}/g, '\n')         // elimina líneas en blanco internas
    .replace(/[\\~=#{}:]/g, '\\$&')   // antepone '\' a cada carácter reservado
    .trim();
}


// Antepone '// ' a cada línea de un texto para que Moodle lo ignore por completo.
// Necesario cuando el enunciado ocupa varias líneas (título + descripción) dentro de un bloque comentado.
function comentarLineas_(texto) {
  return String(texto).split('\n').map(function (linea) {
    return '// ' + linea;
  }).join('\n');
}


// Genera el bloque GIFT para preguntas cerradas (opción múltiple, desplegable y casillas).
// Devuelve { bloque: texto GIFT, revisar: true si requiere revisión manual }.
function construirOpcionesGift_(codigo, enunciado, choices, esCasillas) {
  const correctas = choices.filter(function (c) { return c.isCorrectAnswer(); });
  const incorrectas = choices.filter(function (c) { return !c.isCorrectAnswer(); });

  // CASO 1: no hay respuesta correcta marcada.
  // Se comenta el bloque entero para no bloquear la importación en Moodle.
  if (correctas.length === 0) {
    const lineas = choices.map(function (c) {
      return '//   ~' + escaparGift_(c.getValue());
    }).join('\n');

    return {
      revisar: true,
      bloque:
        '// REVISAR (' + codigo + '): Sin respuesta correcta marcada en Google Forms.\n' +
        '// Cambia ~ por = en la opción correcta y elimina las barras //:\n' +
        // comentarLineas_ evita que un enunciado de varias líneas deje texto sin comentar
        comentarLineas_('::' + codigo + ':: ' + enunciado + ' {') + '\n' +
        lineas + '\n' +
        '// }'
    };
  }

  // CASO 2: respuesta única estándar (opción múltiple o lista con una sola correcta).
  // La correcta lleva '=' y las demás '~'.
  if (!esCasillas && correctas.length === 1) {
    const lineas = choices.map(function (c) {
      const prefijo = c.isCorrectAnswer() ? '=' : '~';
      return '  ' + prefijo + escaparGift_(c.getValue());
    }).join('\n');

    return {
      revisar: false,
      bloque: '::' + codigo + ':: ' + enunciado + ' {\n' + lineas + '\n}'
    };
  }

  // CASO 3: respuesta múltiple (casillas o preguntas con más de una opción correcta).
  // Las correctas se reparten el 100 % positivo y las incorrectas el 100 % negativo,
  // de modo que marcar todas las opciones no suma puntos.
  const pesoPositivo = pesoMoodle_(correctas.length);
  const pesoNegativo = incorrectas.length > 0 ? pesoMoodle_(incorrectas.length) : '0';

  const lineas = choices.map(function (c) {
    const peso = c.isCorrectAnswer() ? pesoPositivo : '-' + pesoNegativo;
    return '  ~%' + peso + '%' + escaparGift_(c.getValue());
  }).join('\n');

  return {
    revisar: false,
    bloque: '::' + codigo + ':: ' + enunciado + ' {\n' + lineas + '\n}'
  };
}


// Devuelve las fracciones decimales aceptadas por el importador de Moodle
// según el número de opciones entre las que se reparte el 100 %.
// Atención: con más de 10 opciones el cálculo de reserva puede dar un valor
// que Moodle no reconozca y rechace la importación de esa pregunta.
function pesoMoodle_(cantidad) {
  const mapa = {
    1: '100',
    2: '50',
    3: '33.33333',
    4: '25',
    5: '20',
    6: '16.66667',
    7: '14.28571',
    8: '12.5',
    9: '11.11111',
    10: '10'
  };
  return mapa[cantidad] || Number((100 / cantidad).toFixed(5)).toString();
}
