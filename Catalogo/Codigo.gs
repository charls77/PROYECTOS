var CONFIG = {
  SPREADSHEET_ID: '1PfViF8cdttDmnct1a3ZeX5W_ntg4Y-5sY7gRfp1CJQ8',
  SHEET_NAME: 'catalogo',
  START_ROW: 2,
  DRIVE_FOLDER_ID: '1mk3D-FJjTtUQt6RhgF_Xi_5iuLNnycih',
  STORE_NAME: 'Ecomodas M&B',
  CURRENCY: 'L.',
  CACHE_SECONDS: 120,

  // ---- Textos de las pestañas (usa \n para separar párrafos) ----
  VISION: "Ser una empresa comprometida con nuestra clientela, adquiriendo el compromiso de brindarle siempre un mejor servicio a un bajo costo. Siendo los mejores en el mercado de la Moda, actualizándonos día a día para estar complaciendo a nuestra valiosa y amable clientela.",
  MISION: "Nuestra empresa se caracteriza por ofrecer la mejor calidad a los mejores precios y estar siempre innovando en Moda, Diseños y Estilos.\nOfrecer a nuestros clientes productos de excelente calidad a precios accesibles, contribuyendo a la economía del país.",

  // ---- Ubicación y contacto (dejar vacío '' lo que aún no se use) ----
  MAPS_LINK: 'https://maps.app.goo.gl/bdXWCpUioDjpuCkb9', // botón "Abrir en Google Maps"
  MAPS_EMBED_URL: '',  // opcional: pegar SOLO el valor de src="..." de Google Maps > Compartir > Insertar un mapa
  MAPS_QUERY: 'Ecomodas M&B, Junto Colectivo de taxis Ecomodas, Esquina Opuesta al parque las Mercedes, El Progreso, Yoro, Honduras',
  WHATSAPP: '',        // número con WhatsApp, ej. '+504 9999-9999' (si escribes 8 dígitos se agrega 504)
  WHATSAPP_MENSAJE: 'Hola, vi su catálogo de Ecomodas M&B y quisiera más información.', // mensaje inicial (déjalo '' si no quieres)
  EMAIL: '',           // ejemplo: 'ventas@ecomodasmb.com'
  INSTAGRAM: '',       // usuario (ej. 'ecomodasmb') o enlace completo
  FACEBOOK: '',        // nombre de la página o enlace completo
  TIKTOK: '',          // usuario (ej. 'ecomodasmb') o enlace completo

  // Enlace /exec de tu web app. Es opcional: si se deja vacío se detecta solo.
  // Se usa cuando el botón de pantalla completa no está disponible (por ejemplo, dentro de Google Sites).
  APP_URL: ''
};

var CACHE_KEY = 'catalogo_data_v5';

// Columnas (índice 0 = A):
// A Producto, B Descripción, C Categoria, D Marca, E Tipo, F Precio, G Tallas,
// H Tamaño, I Medidas, J Promociones. Desde K van los pares [Color, Imagen_URL].
var IDX_PROMO = 9;         // columna J
var IDX_PRIMER_COLOR = 10; // columna K

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Ecomodas M&B')
    .addItem('Abrir Subidor de Fotos', 'abrirSidebar')
    .addItem('Actualizar catálogo web ahora', 'limpiarCacheCatalogo')
    .addToUi();
}

function abrirSidebar() {
  var html = HtmlService.createTemplateFromFile('Sidebar')
    .evaluate()
    .setTitle('Subidor de Fotos - ' + CONFIG.STORE_NAME)
    .setWidth(360);
  SpreadsheetApp.getUi().showSidebar(html);
}

function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  template.storeName = CONFIG.STORE_NAME;
  template.currency = CONFIG.CURRENCY;
  template.vision = CONFIG.VISION;
  template.mision = CONFIG.MISION;
  template.whatsapp = CONFIG.WHATSAPP;
  template.whatsappMsg = CONFIG.WHATSAPP_MENSAJE;
  template.email = CONFIG.EMAIL;
  template.mapsLink = CONFIG.MAPS_LINK;
  template.instagram = CONFIG.INSTAGRAM;
  template.facebook = CONFIG.FACEBOOK;
  template.tiktok = CONFIG.TIKTOK;

  var appUrl = CONFIG.APP_URL || '';
  if (!appUrl) {
    try {
      appUrl = ScriptApp.getService().getUrl() || '';
    } catch (err) {
      appUrl = '';
    }
  }
  template.appUrl = appUrl;

  var embed = CONFIG.MAPS_EMBED_URL || '';
  if (!embed && CONFIG.MAPS_QUERY) {
    embed = 'https://maps.google.com/maps?q=' + encodeURIComponent(CONFIG.MAPS_QUERY) + '&output=embed';
  }
  template.mapsEmbed = embed;

  return template.evaluate()
    .setTitle(CONFIG.STORE_NAME + ' - Catálogo')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function limpiarCacheCatalogo() {
  CacheService.getScriptCache().remove(CACHE_KEY);
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('El catálogo web mostrará los datos actuales.', CONFIG.STORE_NAME, 4);
  } catch (err) {}
}

function extractDriveId(input) {
  if (!input) return '';
  var str = String(input).trim();
  if (!str) return '';

  // Si ya es un ID limpio de Drive
  if (/^[a-zA-Z0-9_-]{20,}$/.test(str)) {
    return str;
  }

  // Formato /d/ID/
  var matchD = str.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (matchD && matchD[1]) return matchD[1];

  // Formato ?id=ID o &id=ID
  var matchId = str.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (matchId && matchId[1]) return matchId[1];

  return '';
}

function formatDriveThumbnail(input) {
  var id = extractDriveId(input);
  if (!id) return '';
  return 'https://drive.google.com/thumbnail?id=' + id + '&sz=w600';
}

// Abre la hoja por ID: funciona en la web app aunque el script no esté vinculado a la hoja.
function getCatalogSheet_() {
  var ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME);
}

function getCatalogoData() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get(CACHE_KEY);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  var productos = leerCatalogo_();

  try {
    var json = JSON.stringify(productos);
    if (json.length < 90000) {
      cache.put(CACHE_KEY, json, CONFIG.CACHE_SECONDS);
    }
  } catch (e) {}

  return productos;
}

function leerCatalogo_() {
  var sheet = getCatalogSheet_();
  if (!sheet) {
    return [];
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < CONFIG.START_ROW || lastCol < 1) {
    return [];
  }

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var rows = sheet.getRange(CONFIG.START_ROW, 1, lastRow - CONFIG.START_ROW + 1, lastCol).getValues();
  var productos = [];

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var nombreProducto = row[0] ? String(row[0]).trim() : '';
    if (!nombreProducto) continue;

    var descripcion = row[1] ? String(row[1]).trim() : '';
    // Columna C: Categoria. Columna D: Marca (una o varias separadas por coma)
    var categoria = row[2] ? String(row[2]).trim() : '';
    var marcas = parseMarcas_(row[3]);

    // Columna E: Tipo de prenda (define la subdivisión dentro de la categoría)
    var tipo = row[4] ? String(row[4]).trim() : '';

    // Columna F: Precio Unitario
    var precioRaw = row[5];
    var precioNum = Number(String(precioRaw || '0').replace(/l(?:ps)?\.?/gi, '').replace(/[^0-9.-]+/g, ''));
    if (isNaN(precioNum)) precioNum = 0;

    // Columna G (índice 6): Tallas. Acepta una o varias separadas por coma, / o ;
    var tallas = parseTallas_(row[6]);

    // Columna H (índice 7): Tamaño y columna I (índice 8): Medidas (camas, cobijas, cobertores)
    var tamanos = parseTallas_(row[7]);
    var medidas = row[8] ? String(row[8]).trim() : '';

    var variantes = [];

    // Columna J (índice 9): Promociones. "2*500" = 2 unidades por 500; "400" = precio rebajado
    var promo = parsePromocion_(row[IDX_PROMO], precioNum);

    // Pares escalonados desde Columna K (índice 10): [Color, Imagen_URL]
    for (var c = IDX_PRIMER_COLOR; c + 1 < lastCol; c += 2) {
      var cellColor = row[c] ? String(row[c]).trim() : '';
      var cellImg = row[c + 1] ? String(row[c + 1]).trim() : '';

      // Solo cuenta el color escrito en la celda de ESTA fila.
      // El encabezado de la columna ya no agrega colores al producto.
      if (!cellColor) continue;

      variantes.push({
        color: cellColor,
        imagenUrl: formatDriveThumbnail(cellImg)
      });
    }

    // Fallback si no hay variantes pero sí imagen en columna 12 (L)
    if (variantes.length === 0 && lastCol >= 12 && row[11]) {
      var fallbackThumb = formatDriveThumbnail(row[11]);
      if (fallbackThumb) {
        variantes.push({
          color: 'Único',
          imagenUrl: fallbackThumb
        });
      }
    }

    // Solo viajan campos permitidos
    productos.push({
      producto: nombreProducto,
      descripcion: descripcion,
      categoria: categoria,
      marcas: marcas,
      tipo: tipo,
      precio: precioNum,
      tallas: tallas,
      tamanos: tamanos,
      medidas: medidas,
      promo: promo,
      variantes: variantes
    });
  }

  return productos;
}

// Marcas de una celda: "TOMMY HILFIGER, ADIDAS, NIKE" -> lista (sin límite de cantidad).
// Se separan por coma, punto y coma, | o salto de línea.
function parseMarcas_(valor) {
  var partes = String(valor || '').split(/[,;|\n]+/);
  var marcas = [];
  var vistas = {};
  for (var i = 0; i < partes.length; i++) {
    var m = partes[i].trim();
    var clave = m.toLowerCase();
    if (m && !/^etc\.?$/i.test(m) && !vistas[clave]) {
      vistas[clave] = true;
      marcas.push(m);
    }
  }
  return marcas;
}

// Interpreta la celda de Promociones:
//   "2*500" -> { tipo: 'combo', cantidad: 2, precio: 500 }
//   "400"   -> { tipo: 'rebaja', cantidad: 1, precio: 400 }
// Devuelve null si está vacía, si no se entiende o si la "rebaja" no baja el precio.
function parsePromocion_(valor, precioOriginal) {
  if (valor === '' || valor === null || valor === undefined) return null;

  var texto = String(valor)
    .replace(/l(?:ps)?\.?/gi, '') // quita "L", "L.", "Lps."
    .replace(/[\s,]+/g, '');   // quita espacios y separadores de miles

  var cantidad = 1;
  var precio = 0;
  var combo = texto.match(/^(\d+)\*(\d+(?:\.\d+)?)$/);

  if (combo) {
    cantidad = Number(combo[1]);
    precio = Number(combo[2]);
  } else if (/^\d+(?:\.\d+)?$/.test(texto)) {
    precio = Number(texto);
  } else {
    return null;
  }

  if (cantidad < 1 || precio <= 0) return null;

  if (cantidad > 1) {
    return { tipo: 'combo', cantidad: cantidad, precio: precio };
  }
  if (precioOriginal > 0 && precio >= precioOriginal) return null;
  return { tipo: 'rebaja', cantidad: 1, precio: precio };
}

// Convierte el contenido de la celda de tallas en una lista: "S, M, L" -> ['S','M','L']
function parseTallas_(valor) {
  if (valor === '' || valor === null || valor === undefined) return [];
  var partes = String(valor).split(/[,;\/|]+/);
  var tallas = [];
  var vistas = {};
  for (var i = 0; i < partes.length; i++) {
    var t = partes[i].trim();
    var clave = t.toLowerCase();
    if (t && !vistas[clave]) {
      vistas[clave] = true;
      tallas.push(t);
    }
  }
  return tallas;
}

function getSidebarInitData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    throw new Error('No se encontró la hoja "' + CONFIG.SHEET_NAME + '".');
  }

  // Fila activa: solo cuenta si la hoja activa es "catalogo"
  var activeRow = CONFIG.START_ROW;
  var enHojaCatalogo = ss.getActiveSheet().getName() === CONFIG.SHEET_NAME;
  if (enHojaCatalogo) {
    var activeRange = ss.getActiveRange();
    if (activeRange) activeRow = activeRange.getRow();
  }

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var activeProductName = '';

  if (!enHojaCatalogo) {
    activeProductName = 'Abrí la hoja "' + CONFIG.SHEET_NAME + '" y elegí una fila';
  } else if (activeRow >= CONFIG.START_ROW && activeRow <= lastRow) {
    var valProd = sheet.getRange(activeRow, 1).getValue();
    activeProductName = valProd ? String(valProd).trim() : '(Sin nombre en fila ' + activeRow + ')';
  } else {
    activeProductName = 'Fila ' + activeRow + ' (fuera de datos)';
  }

  var headers = lastCol >= 1 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var listaProductos = [];

  if (lastRow >= CONFIG.START_ROW) {
    var allRows = sheet.getRange(CONFIG.START_ROW, 1, lastRow - CONFIG.START_ROW + 1, Math.max(lastCol, 5)).getValues();
    for (var r = 0; r < allRows.length; r++) {
      var rowNum = CONFIG.START_ROW + r;
      var pName = allRows[r][0] ? String(allRows[r][0]).trim() : '';
      if (!pName) continue;

      // Slots existentes (pares Color / Imagen_URL ya presentes en la hoja, desde la columna K)
      var slots = [];
      for (var c = IDX_PRIMER_COLOR; c + 1 < lastCol; c += 2) {
        var hColor = headers[c] ? String(headers[c]).trim() : '';
        var cColor = allRows[r][c] ? String(allRows[r][c]).trim() : '';
        var hasImg = !!(allRows[r][c + 1] && String(allRows[r][c + 1]).trim());
        var labelColor = cColor || (hColor && !/^imagen/i.test(hColor) ? hColor : 'Color ' + ((c - IDX_PRIMER_COLOR) / 2 + 1));
        slots.push({
          colorCol: c + 1,       // 1-based columna del color
          imgCol: c + 2,         // 1-based columna Imagen_URL
          hasImg: hasImg,
          label: labelColor + ' (Col ' + columnToLetter(c + 2) + ') - ' + (hasImg ? 'con foto' : 'vacío')
        });
      }

      // Slot extra para agregar un color nuevo a la derecha
      var n = slots.length;
      var nuevoColorCol = IDX_PRIMER_COLOR + 1 + 2 * n;
      var nuevoImgCol = nuevoColorCol + 1;
      slots.push({
        colorCol: nuevoColorCol,
        imgCol: nuevoImgCol,
        hasImg: false,
        label: '+ Color nuevo (Col ' + columnToLetter(nuevoImgCol) + ')'
      });

      listaProductos.push({
        row: rowNum,
        nombre: pName,
        slots: slots
      });
    }
  }

  // Fila por defecto para las fotos: la activa si es un producto, si no el primero de la lista
  var defaultRow = CONFIG.START_ROW;
  var encontrada = false;
  for (var k = 0; k < listaProductos.length; k++) {
    if (listaProductos[k].row === activeRow) {
      encontrada = true;
      break;
    }
  }
  if (encontrada) {
    defaultRow = activeRow;
  } else if (listaProductos.length) {
    defaultRow = listaProductos[0].row;
  }

  return {
    activeRow: activeRow,
    defaultRow: defaultRow,
    activeProductName: activeProductName,
    productos: listaProductos
  };
}

function columnToLetter(col) {
  var temp = '';
  var letter = '';
  while (col > 0) {
    temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

function uploadBatchImages(items) {
  if (!items || !items.length) {
    throw new Error('No se recibieron imágenes para subir.');
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    throw new Error('No se encontró la hoja "' + CONFIG.SHEET_NAME + '".');
  }

  var folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
  var resultados = [];

  for (var i = 0; i < items.length; i++) {
    var item = items[i];
    try {
      var targetRow = parseInt(item.row, 10);
      var targetImgCol = parseInt(item.imgCol, 10) || 12;
      var targetColorCol = parseInt(item.colorCol, 10) || 11;
      var customColor = item.customColor ? String(item.customColor).trim() : '';

      if (!targetRow || targetRow < CONFIG.START_ROW) {
        throw new Error('Fila destino inválida: ' + targetRow);
      }

      // Protege la columna J (Promociones) y las anteriores
      if (targetColorCol <= IDX_PRIMER_COLOR || targetImgCol !== targetColorCol + 1) {
        throw new Error('Columna destino inválida. Cerrá y volvé a abrir el Subidor de Fotos.');
      }

      // El catálogo solo muestra colores escritos en la fila del producto.
      // Si la celda de color está vacía, usamos el nombre del encabezado o pedimos uno.
      if (!customColor) {
        var colorEnCelda = String(sheet.getRange(targetRow, targetColorCol).getValue() || '').trim();
        if (!colorEnCelda) {
          var colorEncabezado = String(sheet.getRange(1, targetColorCol).getValue() || '').trim();
          if (colorEncabezado && !/^imagen/i.test(colorEncabezado) && !/^color\s*\d*$/i.test(colorEncabezado)) {
            customColor = colorEncabezado;
          } else {
            throw new Error('Escribí el nombre del color para esta foto.');
          }
        }
      }

      var decoded = Utilities.base64Decode(item.base64Data);
      var cleanName = (item.fileName || ('foto_' + (i + 1) + '.jpg')).replace(/[^a-zA-Z0-9._-]/g, '_');
      var blob = Utilities.newBlob(decoded, item.mimeType || 'image/jpeg', cleanName);

      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

      var thumbUrl = formatDriveThumbnail(file.getId());

      // Asegurar encabezados básicos si faltan
      if (targetImgCol > sheet.getLastColumn()) {
        sheet.getRange(1, targetColorCol).setValue('Color');
        sheet.getRange(1, targetImgCol).setValue('Imagen_URL');
      } else {
        var currentHeaderImg = String(sheet.getRange(1, targetImgCol).getValue() || '').trim();
        if (!currentHeaderImg) {
          sheet.getRange(1, targetImgCol).setValue('Imagen_URL');
        }
      }

      if (customColor) {
        sheet.getRange(targetRow, targetColorCol).setValue(customColor);
      }

      sheet.getRange(targetRow, targetImgCol).setValue(thumbUrl);

      resultados.push({
        ok: true,
        fileName: item.fileName,
        row: targetRow,
        url: thumbUrl
      });
    } catch (err) {
      resultados.push({
        ok: false,
        fileName: item.fileName || ('Archivo ' + (i + 1)),
        error: err.message || String(err)
      });
    }
  }

  // El catálogo web debe reflejar las fotos nuevas de inmediato
  CacheService.getScriptCache().remove(CACHE_KEY);

  return resultados;
}
