function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetProd = ss.getSheetByName("Productos") || ss.getSheets()[0];
    var sheetRubros = ss.getSheetByName("Rubros");
    var res = { productos: [], rubros: [] };

    var pValues = sheetProd.getDataRange().getValues();
    for (var i = 1; i < pValues.length; i++) {
      if (pValues[i][0]) {
        var ordenCelda = pValues[i][6];
        res.productos.push({
          Nombre: pValues[i][0], Precio: pValues[i][1], Rubro: pValues[i][2],
          Imagenes: pValues[i][3], Descripción: pValues[i][4], Descuento: pValues[i][5],
          // Si todavía no tiene Orden asignado, usa la posición actual en la planilla
          // para no desordenar productos existentes la primera vez que se agrega la columna.
          Orden: (ordenCelda === "" || ordenCelda === undefined) ? i : Number(ordenCelda)
        });
      }
    }
    res.productos.sort(function (a, b) { return a.Orden - b.Orden; });

    if (sheetRubros) {
      var rValues = sheetRubros.getDataRange().getValues();
      for (var j = 1; j < rValues.length; j++) {
        if (rValues[j][0]) res.rubros.push(rValues[j][0]);
      }
    }
    return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    // Antes un error acá devolvía una página de error de Google en vez de JSON,
    // y el fetch del frontend fallaba con un error de parseo confuso.
    return ContentService.createTextOutput(JSON.stringify({ productos: [], rubros: [], error: error.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

function uploadImagesToDrive(imagenesArray) {
  var folderId = "1vpFNWG3wNaAbVk0gy-wVKJZYexPpXVZy";
  var folder = DriveApp.getFolderById(folderId);
  var urls = [];
  for (var i = 0; i < imagenesArray.length; i++) {
    var img = imagenesArray[i];
    var blob = Utilities.newBlob(Utilities.base64Decode(img.base64), img.mimeType, img.nombreArchivo);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    urls.push("https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w800");
  }
  return urls;
}

function responder(status, message) {
  var payload = { status: status };
  if (message) payload.message = message;
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function asegurarColumnaOrden(sheetProd) {
  var header = sheetProd.getRange(1, 7).getValue();
  if (!header) sheetProd.getRange(1, 7).setValue("Orden");
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    // Antes dos guardados al mismo tiempo (dos pestañas del admin, o un doble click)
    // podían pisarse entre sí porque leían y escribían la planilla sin ningún bloqueo.
    lock.waitLock(30000);
  } catch (lockError) {
    return responder("error", "El servidor está ocupado, probá de nuevo en unos segundos.");
  }

  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // GESTIÓN DE RUBROS
    if (data.tipo === "rubro") {
      var sheetRubros = ss.getSheetByName("Rubros");
      var values = sheetRubros.getDataRange().getValues();

      if (data.action === "add") {
        var nombreNuevo = (data.nombre || "").toString().trim();
        if (!nombreNuevo) return responder("error", "El nombre del rubro no puede estar vacío.");
        for (var i = 1; i < values.length; i++) {
          if (values[i][0] === nombreNuevo) return responder("error", "Ese rubro ya existe.");
        }
        sheetRubros.appendRow([nombreNuevo]);
      }
      else if (data.action === "update") {
        var encontrado = false;
        for (var i = 1; i < values.length; i++) {
          if (values[i][0] === data.nombreOriginal) {
            sheetRubros.getRange(i + 1, 1).setValue(data.nombre);
            var sheetProd = ss.getSheetByName("Productos");
            if (sheetProd) {
              var pValues = sheetProd.getDataRange().getValues();
              for (var j = 1; j < pValues.length; j++) {
                if (pValues[j][2] === data.nombreOriginal) sheetProd.getRange(j + 1, 3).setValue(data.nombre);
              }
            }
            encontrado = true;
            break;
          }
        }
        // Antes, si no encontraba el rubro, no hacía nada pero igual respondía "success".
        if (!encontrado) return responder("error", "No se encontró el rubro: " + data.nombreOriginal);
      }
      else if (data.action === "delete") {
        var encontrado = false;
        for (var i = 1; i < values.length; i++) {
          if (values[i][0] === data.nombreOriginal) { sheetRubros.deleteRow(i + 1); encontrado = true; break; }
        }
        if (!encontrado) return responder("error", "No se encontró el rubro: " + data.nombreOriginal);
      }
      else {
        // Antes una acción desconocida hacía que la función terminara sin devolver
        // nada, y el frontend fallaba al parsear una respuesta vacía como JSON.
        return responder("error", "Acción de rubro desconocida: " + data.action);
      }
      return responder("success");
    }

    // GESTIÓN DE PRODUCTOS
    else if (data.tipo === "producto") {
      var sheetProd = ss.getSheetByName("Productos") || ss.getSheets()[0];
      asegurarColumnaOrden(sheetProd);
      var values = sheetProd.getDataRange().getValues();

      if (data.action === "update") {
        var nombreNuevo = (data.nombre || "").toString().trim();
        if (!nombreNuevo || data.precio === "" || data.precio === undefined || !data.rubro) {
          return responder("error", "Faltan datos obligatorios (nombre, precio o rubro).");
        }
        var nuevasUrls = data.nuevasImagenes && data.nuevasImagenes.length > 0 ? uploadImagesToDrive(data.nuevasImagenes) : [];
        var urlsFinales = (data.urlsExistentes || []).concat(nuevasUrls).join(",");

        var encontrado = false;
        for (var i = 1; i < values.length; i++) {
          if (values[i][0] === data.nombreOriginal) {
            sheetProd.getRange(i + 1, 1).setValue(data.nombre);
            sheetProd.getRange(i + 1, 2).setValue(data.precio);
            sheetProd.getRange(i + 1, 3).setValue(data.rubro);
            sheetProd.getRange(i + 1, 4).setValue(urlsFinales);
            sheetProd.getRange(i + 1, 5).setValue(data.descripcion);
            sheetProd.getRange(i + 1, 6).setValue(data.descuento);
            encontrado = true;
            break;
          }
        }
        if (!encontrado) return responder("error", "No se encontró el producto: " + data.nombreOriginal);
      }
      else if (data.action === "delete") {
        var encontrado = false;
        for (var i = 1; i < values.length; i++) {
          if (values[i][0] === data.nombreOriginal) { sheetProd.deleteRow(i + 1); encontrado = true; break; }
        }
        if (!encontrado) return responder("error", "No se encontró el producto: " + data.nombreOriginal);
      }
      else if (data.action === "add") {
        var nombreNuevo = (data.nombre || "").toString().trim();
        if (!nombreNuevo || data.precio === "" || data.precio === undefined || !data.rubro) {
          return responder("error", "Faltan datos obligatorios (nombre, precio o rubro).");
        }
        for (var i = 1; i < values.length; i++) {
          if (values[i][0] === nombreNuevo) return responder("error", "Ya existe un producto con ese nombre.");
        }
        var urlsSubidas = data.nuevasImagenes && data.nuevasImagenes.length > 0 ? uploadImagesToDrive(data.nuevasImagenes) : [];
        var maxOrden = 0;
        for (var i = 1; i < values.length; i++) {
          var ordenActual = Number(values[i][6]) || 0;
          if (ordenActual > maxOrden) maxOrden = ordenActual;
        }
        // El producto nuevo se agrega al final del orden actual, no se mezcla al azar.
        sheetProd.appendRow([data.nombre, data.precio, data.rubro, urlsSubidas.join(","), data.descripcion, data.descuento || "0", maxOrden + 1]);
      }
      else if (data.action === "reordenar") {
        var orden = data.orden || [];
        for (var pos = 0; pos < orden.length; pos++) {
          for (var i = 1; i < values.length; i++) {
            if (values[i][0] === orden[pos]) {
              sheetProd.getRange(i + 1, 7).setValue(pos + 1);
              break;
            }
          }
        }
      }
      else {
        return responder("error", "Acción de producto desconocida: " + data.action);
      }
      return responder("success");
    }

    else {
      return responder("error", "Tipo de dato desconocido: " + data.tipo);
    }
  } catch (error) {
    return responder("error", error.toString());
  } finally {
    lock.releaseLock();
  }
}
