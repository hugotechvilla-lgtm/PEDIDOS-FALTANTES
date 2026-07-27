// Nombre exacto de las pestañas en tu Google Sheets
var NOMBRE_HOJA_PEDIDOS = "Pedidos";
var NOMBRE_HOJA_HISTORIAL = "Historial"; // Donde se mueven los pedidos que ya llegaron

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Control de Pedidos y Faltantes')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Obtiene la lista de pedidos pendientes desde la hoja
 *//*  */
function obtenerPedidos() {
  try {
    var sheet = obtenerOHacerHoja(NOMBRE_HOJA_PEDIDOS);
    var datos = sheet.getDataRange().getValues();
    var pedidos = [];

    // Empezamos en i = 1 para saltar los encabezados (Fila 1)
    for (var i = 1; i < datos.length; i++) {
      var prov = datos[i][0]; // Columna A: Proveedor
      var prod = datos[i][1]; // Columna B: Producto

      if (prov && prod) {
        pedidos.push({
          fila: i + 1, // Guardamos la fila real para referencia
          proveedor: prov.toString().trim(),
          producto: prod.toString().trim()
        });
      }
    }

    return pedidos;

  } catch (error) {
    throw new Error("Error al leer los pedidos: " + error.toString());
  }
}

/**
 * Guarda un nuevo pedido validando la combinación exacta de PROVEEDOR + PRODUCTO
 */
function guardarNuevoPedido(proveedor, producto) {
  try {
    var sheet = obtenerOHacerHoja(NOMBRE_HOJA_PEDIDOS);
    var datos = sheet.getDataRange().getValues();
    
    var provNuevo = proveedor.toString().trim().toLowerCase();
    var prodNuevo = producto.toString().trim().toLowerCase();

    // 1. Validar duplicado por combinación (Proveedor + Producto)
    for (var i = 1; i < datos.length; i++) {
      var provExistente = datos[i][0] ? datos[i][0].toString().trim().toLowerCase() : "";
      var prodExistente = datos[i][1] ? datos[i][1].toString().trim().toLowerCase() : "";

      if (provExistente === provNuevo && prodExistente === prodNuevo) {
        return {
          status: "DUPLICADO",
          mensaje: "⚠️ El artículo \"" + producto + "\" ya está registrado para el proveedor \"" + proveedor + "\"."
        };
      }
    }

    // 2. Registrar en la hoja si es nuevo
    var fechaActual = new Date();
    sheet.appendRow([proveedor.toString().trim(), producto.toString().trim(), fechaActual]);

    return {
      status: "OK",
      mensaje: "✅ Pedido guardado exitosamente."
    };

  } catch (error) {
    return {
      status: "ERROR",
      mensaje: "Error en el servidor: " + error.toString()
    };
  }
}

/**
 * Registra cuando un producto llega, lo pasa al Historial y lo remueve de Pendientes
 */
function marcarComoLlegado(itemData) {
  try {
    var sheetPedidos = obtenerOHacerHoja(NOMBRE_HOJA_PEDIDOS);
    var sheetHistorial = obtenerOHacerHoja(NOMBRE_HOJA_HISTORIAL);
    var datos = sheetPedidos.getDataRange().getValues();

    var provBuscar = itemData.proveedor.toString().trim().toLowerCase();
    var prodBuscar = itemData.producto.toString().trim().toLowerCase();
    var cantidad = itemData.cantidad || 1;
    var observacion = itemData.observacion || "";
    var fechaLlegada = new Date();

    // Buscar la fila exacta del elemento que llegó
    for (var i = 1; i < datos.length; i++) {
      var provFila = datos[i][0] ? datos[i][0].toString().trim().toLowerCase() : "";
      var prodFila = datos[i][1] ? datos[i][1].toString().trim().toLowerCase() : "";

      if (provFila === provBuscar && prodFila === prodBuscar) {
        
        // 1. Guardar en la pestaña Historial [Proveedor, Producto, Cantidad, Observación, Fecha Llegada]
        sheetHistorial.appendRow([
          itemData.proveedor,
          itemData.producto,
          cantidad,
          observacion,
          fechaLlegada
        ]);

        // 2. Eliminar la fila de la lista de Pedidos Pendientes
        sheetPedidos.deleteRow(i + 1);

        return { status: "OK", mensaje: "Entrada registrada correctamente." };
      }
    }

    return { status: "NOT_FOUND", mensaje: "No se encontró el elemento a actualizar." };

  } catch (error) {
    throw new Error("Error al marcar como llegado: " + error.toString());
  }
}

/**
 * Función de apoyo para obtener una hoja o crearla si no existe
 */
function obtenerOHacerHoja(nombreHoja) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(nombreHoja);
  
  if (!sheet) {
    sheet = ss.insertSheet(nombreHoja);
    if (nombreHoja === NOMBRE_HOJA_PEDIDOS) {
      sheet.appendRow(["Proveedor", "Producto / Referencia", "Fecha Registro"]);
    } else if (nombreHoja === NOMBRE_HOJA_HISTORIAL) {
      sheet.appendRow(["Proveedor", "Producto / Referencia", "Cantidad", "Observaciones", "Fecha Llegada"]);
    }
  }
  
  return sheet;
}
