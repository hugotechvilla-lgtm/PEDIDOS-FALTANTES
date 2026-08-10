const HOJA_PEDIDOS = "PEDIDOS";     // Nombre de la hoja de pedidos
const HOJA_HISTORIAL = "HISTORIAL"; // Nombre de la hoja de historial

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Gestión de Pedidos - Bodega')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 1. Lee los faltantes activos
 */
function obtenerPendientes() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hoja = ss.getSheetByName(HOJA_PEDIDOS) || ss.getSheets()[0];
    const datos = hoja.getDataRange().getValues();
    
    let pendientes = [];
    if (datos.length > 1) {
      for (let i = 1; i < datos.length; i++) {
        const proveedor = String(datos[i][0] || "").trim();
        const producto = String(datos[i][1] || "").trim();
        const estado = String(datos[i][2] || "").trim();
        
        if (proveedor !== "" || producto !== "") {
          pendientes.push({
            numFila: i + 1,
            proveedor: proveedor,
            producto: producto,
            estado: estado
          });
        }
      }
    }
    return { exito: true, datos: pendientes };
  } catch (error) {
    return { exito: false, mensaje: error.toString() };
  }
}

/**
 * 2. Lee los registros cargados en la hoja HISTORIAL
 */
function obtenerHistorial() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hoja = ss.getSheetByName(HOJA_HISTORIAL);
    
    if (!hoja) {
      return { exito: true, datos: [] };
    }
    
    const datos = hoja.getDataRange().getValues();
    let historial = [];
    
    if (datos.length > 1) {
      // Recorremos de la última fila a la primera para mostrar lo más reciente arriba
      for (let i = datos.length - 1; i >= 1; i--) {
        const proveedor = String(datos[i][0] || "").trim();
        const producto = String(datos[i][1] || "").trim();
        const cantidad = String(datos[i][2] || "").trim();
        const fecha = String(datos[i][3] || "").trim();
        const observacion = String(datos[i][4] || "").trim();
        
        if (proveedor !== "" || producto !== "") {
          historial.push({
            proveedor: proveedor,
            producto: producto,
            cantidad: cantidad,
            fecha: fecha,
            observacion: observacion
          });
        }
      }
    }
    return { exito: true, datos: historial };
  } catch (error) {
    return { exito: false, mensaje: error.toString() };
  }
}

/**
 * 3. Agrega nuevo pedido con la columna C vacía y la fecha de ingreso en la Columna D
 */
function agregarPedidoPendiente(datosPedido) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hoja = ss.getSheetByName(HOJA_PEDIDOS) || ss.getSheets()[0];
    const fechaActual = new Date().toLocaleString();

    hoja.appendRow([
      datosPedido.proveedor, // Columna A: proveedor
      datosPedido.producto,  // Columna B: producto
      "",                   // Columna C: estado
      fechaActual           // Columna D: fecha
    ]);

    return { exito: true };
  } catch (error) {
    return { exito: false, mensaje: error.toString() };
  }
}

/**
 * 4. Cambia la columna C a "Pedido" en la hoja PEDIDOS
 */
function cambiarEstadoAPedido(numFila) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hoja = ss.getSheetByName(HOJA_PEDIDOS) || ss.getSheets()[0];
    
    hoja.getRange(numFila, 3).setValue("Pedido");

    return { exito: true };
  } catch (error) {
    return { exito: false, mensaje: error.toString() };
  }
}

/**
 * 5. Guarda en HISTORIAL y elimina de PEDIDOS
 */
function marcarComoLlegado(datosLlegada) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hojaPedidos = ss.getSheetByName(HOJA_PEDIDOS) || ss.getSheets()[0];
    let hojaHistorial = ss.getSheetByName(HOJA_HISTORIAL);

    if (!hojaHistorial) {
      hojaHistorial = ss.insertSheet(HOJA_HISTORIAL);
      hojaHistorial.appendRow(["PROVEEDOR", "PRODUCTO", "CANTIDAD", "FECHA", "OBSERVACION"]);
    }

    const proveedor = hojaPedidos.getRange(datosLlegada.numFila, 1).getValue();
    const producto = hojaPedidos.getRange(datosLlegada.numFila, 2).getValue();
    const fechaLlegada = new Date().toLocaleString();

    hojaHistorial.appendRow([
      proveedor,                      // Columna A: PROVEEDOR
      producto,                       // Columna B: PRODUCTO
      datosLlegada.cantidad || 1,     // Columna C: CANTIDAD
      fechaLlegada,                   // Columna D: FECHA
      datosLlegada.observacion || ""  // Columna E: OBSERVACION
    ]);

    hojaPedidos.deleteRow(datosLlegada.numFila);

    return { exito: true };
  } catch (error) {
    return { exito: false, mensaje: error.toString() };
  }
}
