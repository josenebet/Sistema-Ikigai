function onOpen() {  var ui = SpreadsheetApp.getUi();  
  // Creamos el menú personalizado
  ui.createMenu('SISTEMA ')
      .addItem('📦 Facturacion', 'mostrarFormulario') 
      .addItem('📦 Compra a Proveedor', 'mostrarFormularioProveedor')
      .addItem('📦 Registro de Gastos', 'mostrarGastos')
      .addSeparator()
      .addItem('💰 Resumen de Deudores', 'abrirResumenDeudores')
      .addItem('💰 Cobranza a Clientes', 'mostrarInterfaz')
      .addItem('💰 Pagos Proveedores', 'mostrarModuloPagos')
      .addSeparator()
      .addItem('📊 Cierre de Caja', 'mostrarCierreCaja')
      .addItem('📊 Resumen de Ventas', 'mostrarResumenVentas')
      .addSeparator()
      .addItem('🔎 Gestion Factura', 'mostrarGestionAnulaciones')
      .addItem('🔎 Gestion Inventario', 'mostrarGestionInventario')
      .addItem('🔎 Consulta Clientes', 'mostrarConsultaCliente')
      .addToUi();

  // EJECUCIÓN AUTOMÁTICA AL ABRIR:
  // Sincroniza facturas nuevas y actualiza días/estatus de vencimiento
  try {
    sincronizarFacturasPagos();
    actualizarEstatusDias();
  } catch(e) {
    Logger.log("Error en sincronización inicial: " + e.message);
  }
}

function onEdit(e) {
  var s = SpreadsheetApp.getActiveSheet();
  var r = e.range;
  
  // 1. Configuración: Cambia "Hoja1" por el nombre de tu hoja
  // y ajusta si quieres que solo funcione en una columna específica (ej. columna 1)
  if (s.getName() == "Productos" && r.getColumn() == 7 && e.value != null && e.oldValue != null) {
    
    // Si el valor seleccionado ya estaba en la celda, lo elimina (opcional)
    if (e.oldValue.indexOf(e.value) > -1) {
      if (e.oldValue.indexOf(", " + e.value) > -1) {
        r.setValue(e.oldValue.replace(", " + e.value, ""));
      } else if (e.oldValue.indexOf(e.value + ", ") > -1) {
        r.setValue(e.oldValue.replace(e.value + ", ", ""));
      } else {
        r.setValue(e.oldValue.replace(e.value, ""));
      }
    } else {
      // Agrega el nuevo valor a los anteriores separados por coma
      r.setValue(e.oldValue + ", " + e.value);
    }
  }
}
function mostrarCierreCaja() {
  try {
    // Creamos la interfaz desde el archivo HTML
    var uiHtml = HtmlService.createTemplateFromFile('FormularioCierreCaja')
        .evaluate()
        .setWidth(550)
        .setHeight(650)
        .setSandboxMode(HtmlService.SandboxMode.IFRAME); // Asegura compatibilidad moderna
        
    SpreadsheetApp.getUi().showModalDialog(uiHtml, 'Cierre de Caja Diario');
  } catch (e) {
    Logger.log('Error al abrir: ' + e.toString());
    SpreadsheetApp.getUi().alert('Error al abrir el formulario: ' + e.message);
  }
}

function mostrarGastos() {
  try {
    // Creamos la interfaz desde el archivo HTML
    var uiHtml = HtmlService.createTemplateFromFile('Gastos')
        .evaluate()
        .setWidth(850)
        .setHeight(650)
        .setSandboxMode(HtmlService.SandboxMode.IFRAME); // Asegura compatibilidad moderna
        
    SpreadsheetApp.getUi().showModalDialog(uiHtml, 'Registro de Gastos');
  } catch (e) {
    Logger.log('Error al abrir: ' + e.toString());
    SpreadsheetApp.getUi().alert('Error al abrir el formulario: ' + e.message);
  }
}

function mostrarGestionAnulaciones() {
  try {
    // Creamos la interfaz desde el archivo HTML
    var uiHtml = HtmlService.createTemplateFromFile('GestionAnulaciones')
        .evaluate()
        .setWidth(850)
        .setHeight(650)
        .setSandboxMode(HtmlService.SandboxMode.IFRAME); // Asegura compatibilidad moderna
        
    SpreadsheetApp.getUi().showModalDialog(uiHtml, 'Gestion de Facturas');
  } catch (e) {
    Logger.log('Error al abrir: ' + e.toString());
    SpreadsheetApp.getUi().alert('Error al abrir el formulario: ' + e.message);
  }
}

function mostrarFormulario() {
  var htmlServ = HtmlService.createTemplateFromFile('Formulario');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var hojaProd = ss.getSheetByName("Productos");
  // Carga Descripción (Col B) y Precio (Col C)
  htmlServ.productos = hojaProd.getRange(2, 2, hojaProd.getLastRow() - 1, 2).getValues();
  
  var hojaCli = ss.getSheetByName("Clientes");
  // Carga CI (Col A) y Nombre (Col B)
  htmlServ.clientes = hojaCli.getRange(2, 1, hojaCli.getLastRow() - 1, 2).getValues();
  
  // CORRELATIVO en G1 y TASA en G2
  var hojaSistema = ss.getSheetByName("Sistema");
  htmlServ.proximaFactura = hojaSistema.getRange("B1").getValue(); // Antes era Productos!G1
  htmlServ.tasaDia = hojaSistema.getRange("B2").getValue();

  var html = htmlServ.evaluate().setWidth(950).setHeight(900).setTitle('Facturación');
  SpreadsheetApp.getUi().showModelessDialog(html, 'Registro de Ventas');
}

function guardarFacturaMultiple(datos) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaVentas = ss.getSheetByName("Ventas");
  var hojaSistema = ss.getSheetByName("Sistema");
  var hojaProductos = ss.getSheetByName("Productos");
  
  // 1. Obtener correlativo y datos de productos
  var numFac = hojaSistema.getRange("B1").getValue();
  var rangoProductos = hojaProductos.getDataRange().getValues();
  
  // Función para formato latino 6,50
  const toLatin = (val) => {
    if (val === undefined || val === null) return "0,00";
    var n = parseFloat(val) || 0;
    return n.toFixed(2).toString().replace(".", ",");
  };

  // 2. PROCESAR CADA ARTÍCULO (Ventas + Stock)
  datos.articulos.forEach(function(prod) {
    var subtotalProducto = prod.cantidad * prod.precio;
    
    // --- LÓGICA DE DESCUENTO DE STOCK ---
    for (var i = 1; i < rangoProductos.length; i++) {
      if (rangoProductos[i][1] === prod.descripcion) { // Columna B (Índice 1)
        var stockActual = rangoProductos[i][3]; // Columna D (Índice 3)
        var nuevoStock = stockActual - prod.cantidad;
        hojaProductos.getRange(i + 1, 4).setValue(nuevoStock);
        break;
      }
    }
    // ------------------------------------

    // REGISTRO EN VENTAS
    hojaVentas.appendRow([
      numFac,                   // A: Factura
      new Date(),               // B: Fecha
      datos.cliente,            // C: Cliente
      datos.ci,                 // D: CI/RIF
      prod.descripcion,         // E: Producto
      prod.cantidad.toString().replace(".", ","), // F: Cantidad
      toLatin(prod.precio),     // G: P. Unit
      toLatin(subtotalProducto),// H: Subtotal
      datos.estadoFactura,      // I: Estado
      datos.metodoPago          // J: Método
    ]);
  });

  // 3. REGISTRAR EN COBRANZA (Si hay deuda)
  var totalFacturaUsd = parseFloat(datos.montoPagado || 0) + parseFloat(datos.montoCredito || 0);

  if (datos.montoCredito > 0.01) {
    var hojaCobranza = ss.getSheetByName("Cobranza");
    
    hojaCobranza.appendRow([
      "COB-" + numFac,      
      numFac,               
      new Date(),           
      datos.cliente,        
      datos.ci,             
      toLatin(totalFacturaUsd),
      toLatin(datos.montoPagado),  
      toLatin(datos.montoCredito), 
      "PENDIENTE",          
      new Date(),           
      datos.esMixto ? "Pago Mixto: " + datos.detallePago : "Venta a Crédito"
    ]);
  }

  // 4. ACTUALIZAR SISTEMA
  hojaSistema.getRange("B1").setValue(numFac + 1);

  return "Factura #" + numFac + " registrada. Stock actualizado y deuda procesada.";
}

function mostrarFormularioProveedor() {
  var htmlServ = HtmlService.createTemplateFromFile('FormularioProveedor');
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Cargar descripciones de productos (Col B, desde fila 2)
  var hojaProd = ss.getSheetByName("Productos");
  var productos = [];
  if (hojaProd && hojaProd.getLastRow() > 1) {
    var rangoProd = hojaProd.getRange(2, 2, hojaProd.getLastRow() - 1, 1).getValues();
    productos = rangoProd.map(function(r) { return r[0]; }).filter(String);
  }
  htmlServ.productos = productos;

  // 2. Cargar proveedores desde Nomb_Proveedores (incluye fila 1 y evita duplicados)
  htmlServ.proveedores = obtenerListaProveedores();

  // 3. Cargar tasa del día desde Sistema!B2
  var hojaSistema = ss.getSheetByName("Sistema");
  var tasaDia = hojaSistema ? parseFloat(hojaSistema.getRange("B2").getValue().toString().replace(',', '.')) || 1 : 1;
  htmlServ.tasaDia = tasaDia;

  var html = htmlServ.evaluate()
      .setWidth(920)
      .setHeight(740)
      .setTitle('Entrada de Mercancía');
  SpreadsheetApp.getUi().showModalDialog(html, 'Registro de Compra a Proveedor');
}

function guardarCompraProveedor(datos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaProd = ss.getSheetByName("Productos");
    var hojaProv = ss.getSheetByName("Proveedor");
    var hojaPagos = ss.getSheetByName("Pagos_proveedor");

    if (!hojaProd || !hojaProv || !hojaPagos) {
      throw new Error("Faltan hojas requeridas (Productos, Proveedor o Pagos_proveedor).");
    }

    var fechaHoy = new Date();
    var fechaHoySinHora = new Date(fechaHoy.getFullYear(), fechaHoy.getMonth(), fechaHoy.getDate());

    // Parsear fecha de vencimiento sin desfase de zona horaria UTC
    var fechaVenc = fechaHoySinHora;
    if (datos.vencimiento && datos.condicion !== "Contado") {
      var partes = datos.vencimiento.split('-');
      fechaVenc = new Date(Number(partes[0]), Number(partes[1]) - 1, Number(partes[2]));
    }

    // Indexar productos existentes en memoria para evitar sobrescrituras si se repite un producto
    var datosProd = hojaProd.getDataRange().getValues();
    var mapaProductos = {};
    for (var j = 1; j < datosProd.length; j++) {
      var descExistente = datosProd[j][1] ? datosProd[j][1].toString().toUpperCase().trim() : "";
      if (descExistente) {
        mapaProductos[descExistente] = {
          fila: j + 1,
          stock: Number(datosProd[j][3]) || 0,
          proveedores: datosProd[j][7] ? datosProd[j][7].toString().trim() : ""
        };
      }
    }

    var totalFactura = 0;
    var filasProveedor = [];
    var provNombre = datos.nombreProveedor.toString().trim();
    var provMayus = provNombre.toUpperCase();

    // --- PARTE 1: Actualizar Stock/Costo en Productos (PRESERVANDO FÓRMULAS en Col C y Col G) ---
    datos.articulos.forEach(function(item) {
      var descMayus = item.descripcion.toString().toUpperCase().trim();
      var cant = Number(item.cantidad) || 0;
      var costo = Number(item.costo) || 0;
      if (!descMayus || cant <= 0) return;

      var subtotalItem = Math.round((cant * costo) * 10000) / 10000;
      totalFactura += subtotalItem;

      if (mapaProductos[descMayus]) {
        var info = mapaProductos[descMayus];
        var nuevoStock = info.stock + cant;
        info.stock = nuevoStock;

        hojaProd.getRange(info.fila, 4).setValue(nuevoStock);
        hojaProd.getRange(info.fila, 5).setValue(costo);

        if (hojaProd.getRange(info.fila, 7).getFormula() === "") {
          hojaProd.getRange(info.fila, 7).setFormula("=C" + info.fila + "*Sistema!$B$2");
        }

        var listaProvs = info.proveedores ? info.proveedores.split(',').map(function(s) { return s.trim().toUpperCase(); }) : [];
        if (listaProvs.indexOf(provMayus) === -1) {
          var nuevosProvs = info.proveedores ? (info.proveedores + ", " + provNombre) : provNombre;
          hojaProd.getRange(info.fila, 8).setValue(nuevosProvs);
          info.proveedores = nuevosProvs;
        }
      } else {
        hojaProd.appendRow(["NUEVO", descMayus, "", cant, costo, 0, "", provNombre, "", "", "UNID"]);
        var nuevaFila = hojaProd.getLastRow();
        hojaProd.getRange(nuevaFila, 3).setFormula("=E" + nuevaFila + "*(1+F" + nuevaFila + ")");
        hojaProd.getRange(nuevaFila, 7).setFormula("=C" + nuevaFila + "*Sistema!$B$2");

        mapaProductos[descMayus] = {
          fila: nuevaFila,
          stock: cant,
          proveedores: provNombre
        };
      }

      filasProveedor.push([
        datos.numFactura,
        provNombre,
        fechaHoy,
        fechaVenc,
        descMayus,
        cant,
        costo,
        subtotalItem
      ]);
    });

    if (filasProveedor.length > 0) {
      var ultimaFilaProv = hojaProv.getLastRow();
      hojaProv.getRange(ultimaFilaProv + 1, 1, filasProveedor.length, 8).setValues(filasProveedor);
    }

    // --- PARTE 2: Registrar en Pagos_proveedor con el orden EXACTO de columnas A..J ---
    totalFactura = Math.round(totalFactura * 100) / 100;

    var esContado = (datos.condicion === "Contado");
    var totalAbonado = esContado ? totalFactura : 0;
    var saldoPendiente = esContado ? 0 : totalFactura;
    var diasRestantes = esContado ? 0 : Math.ceil((fechaVenc.getTime() - fechaHoySinHora.getTime()) / (1000 * 60 * 60 * 24));
    var estatus = esContado ? "PAGADA" : (diasRestantes < 0 ? "VENCIDA" : "PENDIENTE");
    var observacion = esContado
      ? "Pago de contado (" + (datos.origenFondo || "Sin especificar") + ") el " + Utilities.formatDate(fechaHoy, "GMT-4", "dd/MM/yyyy")
      : "";
    var origenFondo = esContado ? (datos.origenFondo || "") : "";

    var datosPagos = hojaPagos.getDataRange().getValues();
    var filaPagoExistente = -1;
    var idBuscado = datos.numFactura.toString().trim();

    for (var k = 1; k < datosPagos.length; k++) {
      if (datosPagos[k][0].toString().trim() === idBuscado) {
        filaPagoExistente = k + 1;
        break;
      }
    }

    if (filaPagoExistente !== -1) {
      var totalAnt = parseFloat(datosPagos[filaPagoExistente - 1][2]) || 0;
      var abonadoAnt = parseFloat(datosPagos[filaPagoExistente - 1][3]) || 0;
      var nuevoTotal = Math.round((totalAnt + totalFactura) * 100) / 100;
      var nuevoAbonado = Math.round((abonadoAnt + totalAbonado) * 100) / 100;
      var nuevoSaldo = Math.max(0, Math.round((nuevoTotal - nuevoAbonado) * 100) / 100);
      var nuevoEstatus = nuevoSaldo < 0.01 ? "PAGADA" : (diasRestantes < 0 ? "VENCIDA" : (nuevoAbonado > 0.01 ? "ABONADA" : "PENDIENTE"));

      hojaPagos.getRange(filaPagoExistente, 3, 1, 4).setValues([[nuevoTotal, nuevoAbonado, nuevoSaldo, nuevoEstatus]]);
    } else {
      hojaPagos.appendRow([
        idBuscado,
        provMayus,
        totalFactura,
        totalAbonado,
        saldoPendiente,
        estatus,
        fechaVenc,
        diasRestantes,
        observacion,
        origenFondo
      ]);
    }

    return "✅ Compra #" + idBuscado + " registrada (" + datos.condicion + "). Stock, costos y Pagos_proveedor actualizados.";
  } finally {
    lock.releaseLock();
  }
}

function mostrarConsultaCliente() {
  var htmlServ = HtmlService.createTemplateFromFile('ConsultaCliente');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Cargar lista de clientes para el buscador
  var hojaCli = ss.getSheetByName("Clientes");
  var listaCli = hojaCli.getRange(2, 1, hojaCli.getLastRow() - 1, 2).getValues();
  htmlServ.clientes = listaCli;
  
  var html = htmlServ.evaluate().setWidth(850).setHeight(600).setTitle('Estado de Cuenta de Cliente');
  SpreadsheetApp.getUi().showModalDialog(html, 'Consulta de Historial');
}

function buscarVentasCliente(filtros) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaVentas = ss.getSheetByName("Ventas");
  var datos = hojaVentas.getDataRange().getValues();
  var resultados = [];
  
  var tInicio = filtros.fechaInicio ? new Date(filtros.fechaInicio + "T00:00:00").getTime() : null;
  var tFin = filtros.fechaFin ? new Date(filtros.fechaFin + "T23:59:59").getTime() : null;

  for (var i = 1; i < datos.length; i++) {
    var fila = datos[i];
    var fechaVenta = new Date(fila[1]).getTime();

    var cumpleNombre = (fila[2] == filtros.cliente);
    var cumpleFactura = filtros.numFactura ? (fila[0] == filtros.numFactura) : true;
    var cumpleFecha = (tInicio && tFin) ? (fechaVenta >= tInicio && fechaVenta <= tFin) : true;

    if (cumpleNombre && cumpleFactura && cumpleFecha) {
      resultados.push({
        factura: fila[0],
        fecha: Utilities.formatDate(new Date(fila[1]), "GMT-4", "dd/MM/yyyy"),
        producto: fila[4],
        cantidad: fila[5],
        total: fila[7],
        estatus: fila[8]
      });
    }
  }
  return resultados;
}

function registrarPagoFactura(numFactura, nombreCliente) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaVentas = ss.getSheetByName("Ventas");
  var datos = hojaVentas.getDataRange().getValues();
  var filasCambiadas = 0;

  // Recorremos la hoja buscando coincidencias (Col A: Factura, Col C: Cliente)
  for (var i = 1; i < datos.length; i++) {
    if (datos[i][0] == numFactura && datos[i][2] == nombreCliente) {
      // La columna I es el índice 8 (Estado)
      hojaVentas.getRange(i + 1, 9).setValue("PAGADO");
      filasCambiadas++;
    }
  }

  if (filasCambiadas > 0) {
    return "Éxito: La factura #" + numFactura + " ha sido marcada como PAGADA.";
  } else {
    return "Error: No se encontró la factura o ya estaba pagada.";
  }
}

function obtenerReporteCuentasPorCobrar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaVentas = ss.getSheetByName("Ventas");
  var datos = hojaVentas.getDataRange().getValues();
  
  var reporte = {}; // Objeto para agrupar { "Nombre Cliente": { ci: "...", deuda: 0 } }

  // Empezamos desde i=1 para saltar encabezados
  for (var i = 1; i < datos.length; i++) {
    var cliente = datos[i][2];
    var ci = datos[i][3];
    var total = Number(datos[i][7]) || 0;
    var estatus = datos[i][8];

    if (estatus === "CREDITO") {
      if (!reporte[cliente]) {
        reporte[cliente] = { ci: ci, deuda: 0 };
      }
      reporte[cliente].deuda += total;
    }
  }

  // Convertimos el objeto a un arreglo para que el HTML lo entienda fácil
  var listaFinal = [];
  for (var nombre in reporte) {
    listaFinal.push({
      nombre: nombre,
      ci: reporte[nombre].ci,
      deuda: reporte[nombre].deuda
    });
  }

  // Ordenar de mayor a menor deuda
  return listaFinal.sort((a, b) => b.deuda - a.deuda);
}

function mostrarResumenVentas() {
  var html = HtmlService.createTemplateFromFile('ResumenVentas').evaluate()
      .setWidth(620)
      .setHeight(660)
      .setTitle('Resumen de Ventas y Créditos');
  SpreadsheetApp.getUi().showModalDialog(html, 'Resumen Financiero');
}

function obtenerDatosResumen(filtros) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaVentas = ss.getSheetByName("Ventas");
  var datos = hojaVentas.getDataRange().getValues();

  var totales = {
    pagado: 0,
    credito: 0,
    totalGeneral: 0,
    efectivoBs: 0,
    efectivoUsd: 0,
    pagoMovil: 0,
    puntoVenta: 0,
    mixto: 0,
    banco: 0,
    otro: 0,
    anuladas: 0,
    cantAnuladas: 0,
    detallePagado: [],
    detalleCredito: []
  };

  // Normaliza tildes y mayúsculas (ej: "Pago Móvil" -> "PAGO MOVIL")
  var normalizar = function(txt) {
    return (txt || "").toString()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toUpperCase()
      .trim();
  };

  // Parseo de fechas en hora local para evitar desfases UTC
  var pIni = filtros.inicio.split('-');
  var pFin = filtros.fin.split('-');
  var fInicio = new Date(Number(pIni[0]), Number(pIni[1]) - 1, Number(pIni[2]), 0, 0, 0, 0);
  var fFin = new Date(Number(pFin[0]), Number(pFin[1]) - 1, Number(pFin[2]), 23, 59, 59, 999);

  var mapaPagado = {};
  var mapaCredito = {};
  var facturasAnuladas = {};

  // Empieza en i = 0 porque la hoja Ventas no tiene fila de encabezado
  for (var i = 0; i < datos.length; i++) {
    var fila = datos[i];
    if (!fila[1]) continue;

    var fVenta = (fila[1] instanceof Date) ? fila[1] : new Date(fila[1]);
    if (isNaN(fVenta.getTime())) continue;

    if (fVenta >= fInicio && fVenta <= fFin) {
      var montoRaw = fila[7] !== undefined && fila[7] !== null
        ? fila[7].toString().replace('$', '').replace(',', '.').trim()
        : "0";
      var monto = parseFloat(montoRaw) || 0;

      var estado = normalizar(fila[8]);
      var metodoOriginal = fila[9] ? fila[9].toString().trim() : "Sin método";
      var metodo = normalizar(metodoOriginal);
      var facKey = fila[0] !== "" && fila[0] !== null && fila[0] !== undefined
        ? fila[0].toString()
        : "Fila-" + (i + 1);
      var cli = fila[2] ? fila[2].toString() : "";

      if (estado === "PAGADO") {
        totales.pagado += monto;

        if (!mapaPagado[facKey]) {
          mapaPagado[facKey] = { fac: facKey, cli: cli, metodo: metodoOriginal, monto: 0 };
        }
        mapaPagado[facKey].monto += monto;

        if (metodo.includes("PUNTO")) {
          totales.puntoVenta += monto;
        } else if (metodo.includes("PAGO MOVIL")) {
          totales.pagoMovil += monto;
        } else if (metodo.includes("BOLIVARES")) {
          totales.efectivoBs += monto;
        } else if (metodo.includes("DOLARES")) {
          totales.efectivoUsd += monto;
        } else if (metodo.includes("MIXTO")) {
          totales.mixto += monto;
        } else if (metodo.includes("BANCO")) {
          totales.banco += monto;
        } else {
          totales.otro += monto;
        }
      } else if (estado === "CREDITO") {
        totales.credito += monto;

        if (!mapaCredito[facKey]) {
          mapaCredito[facKey] = { fac: facKey, cli: cli, metodo: metodoOriginal, monto: 0 };
        }
        mapaCredito[facKey].monto += monto;
      } else if (estado === "ANULADA") {
        totales.anuladas += monto;
        facturasAnuladas[facKey] = true;
      }
    }
  }

  totales.totalGeneral = totales.pagado + totales.credito;
  totales.cantAnuladas = Object.keys(facturasAnuladas).length;
  totales.detallePagado = Object.keys(mapaPagado).map(function(k) { return mapaPagado[k]; });
  totales.detalleCredito = Object.keys(mapaCredito).map(function(k) { return mapaCredito[k]; });

  return totales;
}

function sincronizarFacturasPagos() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaCompra = ss.getSheetByName("Proveedor");
  var hojaPagos = ss.getSheetByName("Pagos_proveedor");

  var listaOficial = obtenerListaProveedores().map(function(n) { return n.toUpperCase().trim(); });

  var compras = hojaCompra.getDataRange().getValues();
  var pagosExistentes = hojaPagos.getDataRange().getValues();
  var facturasEnPagos = pagosExistentes.map(function(fila) { return fila[0].toString().trim(); });

  var resumenCompra = {};

  for (var i = 1; i < compras.length; i++) {
    var idFactura = compras[i][0] ? compras[i][0].toString().trim() : "";
    var nombreProv = compras[i][1] ? compras[i][1].toString().toUpperCase().trim() : "";

    if (idFactura === "" || listaOficial.indexOf(nombreProv) === -1) continue;

    if (!resumenCompra[idFactura]) {
      resumenCompra[idFactura] = {
        proveedor: nombreProv,
        vencimiento: compras[i][3],
        total: 0
      };
    }

    var montoRaw = compras[i][7].toString().replace('$', '').replace(',', '.').trim();
    var monto = parseFloat(montoRaw) || 0;
    resumenCompra[idFactura].total += monto;
  }

  for (var id in resumenCompra) {
    if (facturasEnPagos.indexOf(id) === -1 && resumenCompra[id].total > 0) {
      var info = resumenCompra[id];
      var totalRedondeado = Math.round(info.total * 100) / 100;
      hojaPagos.appendRow([id, info.proveedor, totalRedondeado, 0, totalRedondeado, "PENDIENTE", info.vencimiento, "", "", ""]);
    }
  }
  actualizarEstatusDias();
}

function actualizarEstatusDias() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Pagos_proveedor");
  var datos = hoja.getDataRange().getValues();
  var hoy = new Date();
  hoy.setHours(0,0,0,0);

  for (var i = 1; i < datos.length; i++) {
    var fechaVenc = new Date(datos[i][6]); // Col G
    var saldo = parseFloat(datos[i][4]) || 0; // Col E
    
    if (saldo < 0.01) { 
      hoja.getRange(i + 1, 6).setValue("PAGADA");
      hoja.getRange(i + 1, 5).setValue(0); // Limpia los decimales fantasma a 0 exacto
      continue;
    }

    var dif = fechaVenc.getTime() - hoy.getTime();
    var dias = Math.ceil(dif / (1000 * 60 * 60 * 24));
    
    hoja.getRange(i + 1, 8).setValue(dias); // Col H (Días restantes)
    
    if (dias < 0) {
      hoja.getRange(i + 1, 6).setValue("VENCIDA");
    } else if (parseFloat(datos[i][3]) > 0.01) {
      hoja.getRange(i + 1, 6).setValue("ABONADA");
    } else {
      hoja.getRange(i + 1, 6).setValue("PENDIENTE");
    }
  }
}

function registrarPagoProveedor(idFactura, montoPago, metodo) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Pagos_proveedor");
  var datos = hoja.getDataRange().getValues();
  
  for (var i = 1; i < datos.length; i++) {
    if (datos[i][0].toString() === idFactura.toString()) {
      var abonadoAnterior = parseFloat(datos[i][3]) || 0;
      var totalFactura = parseFloat(datos[i][2]);
      
      var nuevoAbonado = abonadoAnterior + parseFloat(montoPago);
      var nuevoSaldo = Math.round((totalFactura - nuevoAbonado) * 100) / 100;
      
      hoja.getRange(i + 1, 4).setValue(nuevoAbonado); // Actualizar Col D
      hoja.getRange(i + 1, 5).setValue(nuevoSaldo);   // Actualizar Col E
      
      // Opcional: Registrar detalle en una nota o historial
      var notaActual = hoja.getRange(i + 1, 9).getValue();
      var nuevaNota = notaActual + "\n Pago: $" + montoPago + " (" + metodo + ") el " + new Date().toLocaleDateString();
      hoja.getRange(i + 1, 9).setValue(nuevaNota); // Col I para historial rápido
      
      actualizarEstatusDias();
      return "Pago registrado. Saldo pendiente: $" + nuevoSaldo.toFixed(2);
    }
  }
  return "Error: Factura no encontrada.";
}

function obtenerListaPagos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Primero sincronizamos por si hay compras nuevas
  sincronizarFacturasPagos(); 
  
  const hoja = ss.getSheetByName("Pagos_proveedor");
  const datos = hoja.getDataRange().getValues();
  const resultados = [];

  for (let i = 1; i < datos.length; i++) {
    // Convertir fecha de la hoja a formato ISO para que el JS del HTML pueda compararla
    let fechaRaw = datos[i][6]; // Columna G: Vencimiento
    let fechaISO = "";
    let fechaBonita = "";
    
    if (fechaRaw instanceof Date) {
      fechaISO = fechaRaw.toISOString().split('T')[0];
      fechaBonita = Utilities.formatDate(fechaRaw, "GMT-4", "dd/MM/yyyy");
    }

    resultados.push({
      factura: datos[i][0],
      proveedor: datos[i][1],
      total: parseFloat(datos[i][2]) || 0,
      abonado: parseFloat(datos[i][3]) || 0,
      saldo: Math.round((parseFloat(datos[i][4]) || 0) * 100) / 100,
      estatus: datos[i][5],
      vencimiento: fechaBonita,
      vencimientoISO: fechaISO
    });
  }
  return resultados;
}

function mostrarModuloPagos() {
  var html = HtmlService.createHtmlOutputFromFile('PagosProveedores')
      .setTitle('Control de Pagos a Proveedores')
      .setWidth(1000)
      .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

function obtenerListaProveedores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Nomb_Proveedores");
  if (!hoja || hoja.getLastRow() < 1) return [];

  var datos = hoja.getRange(1, 1, hoja.getLastRow(), 1).getValues();
  var vistos = {};
  var lista = [];

  for (var i = 0; i < datos.length; i++) {
    var nombre = datos[i][0] ? datos[i][0].toString().trim() : "";
    if (!nombre) continue;
    var clave = nombre.toUpperCase();
    if (clave === "PROVEEDOR" || clave === "NOMBRE" || clave === "PROVEEDORES") continue;
    if (!vistos[clave]) {
      vistos[clave] = true;
      lista.push(nombre);
    }
  }

  return lista.sort(function(a, b) { return a.localeCompare(b); });
}

function mostrarInterfaz() {
  var html = HtmlService.createHtmlOutputFromFile('Interfaz')
      .setWidth(600)
      .setHeight(500)
      .setTitle('Gestión de Pagos y Abonos');
  SpreadsheetApp.getUi().showModalDialog(html, 'Panel de Control de Cobranza');
}

function buscarRegistro(filtros) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Cobranza");
  var data = sheet.getDataRange().getValues();
  var resultados = [];
  
  // Normalizar los criterios de búsqueda
  var fNombre = filtros.nombre.toLowerCase();
  var fFactura = filtros.factura.toLowerCase();
  var fEstatus = filtros.estatus.toLowerCase();
  var fFecha = filtros.fecha; // El formato de fecha puede variar

  for (var i = 1; i < data.length; i++) {
    var facturaRow = data[i][1].toString().toLowerCase();
    var fechaRow = Utilities.formatDate(new Date(data[i][2]), "GMT", "yyyy-MM-dd"); // Formato estándar input date
    var clienteRow = data[i][3].toString().toLowerCase();
    var estatusRow = data[i][8].toString().toLowerCase();

    // Lógica de coincidencia: si el filtro tiene algo, debe coincidir. Si está vacío, pasa (true).
    var matchNombre = fNombre === "" || clienteRow.includes(fNombre);
    var matchFactura = fFactura === "" || facturaRow.includes(fFactura);
    var matchEstatus = fEstatus === "" || estatusRow === fEstatus;
    var matchFecha = fFecha === "" || fechaRow === fFecha;

    if (matchNombre && matchFactura && matchEstatus && matchFecha) {
      resultados.push({
        fila: i + 1,
        factura: data[i][1],
        cliente: data[i][3],
        saldo: data[i][7],
        estatus: data[i][8]
      });
    }
  }
  return resultados.length > 0 ? resultados : null;
}

function obtenerClientesUnicos() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Cobranza");
  var data = sheet.getDataRange().getValues();
  var clientes = [];
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][3]) { // Columna D (Índice 3)
      clientes.push(data[i][3]);
    }
  }
  // Eliminar duplicados y ordenar alfabéticamente
  return [...new Set(clientes)].sort();
}

function mostrarInterfaz() {
  var html = HtmlService.createTemplateFromFile('Interfaz');
  html.listaClientes = obtenerClientesUnicos(); // Pasamos la lista a la plantilla
  
  var output = html.evaluate()
      .setWidth(700)
      .setHeight(600)
      .setTitle('Gestión de Pagos y Abonos');
  SpreadsheetApp.getUi().showModalDialog(output, 'Panel de Control de Cobranza');
}

function registrarPago(datos) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetCobranza = ss.getSheetByName("Cobranza");
  var sheetVentas = ss.getSheetByName("Ventas");
  var fila = parseInt(datos.fila);
  
  var numFactura = sheetCobranza.getRange(fila, 2).getValue(); // Col B: # Factura
  var totalVenta = parseFloat(sheetCobranza.getRange(fila, 6).getValue()) || 0;
  var abonoAnterior = parseFloat(sheetCobranza.getRange(fila, 7).getValue()) || 0;
  var nuevoAbonoIngresado = parseFloat(datos.monto) || 0;
  
  var totalAbonadoActualizado = abonoAnterior + nuevoAbonoIngresado;
  var nuevoSaldo = Math.round((totalVenta - totalAbonadoActualizado) * 100) / 100;
  
  var nuevoEstatus = (nuevoSaldo <= 0) ? "PAGADO" : "PENDIENTE";
  if (nuevoSaldo < 0) nuevoSaldo = 0;

  // 1. Actualizar Hoja Cobranza
  sheetCobranza.getRange(fila, 7).setValue(totalAbonadoActualizado);
  sheetCobranza.getRange(fila, 8).setValue(nuevoSaldo);
  sheetCobranza.getRange(fila, 9).setValue(nuevoEstatus);
  sheetCobranza.getRange(fila, 10).setValue(new Date());
  sheetCobranza.getRange(fila, 11).setValue(datos.obs);

  // 2. Sincronizar con Hoja Ventas (Si ya se pagó completo)
  if (nuevoEstatus === "PAGADO") {
    var datosVentas = sheetVentas.getDataRange().getValues();
    for (var i = 0; i < datosVentas.length; i++) {
      if (datosVentas[i][0] == numFactura) {
        sheetVentas.getRange(i + 1, 9).setValue("PAGADO"); // Col I: Estado
        if (datos.obs) {
          sheetVentas.getRange(i + 1, 10).setValue(datos.obs); // Col J: Método real de cobro
        }
      }
    }
  }
  
  return "¡Pago registrado! Saldo restante: $" + nuevoSaldo.toFixed(2);
}

function obtenerNuevoCorrelativo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaSistema = ss.getSheetByName("Sistema");
  return hojaSistema.getRange("B1").getValue();
}

function procesarMultiplesPagos(listaPagos) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetCobranza = ss.getSheetByName("Cobranza");
  var sheetVentas = ss.getSheetByName("Ventas");
  var fecha = new Date();
  
  listaPagos.forEach(function(pago) {
    var fila = parseInt(pago.fila);
    var montoAbono = parseFloat(pago.monto);
    
    // Obtener valores actuales de la fila en Cobranza
    var totalVenta = parseFloat(sheetCobranza.getRange(fila, 6).getValue());
    var abonoAnterior = parseFloat(sheetCobranza.getRange(fila, 7).getValue()) || 0;
    
    var nuevoTotalAbonado = abonoAnterior + montoAbono;
    var nuevoSaldo = Math.max(0, totalVenta - nuevoTotalAbonado);
    var nuevoEstatus = (nuevoSaldo <= 0.01) ? "PAGADO" : "PENDIENTE";

    // 1. Actualizar Cobranza
    sheetCobranza.getRange(fila, 7).setValue(nuevoTotalAbonado); // Abonado
    sheetCobranza.getRange(fila, 8).setValue(nuevoSaldo);        // Saldo
    sheetCobranza.getRange(fila, 9).setValue(nuevoEstatus);      // Estatus
    sheetCobranza.getRange(fila, 10).setValue(fecha);            // Fecha Pago
    sheetCobranza.getRange(fila, 11).setValue(pago.obs || "Pago en cascada");

    // 2. Sincronizar con Ventas si se completó el pago (todas las filas de la factura)
    if (nuevoEstatus === "PAGADO") {
      var facturaNum = sheetCobranza.getRange(fila, 2).getValue();
      var datosVentas = sheetVentas.getDataRange().getValues();
      for (var j = 0; j < datosVentas.length; j++) {
        if (datosVentas[j][0] == facturaNum) {
          sheetVentas.getRange(j + 1, 9).setValue("PAGADO");
          if (pago.obs) {
            sheetVentas.getRange(j + 1, 10).setValue(pago.obs);
          }
        }
      }
    }
  });

  return listaPagos.length + " facturas procesadas correctamente.";
}

function actualizarReporteCaja() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaVentas = ss.getSheetByName("Ventas");
  const hojaPagos = ss.getSheetByName("Pagos_proveedor");
  const hojaCobranza = ss.getSheetByName("Cobranza");
  const hojaReporte = ss.getSheetByName("Reporte");
  const hojaSistema = ss.getSheetByName("Sistema");
  
  // Verificación de existencia de hojas
  if (!hojaVentas || !hojaPagos || !hojaReporte || !hojaCobranza) {
    return SpreadsheetApp.getUi().alert("Error: Faltan hojas base (Ventas, Pagos_proveedor, Cobranza o Reporte).");
  }

  // Carga de Datos y Tasa
  const tasa = parseFloat(hojaSistema.getRange("B2").getValue()) || 1;
  const datosVentas = hojaVentas.getDataRange().getValues();
  const datosPagos = hojaPagos.getDataRange().getValues();
  const datosCobranza = hojaCobranza.getDataRange().getValues();

  // Acumuladores de saldo
  let saldos = { usdEfec: 0, bsEfec: 0, banco: 0 };

  // --- 1. PROCESAR VENTAS (INGRESOS DIRECTOS) ---
  for (let i = 1; i < datosVentas.length; i++) {
    let estatusVenta = datosVentas[i][8]; // Columna I: PAGADO / CREDITO
    let metodoVenta = datosVentas[i][9];  // Columna J: Método
    let montoTotalUsd = parseFloat(datosVentas[i][7].toString().replace(',', '.')) || 0; // Columna H
    let obsVenta = datosVentas[i][10] || ""; // Columna K: Desglose Mixto

    if (estatusVenta === "PAGADO") {
      if (metodoVenta === "Efectivo Dólares") {
        saldos.usdEfec += montoTotalUsd;
      } 
      else if (metodoVenta === "Efectivo Bolívares") {
        saldos.bsEfec += (montoTotalUsd * tasa);
      } 
      else if (metodoVenta === "Pago Móvil" || metodoVenta === "Punto de Venta") {
        saldos.banco += (montoTotalUsd * tasa);
      } 
      else if (metodoVenta === "MIXTO") {
        // Extraemos montos del texto "USD:X$ | EfecBs:X | Punto:X | PM:X"
        saldos.usdEfec += extraerMonto(obsVenta, "USD:", "$");
        saldos.bsEfec += extraerMonto(obsVenta, "EfecBs:", " |");
        saldos.banco += extraerMonto(obsVenta, "Punto:", " |") + extraerMonto(obsVenta, "PM:", " |");
      }
    }
  }

  // --- 2. PROCESAR COBRANZA (INGRESOS POR PAGO DE DEUDAS) ---
  for (let k = 1; k < datosCobranza.length; k++) {
    let montoAbonadoUsd = parseFloat(datosCobranza[k][6].toString().replace(',', '.')) || 0; // Columna G: ABONADO $
    let formaPagoDeuda = datosCobranza[k][10].toString(); // Columna K: Ahora con opciones fijas

    if (montoAbonadoUsd > 0) {
      if (formaPagoDeuda === "Efectivo Dólares") {
        saldos.usdEfec += montoAbonadoUsd;
      } 
      else if (formaPagoDeuda === "Efectivo Bolívares") {
        saldos.bsEfec += (montoAbonadoUsd * tasa);
      } 
      else if (formaPagoDeuda === "Banco") {
        saldos.banco += (montoAbonadoUsd * tasa);
      }
    }
  }

  // --- 3. PROCESAR PAGOS PROVEEDOR (EGRESOS / GASTOS) ---
  for (let j = 1; j < datosPagos.length; j++) {
    let montoGastadoRaw = datosPagos[j][3]; // Columna D: TOTAL ABONADO
    let montoGastado = parseFloat(montoGastadoRaw.toString().replace(',', '.')) || 0;
    let origenFondo = datosPagos[j][9].toString(); // Columna J: ORIGEN FONDO

    if (montoGastado > 0) {
      if (origenFondo === "Efectivo Dólares") {
        saldos.usdEfec -= montoGastado; // Restamos $
      } 
      else if (origenFondo === "Efectivo Bolívares") {
        saldos.bsEfec -= montoGastado; // Restamos Bs
      } 
      else if (origenFondo === "Banco") {
        saldos.banco -= montoGastado; // Restamos Bs del banco
      }
    }
  }

  // --- 4. ACTUALIZAR HOJA DE REPORTE ---
  // Limpiamos los resultados anteriores en el rango especificado
  hojaReporte.getRange("B2:C4").clearContent();

  // Escribimos los nuevos saldos con formato de moneda
  // B = Saldo en Bs | C = Saldo en $
  
  // Fila Dólares Efectivo
  hojaReporte.getRange("B2").setValue(saldos.usdEfec * tasa).setNumberFormat("#,##0.00");
  hojaReporte.getRange("C2").setValue(saldos.usdEfec).setNumberFormat("#,##0.00");
  
  // Fila Bolívares Efectivo
  hojaReporte.getRange("B3").setValue(saldos.bsEfec).setNumberFormat("#,##0.00");
  hojaReporte.getRange("C3").setValue(saldos.bsEfec / tasa).setNumberFormat("#,##0.00");
  
  // Fila Banco
  hojaReporte.getRange("B4").setValue(saldos.banco).setNumberFormat("#,##0.00");
  hojaReporte.getRange("C4").setValue(saldos.banco / tasa).setNumberFormat("#,##0.00");

  SpreadsheetApp.getActive().toast("Caja sincronizada con Ventas, Cobranzas y Gastos.", "Reporte Actualizado ✅");
}

function extraerMonto(texto, prefijo, sufijo) {
  if (texto.indexOf(prefijo) === -1) return 0;
  try {
    let parte = texto.split(prefijo)[1].split(sufijo)[0];
    return parseFloat(parte.trim().replace(',', '.')) || 0;
  } catch (e) {
    return 0;
  }
}

function obtenerResumenDeudores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Cobranza");
  const datos = hoja.getDataRange().getValues();
  
  let resumen = {};

  // Empezamos en i=1 para saltar el encabezado
  for (let i = 1; i < datos.length; i++) {
    let cliente = datos[i][3]; // Columna D: CLIENTE
    let saldoRaw = datos[i][7]; // Columna H: SALDO PENDIENTE ($)
    
    // Limpieza de saldo (por si hay puntos o comas)
    let saldo = parseFloat(saldoRaw.toString().replace(',', '.')) || 0;

    if (saldo > 0) {
      if (!resumen[cliente]) {
        resumen[cliente] = 0;
      }
      resumen[cliente] += saldo;
    }
  }

  // Convertir el objeto a un array para poder ordenarlo
  let listaOrdenada = [];
  for (let cliente in resumen) {
    listaOrdenada.push({
      nombre: cliente,
      totalDeuda: resumen[cliente]
    });
  }

  // Ordenar alfabéticamente
  listaOrdenada.sort((a, b) => a.nombre.localeCompare(b.nombre));

  return listaOrdenada;
}

function abrirResumenDeudores() {
  var html = HtmlService.createHtmlOutputFromFile('InterfazResumen')
      .setWidth(450)
      .setHeight(600)
      .setTitle('Resumen de Saldos Pendientes');
  SpreadsheetApp.getUi().showModalDialog(html, 'Deudores');
}

function registrarCierreCaja(datos) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = ss.getSheetByName("Cierre Caja");
    
    if (!hoja) {
      hoja = ss.insertSheet("Cierre Caja");
      hoja.appendRow(["FECHA", "HORA", "EFECTIVO BS", "EFECTIVO USD", "PUNTO DE VENTA BS", "TOTAL COMBINADO (REF)"]);
      hoja.getRange("A1:F1").setFontWeight("bold").setBackground("#5C230E").setFontColor("white");
    }
    
    // CAMBIO: Procesar la fecha que viene del formulario
    // El formato del input date es YYYY-MM-DD
    var partesFecha = datos.fechaManual.split('-');
    var fechaObj = new Date(partesFecha[0], partesFecha[1] - 1, partesFecha[2]);
    
    // La hora sigue siendo la del momento real del registro
    var horaActual = Utilities.formatDate(new Date(), "GMT-4", "HH:mm:ss");
    
    // CAMBIO: Calculamos un total referencial simple (puedes ajustarlo si tienes tasa)
    var totalRef = datos.bs + datos.usd + datos.punto;

    // Insertamos la fila con la FECHA MANUAL
    hoja.appendRow([
      fechaObj,       // FECHA elegida en el formulario
      horaActual,     // HORA del registro
      datos.bs,
      datos.usd,
      datos.punto,
      totalRef        // TOTAL
    ]);

    return "Éxito";
  } catch (e) {
    throw "Error en servidor: " + e.message;
  }
}

function buscarFacturasVentas(filtros) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Ventas");
  const datos = hoja.getDataRange().getValues();
  const resultados = [];
  
  // Normalizar filtros
  const fNum = filtros.num.toString().toLowerCase();
  const fCliente = filtros.cliente.toString().toLowerCase();
  const fFecha = filtros.fecha; // Viene en formato YYYY-MM-DD del input date

  const facturasProcesadas = {};

  for (let i = 1; i < datos.length; i++) {
    const num = datos[i][0].toString();
    const fechaOriginal = new Date(datos[i][1]);
    const fechaISO = fechaOriginal.toISOString().split('T')[0]; // Convertir a YYYY-MM-DD
    const cliente = datos[i][2].toString().toLowerCase();
    
    // Lógica de filtrado: Si el filtro tiene algo, debe coincidir. Si está vacío, pasa el test.
    const matchNum = fNum === "" || num.includes(fNum);
    const matchCliente = fCliente === "" || cliente.includes(fCliente);
    const matchFecha = fFecha === "" || fechaISO === fFecha;

    if (matchNum && matchCliente && matchFecha && !facturasProcesadas[num]) {
      resultados.push({ 
        num: num, 
        fecha: Utilities.formatDate(fechaOriginal, "GMT-4", "dd/MM/yyyy"), 
        cliente: datos[i][2], 
        total: datos[i][7], 
        estatus: datos[i][8] 
      });
      facturasProcesadas[num] = true;
    }
  }
  return resultados;
}

function obtenerDetalleFactura(numFactura) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Ventas");
  const datos = hoja.getDataRange().getValues();
  return datos.filter(fila => fila[0].toString() === numFactura.toString())
              .map(fila => ({ producto: fila[4], cant: fila[5], precio: fila[6] }));
}

function ejecutarAnulacionIntegral(numFactura) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaVentas = ss.getSheetByName("Ventas");
    const hojaProd = ss.getSheetByName("Productos");
    const hojaCob = ss.getSheetByName("Cobranza");
    
    const datosVentas = hojaVentas.getDataRange().getValues();
    const itemsParaRevertir = [];

    // 1. Identificar items y marcar como ANULADA en Ventas
    for (let i = 1; i < datosVentas.length; i++) {
      if (datosVentas[i][0].toString() === numFactura.toString()) {
        if(datosVentas[i][8] === "ANULADA") throw new Error("La factura ya se encuentra anulada.");
        
        hojaVentas.getRange(i + 1, 9).setValue("ANULADA"); // Columna I
        itemsParaRevertir.push({ nombre: datosVentas[i][4], cantidad: parseFloat(datosVentas[i][5].toString().replace(',','.')) });
      }
    }

    // 2. Revertir Stock en Productos
    const stockData = hojaProd.getDataRange().getValues();
    itemsParaRevertir.forEach(item => {
      for (let j = 1; j < stockData.length; j++) {
        if (stockData[j][1].toString().trim().toUpperCase() === item.nombre.toString().trim().toUpperCase()) {
          const stockActual = parseFloat(stockData[j][3]) || 0;
          hojaProd.getRange(j + 1, 4).setValue(stockActual + item.cantidad);
          break;
        }
      }
    });

    // 3. Limpiar Deuda en Cobranza (si existe)
    const datosCob = hojaCob.getDataRange().getValues();
    for (let k = 1; k < datosCob.length; k++) {
      if (datosCob[k][1].toString() === numFactura.toString()) {
        hojaCob.getRange(k + 1, 8).setValue(0); // Saldo a 0
        hojaCob.getRange(k + 1, 9).setValue("ANULADA"); // Estatus PENDIENTE -> ANULADA
      }
    }

    return "✅ Factura #" + numFactura + " anulada. Inventario y deuda restaurados.";
  } catch (e) {
    throw new Error("Error en anulación: " + e.message);
  }
}

/**
 * Obtiene la lista de nombres de la hoja 'cliente' columna B
 */
function obtenerListaClientes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Clientes");
  if (!hoja) return [];
  
  // Obtenemos los datos de la columna B (desde la fila 2 para saltar encabezado)
  const datos = hoja.getRange("B2:B" + hoja.getLastRow()).getValues();
  
  // Limpiamos la lista de duplicados o celdas vacías
  const listaLimpia = [...new Set(datos.flat())].filter(n => n !== "").sort();
  
  return listaLimpia;
}

/**
 * Obtiene todos los productos y genera el resumen para los KPIs
 * Mapeo actualizado:
 * A:CATEGORIA, B:DESCRIPCION, C:PRECIO UNIT, D:STOCK, E:COSTO UNIT, 
 * F:% GANANCIA, G:Bs, H:PROVEEDOR, I:MAXIMO, J:MINIMO
 */
function obtenerDatosInventario() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Productos");
  
  if (!hoja) throw new Error("No se encontró la hoja 'Productos'");
  
  const datos = hoja.getDataRange().getValues();
  const productos = [];
  const resumen = {
    criticos: 0,
    sobrestock: 0,
    valorTotal: 0
  };

  // Empezamos en i=1 para saltar el encabezado
  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    
    // Mapeo ajustado a tu solicitud
    const p = {
      categoria:   fila[0],             // A
      descripcion: fila[1],             // B
      precio:      parseFloat(fila[2])  || 0, // C: PRECIO UNIT
      stock:       parseFloat(fila[3])  || 0, // D: STOCK
      costo:       parseFloat(fila[4])  || 0, // E: COSTO UNIT
      ganancia:    fila[5],             // F: % GANANCIA (opcional para mostrar)
      precioBs:    fila[6],             // G: Bs (opcional para mostrar)
      proveedores: fila[7] ? fila[7].toString() : "", // H: PROVEEDOR
      max:         parseFloat(fila[8])  || 0, // I: MAXIMO
      min:         parseFloat(fila[9])  || 0,  // J: MINIMO
      unit:        fila[10] ? fila[10].toString() : "Und."
    };

    // Cálculos para el Resumen (KPIs) basados en el nuevo mapeo
    if (p.min > 0 && p.stock <= p.min) resumen.criticos++;
    if (p.max > 0 && p.stock >= p.max) resumen.sobrestock++;
    
    // Valorización del inventario (Stock x Costo Unitario)
    resumen.valorTotal += (p.stock * p.costo);

    productos.push(p);
  }

  return { productos: productos, resumen: resumen };
}

/**
 * Obtiene las categorías de 'Productos' y los nombres de 'Nomb_Proveedores'
 */
function obtenerListasFiltros() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Obtener Categorías Únicas de la hoja Productos (Columna A)
  const hojaProd = ss.getSheetByName("Productos");
  let categorias = [];
  if (hojaProd && hojaProd.getLastRow() > 1) {
    const datosCat = hojaProd.getRange("A2:A" + hojaProd.getLastRow()).getValues();
    categorias = [...new Set(datosCat.flat())].filter(c => c !== "").sort();
  }

  // 2. Obtener Proveedores de la hoja Nomb_Proveedores (Columna A)
  const hojaProv = ss.getSheetByName("Nomb_Proveedores");
  let proveedores = [];
  if (hojaProv && hojaProv.getLastRow() > 1) {
    const datosProv = hojaProv.getRange("A2:A" + hojaProv.getLastRow()).getValues();
    proveedores = [...new Set(datosProv.flat())].filter(p => p !== "").sort();
  }

  return {
    categorias: categorias,
    proveedores: proveedores
  };
}

/**
 * Función para lanzar el formulario de Inventario
 */
function mostrarGestionInventario() {
  const html = HtmlService.createHtmlOutputFromFile('GestionInventario')
      .setWidth(1550)
      .setHeight(850)
      .setTitle('Gestión de Inventario Ikigai Foods');
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

/**
 * Actualiza los datos de un producto en la hoja Productos
 */
/**
 * Actualiza los datos de un producto en la hoja Productos
 * Mapeo: D(4): STOCK, E(5): COSTO UNIT, F(6): % GANANCIA
 */
function actualizarProductoServidor(datos) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Productos");
  const tableData = hoja.getDataRange().getValues();
  
  for (let i = 1; i < tableData.length; i++) {
    if (tableData[i][1] === datos.descripcion) { // Columna B: Descripción
      
      // Actualizamos solo los campos permitidos
      hoja.getRange(i + 1, 4).setValue(datos.stock);    // Columna D
      hoja.getRange(i + 1, 5).setValue(datos.costo);    // Columna E
      hoja.getRange(i + 1, 6).setValue(datos.ganancia); // Columna F
      
      return "Producto '" + datos.descripcion + "' actualizado. El precio se recalculará automáticamente.";
    }
  }
  throw new Error("No se encontró el producto.");
}

/**
 * Registra un nuevo gasto en la pestaña 'Gastos' respetando las columnas:
 * FECHA, TIPO DE GASTO, MONTO ($), TIPO DE PAGO, OBSERVACIONES
 * 
 * @param {Object} datos Objeto con la información recolectada del HTML
 * @return {Object} Objeto con estado de la operación (exito: true/false)
 */
function registrarGastoBackend(datos) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaGastos = ss.getSheetByName("Gastos");

    if (!hojaGastos) {
      return {
        exito: false,
        mensaje: "Error: No se encontró la pestaña llamada 'Gastos' en el libro de trabajo."
      };
    }

    // Validaciones básicas de seguridad del lado del servidor
    if (!datos.fecha || !datos.tipoGasto || !datos.monto || !datos.tipoPago) {
      return {
        exito: false,
        mensaje: "Error: Por favor complete todos los campos obligatorios."
      };
    }

    // Formatear o convertir fecha si es necesario
    const fechaObj = new Date(datos.fecha + "T00:00:00");

    // Construir la fila siguiendo el orden exacto de las columnas:
    // [ FECHA, TIPO DE GASTO, MONTO ($), TIPO DE PAGO, OBSERVACIONES ]
    const nuevaFila = [
      fechaObj,
      datos.tipoGasto,
      datos.monto,
      datos.tipoPago,
      datos.observaciones || ""
    ];

    // Insertar al final de la hoja
    hojaGastos.appendRow(nuevaFila);

    return {
      exito: true,
      mensaje: "El gasto ha sido guardado correctamente en la hoja 'Gastos'."
    };

  } catch (error) {
    return {
      exito: false,
      mensaje: "Ocurrió un error inesperado: " + error.toString()
    };
  }
}