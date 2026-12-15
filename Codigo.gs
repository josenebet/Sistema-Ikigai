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
      .addItem('📊 Actualizar Reporte de Caja', 'actualizarReporteCaja')
      .addSeparator()
      .addItem('🔎 Gestion Factura', 'mostrarGestionAnulaciones')
      .addItem('🔎 Gestion Inventario', 'mostrarGestionInventario')
      .addItem('🔎 Consulta Clientes', 'mostrarConsultaCliente')
      .addSeparator()
      .addItem('🔄 Reconciliar Cobranza y Ventas', 'reconciliarCobranzaYVentas')
      .addItem('🔧 Reparar Fórmulas de Productos', 'repararFormulasProductos')
      .addItem('🧹 Estandarizar Hojas y Duplicados', 'estandarizarYMantenerHojas')
      .addItem('🗄️ Archivar Ventas Históricas Cerradas', 'archivarVentasHistoricas')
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
  if (!e || !e.range) return;
  var r = e.range;
  var s = r.getSheet();

  // Multiselección de proveedores en Productos -> Columna H (8 = PROVEEDOR), excluyendo encabezado
  if (
    s.getName() === "Productos" &&
    r.getColumn() === 8 &&
    r.getRow() > 1 &&
    r.getNumRows() === 1 &&
    r.getNumColumns() === 1 &&
    e.value !== undefined &&
    e.value !== null &&
    e.oldValue !== undefined &&
    e.oldValue !== null
  ) {
    var nuevo = e.value.toString().trim();
    if (!nuevo) return;

    var anteriores = e.oldValue
      .toString()
      .split(",")
      .map(function(p) { return p.trim(); })
      .filter(function(p) { return p !== ""; });

    var claveNuevo = normalizarClave_(nuevo);
    var idxExistente = -1;
    for (var i = 0; i < anteriores.length; i++) {
      if (normalizarClave_(anteriores[i]) === claveNuevo) {
        idxExistente = i;
        break;
      }
    }

    if (idxExistente > -1) {
      // Si ya estaba en la lista, lo quita (toggle)
      anteriores.splice(idxExistente, 1);
    } else {
      // Si no estaba, lo agrega
      anteriores.push(nuevo);
    }

    r.setValue(anteriores.join(", "));
  }
}
function mostrarCierreCaja() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaSistema = ss.getSheetByName("Sistema");
    var tpl = HtmlService.createTemplateFromFile('FormularioCierreCaja');
    tpl.tasaDia = hojaSistema ? (parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1) : 1;

    var uiHtml = tpl
        .evaluate()
        .setWidth(560)
        .setHeight(740)
        .setSandboxMode(HtmlService.SandboxMode.IFRAME);

    SpreadsheetApp.getUi().showModalDialog(uiHtml, 'Cierre de Caja Diario');
  } catch (e) {
    Logger.log('Error al abrir: ' + e.toString());
    SpreadsheetApp.getUi().alert('Error al abrir el formulario: ' + e.message);
  }
}

function mostrarGastos() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaSistema = ss.getSheetByName("Sistema");
    var tpl = HtmlService.createTemplateFromFile('Gastos');
    tpl.tasaDia = hojaSistema ? (parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1) : 1;

    var uiHtml = tpl
        .evaluate()
        .setWidth(760)
        .setHeight(680)
        .setSandboxMode(HtmlService.SandboxMode.IFRAME);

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
        .setWidth(960)
        .setHeight(700)
        .setSandboxMode(HtmlService.SandboxMode.IFRAME); // Asegura compatibilidad moderna
        
    SpreadsheetApp.getUi().showModalDialog(uiHtml, 'Gestión y Anulación de Facturas');
  } catch (e) {
    Logger.log('Error al abrir: ' + e.toString());
    SpreadsheetApp.getUi().alert('Error al abrir el formulario: ' + e.message);
  }
}

function mostrarFormulario() {
  var htmlServ = HtmlService.createTemplateFromFile('Formulario');
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var hojaProd = ss.getSheetByName("Productos");
  var productosLimpios = [];
  if (hojaProd && hojaProd.getLastRow() > 1) {
    var rawProd = hojaProd.getRange(2, 2, hojaProd.getLastRow() - 1, 2).getValues();
    for (var p = 0; p < rawProd.length; p++) {
      var descP = rawProd[p][0] ? rawProd[p][0].toString().trim() : "";
      if (descP) {
        productosLimpios.push([descP, Math.round(parseMontoSeguro_(rawProd[p][1]) * 100) / 100]);
      }
    }
  }
  htmlServ.productos = productosLimpios;

  var hojaCli = ss.getSheetByName("Clientes");
  var clientesLimpios = [];
  if (hojaCli && hojaCli.getLastRow() > 1) {
    var rawCli = hojaCli.getRange(2, 1, hojaCli.getLastRow() - 1, 2).getValues();
    var mapaCli = {};
    for (var c = 0; c < rawCli.length; c++) {
      var nomC = rawCli[c][1] ? rawCli[c][1].toString().trim() : "";
      if (!nomC) continue;
      var claveC = normalizarClave_(nomC);
      var ciRaw = (rawCli[c][0] !== null && rawCli[c][0] !== undefined) ? rawCli[c][0].toString().trim().replace(/\.0+$/, "") : "";
      if (!mapaCli[claveC]) {
        mapaCli[claveC] = [ciRaw, nomC];
      } else if (!mapaCli[claveC][0] && ciRaw) {
        mapaCli[claveC][0] = ciRaw;
      }
    }
    clientesLimpios = Object.keys(mapaCli)
      .map(function(k) { return mapaCli[k]; })
      .sort(function(a, b) { return a[1].localeCompare(b[1]); });
  }
  htmlServ.clientes = clientesLimpios;

  // CORRELATIVO en B1 y TASA en B2
  var hojaSistema = ss.getSheetByName("Sistema");
  htmlServ.proximaFactura = hojaSistema.getRange("B1").getValue();
  htmlServ.tasaDia = parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1;

  var html = htmlServ.evaluate().setWidth(950).setHeight(900).setTitle('Facturación');
  SpreadsheetApp.getUi().showModelessDialog(html, 'Registro de Ventas');
}

function guardarFacturaMultiple(datos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!datos || !datos.articulos || !datos.articulos.length) {
      throw new Error("No se recibieron productos válidos para facturar.");
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaVentas = ss.getSheetByName("Ventas");
    var hojaSistema = ss.getSheetByName("Sistema");
    var hojaProductos = ss.getSheetByName("Productos");

    if (!hojaVentas || !hojaSistema || !hojaProductos) {
      throw new Error("Faltan hojas requeridas (Ventas, Sistema o Productos).");
    }

    // 1. Leer correlativo actual dentro del candado para evitar facturas duplicadas
    var numFac = parseInt(hojaSistema.getRange("B1").getValue(), 10);
    if (isNaN(numFac) || numFac <= 0) {
      throw new Error("El correlativo de factura en Sistema!B1 no es válido.");
    }

    var fechaVenta = new Date();
    var clienteNombre = datos.cliente ? datos.cliente.toString().trim() : "";
    var clienteCI = (datos.ci !== undefined && datos.ci !== null) ? datos.ci : "";

    // 2. Indexar stock de productos en memoria (soporta mismo producto repetido en varias líneas)
    var rangoProductos = hojaProductos.getDataRange().getValues();
    var mapaProductos = {};
    for (var i = 1; i < rangoProductos.length; i++) {
      var nombreProd = rangoProductos[i][1] ? rangoProductos[i][1].toString().trim().toUpperCase() : "";
      if (nombreProd && !mapaProductos[nombreProd]) {
        mapaProductos[nombreProd] = {
          fila: i + 1,
          stock: parseMontoSeguro_(rangoProductos[i][3]),
          modificado: false
        };
      }
    }

    // 3. Calcular líneas de venta y acumular descuento de stock
    var totalFacturaUsd = 0;
    var itemsLimpiados = [];

    datos.articulos.forEach(function(prod) {
      var desc = prod.descripcion ? prod.descripcion.toString().trim() : "";
      var cant = Math.round(parseMontoSeguro_(prod.cantidad) * 10000) / 10000;
      var precio = Math.round(parseMontoSeguro_(prod.precio) * 100) / 100;
      if (!desc || cant <= 0) return;

      var subtotalProducto = Math.round((cant * precio) * 100) / 100;
      totalFacturaUsd += subtotalProducto;

      var claveProd = desc.toUpperCase();
      if (mapaProductos[claveProd]) {
        mapaProductos[claveProd].stock = Math.round((mapaProductos[claveProd].stock - cant) * 10000) / 10000;
        mapaProductos[claveProd].modificado = true;
      }

      itemsLimpiados.push({
        descripcion: desc,
        cantidad: cant,
        precio: precio,
        subtotal: subtotalProducto
      });
    });

    if (itemsLimpiados.length === 0) {
      throw new Error("La factura no contiene productos con cantidad mayor a cero.");
    }

    totalFacturaUsd = Math.round(totalFacturaUsd * 100) / 100;

    // 4. Determinar estado, método, montos exactos y desglose mixto (Columna K)
    var esMixto = Boolean(datos.esMixto);
    var estadoFactura = "PAGADO";
    var metodoPago = "Punto de Venta";
    var montoPagado = totalFacturaUsd;
    var montoCredito = 0;
    var desgloseColK = "";

    if (esMixto) {
      metodoPago = "MIXTO";
      var abonadoMix = Math.max(0, Math.round(parseMontoSeguro_(datos.montoPagado) * 100) / 100);
      montoPagado = Math.min(totalFacturaUsd, abonadoMix);
      montoCredito = Math.max(0, Math.round((totalFacturaUsd - montoPagado) * 100) / 100);
      estadoFactura = (montoCredito > 0.01) ? "CREDITO" : "PAGADO";
      desgloseColK = datos.detallePago ? datos.detallePago.toString().trim() : "";
    } else {
      metodoPago = datos.metodoPago ? datos.metodoPago.toString().trim() : "Punto de Venta";
      estadoFactura = (normalizarClave_(datos.estadoFactura) === "CREDITO") ? "CREDITO" : "PAGADO";
      montoPagado = (estadoFactura === "PAGADO") ? totalFacturaUsd : 0;
      montoCredito = (estadoFactura === "CREDITO") ? totalFacturaUsd : 0;
      desgloseColK = "";
    }

    // 5. Construir e insertar todas las filas de Ventas en un solo bloque (Cols A..K con valores numéricos reales)
    var filasVentas = itemsLimpiados.map(function(item) {
      return [
        numFac,            // A: Factura
        fechaVenta,        // B: Fecha
        clienteNombre,     // C: Cliente
        clienteCI,         // D: CI/RIF
        item.descripcion,  // E: Producto
        item.cantidad,     // F: Cantidad (Number)
        item.precio,       // G: P. Unit $ (Number)
        item.subtotal,     // H: Subtotal $ (Number)
        estadoFactura,     // I: Estado (PAGADO / CREDITO)
        metodoPago,        // J: Método de Pago
        desgloseColK       // K: Desglose Pago Mixto
      ];
    });

    var filaDestinoVentas = hojaVentas.getLastRow() + 1;
    hojaVentas.getRange(filaDestinoVentas, 1, filasVentas.length, 11).setValues(filasVentas);

    // 6. Aplicar descuento de stock en Productos
    for (var k in mapaProductos) {
      if (mapaProductos[k].modificado) {
        hojaProductos.getRange(mapaProductos[k].fila, 4).setValue(mapaProductos[k].stock);
      }
    }

    // 7. Registrar en Cobranza si existe saldo a crédito (con montos numéricos reales)
    if (montoCredito > 0.01) {
      var hojaCobranza = ss.getSheetByName("Cobranza");
      if (!hojaCobranza) {
        throw new Error("No se encontró la hoja 'Cobranza' para registrar el saldo pendiente.");
      }
      var filaCob = [[
        "COB-" + numFac,
        numFac,
        fechaVenta,
        clienteNombre,
        clienteCI,
        totalFacturaUsd,
        montoPagado,
        montoCredito,
        "PENDIENTE",
        fechaVenta,
        esMixto ? ("Pago Mixto: " + desgloseColK) : "Venta a Crédito"
      ]];
      hojaCobranza.getRange(hojaCobranza.getLastRow() + 1, 1, 1, 11).setValues(filaCob);
    }

    // 8. Actualizar correlativo en Sistema!B1
    var siguienteCorrelativo = numFac + 1;
    hojaSistema.getRange("B1").setValue(siguienteCorrelativo);

    return {
      mensaje: "Factura #" + numFac + " registrada. Stock actualizado" +
        (montoCredito > 0.01 ? " y saldo pendiente ($" + montoCredito.toFixed(2) + ") cargado en Cobranza." : "."),
      siguienteFactura: siguienteCorrelativo
    };
  } finally {
    lock.releaseLock();
  }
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

  // Combinar clientes de la hoja Clientes y de Cobranza sin duplicados para el buscador
  var vistos = {};
  var listaCli = [];

  var hojaCli = ss.getSheetByName("Clientes");
  if (hojaCli && hojaCli.getLastRow() > 1) {
    var datosCli = hojaCli.getRange(2, 1, hojaCli.getLastRow() - 1, 2).getValues();
    datosCli.forEach(function(r) {
      var nom = r[1] ? r[1].toString().trim() : "";
      var clave = normalizarClave_(nom);
      if (nom && !vistos[clave]) {
        vistos[clave] = true;
        listaCli.push([r[0], nom]);
      }
    });
  }

  var hojaCob = ss.getSheetByName("Cobranza");
  if (hojaCob && hojaCob.getLastRow() > 1) {
    var datosCob = hojaCob.getRange(2, 4, hojaCob.getLastRow() - 1, 2).getValues();
    datosCob.forEach(function(r) {
      var nom = r[0] ? r[0].toString().trim() : "";
      var clave = normalizarClave_(nom);
      if (nom && !vistos[clave]) {
        vistos[clave] = true;
        listaCli.push([r[1] || "", nom]);
      }
    });
  }

  listaCli.sort(function(a, b) { return a[1].localeCompare(b[1]); });
  htmlServ.clientes = listaCli;

  var html = htmlServ.evaluate().setWidth(900).setHeight(640).setTitle('Estado de Cuenta de Cliente');
  SpreadsheetApp.getUi().showModalDialog(html, 'Consulta de Historial');
}

function buscarVentasCliente(filtros) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaVentas = ss.getSheetByName("Ventas");
  var hojaVentasHist = ss.getSheetByName("Ventas_Historico");
  var hojaCob = ss.getSheetByName("Cobranza");
  if (!hojaVentas) return [];

  var datosActivos = hojaVentas.getDataRange().getValues();
  var datosHist = (hojaVentasHist && hojaVentasHist.getLastRow() > 1)
    ? hojaVentasHist.getRange(2, 1, hojaVentasHist.getLastRow() - 1, 11).getValues()
    : [];
  var datos = datosHist.length > 0 ? datosHist.concat(datosActivos) : datosActivos;
  var resultados = [];

  // Indexar saldos pendientes reales desde Cobranza por (Factura || Cliente)
  var saldosCobPorPar = {};
  if (hojaCob && hojaCob.getLastRow() > 1) {
    var datosCob = hojaCob.getDataRange().getValues();
    for (var c = 1; c < datosCob.length; c++) {
      var fCob = normalizarFacturaId_(datosCob[c][1]);
      if (!fCob) continue;
      var estCob = normalizarClave_(datosCob[c][8]);
      if (estCob === "PAGADO" || estCob === "ANULADA") continue;
      var salCob = Math.max(0, Math.round(parseMontoSeguro_(datosCob[c][7]) * 100) / 100);
      if (salCob > 0.005) {
        var kPar = fCob + "||" + normalizarClave_(datosCob[c][3]);
        saldosCobPorPar[kPar] = Math.round(((saldosCobPorPar[kPar] || 0) + salCob) * 100) / 100;
      }
    }
  }

  var tInicio = null;
  var tFin = null;
  if (filtros.fechaInicio) {
    var pIni = filtros.fechaInicio.split("-");
    tInicio = new Date(Number(pIni[0]), Number(pIni[1]) - 1, Number(pIni[2]), 0, 0, 0, 0).getTime();
  }
  if (filtros.fechaFin) {
    var pFin = filtros.fechaFin.split("-");
    tFin = new Date(Number(pFin[0]), Number(pFin[1]) - 1, Number(pFin[2]), 23, 59, 59, 999).getTime();
  }

  var fClienteNorm = normalizarClave_(filtros.cliente);
  var rawFacFiltro = (filtros.numFactura || "").toString().replace(/^#\s*/, "").trim();
  var fFacNorm = normalizarFacturaId_(rawFacFiltro);

  var ultimaFilaPorPar = {};

  // Empieza desde i = 0 porque Ventas no tiene fila de encabezado
  for (var i = 0; i < datos.length; i++) {
    var fila = datos[i];
    var facRaw = fila[0];
    var facNorm = normalizarFacturaId_(facRaw);
    if (facNorm.toUpperCase() === "FACTURA" || facNorm.toUpperCase() === "# FACTURA") continue;
    if (!fila[1] && !fila[2] && !facNorm) continue;

    var fObj = (fila[1] instanceof Date) ? fila[1] : new Date(fila[1]);
    var fechaValida = !isNaN(fObj.getTime());
    var fechaVenta = fechaValida ? fObj.getTime() : 0;

    var cliOriginal = fila[2] ? fila[2].toString().trim() : "";
    var cliNorm = normalizarClave_(cliOriginal);

    var cumpleNombre = fClienteNorm ? (cliNorm === fClienteNorm || cliNorm.indexOf(fClienteNorm) !== -1) : true;
    var cumpleFactura = fFacNorm ? (facNorm.toLowerCase() === fFacNorm.toLowerCase()) : true;
    var cumpleInicio = tInicio !== null ? (fechaValida && fechaVenta >= tInicio) : true;
    var cumpleFin = tFin !== null ? (fechaValida && fechaVenta <= tFin) : true;

    if (cumpleNombre && cumpleFactura && cumpleInicio && cumpleFin) {
      var parKey = facNorm + "||" + cliNorm;
      var estatusUpper = fila[8] ? fila[8].toString().trim().toUpperCase() : "";
      var totalLinea = Math.round(parseMontoSeguro_(fila[7]) * 100) / 100;

      ultimaFilaPorPar[parKey] = i;

      resultados.push({
        _idxFila: i,
        _parKey: parKey,
        factura: facNorm || (facRaw !== null && facRaw !== undefined ? facRaw.toString() : ""),
        fecha: fechaValida ? Utilities.formatDate(fObj, "GMT-4", "dd/MM/yyyy") : "",
        cliente: cliOriginal,
        producto: fila[4] ? fila[4].toString() : "",
        cantidad: parseMontoSeguro_(fila[5]) || fila[5],
        total: totalLinea,
        metodo: fila[9] ? fila[9].toString().trim() : "",
        estatus: estatusUpper,
        saldoFactura: Object.prototype.hasOwnProperty.call(saldosCobPorPar, parKey) ? saldosCobPorPar[parKey] : null
      });
    }
  }

  // Ordenar mostrando las facturas más recientes primero y conservando el orden interno de sus líneas
  resultados.sort(function(a, b) {
    var maxA = ultimaFilaPorPar[a._parKey] || 0;
    var maxB = ultimaFilaPorPar[b._parKey] || 0;
    if (maxB !== maxA) return maxB - maxA;
    return a._idxFila - b._idxFila;
  });

  resultados.forEach(function(r) {
    delete r._idxFila;
    delete r._parKey;
  });

  return resultados;
}

function registrarPagoFactura(numFactura, nombreCliente, metodoPago) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var facId = normalizarFacturaId_(numFactura);
    if (!facId) {
      throw new Error("Número de factura no válido.");
    }

    var cliInput = nombreCliente ? nombreCliente.toString().trim() : "";
    var cliNorm = normalizarClave_(cliInput);
    var metodoSeleccionado = metodoPago ? metodoPago.toString().trim() : "Punto de Venta";
    var metClave = normalizarClave_(metodoSeleccionado);

    // Mapeo compatible con Cobranza / Reporte de Caja (Col K de Cobranza usa Efectivo Dólares, Efectivo Bolívares o Banco)
    var metodoCobranza = "Banco";
    if (metClave.indexOf("DOLARES") !== -1) {
      metodoCobranza = "Efectivo Dólares";
    } else if (metClave.indexOf("BOLIVARES") !== -1) {
      metodoCobranza = "Efectivo Bolívares";
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaVentas = ss.getSheetByName("Ventas");
    var hojaCobranza = ss.getSheetByName("Cobranza");
    var fechaPago = new Date();

    var actualizoCobranza = false;
    var clienteResuelto = cliInput;

    // 1. Actualizar Cobranza (si existe registro para esa factura y cliente)
    if (hojaCobranza && hojaCobranza.getLastRow() > 1) {
      var datosCob = hojaCobranza.getDataRange().getValues();
      var coincidencias = [];
      for (var c = 1; c < datosCob.length; c++) {
        if (normalizarFacturaId_(datosCob[c][1]) !== facId) continue;
        var cFilaNorm = normalizarClave_(datosCob[c][3]);
        if (!cliNorm || cFilaNorm === cliNorm) {
          coincidencias.push(c);
        }
      }

      var yaLiquidoPrincipal = false;
      coincidencias.forEach(function(idx) {
        var est = normalizarClave_(datosCob[idx][8]);
        if (est === "ANULADA") return;
        if (!clienteResuelto && datosCob[idx][3]) {
          clienteResuelto = datosCob[idx][3].toString().trim();
        }
        var totalVenta = Math.round(parseMontoSeguro_(datosCob[idx][5]) * 100) / 100;
        var abonoAnt = Math.round(parseMontoSeguro_(datosCob[idx][6]) * 100) / 100;
        var saldoAnt = Math.round(parseMontoSeguro_(datosCob[idx][7]) * 100) / 100;

        if (!yaLiquidoPrincipal) {
          yaLiquidoPrincipal = true;
          if (est !== "PAGADO" || saldoAnt > 0.005) {
            var abonadoFinal = totalVenta > 0 ? totalVenta : Math.max(abonoAnt, saldoAnt);
            hojaCobranza.getRange(idx + 1, 7, 1, 5).setValues([[
              abonadoFinal,
              0,
              "PAGADO",
              fechaPago,
              metodoCobranza
            ]]);
            actualizoCobranza = true;
          }
        } else if (saldoAnt > 0.005 && abonoAnt <= 0.01) {
          // Si había una fila gemela duplicada sin abonos, anularla para no dejar deuda fantasma
          hojaCobranza.getRange(idx + 1, 7, 1, 5).setValues([[
            0,
            0,
            "ANULADA",
            fechaPago,
            "Duplicado anulado automáticamente al pagar factura #" + facId
          ]]);
          actualizoCobranza = true;
        }
      });
    }

    // 2. Actualizar todas las líneas de la factura en Ventas en una sola operación en bloque
    var datosVentas = hojaVentas.getDataRange().getValues();
    var rangoIJ = hojaVentas.getRange(1, 9, datosVentas.length, 2);
    var valoresIJ = rangoIJ.getValues();
    var filasVentasCambiadas = 0;

    for (var i = 0; i < datosVentas.length; i++) {
      if (normalizarFacturaId_(datosVentas[i][0]) !== facId) continue;
      var cliVentaNorm = normalizarClave_(datosVentas[i][2]);
      if (cliNorm && cliVentaNorm !== cliNorm) continue;

      var estVenta = normalizarClave_(valoresIJ[i][0]);
      if (estVenta === "ANULADA") continue;

      if (valoresIJ[i][0] !== "PAGADO" || valoresIJ[i][1] !== metodoSeleccionado) {
        valoresIJ[i][0] = "PAGADO";
        valoresIJ[i][1] = metodoSeleccionado;
        filasVentasCambiadas++;
      }
    }

    if (filasVentasCambiadas > 0) {
      rangoIJ.setValues(valoresIJ);
    }

    if (filasVentasCambiadas > 0 || actualizoCobranza) {
      return "✅ La factura #" + facId + " fue marcada como PAGADA (" + metodoSeleccionado + ") en Ventas y Cobranza.";
    } else {
      return "Aviso: La factura #" + facId + " no se encontró pendiente o ya estaba marcada como PAGADA.";
    }
  } finally {
    lock.releaseLock();
  }
}

function obtenerReporteCuentasPorCobrar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaCobranza = ss.getSheetByName("Cobranza");
  if (!hojaCobranza || hojaCobranza.getLastRow() < 2) return [];

  // Mapa auxiliar de CI/RIF desde la hoja Clientes para completar CIs vacíos en registros antiguos de Cobranza
  var ciPorCliente = {};
  var hojaCli = ss.getSheetByName("Clientes");
  if (hojaCli && hojaCli.getLastRow() > 1) {
    var datosCli = hojaCli.getRange(2, 1, hojaCli.getLastRow() - 1, 2).getValues();
    for (var c = 0; c < datosCli.length; c++) {
      var nomCli = normalizarClave_(datosCli[c][1]);
      if (nomCli && datosCli[c][0] !== "" && datosCli[c][0] !== null) {
        ciPorCliente[nomCli] = datosCli[c][0];
      }
    }
  }

  var datos = hojaCobranza.getDataRange().getValues();
  var reporte = {};

  for (var i = 1; i < datos.length; i++) {
    var estatus = normalizarClave_(datos[i][8]);
    if (estatus === "PAGADO" || estatus === "ANULADA") continue;

    var saldo = Math.round(parseMontoSeguro_(datos[i][7]) * 100) / 100;
    if (saldo <= 0.005) continue;

    var clienteOriginal = datos[i][3] ? datos[i][3].toString().trim() : "SIN NOMBRE";
    var clave = normalizarClave_(clienteOriginal);
    var ci = (datos[i][4] !== "" && datos[i][4] !== null && datos[i][4] !== undefined)
      ? datos[i][4]
      : (ciPorCliente[clave] !== undefined ? ciPorCliente[clave] : "");

    if (!reporte[clave]) {
      reporte[clave] = {
        nombre: clienteOriginal,
        ci: ci,
        deuda: 0,
        facturas: 0
      };
    } else if (!reporte[clave].ci && ci !== "") {
      reporte[clave].ci = ci;
    }

    reporte[clave].deuda = Math.round((reporte[clave].deuda + saldo) * 100) / 100;
    reporte[clave].facturas++;
  }

  var listaFinal = Object.keys(reporte).map(function(k) { return reporte[k]; });
  return listaFinal.sort(function(a, b) { return b.deuda - a.deuda; });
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
  var hojaVentasHist = ss.getSheetByName("Ventas_Historico");
  var datosActivos = hojaVentas ? hojaVentas.getDataRange().getValues() : [];
  var datosHist = (hojaVentasHist && hojaVentasHist.getLastRow() > 1)
    ? hojaVentasHist.getRange(2, 1, hojaVentasHist.getLastRow() - 1, 11).getValues()
    : [];
  var datos = datosHist.length > 0 ? datosHist.concat(datosActivos) : datosActivos;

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
  var hojaNombProv = ss.getSheetByName("Nomb_Proveedores");
  if (!hojaCompra || !hojaPagos) return;

  var mapaOficial = {};
  obtenerListaProveedores().forEach(function(n) {
    mapaOficial[normalizarClave_(n)] = true;
  });

  var compras = hojaCompra.getDataRange().getValues();
  var pagosExistentes = hojaPagos.getDataRange().getValues();
  var facturasEnPagos = {};
  var ultimaFilaRealPagos = 1;
  for (var p = 1; p < pagosExistentes.length; p++) {
    var idExist = normalizarFacturaId_(pagosExistentes[p][0]);
    var provExist = pagosExistentes[p][1] ? pagosExistentes[p][1].toString().trim() : "";
    if (idExist) facturasEnPagos[idExist] = true;
    if (idExist || provExist) {
      ultimaFilaRealPagos = p + 1;
    }
  }

  var resumenCompra = {};
  var nuevosProveedores = [];

  for (var i = 1; i < compras.length; i++) {
    var idRaw = compras[i][0] ? compras[i][0].toString().trim() : "";
    var idFactura = normalizarFacturaId_(idRaw);
    var provOriginal = compras[i][1] ? compras[i][1].toString().trim() : "";
    var nombreProv = provOriginal.toUpperCase();
    var claveProv = normalizarClave_(nombreProv);

    if (!idFactura || !nombreProv) continue;

    // Si aparece un proveedor válido en Proveedor que no estaba en Nomb_Proveedores (ej. DISTRIBUIDORA CHONA 2023), registrarlo
    if (!mapaOficial[claveProv]) {
      mapaOficial[claveProv] = true;
      nuevosProveedores.push([nombreProv]);
    }

    if (!resumenCompra[idFactura]) {
      resumenCompra[idFactura] = {
        idOriginal: idRaw,
        proveedor: nombreProv,
        vencimiento: compras[i][3],
        total: 0
      };
    }

    var monto = parseMontoSeguro_(compras[i][7]);
    resumenCompra[idFactura].total += monto;
  }

  if (nuevosProveedores.length > 0 && hojaNombProv) {
    var filaDestProv = hojaNombProv.getLastRow() + 1;
    hojaNombProv.getRange(filaDestProv, 1, nuevosProveedores.length, 1).setValues(nuevosProveedores);
  }

  var nuevasFilasPagos = [];
  for (var id in resumenCompra) {
    if (!facturasEnPagos[id] && resumenCompra[id].total > 0) {
      var info = resumenCompra[id];
      var totalRedondeado = Math.round(info.total * 100) / 100;
      nuevasFilasPagos.push([
        info.idOriginal || id,
        info.proveedor,
        totalRedondeado,
        0,
        totalRedondeado,
        "PENDIENTE",
        info.vencimiento,
        "",
        "",
        ""
      ]);
    }
  }

  if (nuevasFilasPagos.length > 0) {
    hojaPagos.getRange(ultimaFilaRealPagos + 1, 1, nuevasFilasPagos.length, 10).setValues(nuevasFilasPagos);
  }

  actualizarEstatusDias();
}

/**
 * Actualiza en una sola operación en bloque (setValues) los saldos, estatus y días restantes
 * de Pagos_proveedor, reduciendo el tiempo de ejecución en onOpen de ~20s a < 1s.
 */
function actualizarEstatusDias() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Pagos_proveedor");
  if (!hoja || hoja.getLastRow() < 2) return;

  var totalFilas = hoja.getLastRow();
  var datos = hoja.getRange(1, 1, totalFilas, 8).getValues();
  if (datos.length < 2) return;

  var hoy = new Date();
  hoy.setHours(0, 0, 0, 0);
  var tHoy = hoy.getTime();

  var bloqueEFGH = [];
  var huboCambios = false;

  for (var i = 1; i < datos.length; i++) {
    var fila = datos[i];
    var idFac = normalizarFacturaId_(fila[0]);
    var nomProv = fila[1] ? fila[1].toString().trim() : "";
    var totalCompra = parseMontoSeguro_(fila[2]);

    var colE_Orig = fila[4];
    var colF_Orig = fila[5];
    var colG_Orig = fila[6];
    var colH_Orig = fila[7];

    // Ignorar filas vacías al final (y limpiar residuos "PAGADA"/0 escritos por la versión anterior en filas en blanco)
    if (!idFac && !nomProv && totalCompra <= 0) {
      if (colE_Orig !== "" || colF_Orig !== "" || colH_Orig !== "") {
        bloqueEFGH.push(["", "", colG_Orig, ""]);
        huboCambios = true;
      } else {
        bloqueEFGH.push([colE_Orig, colF_Orig, colG_Orig, colH_Orig]);
      }
      continue;
    }

    var estActualNorm = normalizarClave_(colF_Orig);
    if (estActualNorm === "ANULADA") {
      bloqueEFGH.push([0, "ANULADA", colG_Orig, ""]);
      if (colE_Orig !== 0 || colF_Orig !== "ANULADA" || colH_Orig !== "") {
        huboCambios = true;
      }
      continue;
    }

    var abonado = parseMontoSeguro_(fila[3]);
    var saldo = parseMontoSeguro_(colE_Orig);
    var nuevoSaldo;
    var nuevoEstatus;
    var nuevosDias;

    if (saldo < 0.01) {
      nuevoSaldo = 0;
      nuevoEstatus = "PAGADA";
      nuevosDias = "";
    } else {
      nuevoSaldo = Math.round(saldo * 100) / 100;
      var fVenc = (colG_Orig instanceof Date) ? colG_Orig : new Date(colG_Orig);
      if (!isNaN(fVenc.getTime())) {
        var vencSinHora = new Date(fVenc.getFullYear(), fVenc.getMonth(), fVenc.getDate());
        nuevosDias = Math.ceil((vencSinHora.getTime() - tHoy) / 86400000);
      } else {
        nuevosDias = 0;
      }

      if (nuevosDias < 0) {
        nuevoEstatus = "VENCIDA";
      } else if (abonado > 0.01) {
        nuevoEstatus = "ABONADA";
      } else {
        nuevoEstatus = "PENDIENTE";
      }
    }

    if (colE_Orig !== nuevoSaldo || colF_Orig !== nuevoEstatus || colH_Orig !== nuevosDias) {
      huboCambios = true;
    }
    bloqueEFGH.push([nuevoSaldo, nuevoEstatus, colG_Orig, nuevosDias]);
  }

  if (huboCambios && bloqueEFGH.length > 0) {
    hoja.getRange(2, 5, bloqueEFGH.length, 4).setValues(bloqueEFGH);
  }
}

function registrarPagoProveedor(datosOrId, montoLegacy, metodoLegacy) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var payload = (datosOrId && typeof datosOrId === "object")
      ? datosOrId
      : {
          idFactura: datosOrId,
          montoPago: montoLegacy,
          origenFondo: metodoLegacy || "Banco",
          nota: ""
        };

    var idBuscado = normalizarFacturaId_(payload.idFactura);
    if (!idBuscado) {
      throw new Error("Identificador de factura no válido.");
    }

    var montoAbono = Math.round(parseMontoSeguro_(payload.montoPago) * 100) / 100;
    if (montoAbono <= 0) {
      throw new Error("El monto a abonar debe ser mayor a $0.00.");
    }

    var origenRaw = payload.origenFondo ? payload.origenFondo.toString().trim() : "Banco";
    var origenClave = normalizarClave_(origenRaw);
    var origenEstandar = "Banco";
    if (origenClave.indexOf("DOLARES") !== -1 || origenClave.indexOf("USD") !== -1) {
      origenEstandar = "Efectivo Dólares";
    } else if (origenClave.indexOf("BOLIVARES") !== -1 || origenClave === "EFECTIVO BS") {
      origenEstandar = "Efectivo Bolívares";
    }

    var notaExtra = payload.nota ? payload.nota.toString().trim() : "";

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = ss.getSheetByName("Pagos_proveedor");
    if (!hoja) throw new Error("No se encontró la hoja 'Pagos_proveedor'.");

    var datos = hoja.getDataRange().getValues();
    var filaObjetivo = -1;

    if (payload.fila && payload.fila >= 2 && payload.fila <= datos.length) {
      if (normalizarFacturaId_(datos[payload.fila - 1][0]) === idBuscado) {
        filaObjetivo = Number(payload.fila);
      }
    }

    if (filaObjetivo === -1) {
      for (var i = 1; i < datos.length; i++) {
        if (normalizarFacturaId_(datos[i][0]) === idBuscado) {
          filaObjetivo = i + 1;
          break;
        }
      }
    }

    if (filaObjetivo === -1) {
      throw new Error("Factura #" + idBuscado + " no encontrada en Pagos_proveedor.");
    }

    var filaActual = datos[filaObjetivo - 1];
    var totalFactura = Math.round(parseMontoSeguro_(filaActual[2]) * 100) / 100;
    var abonadoAnterior = Math.round(parseMontoSeguro_(filaActual[3]) * 100) / 100;
    var saldoCol = Math.round(parseMontoSeguro_(filaActual[4]) * 100) / 100;
    var saldoActual = Math.max(0, saldoCol > 0 ? saldoCol : Math.round((totalFactura - abonadoAnterior) * 100) / 100);
    var estatusActual = normalizarClave_(filaActual[5]);

    if (estatusActual === "PAGADA" || saldoActual <= 0.005) {
      throw new Error("La factura #" + idBuscado + " ya se encuentra totalmente pagada.");
    }

    if (montoAbono > saldoActual + 0.01) {
      throw new Error("El monto ($" + montoAbono.toFixed(2) + ") supera el saldo pendiente ($" + saldoActual.toFixed(2) + ").");
    }

    var abonoEfectivo = Math.min(montoAbono, saldoActual);
    var nuevoAbonado = Math.min(totalFactura > 0 ? totalFactura : (abonadoAnterior + abonoEfectivo), Math.round((abonadoAnterior + abonoEfectivo) * 100) / 100);
    var nuevoSaldo = Math.max(0, Math.round((saldoActual - abonoEfectivo) * 100) / 100);
    if (nuevoSaldo <= 0.009) nuevoSaldo = 0;

    var hoy = new Date();
    var hoySinHora = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
    var fechaVenc = (filaActual[6] instanceof Date) ? filaActual[6] : new Date(filaActual[6]);
    var dias = !isNaN(fechaVenc.getTime())
      ? Math.ceil((fechaVenc.getTime() - hoySinHora.getTime()) / (1000 * 60 * 60 * 24))
      : 0;

    var nuevoEstatus = nuevoSaldo === 0
      ? "PAGADA"
      : (dias < 0 ? "VENCIDA" : "ABONADA");

    var fechaStr = Utilities.formatDate(hoy, "GMT-4", "dd/MM/yyyy");
    var notaActual = filaActual[8] ? filaActual[8].toString().trim() : "";
    var lineaPago = "Pago: $" + abonoEfectivo.toFixed(2) + " [" + origenEstandar + "]" +
      (notaExtra ? " (" + notaExtra + ")" : "") + " el " + fechaStr;
    var nuevaNota = notaActual ? (notaActual + "\n" + lineaPago) : lineaPago;

    // Actualizar Cols D..F (Abonado, Saldo, Estatus) y Cols I..J (Observación y Origen Fondo)
    hoja.getRange(filaObjetivo, 4, 1, 3).setValues([[nuevoAbonado, nuevoSaldo, nuevoEstatus]]);
    hoja.getRange(filaObjetivo, 9, 1, 2).setValues([[nuevaNota, origenEstandar]]);

    return "✅ Pago de $" + abonoEfectivo.toFixed(2) + " registrado (" + origenEstandar + "). Saldo pendiente: $" + nuevoSaldo.toFixed(2);
  } finally {
    lock.releaseLock();
  }
}

function obtenerListaPagos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  sincronizarFacturasPagos();

  const hoja = ss.getSheetByName("Pagos_proveedor");
  if (!hoja || hoja.getLastRow() < 2) return [];
  const datos = hoja.getDataRange().getValues();
  const resultados = [];

  for (let i = 1; i < datos.length; i++) {
    const facId = normalizarFacturaId_(datos[i][0]);
    if (!facId && !datos[i][1]) continue;

    let fechaRaw = datos[i][6];
    let fechaISO = "";
    let fechaBonita = "";

    if (fechaRaw) {
      const fObj = (fechaRaw instanceof Date) ? fechaRaw : new Date(fechaRaw);
      if (!isNaN(fObj.getTime())) {
        fechaISO = Utilities.formatDate(fObj, "GMT-4", "yyyy-MM-dd");
        fechaBonita = Utilities.formatDate(fObj, "GMT-4", "dd/MM/yyyy");
      }
    }

    resultados.push({
      fila: i + 1,
      factura: facId || datos[i][0],
      proveedor: datos[i][1] ? datos[i][1].toString().trim() : "",
      total: Math.round(parseMontoSeguro_(datos[i][2]) * 100) / 100,
      abonado: Math.round(parseMontoSeguro_(datos[i][3]) * 100) / 100,
      saldo: Math.max(0, Math.round(parseMontoSeguro_(datos[i][4]) * 100) / 100),
      estatus: datos[i][5] ? datos[i][5].toString().trim().toUpperCase() : "PENDIENTE",
      vencimiento: fechaBonita,
      vencimientoISO: fechaISO,
      origenFondo: datos[i][9] ? datos[i][9].toString().trim() : "",
      observacion: datos[i][8] ? datos[i][8].toString().trim() : ""
    });
  }
  return resultados;
}

function mostrarModuloPagos() {
  var html = HtmlService.createHtmlOutputFromFile('PagosProveedores')
      .setTitle('Control de Pagos a Proveedores')
      .setWidth(1050)
      .setHeight(680);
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

function buscarRegistro(filtros) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Cobranza");
  if (!sheet || sheet.getLastRow() < 2) return null;

  var data = sheet.getDataRange().getValues();
  var resultados = [];

  var fNombre = normalizarClave_(filtros.nombre);
  var fFactura = normalizarFacturaId_(filtros.factura).toLowerCase();
  var fEstatus = normalizarClave_(filtros.estatus);
  var fFecha = filtros.fecha || "";

  for (var i = 1; i < data.length; i++) {
    var facNorm = normalizarFacturaId_(data[i][1]);
    if (!facNorm && !data[i][3]) continue;

    var facturaRow = facNorm.toLowerCase();
    var fechaRow = "";
    if (data[i][2]) {
      var dObj = (data[i][2] instanceof Date) ? data[i][2] : new Date(data[i][2]);
      if (!isNaN(dObj.getTime())) {
        fechaRow = Utilities.formatDate(dObj, "GMT-4", "yyyy-MM-dd");
      }
    }
    var clienteOriginal = data[i][3] ? data[i][3].toString().trim() : "";
    var clienteRow = normalizarClave_(clienteOriginal);
    var estatusOriginal = data[i][8] ? data[i][8].toString().trim().toUpperCase() : "PENDIENTE";
    var estatusRow = normalizarClave_(estatusOriginal);

    var totalNum = Math.round(parseMontoSeguro_(data[i][5]) * 100) / 100;
    var abonadoNum = Math.round(parseMontoSeguro_(data[i][6]) * 100) / 100;
    var saldoNum = Math.max(0, Math.round(parseMontoSeguro_(data[i][7]) * 100) / 100);

    var matchNombre = fNombre === "" || clienteRow.indexOf(fNombre) !== -1;
    var matchFactura = fFactura === "" || facturaRow.indexOf(fFactura) !== -1;
    var matchEstatus = fEstatus === "" || estatusRow === fEstatus;
    var matchFecha = fFecha === "" || fechaRow === fFecha;

    if (matchNombre && matchFactura && matchEstatus && matchFecha) {
      resultados.push({
        fila: i + 1,
        factura: facNorm || data[i][1],
        cliente: clienteOriginal,
        total: totalNum,
        abonado: abonadoNum,
        saldo: saldoNum,
        estatus: estatusOriginal
      });
    }
  }
  return resultados.length > 0 ? resultados : null;
}

function obtenerClientesUnicos() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Cobranza");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getDataRange().getValues();
  var clientes = [];

  for (var i = 1; i < data.length; i++) {
    if (data[i][3]) {
      var nom = data[i][3].toString().trim();
      if (nom) clientes.push(nom);
    }
  }
  return [...new Set(clientes)].sort(function(a, b) { return a.localeCompare(b); });
}

function mostrarInterfaz() {
  var html = HtmlService.createTemplateFromFile('Interfaz');
  html.listaClientes = obtenerClientesUnicos();
  
  var output = html.evaluate()
      .setWidth(700)
      .setHeight(600)
      .setTitle('Gestión de Pagos y Abonos');
  SpreadsheetApp.getUi().showModalDialog(output, 'Panel de Control de Cobranza');
}

/**
 * Sincroniza en una sola escritura en bloque (Cols I:J) las facturas pagadas hacia la hoja Ventas.
 */
function sincronizarPagosEnVentasBatch_(sheetVentas, listaFacturasPagadas) {
  if (!sheetVentas || !listaFacturasPagadas || listaFacturasPagadas.length === 0) return;

  var datosVentas = sheetVentas.getDataRange().getValues();
  if (datosVentas.length === 0) return;

  // Contar cuántos clientes distintos existen por # de factura en Ventas (protege correlativos antiguos repetidos como #19)
  var clientesPorFac = {};
  for (var k = 0; k < datosVentas.length; k++) {
    var fId = normalizarFacturaId_(datosVentas[k][0]);
    if (!fId) continue;
    var cNorm = normalizarClave_(datosVentas[k][2]);
    if (!clientesPorFac[fId]) clientesPorFac[fId] = {};
    clientesPorFac[fId][cNorm] = true;
  }

  var mapaPorPar = {};
  var mapaPorFacUnica = {};
  listaFacturasPagadas.forEach(function(item) {
    var f = normalizarFacturaId_(item.fac);
    var c = normalizarClave_(item.cli);
    if (!f) return;
    mapaPorPar[f + "||" + c] = item.metodo || "";
    if (!mapaPorFacUnica[f]) {
      mapaPorFacUnica[f] = { cli: c, metodo: item.metodo || "", multiple: false };
    } else if (mapaPorFacUnica[f].cli !== c) {
      mapaPorFacUnica[f].multiple = true;
    }
  });

  var rangoIJ = sheetVentas.getRange(1, 9, datosVentas.length, 2);
  var valoresIJ = rangoIJ.getValues();
  var huboCambios = false;

  for (var i = 0; i < datosVentas.length; i++) {
    var facFila = normalizarFacturaId_(datosVentas[i][0]);
    if (!facFila) continue;
    var estadoFila = normalizarClave_(valoresIJ[i][0]);
    if (estadoFila === "ANULADA") continue;

    var cliFila = normalizarClave_(datosVentas[i][2]);
    var par = facFila + "||" + cliFila;
    var metodoNuevo = null;

    if (Object.prototype.hasOwnProperty.call(mapaPorPar, par)) {
      metodoNuevo = mapaPorPar[par];
    } else if (
      mapaPorFacUnica[facFila] &&
      !mapaPorFacUnica[facFila].multiple &&
      Object.keys(clientesPorFac[facFila] || {}).length === 1
    ) {
      metodoNuevo = mapaPorFacUnica[facFila].metodo;
    }

    if (metodoNuevo !== null) {
      if (valoresIJ[i][0] !== "PAGADO") {
        valoresIJ[i][0] = "PAGADO";
        huboCambios = true;
      }
      if (metodoNuevo && valoresIJ[i][1] !== metodoNuevo) {
        valoresIJ[i][1] = metodoNuevo;
        huboCambios = true;
      }
    }
  }

  if (huboCambios) {
    rangoIJ.setValues(valoresIJ);
  }
}

function registrarPago(datos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetCobranza = ss.getSheetByName("Cobranza");
    var sheetVentas = ss.getSheetByName("Ventas");
    var fila = parseInt(datos.fila, 10);

    if (!sheetCobranza || isNaN(fila) || fila < 2 || fila > sheetCobranza.getLastRow()) {
      throw new Error("La fila seleccionada en Cobranza no es válida.");
    }

    var filaValores = sheetCobranza.getRange(fila, 1, 1, 11).getValues()[0];
    var numFactura = filaValores[1];
    var facId = normalizarFacturaId_(numFactura);
    var clienteFila = filaValores[3] ? filaValores[3].toString().trim() : "";

    if (datos.facturaNum && normalizarFacturaId_(datos.facturaNum) !== facId) {
      throw new Error("Los registros cambiaron. Por favor vuelva a filtrar antes de abonar.");
    }

    var estatusActual = normalizarClave_(filaValores[8]);
    if (estatusActual === "PAGADO" || estatusActual === "ANULADA") {
      throw new Error("La factura #" + facId + " ya figura como " + estatusActual + " y no admite nuevos abonos.");
    }

    var totalVenta = Math.round(parseMontoSeguro_(filaValores[5]) * 100) / 100;
    var abonoAnterior = Math.round(parseMontoSeguro_(filaValores[6]) * 100) / 100;
    var saldoCol = Math.round(parseMontoSeguro_(filaValores[7]) * 100) / 100;
    var saldoActual = Math.max(0, saldoCol > 0 ? saldoCol : Math.round((totalVenta - abonoAnterior) * 100) / 100);

    if (saldoActual <= 0.005) {
      throw new Error("La factura #" + facId + " ya no tiene saldo pendiente.");
    }

    var nuevoAbonoIngresado = Math.round(parseMontoSeguro_(datos.monto) * 100) / 100;
    if (nuevoAbonoIngresado <= 0) {
      throw new Error("El monto a abonar debe ser mayor a $0.00.");
    }
    if (nuevoAbonoIngresado > saldoActual + 0.01) {
      throw new Error("El abono ($" + nuevoAbonoIngresado.toFixed(2) + ") no puede superar el saldo pendiente ($" + saldoActual.toFixed(2) + ").");
    }

    var abonoAplicado = Math.min(nuevoAbonoIngresado, saldoActual);
    var totalAbonadoActualizado = Math.round((abonoAnterior + abonoAplicado) * 100) / 100;
    if (totalVenta > 0 && totalAbonadoActualizado > totalVenta) {
      totalAbonadoActualizado = totalVenta;
    }

    var nuevoSaldo = Math.max(0, Math.round((saldoActual - abonoAplicado) * 100) / 100);
    var nuevoEstatus = (nuevoSaldo <= 0.009) ? "PAGADO" : "PENDIENTE";
    if (nuevoEstatus === "PAGADO") nuevoSaldo = 0;

    var fechaPago = new Date();
    var metodoObs = datos.obs ? datos.obs.toString().trim() : "";

    // 1. Actualizar fila en Cobranza en una sola llamada
    sheetCobranza.getRange(fila, 7, 1, 5).setValues([[
      totalAbonadoActualizado,
      nuevoSaldo,
      nuevoEstatus,
      fechaPago,
      metodoObs
    ]]);

    // 2. Si se pagó completo, limpiar posibles filas gemelas duplicadas sin abonos y sincronizar Ventas en bloque
    if (nuevoEstatus === "PAGADO") {
      var todosCob = sheetCobranza.getDataRange().getValues();
      var cliNorm = normalizarClave_(clienteFila);
      for (var c = 1; c < todosCob.length; c++) {
        if ((c + 1) === fila) continue;
        if (
          normalizarFacturaId_(todosCob[c][1]) === facId &&
          normalizarClave_(todosCob[c][3]) === cliNorm &&
          Math.abs(parseMontoSeguro_(todosCob[c][5]) - totalVenta) < 0.05 &&
          parseMontoSeguro_(todosCob[c][6]) <= 0.01 &&
          parseMontoSeguro_(todosCob[c][7]) > 0.01 &&
          normalizarClave_(todosCob[c][8]) !== "ANULADA"
        ) {
          sheetCobranza.getRange(c + 1, 7, 1, 5).setValues([[
            0,
            0,
            "ANULADA",
            fechaPago,
            "Duplicado anulado automáticamente al pagar factura #" + facId
          ]]);
        }
      }

      sincronizarPagosEnVentasBatch_(sheetVentas, [{
        fac: facId,
        cli: clienteFila,
        metodo: metodoObs
      }]);
    }

    return "¡Pago registrado! Saldo restante: $" + nuevoSaldo.toFixed(2);
  } finally {
    lock.releaseLock();
  }
}

function obtenerNuevoCorrelativo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaSistema = ss.getSheetByName("Sistema");
  return hojaSistema.getRange("B1").getValue();
}

function procesarMultiplesPagos(listaPagos) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!listaPagos || !listaPagos.length) {
      throw new Error("No hay facturas válidas para procesar.");
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetCobranza = ss.getSheetByName("Cobranza");
    var sheetVentas = ss.getSheetByName("Ventas");
    var datosCob = sheetCobranza.getDataRange().getValues();
    var fecha = new Date();

    var facturasPagadasParaVentas = [];
    var paresPagadosEnEsteLote = {};
    var procesadas = 0;

    listaPagos.forEach(function(pago) {
      var fila = parseInt(pago.fila, 10);
      var montoSolicitado = Math.round(parseMontoSeguro_(pago.monto) * 100) / 100;
      if (isNaN(fila) || fila < 2 || fila > datosCob.length || montoSolicitado <= 0) return;

      var rowData = datosCob[fila - 1];
      var facId = normalizarFacturaId_(rowData[1]);
      var cliOriginal = rowData[3] ? rowData[3].toString().trim() : "";
      var cliNorm = normalizarClave_(cliOriginal);
      var estActual = normalizarClave_(rowData[8]);

      if (estActual === "PAGADO" || estActual === "ANULADA") return;

      var totalVenta = Math.round(parseMontoSeguro_(rowData[5]) * 100) / 100;
      var abonoAnterior = Math.round(parseMontoSeguro_(rowData[6]) * 100) / 100;
      var saldoCol = Math.round(parseMontoSeguro_(rowData[7]) * 100) / 100;
      var saldoActual = Math.max(0, saldoCol > 0 ? saldoCol : Math.round((totalVenta - abonoAnterior) * 100) / 100);

      if (saldoActual <= 0.005) return;

      // Si ya se pagó una fila idéntica (duplicado por doble clic antiguo) en este mismo lote, anular el duplicado sin cobrar doble
      var claveGemela = facId + "||" + cliNorm + "||" + totalVenta.toFixed(2);
      if (paresPagadosEnEsteLote[claveGemela] && abonoAnterior <= 0.01) {
        sheetCobranza.getRange(fila, 7, 1, 5).setValues([[
          0,
          0,
          "ANULADA",
          fecha,
          "Duplicado anulado automáticamente en pago en cascada"
        ]]);
        return;
      }

      var abonoAplicado = Math.min(montoSolicitado, saldoActual);
      var nuevoTotalAbonado = Math.round((abonoAnterior + abonoAplicado) * 100) / 100;
      if (totalVenta > 0 && nuevoTotalAbonado > totalVenta) {
        nuevoTotalAbonado = totalVenta;
      }

      var nuevoSaldo = Math.max(0, Math.round((saldoActual - abonoAplicado) * 100) / 100);
      var nuevoEstatus = (nuevoSaldo <= 0.009) ? "PAGADO" : "PENDIENTE";
      if (nuevoEstatus === "PAGADO") nuevoSaldo = 0;

      var metodoObs = pago.obs ? pago.obs.toString().trim() : "Pago en cascada";

      sheetCobranza.getRange(fila, 7, 1, 5).setValues([[
        nuevoTotalAbonado,
        nuevoSaldo,
        nuevoEstatus,
        fecha,
        metodoObs
      ]]);

      procesadas++;

      if (nuevoEstatus === "PAGADO") {
        paresPagadosEnEsteLote[claveGemela] = true;
        facturasPagadasParaVentas.push({
          fac: facId,
          cli: cliOriginal,
          metodo: metodoObs
        });
      }
    });

    if (facturasPagadasParaVentas.length > 0) {
      sincronizarPagosEnVentasBatch_(sheetVentas, facturasPagadasParaVentas);
    }

    return procesadas + " factura(s) procesada(s) correctamente.";
  } finally {
    lock.releaseLock();
  }
}

function actualizarReporteCaja() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return ui.alert("Operación en curso", "Otro proceso está actualizando el documento. Intente en unos segundos.", ui.ButtonSet.OK);
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaVentas = ss.getSheetByName("Ventas");
    const hojaPagos = ss.getSheetByName("Pagos_proveedor");
    const hojaCobranza = ss.getSheetByName("Cobranza");
    const hojaGastos = ss.getSheetByName("Gastos");
    const hojaReporte = ss.getSheetByName("Reporte");
    const hojaSistema = ss.getSheetByName("Sistema");

    if (!hojaVentas || !hojaPagos || !hojaReporte || !hojaCobranza || !hojaSistema) {
      return ui.alert("Error: Faltan hojas base (Ventas, Pagos_proveedor, Cobranza, Sistema o Reporte).");
    }

    const tasa = parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1;
    const hojaVentasHist = ss.getSheetByName("Ventas_Historico");
    const datosVentasHist = (hojaVentasHist && hojaVentasHist.getLastRow() > 1)
      ? hojaVentasHist.getRange(2, 1, hojaVentasHist.getLastRow() - 1, 11).getValues()
      : [];
    const datosVentasAct = hojaVentas.getDataRange().getValues();
    const datosVentas = datosVentasHist.length > 0 ? datosVentasHist.concat(datosVentasAct) : datosVentasAct;
    const datosPagos = hojaPagos.getDataRange().getValues();
    const datosCobranza = hojaCobranza.getDataRange().getValues();
    let datosGastos = (hojaGastos && hojaGastos.getLastRow() > 0) ? hojaGastos.getDataRange().getValues() : [];

    // 0. Verificación preventiva en Gastos: detectar montos antiguos en Bs cargados como USD (ej. 1200 en AGUA POTABLE / EFECTIVO Bs)
    if (hojaGastos && datosGastos.length > 1) {
      if (!datosGastos[0][0] || datosGastos[0][0].toString().trim() === "") {
        hojaGastos.getRange(1, 1).setValue("FECHA");
      }

      const sospechososBs = [];
      for (let g = 1; g < datosGastos.length; g++) {
        const montoG = parseMontoSeguro_(datosGastos[g][2]);
        const pagoG = normalizarClave_(datosGastos[g][3]);
        const obsG = datosGastos[g][4] ? datosGastos[g][4].toString() : "";
        if (
          montoG >= 500 &&
          (pagoG.indexOf("BOLIVARES") !== -1 || pagoG === "EFECTIVO BS") &&
          obsG.indexOf("[Pago en Bs") === -1 &&
          obsG.indexOf("[Convertido de Bs") === -1
        ) {
          sospechososBs.push({ idx: g, tipo: datosGastos[g][1], monto: montoG, obs: obsG });
        }
      }

      if (sospechososBs.length > 0) {
        const ejTexto = sospechososBs.map(function(s) { return s.tipo + ": " + s.monto; }).join(", ");
        const respG = ui.alert(
          "Montos en Bolívares detectados en Gastos",
          "Se detectaron " + sospechososBs.length + " registro(s) en la hoja Gastos con pago en Efectivo Bs y monto >= 500 en la columna MONTO ($) (" + ejTexto + ").\n\n" +
          "¿Fueron ingresados originalmente en Bolívares y desea convertirlos ahora a USD (usando tasa " + tasa + " Bs/$) para que no descuenten miles de dólares por error?",
          ui.ButtonSet.YES_NO
        );
        if (respG === ui.Button.YES) {
          sospechososBs.forEach(function(s) {
            const usdConv = Math.round((s.monto / tasa) * 100) / 100;
            const nuevaObs = "[Convertido de Bs. " + s.monto.toFixed(2) + " @ Tasa " + tasa + "]" + (s.obs ? " " + s.obs : "");
            hojaGastos.getRange(s.idx + 1, 3).setValue(usdConv);
            hojaGastos.getRange(s.idx + 1, 5).setValue(nuevaObs);
            datosGastos[s.idx][2] = usdConv;
            datosGastos[s.idx][4] = nuevaObs;
          });
        }
      }
    }

    // Acumuladores unificados en USD ($) para evitar errores de escala entre Bs y USD
    const saldosUsd = { usdEfec: 0, bsEfec: 0, banco: 0 };

    const clasificarIngresoUsd_ = function(montoUsd, metodoTexto, desgloseMixto) {
      if (montoUsd <= 0) return;
      const m = normalizarClave_(metodoTexto);

      if (m.indexOf("MIXTO") !== -1) {
        if (desgloseMixto && desgloseMixto.indexOf("USD:") !== -1) {
          const u = extraerMonto(desgloseMixto, "USD:");
          const eb = extraerMonto(desgloseMixto, "EfecBs:") / tasa;
          const pt = extraerMonto(desgloseMixto, "Punto:") / tasa;
          const pm = extraerMonto(desgloseMixto, "PM:") / tasa;
          const sumaMix = u + eb + pt + pm;
          if (sumaMix > 0) {
            // Ajustar proporcionalmente si no excede o si hubo redondeo de tasa
            const factor = (sumaMix > montoUsd + 0.05) ? (montoUsd / sumaMix) : 1;
            saldosUsd.usdEfec += (u * factor);
            saldosUsd.bsEfec += (eb * factor);
            saldosUsd.banco += ((pt + pm) * factor);
            return;
          }
        }
        saldosUsd.banco += montoUsd;
        return;
      }

      if (m.indexOf("DOLARES") !== -1 || m === "EFECTIVO $" || m.indexOf("USD") !== -1) {
        saldosUsd.usdEfec += montoUsd;
      } else if (m.indexOf("BOLIVARES") !== -1 || m === "EFECTIVO BS") {
        saldosUsd.bsEfec += montoUsd;
      } else {
        // Pago Móvil, Punto de Venta, Transferencia, Banco, etc.
        saldosUsd.banco += montoUsd;
      }
    };

    // --- 1. INDEXAR VENTAS POR FACTURA Y CLIENTE (desde fila 0 porque Ventas no tiene encabezado) ---
    const facturasVentas = {};
    const facturasVentasPorIdSolo = {};

    for (let i = 0; i < datosVentas.length; i++) {
      const fila = datosVentas[i];
      const facId = normalizarFacturaId_(fila[0]);
      if (facId.toUpperCase() === "FACTURA" || facId.toUpperCase() === "# FACTURA") continue;
      if (!fila[1] && !fila[2] && !facId) continue;

      const estado = normalizarClave_(fila[8]);
      if (estado === "ANULADA") continue;

      const cliNorm = normalizarClave_(fila[2]);
      const claveFactura = (facId || ("FILA_" + i)) + "||" + cliNorm;
      const montoLinea = parseMontoSeguro_(fila[7]);

      if (!facturasVentas[claveFactura]) {
        facturasVentas[claveFactura] = {
          fac: facId,
          cli: cliNorm,
          estado: estado,
          metodo: fila[9] ? fila[9].toString().trim() : "",
          obsMixto: fila[10] ? fila[10].toString().trim() : "",
          totalPagadoUsd: 0
        };
      }
      if (estado === "PAGADO") {
        facturasVentas[claveFactura].totalPagadoUsd += montoLinea;
        if (!facturasVentas[claveFactura].obsMixto && fila[10]) {
          facturasVentas[claveFactura].obsMixto = fila[10].toString().trim();
        }
      }
      if (facId) {
        if (!facturasVentasPorIdSolo[facId]) facturasVentasPorIdSolo[facId] = [];
        if (facturasVentasPorIdSolo[facId].indexOf(claveFactura) === -1) {
          facturasVentasPorIdSolo[facId].push(claveFactura);
        }
      }
    }

    // --- 2. PROCESAR COBRANZA (ÚNICA FUENTE PARA FACTURAS QUE NACIERON A CRÉDITO, SIN DOBLE CONTEO NI SOBRE-ABONOS) ---
    const paresEnCobranza = {};
    const cobUnicos = {};

    for (let k = 1; k < datosCobranza.length; k++) {
      const estCob = normalizarClave_(datosCobranza[k][8]);
      if (estCob === "ANULADA") continue;

      const facCob = normalizarFacturaId_(datosCobranza[k][1]);
      const cliCob = normalizarClave_(datosCobranza[k][3]);
      if (!facCob && !cliCob) continue;

      const parCob = facCob + "||" + cliCob;
      paresEnCobranza[parCob] = true;
      // Si en Ventas esa factura pertenece a un único cliente, marcarla también para evitar doble conteo por diferencias menores de nombre
      if (facCob && facturasVentasPorIdSolo[facCob] && facturasVentasPorIdSolo[facCob].length === 1) {
        paresEnCobranza[facturasVentasPorIdSolo[facCob][0]] = true;
      }

      const totalVentaCob = parseMontoSeguro_(datosCobranza[k][5]);
      const abonadoRawCob = parseMontoSeguro_(datosCobranza[k][6]);
      // Topar en totalVentaCob para neutralizar los sobre-abonos históricos por doble/triple clic
      const abonadoRealUsd = (totalVentaCob > 0) ? Math.min(abonadoRawCob, totalVentaCob) : abonadoRawCob;
      const obsCob = datosCobranza[k][10] ? datosCobranza[k][10].toString().trim() : "";

      // Deduplicar posibles filas gemelas históricas de la misma (Factura + Cliente) quedándose con la de mayor abono válido
      if (!cobUnicos[parCob] || abonadoRealUsd > cobUnicos[parCob].abonado) {
        cobUnicos[parCob] = {
          fac: facCob,
          par: parCob,
          abonado: abonadoRealUsd,
          obs: obsCob
        };
      }
    }

    for (const pc in cobUnicos) {
      const regC = cobUnicos[pc];
      if (regC.abonado <= 0) continue;

      const obsNorm = normalizarClave_(regC.obs);
      if (obsNorm.indexOf("PAGO MIXTO") !== -1) {
        clasificarIngresoUsd_(regC.abonado, "MIXTO", regC.obs);
      } else if (
        obsNorm.indexOf("DOLARES") !== -1 ||
        obsNorm.indexOf("BOLIVARES") !== -1 ||
        obsNorm.indexOf("BANCO") !== -1 ||
        obsNorm.indexOf("PUNTO") !== -1 ||
        obsNorm.indexOf("PAGO MOVIL") !== -1
      ) {
        clasificarIngresoUsd_(regC.abonado, regC.obs, "");
      } else {
        // Respaldo (ej. "Pago en cascada global"): usar método sincronizado en Ventas o Banco por defecto
        const infoV = facturasVentas[regC.par];
        clasificarIngresoUsd_(regC.abonado, (infoV && infoV.metodo) ? infoV.metodo : "Banco", "");
      }
    }

    // --- 3. SUMAR VENTAS DIRECTAS DE CONTADO (EXCLUYENDO LAS GESTIONADAS EN COBRANZA) ---
    for (const cv in facturasVentas) {
      if (paresEnCobranza[cv]) continue;
      const fv = facturasVentas[cv];
      if (fv.totalPagadoUsd > 0) {
        clasificarIngresoUsd_(fv.totalPagadoUsd, fv.metodo, fv.obsMixto);
      }
    }

    // --- 4. RESTAR EGRESOS DE PAGOS A PROVEEDORES (EN USD) ---
    for (let j = 1; j < datosPagos.length; j++) {
      const estPago = normalizarClave_(datosPagos[j][5]);
      if (estPago === "ANULADA") continue;

      const montoPagadoUsd = parseMontoSeguro_(datosPagos[j][3]); // Col D: TOTAL ABONADO ($)
      if (montoPagadoUsd <= 0) continue;

      const origenRaw = (datosPagos[j][9] ? datosPagos[j][9].toString() : "") || (datosPagos[j][8] ? datosPagos[j][8].toString() : "");
      const origenNorm = normalizarClave_(origenRaw);

      if (origenNorm.indexOf("DOLARES") !== -1 || origenNorm.indexOf("USD") !== -1) {
        saldosUsd.usdEfec -= montoPagadoUsd;
      } else if (origenNorm.indexOf("BOLIVARES") !== -1 || origenNorm === "EFECTIVO BS") {
        saldosUsd.bsEfec -= montoPagadoUsd;
      } else if (
        origenNorm.indexOf("BANCO") !== -1 ||
        origenNorm.indexOf("TRANSFERENCIA") !== -1 ||
        origenNorm.indexOf("PAGO MOVIL") !== -1 ||
        origenNorm.indexOf("PUNTO") !== -1
      ) {
        saldosUsd.banco -= montoPagadoUsd;
      }
    }

    // --- 5. RESTAR EGRESOS OPERATIVOS DE LA HOJA GASTOS (EN USD) ---
    for (let g = 1; g < datosGastos.length; g++) {
      const montoGastoUsd = parseMontoSeguro_(datosGastos[g][2]); // Col C: MONTO ($)
      if (montoGastoUsd <= 0) continue;

      const tipoPagoGasto = normalizarClave_(datosGastos[g][3]); // Col D: TIPO DE PAGO
      if (tipoPagoGasto.indexOf("EFECTIVO $") !== -1 || tipoPagoGasto.indexOf("DOLARES") !== -1 || tipoPagoGasto.indexOf("USD") !== -1) {
        saldosUsd.usdEfec -= montoGastoUsd;
      } else if (tipoPagoGasto.indexOf("EFECTIVO BS") !== -1 || tipoPagoGasto.indexOf("BOLIVARES") !== -1) {
        saldosUsd.bsEfec -= montoGastoUsd;
      } else {
        // PAGO MOVIL, TRANSFERENCIA, PUNTO DE VENTA, BANCO
        saldosUsd.banco -= montoGastoUsd;
      }
    }

    // --- 6. ESCRIBIR SALDOS EN HOJA REPORTE EN BLOQUE Y ASEGURAR FÓRMULAS DE TOTAL ---
    const matrizReporte = [
      [Math.round(saldosUsd.usdEfec * tasa * 100) / 100, Math.round(saldosUsd.usdEfec * 100) / 100],
      [Math.round(saldosUsd.bsEfec * tasa * 100) / 100,  Math.round(saldosUsd.bsEfec * 100) / 100],
      [Math.round(saldosUsd.banco * tasa * 100) / 100,   Math.round(saldosUsd.banco * 100) / 100]
    ];

    hojaReporte.getRange("B2:C4").setValues(matrizReporte).setNumberFormat("#,##0.00");
    if (!hojaReporte.getRange("B5").getFormula()) {
      hojaReporte.getRange("B5").setFormula("=SUM(B2:B4)").setNumberFormat("#,##0.00");
    }
    if (!hojaReporte.getRange("C5").getFormula()) {
      hojaReporte.getRange("C5").setFormula("=SUM(C2:C4)").setNumberFormat("#,##0.00");
    }

    SpreadsheetApp.getActive().toast("Caja sincronizada con Ventas, Cobranza, Pagos a Proveedores y Gastos.", "Reporte Actualizado ✅", 5);
  } finally {
    lock.releaseLock();
  }
}

function extraerMonto(texto, prefijo) {
  if (!texto || texto.indexOf(prefijo) === -1) return 0;
  try {
    const resto = texto.split(prefijo)[1];
    const match = resto.match(/^\s*([0-9]+(?:[.,][0-9]+)?)/);
    if (!match) return 0;
    return parseMontoSeguro_(match[1]);
  } catch (e) {
    return 0;
  }
}

function obtenerResumenDeudores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Cobranza");
  if (!hoja || hoja.getLastRow() < 2) return [];
  const datos = hoja.getDataRange().getValues();
  
  let resumen = {};

  // Empezamos en i=1 para saltar el encabezado
  for (let i = 1; i < datos.length; i++) {
    let estatus = normalizarClave_(datos[i][8]);
    if (estatus === "PAGADO" || estatus === "ANULADA") continue;

    let saldo = Math.round(parseMontoSeguro_(datos[i][7]) * 100) / 100;
    if (saldo > 0.005) {
      let clienteOriginal = datos[i][3] ? datos[i][3].toString().trim() : "SIN NOMBRE";
      let clave = normalizarClave_(clienteOriginal);
      if (!resumen[clave]) {
        resumen[clave] = { nombre: clienteOriginal, totalDeuda: 0 };
      }
      resumen[clave].totalDeuda = Math.round((resumen[clave].totalDeuda + saldo) * 100) / 100;
    }
  }

  let listaOrdenada = Object.keys(resumen).map(function(k) { return resumen[k]; });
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
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = ss.getSheetByName("Cierre Caja");
    var hojaSistema = ss.getSheetByName("Sistema");

    var encabezadosIdeales = [[
      "FECHA",
      "HORA",
      "EFECTIVO BS",
      "EFECTIVO USD ($)",
      "PUNTO DE VENTA BS",
      "PAGO MOVIL / TRANSF. BS",
      "TASA (BS/$)",
      "TOTAL COMBINADO ($)"
    ]];

    if (!hoja) {
      hoja = ss.insertSheet("Cierre Caja");
      hoja.getRange(1, 1, 1, 8).setValues(encabezadosIdeales)
        .setFontWeight("bold")
        .setBackground("#5C230E")
        .setFontColor("white");
    } else {
      // Si la hoja aún tiene el encabezado viejo de 6 columnas (F1 = TOTAL COMBINADO), expandir a 8 columnas conservando datos previos
      var encActual = hoja.getRange(1, 1, 1, 8).getValues()[0];
      if (normalizarClave_(encActual[5]).indexOf("TOTAL") !== -1 && !encActual[7]) {
        var ultFila = hoja.getLastRow();
        if (ultFila >= 2) {
          var viejosTotales = hoja.getRange(2, 6, ultFila - 1, 1).getValues();
          var cerosPM = viejosTotales.map(function() { return [0]; });
          hoja.getRange(2, 8, ultFila - 1, 1).setValues(viejosTotales);
          hoja.getRange(2, 6, ultFila - 1, 1).setValues(cerosPM);
        }
        hoja.getRange(1, 1, 1, 8).setValues(encabezadosIdeales)
          .setFontWeight("bold")
          .setBackground("#5C230E")
          .setFontColor("white");
      }
    }

    var partesFecha = (datos.fechaManual || "").split("-");
    if (partesFecha.length !== 3) {
      throw new Error("Fecha de cierre inválida.");
    }
    var fechaObj = new Date(Number(partesFecha[0]), Number(partesFecha[1]) - 1, Number(partesFecha[2]));
    var horaActual = Utilities.formatDate(new Date(), "GMT-4", "HH:mm:ss");

    var tasaSistema = hojaSistema ? (parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1) : 1;
    var tasaAplicada = parseMontoSeguro_(datos.tasa) > 0 ? parseMontoSeguro_(datos.tasa) : tasaSistema;

    var efectivoBs = Math.max(0, Math.round(parseMontoSeguro_(datos.bs) * 100) / 100);
    var efectivoUsd = Math.max(0, Math.round(parseMontoSeguro_(datos.usd) * 100) / 100);
    var puntoBs = Math.max(0, Math.round(parseMontoSeguro_(datos.punto) * 100) / 100);
    var pagoMovilBs = Math.max(0, Math.round(parseMontoSeguro_(datos.pagoMovil) * 100) / 100);

    // Convertir montos en Bolívares a USD con la tasa del cierre antes de combinar con Efectivo USD
    var totalCombinadoUsd = Math.round((efectivoUsd + ((efectivoBs + puntoBs + pagoMovilBs) / tasaAplicada)) * 100) / 100;

    var filaNueva = [[
      fechaObj,
      horaActual,
      efectivoBs,
      efectivoUsd,
      puntoBs,
      pagoMovilBs,
      tasaAplicada,
      totalCombinadoUsd
    ]];

    hoja.getRange(hoja.getLastRow() + 1, 1, 1, 8).setValues(filaNueva);
    return "Éxito";
  } catch (e) {
    throw new Error("Error en servidor: " + (e && e.message ? e.message : e));
  } finally {
    lock.releaseLock();
  }
}

function buscarFacturasVentas(filtros) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Ventas");
  if (!hoja || hoja.getLastRow() < 1) return [];

  const datos = hoja.getDataRange().getValues();
  if (!datos || datos.length === 0) return [];

  const rawNum = ((filtros && filtros.num) || "").toString().replace(/^#\s*/, "").trim();
  const fNum = normalizarFacturaId_(rawNum).toLowerCase();
  const fCliente = normalizarClave_(filtros && filtros.cliente);
  const fFecha = (filtros && filtros.fecha) ? filtros.fecha.toString().trim() : "";
  const fEstatus = normalizarClave_(filtros && filtros.estatus);
  const modoUltimas = Boolean(filtros && filtros.ultimas);
  const limiteUltimas = Number((filtros && filtros.limite) || 30);

  // Modo rápido: últimas N facturas emitidas (recorre de abajo hacia arriba sin procesar las 19,000+ filas)
  if (modoUltimas && !fNum && !fCliente && !fFecha) {
    const mapaRecientes = {};
    const ordenClaves = [];

    for (let i = datos.length - 1; i >= 0; i--) {
      const fila = datos[i];
      const facNorm = normalizarFacturaId_(fila[0]);
      if (!facNorm || facNorm.toUpperCase() === "FACTURA" || facNorm.toUpperCase() === "# FACTURA") continue;

      const cliOrig = fila[2] ? fila[2].toString().trim() : "";
      const cliNorm = normalizarClave_(cliOrig);
      const parKey = facNorm + "||" + cliNorm;

      if (!mapaRecientes[parKey]) {
        // Si ya completamos limiteUltimas facturas distintas y todavía no habíamos abierto esta nueva clave,
        // solo cortamos cuando estemos seguros de haber cerrado las anteriores (correlativos contiguos)
        if (ordenClaves.length >= limiteUltimas + 5) {
          break;
        }
        const fObj = (fila[1] instanceof Date) ? fila[1] : new Date(fila[1]);
        const fechaValida = !isNaN(fObj.getTime());
        mapaRecientes[parKey] = {
          num: facNorm,
          fecha: fechaValida ? Utilities.formatDate(fObj, "GMT-4", "dd/MM/yyyy") : "",
          cliente: cliOrig,
          total: 0,
          itemsCount: 0,
          metodo: fila[9] ? fila[9].toString().trim() : "",
          tieneCredito: false,
          tienePagado: false,
          todasAnuladas: true,
          maxFilaIdx: i
        };
        ordenClaves.push(parKey);
      }

      const acc = mapaRecientes[parKey];
      acc.total += parseMontoSeguro_(fila[7]);
      acc.itemsCount++;
      if (!acc.metodo && fila[9]) acc.metodo = fila[9].toString().trim();

      const estLinea = normalizarClave_(fila[8]);
      if (estLinea !== "ANULADA") {
        acc.todasAnuladas = false;
        if (estLinea === "CREDITO") acc.tieneCredito = true;
        else acc.tienePagado = true;
      }
    }

    const salidaRecientes = [];
    for (let k = 0; k < ordenClaves.length; k++) {
      const item = mapaRecientes[ordenClaves[k]];
      const estatusFinal = item.todasAnuladas ? "ANULADA" : (item.tieneCredito ? "CREDITO" : "PAGADO");
      if (fEstatus && normalizarClave_(estatusFinal) !== fEstatus) continue;
      salidaRecientes.push({
        num: item.num,
        fecha: item.fecha,
        cliente: item.cliente,
        total: Math.round(item.total * 100) / 100,
        estatus: estatusFinal,
        metodo: item.metodo,
        itemsCount: item.itemsCount
      });
      if (salidaRecientes.length >= limiteUltimas) break;
    }
    return salidaRecientes;
  }

  // Si no se ingresó ningún filtro, evitar volcar miles de facturas al navegador
  if (!fNum && !fCliente && !fFecha && !fEstatus) {
    return [];
  }

  const mapaExacto = {};
  const mapaParcial = {};

  // Recorre desde i = 0 porque la hoja Ventas no tiene fila de encabezado
  for (let i = 0; i < datos.length; i++) {
    const fila = datos[i];
    const facNorm = normalizarFacturaId_(fila[0]);
    if (!facNorm || facNorm.toUpperCase() === "FACTURA" || facNorm.toUpperCase() === "# FACTURA") continue;

    const facLower = facNorm.toLowerCase();
    const esNumExacto = !fNum || (facLower === fNum);
    const esNumParcial = fNum && !esNumExacto && (facLower.indexOf(fNum) !== -1);
    if (!esNumExacto && !esNumParcial) continue;

    const cliOrig = fila[2] ? fila[2].toString().trim() : "";
    const cliNorm = normalizarClave_(cliOrig);
    if (fCliente && cliNorm.indexOf(fCliente) === -1) continue;

    const fObj = (fila[1] instanceof Date) ? fila[1] : new Date(fila[1]);
    const fechaValida = !isNaN(fObj.getTime());
    const fechaISO = fechaValida ? Utilities.formatDate(fObj, "GMT-4", "yyyy-MM-dd") : "";
    if (fFecha && fechaISO !== fFecha) continue;

    const destinoMapa = esNumExacto ? mapaExacto : mapaParcial;
    const parKey = facNorm + "||" + cliNorm;

    if (!destinoMapa[parKey]) {
      destinoMapa[parKey] = {
        num: facNorm,
        fecha: fechaValida ? Utilities.formatDate(fObj, "GMT-4", "dd/MM/yyyy") : "",
        cliente: cliOrig,
        total: 0,
        itemsCount: 0,
        metodo: fila[9] ? fila[9].toString().trim() : "",
        tieneCredito: false,
        tienePagado: false,
        todasAnuladas: true,
        maxFilaIdx: i
      };
    }

    const reg = destinoMapa[parKey];
    reg.total += parseMontoSeguro_(fila[7]);
    reg.itemsCount++;
    if (i > reg.maxFilaIdx) reg.maxFilaIdx = i;
    if (!reg.metodo && fila[9]) reg.metodo = fila[9].toString().trim();

    const estLinea = normalizarClave_(fila[8]);
    if (estLinea !== "ANULADA") {
      reg.todasAnuladas = false;
      if (estLinea === "CREDITO") reg.tieneCredito = true;
      else reg.tienePagado = true;
    }
  }

  // Priorizar coincidencia exacta de N° Factura; si no existe, usar coincidencias parciales
  const clavesExactas = Object.keys(mapaExacto);
  const mapaElegido = clavesExactas.length > 0 ? mapaExacto : mapaParcial;

  const lista = [];
  Object.keys(mapaElegido).forEach(function(k) {
    const item = mapaElegido[k];
    const estatusFinal = item.todasAnuladas ? "ANULADA" : (item.tieneCredito ? "CREDITO" : "PAGADO");
    if (fEstatus && normalizarClave_(estatusFinal) !== fEstatus) return;
    lista.push({
      num: item.num,
      fecha: item.fecha,
      cliente: item.cliente,
      total: Math.round(item.total * 100) / 100,
      estatus: estatusFinal,
      metodo: item.metodo,
      itemsCount: item.itemsCount,
      _orden: item.maxFilaIdx
    });
  });

  // Ordenar de más reciente a más antigua y limitar a 250 para mantener la tabla ágil
  lista.sort(function(a, b) { return b._orden - a._orden; });
  return lista.slice(0, 250).map(function(x) {
    delete x._orden;
    return x;
  });
}

function obtenerDetalleFactura(numFactura, cliente) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Ventas");
  const hojaCob = ss.getSheetByName("Cobranza");
  if (!hoja || hoja.getLastRow() < 1) {
    return { items: [], total: 0, metodo: "", obs: "", abonadoCobranza: 0, saldoCobranza: 0 };
  }

  const facId = normalizarFacturaId_((numFactura || "").toString().replace(/^#\s*/, ""));
  const cliNorm = normalizarClave_(cliente);
  const datos = hoja.getDataRange().getValues();

  let filasCoincidentes = [];
  const todasPorFac = [];

  for (let i = 0; i < datos.length; i++) {
    if (normalizarFacturaId_(datos[i][0]) !== facId) continue;
    todasPorFac.push(datos[i]);
    if (!cliNorm || normalizarClave_(datos[i][2]) === cliNorm) {
      filasCoincidentes.push(datos[i]);
    }
  }

  if (filasCoincidentes.length === 0 && todasPorFac.length > 0 && !cliNorm) {
    filasCoincidentes = todasPorFac;
  }

  let totalFactura = 0;
  let metodo = "";
  let obs = "";

  const items = filasCoincidentes.map(function(fila) {
    const cant = Math.round(parseMontoSeguro_(fila[5]) * 10000) / 10000;
    const precio = Math.round(parseMontoSeguro_(fila[6]) * 100) / 100;
    const subCol = parseMontoSeguro_(fila[7]);
    const subtotal = Math.round((subCol > 0 ? subCol : (cant * precio)) * 100) / 100;
    totalFactura += subtotal;
    if (!metodo && fila[9]) metodo = fila[9].toString().trim();
    if (!obs && fila[10]) obs = fila[10].toString().trim();

    return {
      producto: fila[4] ? fila[4].toString().trim() : "",
      cant: cant,
      precio: precio,
      subtotal: subtotal,
      estatus: fila[8] ? fila[8].toString().trim().toUpperCase() : ""
    };
  });

  // Consultar si existe registro o abonos previos en Cobranza
  let abonadoCobranza = 0;
  let saldoCobranza = 0;
  let estatusCobranza = "";
  if (hojaCob && hojaCob.getLastRow() > 1) {
    const datosCob = hojaCob.getDataRange().getValues();
    for (let c = 1; c < datosCob.length; c++) {
      if (normalizarFacturaId_(datosCob[c][1]) !== facId) continue;
      if (cliNorm && normalizarClave_(datosCob[c][3]) !== cliNorm) continue;
      const estC = normalizarClave_(datosCob[c][8]);
      if (estC === "ANULADA") {
        if (!estatusCobranza) estatusCobranza = "ANULADA";
        continue;
      }
      abonadoCobranza += parseMontoSeguro_(datosCob[c][6]);
      saldoCobranza += Math.max(0, parseMontoSeguro_(datosCob[c][7]));
      estatusCobranza = datosCob[c][8] ? datosCob[c][8].toString().trim().toUpperCase() : "PENDIENTE";
    }
  }

  return {
    items: items,
    total: Math.round(totalFactura * 100) / 100,
    metodo: metodo,
    obs: obs,
    abonadoCobranza: Math.round(abonadoCobranza * 100) / 100,
    saldoCobranza: Math.round(saldoCobranza * 100) / 100,
    estatusCobranza: estatusCobranza
  };
}

function ejecutarAnulacionIntegral(numFactura, cliente, motivo) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const facId = normalizarFacturaId_((numFactura || "").toString().replace(/^#\s*/, ""));
    if (!facId) {
      throw new Error("Número de factura inválido.");
    }

    const cliNorm = normalizarClave_(cliente);
    const motivoLimpio = (motivo || "").toString().trim();
    const fechaStr = Utilities.formatDate(new Date(), "GMT-4", "dd/MM/yyyy");
    const selloAnulacion = "[ANULADA " + fechaStr + (motivoLimpio ? ": " + motivoLimpio : "") + "]";

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaVentas = ss.getSheetByName("Ventas");
    const hojaProd = ss.getSheetByName("Productos");
    const hojaCob = ss.getSheetByName("Cobranza");

    if (!hojaVentas || !hojaProd) {
      throw new Error("No se encontraron las hojas 'Ventas' o 'Productos'.");
    }

    const datosVentas = hojaVentas.getDataRange().getValues();
    const indicesFactura = [];
    const clientesDetectados = {};

    // 1. Localizar todas las líneas de la factura desde i = 0 (Ventas no tiene encabezado)
    for (let i = 0; i < datosVentas.length; i++) {
      if (normalizarFacturaId_(datosVentas[i][0]) !== facId) continue;
      const cFilaOrig = datosVentas[i][2] ? datosVentas[i][2].toString().trim() : "";
      const cFilaNorm = normalizarClave_(cFilaOrig);
      clientesDetectados[cFilaNorm] = cFilaOrig;

      if (!cliNorm || cFilaNorm === cliNorm) {
        indicesFactura.push(i);
      }
    }

    if (!cliNorm && Object.keys(clientesDetectados).length > 1) {
      throw new Error("Existen múltiples clientes históricos con el correlativo #" + facId + ". Seleccione la fila específica del cliente.");
    }

    if (indicesFactura.length === 0) {
      throw new Error("No se encontró la factura #" + facId + " en la hoja Ventas.");
    }

    // Verificar si ya está completamente anulada y acumular cantidades a revertir por producto en memoria
    const cantPorProducto = {};
    let lineasActivas = 0;
    let totalUnidadesRevertidas = 0;
    let minIdx = indicesFactura[0];
    let maxIdx = indicesFactura[0];
    let clienteResuelto = cliente ? cliente.toString().trim() : "";

    indicesFactura.forEach(function(idx) {
      if (idx < minIdx) minIdx = idx;
      if (idx > maxIdx) maxIdx = idx;
      if (!clienteResuelto && datosVentas[idx][2]) {
        clienteResuelto = datosVentas[idx][2].toString().trim();
      }

      const estActual = normalizarClave_(datosVentas[idx][8]);
      if (estActual !== "ANULADA") {
        lineasActivas++;
        const nomProdOrig = datosVentas[idx][4] ? datosVentas[idx][4].toString().trim() : "";
        const claveProd = normalizarClave_(nomProdOrig);
        const cant = parseMontoSeguro_(datosVentas[idx][5]);

        if (claveProd && cant > 0) {
          if (!cantPorProducto[claveProd]) {
            cantPorProducto[claveProd] = { nombre: nomProdOrig, cantidad: 0 };
          }
          cantPorProducto[claveProd].cantidad = Math.round((cantPorProducto[claveProd].cantidad + cant) * 10000) / 10000;
          totalUnidadesRevertidas = Math.round((totalUnidadesRevertidas + cant) * 10000) / 10000;
        }
      }
    });

    if (lineasActivas === 0) {
      throw new Error("La factura #" + facId + " ya se encuentra anulada.");
    }

    // Actualizar Ventas en un solo bloque sobre el rango [minIdx..maxIdx], Columnas I..K (9..11)
    const numFilasBloque = maxIdx - minIdx + 1;
    const rangoIJK = hojaVentas.getRange(minIdx + 1, 9, numFilasBloque, 3);
    const valoresIJK = rangoIJK.getValues();

    indicesFactura.forEach(function(idx) {
      const offset = idx - minIdx;
      valoresIJK[offset][0] = "ANULADA"; // Col I: Estado
      const obsAnt = valoresIJK[offset][2] ? valoresIJK[offset][2].toString().trim() : "";
      if (obsAnt.indexOf("[ANULADA") === -1) {
        valoresIJK[offset][2] = obsAnt ? (obsAnt + " " + selloAnulacion) : selloAnulacion;
      }
    });
    rangoIJK.setValues(valoresIJK);

    // 2. Revertir Stock en Productos en memoria y escribir SOLO Columna D (Stock) sin tocar fórmulas de precios
    const clavesProdARevertir = Object.keys(cantPorProducto);
    let productosActualizados = 0;
    const productosNoEncontrados = [];

    if (clavesProdARevertir.length > 0 && hojaProd.getLastRow() >= 2) {
      const numFilasProd = hojaProd.getLastRow() - 1;
      const colDescripciones = hojaProd.getRange(2, 2, numFilasProd, 1).getValues();
      const colStocks = hojaProd.getRange(2, 4, numFilasProd, 1).getValues();
      const mapaFilaPorProd = {};

      for (let j = 0; j < numFilasProd; j++) {
        const descClave = normalizarClave_(colDescripciones[j][0]);
        if (descClave && mapaFilaPorProd[descClave] === undefined) {
          mapaFilaPorProd[descClave] = j;
        }
      }

      let huboCambioStock = false;
      clavesProdARevertir.forEach(function(cp) {
        const infoItem = cantPorProducto[cp];
        const idxProd = mapaFilaPorProd[cp];
        if (idxProd !== undefined) {
          const stockActual = parseMontoSeguro_(colStocks[idxProd][0]);
          colStocks[idxProd][0] = Math.round((stockActual + infoItem.cantidad) * 10000) / 10000;
          productosActualizados++;
          huboCambioStock = true;
        } else {
          productosNoEncontrados.push(infoItem.nombre + " (+" + infoItem.cantidad + ")");
        }
      });

      if (huboCambioStock) {
        hojaProd.getRange(2, 4, numFilasProd, 1).setValues(colStocks);
      }
    }

    // 3. Limpiar Deuda en Cobranza (si existe registro para esa factura y cliente)
    let registrosCobAnulados = 0;
    if (hojaCob && hojaCob.getLastRow() >= 2) {
      const datosCob = hojaCob.getDataRange().getValues();
      const cliEfectivoNorm = cliNorm || normalizarClave_(clienteResuelto);

      for (let k = 1; k < datosCob.length; k++) {
        if (normalizarFacturaId_(datosCob[k][1]) !== facId) continue;
        if (cliEfectivoNorm && normalizarClave_(datosCob[k][3]) !== cliEfectivoNorm) continue;

        const obsCobAnt = datosCob[k][10] ? datosCob[k][10].toString().trim() : "";
        const nuevaObsCob = (obsCobAnt.indexOf("[ANULADA") === -1)
          ? (obsCobAnt ? (obsCobAnt + " | " + selloAnulacion) : selloAnulacion)
          : obsCobAnt;

        hojaCob.getRange(k + 1, 8, 1, 2).setValues([[0, "ANULADA"]]);
        hojaCob.getRange(k + 1, 11).setValue(nuevaObsCob);
        registrosCobAnulados++;
      }
    }

    SpreadsheetApp.flush();

    let msg = "✅ Factura #" + facId + (clienteResuelto ? " (" + clienteResuelto + ")" : "") +
      " anulada. Se restauraron " + totalUnidadesRevertidas + " unidad(es) en " + productosActualizados + " producto(s).";
    if (registrosCobAnulados > 0) {
      msg += " Deuda cancelada en Cobranza.";
    }
    if (productosNoEncontrados.length > 0) {
      msg += "\nNota: No se encontró coincidencia exacta en Productos para: " + productosNoEncontrados.join(", ") + ".";
    }
    return msg;
  } catch (e) {
    throw new Error("Error en anulación: " + (e && e.message ? e.message : e));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Obtiene la lista limpia y sin duplicados de nombres de la hoja 'Clientes' columna B
 */
function obtenerListaClientes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Clientes");
  if (!hoja || hoja.getLastRow() < 2) return [];

  const datos = hoja.getRange(2, 2, hoja.getLastRow() - 1, 1).getValues();
  const vistos = {};
  const listaLimpia = [];

  for (let i = 0; i < datos.length; i++) {
    const nombre = datos[i][0] ? datos[i][0].toString().trim() : "";
    const clave = normalizarClave_(nombre);
    if (nombre && !vistos[clave]) {
      vistos[clave] = true;
      listaLimpia.push(nombre);
    }
  }

  return listaLimpia.sort(function(a, b) { return a.localeCompare(b); });
}

/**
 * Obtiene todos los productos y genera el resumen para los KPIs
 * Mapeo:
 * A:CATEGORIA, B:DESCRIPCION, C:PRECIO UNIT, D:STOCK, E:COSTO UNIT,
 * F:% GANANCIA, G:Bs, H:PROVEEDOR, I:MAXIMO, J:MINIMO, K:UNID
 */
function obtenerDatosInventario() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("Productos");
  if (!hoja) throw new Error("No se encontró la hoja 'Productos'");

  const hojaSistema = ss.getSheetByName("Sistema");
  const tasaDia = hojaSistema ? (parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1) : 1;

  const rango = hoja.getDataRange();
  const datos = rango.getValues();
  const formulas = rango.getFormulas();

  const productos = [];
  const resumen = {
    criticos: 0,
    negativos: 0,
    sobrestock: 0,
    nuevos: 0,
    sinFormula: 0,
    valorTotal: 0
  };

  // Empezamos en i=1 para saltar el encabezado
  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];
    const fFila = formulas[i] || [];
    const descripcion = fila[1] ? fila[1].toString().trim() : "";
    if (!descripcion) continue;

    const categoria = fila[0] ? fila[0].toString().trim() : "SIN CATEGORÍA";
    const precio = Math.round(parseMontoSeguro_(fila[2]) * 100) / 100;
    const stock = Math.round(parseMontoSeguro_(fila[3]) * 10000) / 10000;
    const costo = Math.round(parseMontoSeguro_(fila[4]) * 10000) / 10000;
    const gananciaDec = parseMontoSeguro_(fila[5]);
    const gananciaPct = Math.round((gananciaDec * 100) * 100) / 100;
    const precioBs = Math.round(parseMontoSeguro_(fila[6]) * 100) / 100;
    const proveedores = fila[7] ? fila[7].toString().trim() : "";
    const max = parseMontoSeguro_(fila[8]);
    const min = parseMontoSeguro_(fila[9]);
    const unit = fila[10] ? fila[10].toString().trim() : "UNID";

    const tieneFormulaC = Boolean(fFila[2] && fFila[2] !== "");
    const tieneFormulaG = Boolean(fFila[6] && fFila[6] !== "");

    const p = {
      fila: i + 1,
      categoria: categoria,
      descripcion: descripcion,
      precio: precio,
      stock: stock,
      costo: costo,
      ganancia: gananciaDec,
      gananciaPct: gananciaPct,
      precioBs: precioBs,
      proveedores: proveedores,
      max: max,
      min: min,
      unit: unit,
      tieneFormulaC: tieneFormulaC,
      tieneFormulaG: tieneFormulaG
    };

    if (p.stock < 0) resumen.negativos++;
    if ((p.min > 0 && p.stock <= p.min) || p.stock < 0) resumen.criticos++;
    if (p.max > 0 && p.stock >= p.max) resumen.sobrestock++;
    if (normalizarClave_(p.categoria) === "NUEVO") resumen.nuevos++;
    if (!tieneFormulaC || !tieneFormulaG) resumen.sinFormula++;

    // Valorización sobre stock físico positivo para que stocks negativos por ajustar no resten valor
    if (p.stock > 0 && p.costo > 0) {
      resumen.valorTotal += (p.stock * p.costo);
    }

    productos.push(p);
  }

  return {
    productos: productos,
    resumen: resumen,
    tasaDia: tasaDia
  };
}

/**
 * Obtiene las categorías únicas de 'Productos' y todos los proveedores de 'Nomb_Proveedores' (desde A1)
 */
function obtenerListasFiltros() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Obtener Categorías Únicas de la hoja Productos (Columna A)
  const hojaProd = ss.getSheetByName("Productos");
  let categorias = [];
  if (hojaProd && hojaProd.getLastRow() > 1) {
    const datosCat = hojaProd.getRange(2, 1, hojaProd.getLastRow() - 1, 1).getValues();
    const mapaCat = {};
    datosCat.forEach(function(r) {
      const c = r[0] ? r[0].toString().trim() : "";
      const clave = normalizarClave_(c);
      if (c && !mapaCat[clave]) {
        mapaCat[clave] = c;
      }
    });
    categorias = Object.keys(mapaCat).map(function(k) { return mapaCat[k]; }).sort(function(a, b) {
      return a.localeCompare(b);
    });
  }

  // 2. Obtener Proveedores usando obtenerListaProveedores() (incluye fila 1 "Aceite de coco" y elimina duplicados)
  const proveedores = obtenerListaProveedores();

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
      .setWidth(1350)
      .setHeight(820)
      .setTitle('Gestión de Inventario Ikigai Foods');
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

/**
 * Actualiza un producto en la hoja Productos preservando/restaurando fórmulas de precio en USD (Col C) y Bs (Col G).
 * Recibe gananciaPct en escala 0..100 (ej. 40 -> guarda 0.40 en Col F).
 */
function actualizarProductoServidor(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!datos || !datos.descripcion) {
      throw new Error("Datos de producto incompletos.");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = ss.getSheetByName("Productos");
    if (!hoja) throw new Error("No se encontró la hoja 'Productos'.");

    const hojaSistema = ss.getSheetByName("Sistema");
    const tasaDia = hojaSistema ? (parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1) : 1;

    const descBuscada = normalizarClave_(datos.descripcion);
    let filaObjetivo = -1;

    // Verificar primero la fila exacta enviada si coincide en descripción
    if (datos.fila && datos.fila >= 2 && datos.fila <= hoja.getLastRow()) {
      const descEnFila = hoja.getRange(datos.fila, 2).getValue();
      if (normalizarClave_(descEnFila) === descBuscada) {
        filaObjetivo = Number(datos.fila);
      }
    }

    // Respaldo por búsqueda completa en Columna B
    if (filaObjetivo === -1) {
      const tableData = hoja.getRange(2, 2, Math.max(1, hoja.getLastRow() - 1), 1).getValues();
      for (let i = 0; i < tableData.length; i++) {
        if (normalizarClave_(tableData[i][0]) === descBuscada) {
          filaObjetivo = i + 2;
          break;
        }
      }
    }

    if (filaObjetivo === -1) {
      throw new Error("No se encontró el producto '" + datos.descripcion + "' en la hoja Productos.");
    }

    const nuevaCategoria = (datos.categoria && datos.categoria.toString().trim() !== "")
      ? datos.categoria.toString().trim().toUpperCase()
      : "SIN CATEGORÍA";
    const nuevoStock = Math.round(parseMontoSeguro_(datos.stock) * 10000) / 10000;
    const nuevoCosto = Math.max(0, Math.round(parseMontoSeguro_(datos.costo) * 10000) / 10000);

    // Convertir porcentaje humano (ej. 40%) a decimal de hoja (0.40)
    let gananciaDec = 0;
    if (datos.gananciaPct !== undefined && datos.gananciaPct !== null && datos.gananciaPct !== "") {
      gananciaDec = Math.round((parseMontoSeguro_(datos.gananciaPct) / 100) * 1000000) / 1000000;
    } else if (datos.ganancia !== undefined) {
      gananciaDec = parseMontoSeguro_(datos.ganancia);
    }

    const tieneMax = datos.max !== undefined && datos.max !== null && datos.max !== "";
    const tieneMin = datos.min !== undefined && datos.min !== null && datos.min !== "";
    const nuevoMax = tieneMax ? Math.max(0, parseMontoSeguro_(datos.max)) : "";
    const nuevoMin = tieneMin ? Math.max(0, parseMontoSeguro_(datos.min)) : "";

    // 1. Actualizar Categoría (Col A), Stock/Costo/%Ganancia (Cols D..F) y Máx/Mín (Cols I..J)
    hoja.getRange(filaObjetivo, 1).setValue(nuevaCategoria);
    hoja.getRange(filaObjetivo, 4, 1, 3).setValues([[nuevoStock, nuevoCosto, gananciaDec]]);
    hoja.getRange(filaObjetivo, 9, 1, 2).setValues([[nuevoMax, nuevoMin]]);

    // 2. Asegurar fórmulas intactas en Col C (Precio USD) y Col G (Precio Bs)
    const celdaC = hoja.getRange(filaObjetivo, 3);
    const celdaG = hoja.getRange(filaObjetivo, 7);
    if (nuevoCosto > 0 && celdaC.getFormula() === "") {
      celdaC.setFormula("=E" + filaObjetivo + "*(1+F" + filaObjetivo + ")");
    }
    if (celdaG.getFormula() === "") {
      celdaG.setFormula("=C" + filaObjetivo + "*Sistema!$B$2");
    }

    SpreadsheetApp.flush();

    // Leer fila actualizada para devolver valores recalculados al instante sin recargar toda la tabla
    const filaAct = hoja.getRange(filaObjetivo, 1, 1, 11).getValues()[0];
    const formAct = hoja.getRange(filaObjetivo, 1, 1, 11).getFormulas()[0];

    return {
      mensaje: "✅ Producto '" + filaAct[1] + "' actualizado correctamente.",
      producto: {
        fila: filaObjetivo,
        categoria: filaAct[0] ? filaAct[0].toString().trim() : nuevaCategoria,
        descripcion: filaAct[1] ? filaAct[1].toString().trim() : datos.descripcion,
        precio: Math.round(parseMontoSeguro_(filaAct[2]) * 100) / 100,
        stock: Math.round(parseMontoSeguro_(filaAct[3]) * 10000) / 10000,
        costo: Math.round(parseMontoSeguro_(filaAct[4]) * 10000) / 10000,
        ganancia: parseMontoSeguro_(filaAct[5]),
        gananciaPct: Math.round((parseMontoSeguro_(filaAct[5]) * 100) * 100) / 100,
        precioBs: Math.round((parseMontoSeguro_(filaAct[6]) || (parseMontoSeguro_(filaAct[2]) * tasaDia)) * 100) / 100,
        proveedores: filaAct[7] ? filaAct[7].toString().trim() : "",
        max: parseMontoSeguro_(filaAct[8]),
        min: parseMontoSeguro_(filaAct[9]),
        unit: filaAct[10] ? filaAct[10].toString().trim() : "UNID",
        tieneFormulaC: Boolean(formAct[2]),
        tieneFormulaG: Boolean(formAct[6])
      }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Restaura en lote las fórmulas faltantes en la hoja Productos:
 * - Columna G (Bs): =C{fila}*Sistema!$B$2 en todos los productos sin fórmula en Bs (~396 filas).
 * - Columna C (Precio USD): =E{fila}*(1+F{fila}) en productos sin fórmula que tengan Costo > 0,
 *   protegiendo aquellos con Costo = 0 y Precio > 0 para no bajar su precio de venta a $0.00.
 * - Completa el encabezado A1 = "CATEGORIA" si está vacío.
 */
function repararFormulasProductos() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("Operación en curso", "Otro proceso está modificando el documento. Intente de nuevo en unos segundos.", ui.ButtonSet.OK);
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = ss.getSheetByName("Productos");
    if (!hoja || hoja.getLastRow() < 2) {
      ui.alert("Aviso", "La hoja 'Productos' no existe o no contiene registros.", ui.ButtonSet.OK);
      return;
    }

    const totalFilas = hoja.getLastRow();
    const rangoDatos = hoja.getRange(1, 1, totalFilas, 11);
    const valores = rangoDatos.getValues();
    const formulas = rangoDatos.getFormulas();

    let faltanColG = 0;
    let faltanColCReparables = 0;
    const omitidosCostoCero = [];
    const cambiosPrecioC = [];

    for (let i = 1; i < totalFilas; i++) {
      const desc = valores[i][1] ? valores[i][1].toString().trim() : "";
      if (!desc) continue;

      const filaHoja = i + 1;
      const formC = formulas[i][2];
      const formG = formulas[i][6];
      const precioActual = parseMontoSeguro_(valores[i][2]);
      const costoActual = parseMontoSeguro_(valores[i][4]);
      const margenActual = parseMontoSeguro_(valores[i][5]);

      if (!formG) {
        faltanColG++;
      }

      if (!formC) {
        if (costoActual > 0) {
          faltanColCReparables++;
          const precioConFormula = Math.round((costoActual * (1 + margenActual)) * 100) / 100;
          if (Math.abs(precioConFormula - precioActual) > 0.02) {
            cambiosPrecioC.push(desc + " ($" + precioActual.toFixed(2) + " → $" + precioConFormula.toFixed(2) + ")");
          }
        } else if (precioActual > 0) {
          omitidosCostoCero.push(desc + " (Precio actual $" + precioActual.toFixed(2) + ", Costo $0.00)");
        }
      }
    }

    const faltaEncabezadoA1 = !valores[0][0] || valores[0][0].toString().trim() === "";

    if (faltanColG === 0 && faltanColCReparables === 0 && !faltaEncabezadoA1) {
      let msgOk = "Todas las fórmulas reparables de precios en USD y Bs ya están activas.";
      if (omitidosCostoCero.length > 0) {
        msgOk += "\n\nNota: Se mantienen con precio manual " + omitidosCostoCero.length +
          " producto(s) porque tienen Costo = $0.00:\n• " + omitidosCostoCero.join("\n• ");
      }
      ui.alert("✅ Fórmulas al día", msgOk, ui.ButtonSet.OK);
      return;
    }

    let msgConfirm =
      "Diagnóstico de la hoja Productos:\n\n" +
      "• Productos sin fórmula de Bs en Columna G (=C*Sistema!$B$2): " + faltanColG + "\n" +
      "• Productos sin fórmula de USD en Columna C (=E*(1+F)) con costo válido: " + faltanColCReparables + "\n";

    if (cambiosPrecioC.length > 0) {
      msgConfirm += "  (Ajustarán precio según Costo + % Ganancia: " + cambiosPrecioC.join(", ") + ")\n";
    }
    if (omitidosCostoCero.length > 0) {
      msgConfirm += "• Productos protegidos (no se sobreescribirá su precio USD porque tienen Costo $0.00): " +
        omitidosCostoCero.length + " (" + omitidosCostoCero.join("; ") + ")\n";
    }
    if (faltaEncabezadoA1) {
      msgConfirm += "• Se completará el encabezado faltante A1 = 'CATEGORIA'.\n";
    }
    msgConfirm += "\n¿Desea restaurar estas fórmulas en lote ahora?";

    const resp = ui.alert("🔧 Reparar Fórmulas de Productos", msgConfirm, ui.ButtonSet.YES_NO);
    if (resp !== ui.Button.YES) return;

    if (faltaEncabezadoA1) {
      hoja.getRange(1, 1).setValue("CATEGORIA");
    }

    // 1. Restaurar Columna G en bloque usando una matriz combinada (fórmula o vacío si fila en blanco)
    if (faltanColG > 0) {
      const numFilasProd = totalFilas - 1;
      const matrizFormulasG = [];
      for (let i = 1; i < totalFilas; i++) {
        const desc = valores[i][1] ? valores[i][1].toString().trim() : "";
        const filaHoja = i + 1;
        if (!desc) {
          matrizFormulasG.push([formulas[i][6] || ""]);
        } else if (formulas[i][6]) {
          matrizFormulasG.push([formulas[i][6]]);
        } else {
          matrizFormulasG.push(["=C" + filaHoja + "*Sistema!$B$2"]);
        }
      }
      hoja.getRange(2, 7, numFilasProd, 1).setFormulas(matrizFormulasG);
    }

    // 2. Restaurar Columna C puntualmente en las filas reparables (Costo > 0)
    if (faltanColCReparables > 0) {
      for (let i = 1; i < totalFilas; i++) {
        const desc = valores[i][1] ? valores[i][1].toString().trim() : "";
        if (!desc) continue;
        if (!formulas[i][2] && parseMontoSeguro_(valores[i][4]) > 0) {
          const filaHoja = i + 1;
          hoja.getRange(filaHoja, 3).setFormula("=E" + filaHoja + "*(1+F" + filaHoja + ")");
        }
      }
    }

    SpreadsheetApp.flush();

    let msgExito =
      "• Fórmulas de Bs restauradas (Col G): " + faltanColG + "\n" +
      "• Fórmulas de USD restauradas (Col C): " + faltanColCReparables;
    if (omitidosCostoCero.length > 0) {
      msgExito += "\n\nProductos con Costo $0.00 conservados con su precio actual (asígneles costo en Gestión de Inventario para activar su fórmula USD):\n• " +
        omitidosCostoCero.join("\n• ");
    }

    ui.alert("✅ Fórmulas Restauradas", msgExito, ui.ButtonSet.OK);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Registra un nuevo gasto en la pestaña 'Gastos' respetando las columnas:
 * FECHA, TIPO DE GASTO, MONTO ($), TIPO DE PAGO, OBSERVACIONES
 * 
 * @param {Object} datos Objeto con la información recolectada del HTML
 * @return {Object} Objeto con estado de la operación (exito: true/false)
 */
function registrarGastoBackend(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaGastos = ss.getSheetByName("Gastos");
    const hojaSistema = ss.getSheetByName("Sistema");

    if (!hojaGastos) {
      return {
        exito: false,
        mensaje: "Error: No se encontró la pestaña llamada 'Gastos' en el libro de trabajo."
      };
    }

    const montoIngresado = parseMontoSeguro_(datos.monto);
    if (!datos.fecha || !datos.tipoGasto || montoIngresado <= 0 || !datos.tipoPago) {
      return {
        exito: false,
        mensaje: "Error: Por favor complete todos los campos obligatorios con un monto válido."
      };
    }

    // Completar encabezado A1 = FECHA si estaba en blanco
    if (hojaGastos.getLastRow() >= 1) {
      const a1Val = hojaGastos.getRange(1, 1).getValue();
      if (!a1Val || a1Val.toString().trim() === "") {
        hojaGastos.getRange(1, 1).setValue("FECHA");
      }
    }

    const partes = datos.fecha.split("-");
    const fechaObj = (partes.length === 3)
      ? new Date(Number(partes[0]), Number(partes[1]) - 1, Number(partes[2]))
      : new Date(datos.fecha + "T00:00:00");

    const moneda = (datos.moneda || "USD").toString().toUpperCase();
    const tasaSistema = hojaSistema ? (parseMontoSeguro_(hojaSistema.getRange("B2").getValue()) || 1) : 1;
    const tasaAplicada = parseMontoSeguro_(datos.tasa) > 0 ? parseMontoSeguro_(datos.tasa) : tasaSistema;

    let montoUsd = Math.round(montoIngresado * 100) / 100;
    let obsUsuario = datos.observaciones ? datos.observaciones.toString().trim() : "";
    let obsFinal = obsUsuario;

    if (moneda === "BS") {
      if (tasaAplicada <= 0) {
        return {
          exito: false,
          mensaje: "Error: La tasa de cambio debe ser mayor a cero para convertir Bolívares a USD."
        };
      }
      montoUsd = Math.round((montoIngresado / tasaAplicada) * 100) / 100;
      const detalleBs = "[Pago en Bs: Bs. " + montoIngresado.toFixed(2) + " @ Tasa " + tasaAplicada.toFixed(2) + "]";
      obsFinal = obsUsuario ? (detalleBs + " " + obsUsuario) : detalleBs;
    }

    const nuevaFila = [[
      fechaObj,
      datos.tipoGasto,
      montoUsd,
      datos.tipoPago,
      obsFinal
    ]];

    hojaGastos.getRange(hojaGastos.getLastRow() + 1, 1, 1, 5).setValues(nuevaFila);

    const msgExito = (moneda === "BS")
      ? ("Gasto de Bs. " + montoIngresado.toFixed(2) + " registrado como $" + montoUsd.toFixed(2) + " USD (Tasa " + tasaAplicada.toFixed(2) + ").")
      : ("Gasto de $" + montoUsd.toFixed(2) + " USD guardado correctamente en la hoja 'Gastos'.");

    return {
      exito: true,
      mensaje: msgExito
    };
  } catch (error) {
    return {
      exito: false,
      mensaje: "Ocurrió un error inesperado: " + error.toString()
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// UTILIDADES COMPARTIDAS DE NORMALIZACIÓN Y RECONCILIACIÓN (FASE 1)
// ============================================================================

/**
 * Convierte montos numéricos o textos con formato latino ("12,50", "$12.50") a Number seguro.
 */
function parseMontoSeguro_(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === "") return 0;
  var limpio = val.toString().replace(/\$/g, "").replace(/\s/g, "");
  // Si tiene punto de miles y coma decimal (ej. "1.250,50")
  if (limpio.indexOf(".") !== -1 && limpio.indexOf(",") !== -1) {
    if (limpio.lastIndexOf(",") > limpio.lastIndexOf(".")) {
      limpio = limpio.replace(/\./g, "").replace(",", ".");
    } else {
      limpio = limpio.replace(/,/g, "");
    }
  } else {
    limpio = limpio.replace(",", ".");
  }
  var num = parseFloat(limpio);
  return isNaN(num) ? 0 : num;
}

/**
 * Normaliza texto eliminando tildes, espacios extremos y pasando a mayúsculas.
 */
function normalizarClave_(val) {
  if (val === null || val === undefined) return "";
  return val.toString()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .trim();
}

/**
 * Normaliza el identificador de factura (ej. 5132, "5132 ", "5132.0" -> "5132").
 */
function normalizarFacturaId_(val) {
  if (val === null || val === undefined) return "";
  var s = val.toString().trim();
  if (!s) return "";
  return s.replace(/\.0+$/, "");
}

/**
 * Reconcilia en lote el histórico entre Cobranza (fuente real de saldos) y Ventas.
 * - Alinea facturas PAGADO / ANULADA en Cobranza que quedaron como CREDITO en Ventas.
 * - Limpia filas duplicadas pendientes en Cobranza cuyo par exacto (Factura + Cliente) ya fue PAGADO.
 * - Sincroniza facturas ANULADA en Ventas que hubiesen quedado abiertas en Cobranza.
 * - Consulta confirmación antes de escribir y ofrece alinear facturas CREDITO huérfanas antiguas.
 */
function reconciliarCobranzaYVentas() {
  var ui = SpreadsheetApp.getUi();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("Operación en curso", "Otro usuario está procesando una operación en este momento. Intente de nuevo en unos segundos.", ui.ButtonSet.OK);
    return;
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaCob = ss.getSheetByName("Cobranza");
    var hojaVen = ss.getSheetByName("Ventas");

    if (!hojaCob || !hojaVen) {
      ui.alert("Error", "No se encontraron las hojas 'Cobranza' o 'Ventas'.", ui.ButtonSet.OK);
      return;
    }

    var datosCob = hojaCob.getDataRange().getValues();
    var datosVen = hojaVen.getDataRange().getValues();

    // 1. Indexar Cobranza por (Factura || Cliente) y por Factura sola
    var cobPorPar = {};
    var cobClientesPorFac = {};

    for (var c = 1; c < datosCob.length; c++) {
      var facCob = normalizarFacturaId_(datosCob[c][1]);
      if (!facCob) continue;
      var cliCob = normalizarClave_(datosCob[c][3]);
      var parKey = facCob + "||" + cliCob;

      var totalCob = parseMontoSeguro_(datosCob[c][5]);
      var abonadoCob = parseMontoSeguro_(datosCob[c][6]);
      var saldoCob = parseMontoSeguro_(datosCob[c][7]);
      var estCob = normalizarClave_(datosCob[c][8]);
      var obsCob = datosCob[c][10] ? datosCob[c][10].toString().trim() : "";

      if (!cobPorPar[parKey]) {
        cobPorPar[parKey] = [];
      }
      cobPorPar[parKey].push({
        idx: c, // índice 0-based en datosCob
        filaHoja: c + 1,
        fac: facCob,
        cli: cliCob,
        total: totalCob,
        abonado: abonadoCob,
        saldo: saldoCob,
        estatus: estCob,
        obs: obsCob
      });

      if (!cobClientesPorFac[facCob]) {
        cobClientesPorFac[facCob] = {};
      }
      cobClientesPorFac[facCob][cliCob] = parKey;
    }

    // Helper para obtener registros de Cobranza correspondientes a una venta
    var obtenerGrupoCob_ = function(facId, cliNorm, clientesVentasEnFac) {
      var exactKey = facId + "||" + cliNorm;
      if (cobPorPar[exactKey]) return cobPorPar[exactKey];
      // Respaldo seguro solo si ese # de factura tiene 1 único cliente en Cobranza y 1 único cliente en Ventas
      var mapaCliCob = cobClientesPorFac[facId];
      if (mapaCliCob) {
        var listaClisCob = Object.keys(mapaCliCob);
        var listaClisVen = Object.keys(clientesVentasEnFac[facId] || {});
        if (listaClisCob.length === 1 && listaClisVen.length === 1) {
          return cobPorPar[mapaCliCob[listaClisCob[0]]];
        }
      }
      return null;
    };

    // 2. Indexar Ventas por factura y cliente (empieza en 0 porque Ventas no tiene encabezado)
    var venClientesPorFac = {};
    var estadoVentasPorPar = {}; // parKey -> { tieneCredito, tienePagado, tieneAnulada, filasIndices: [] }

    for (var v = 0; v < datosVen.length; v++) {
      var facVen = normalizarFacturaId_(datosVen[v][0]);
      if (!facVen) continue;
      // Saltar posible encabezado si algún día se agrega
      if (facVen.toUpperCase() === "FACTURA" || facVen.toUpperCase() === "# FACTURA") continue;

      var cliVen = normalizarClave_(datosVen[v][2]);
      if (!venClientesPorFac[facVen]) venClientesPorFac[facVen] = {};
      venClientesPorFac[facVen][cliVen] = true;

      var parVen = facVen + "||" + cliVen;
      if (!estadoVentasPorPar[parVen]) {
        estadoVentasPorPar[parVen] = {
          fac: facVen,
          cli: cliVen,
          clienteOriginal: datosVen[v][2] ? datosVen[v][2].toString().trim() : "",
          tieneCredito: false,
          tienePagado: false,
          tieneAnulada: false,
          montoCredito: 0,
          filas: []
        };
      }
      var estVen = normalizarClave_(datosVen[v][8]);
      var subVen = parseMontoSeguro_(datosVen[v][7]);
      if (estVen === "CREDITO") {
        estadoVentasPorPar[parVen].tieneCredito = true;
        estadoVentasPorPar[parVen].montoCredito += subVen;
      } else if (estVen === "PAGADO") {
        estadoVentasPorPar[parVen].tienePagado = true;
      } else if (estVen === "ANULADA") {
        estadoVentasPorPar[parVen].tieneAnulada = true;
      }
      estadoVentasPorPar[parVen].filas.push(v);
    }

    // 3. Evaluar discrepancias
    var cambiosVentas = {}; // idxVenta -> { estado, metodo }
    var facturasVentasSincronizadas = {};
    var montoDescuadreCorregido = 0;

    var cambiosCobranza = {}; // idxCob -> { abonado, saldo, estatus, obs }
    var duplicadosCobCerrados = 0;
    var anuladasSincronizadasEnCob = 0;

    var huerfanasCredito = []; // Facturas CREDITO en Ventas que no existen en Cobranza

    // 3A. Detectar duplicados pendientes en Cobranza donde el mismo (Factura + Cliente) ya tiene una fila PAGADO
    for (var pk in cobPorPar) {
      var grupo = cobPorPar[pk];
      if (grupo.length > 1) {
        var filaPagada = null;
        for (var g = 0; g < grupo.length; g++) {
          if (grupo[g].estatus === "PAGADO" || (grupo[g].total > 0 && grupo[g].saldo <= 0.01 && grupo[g].estatus !== "ANULADA")) {
            filaPagada = grupo[g];
            break;
          }
        }
        if (filaPagada) {
          for (var g2 = 0; g2 < grupo.length; g2++) {
            var cand = grupo[g2];
            if (cand.idx !== filaPagada.idx && cand.saldo > 0.01 && cand.abonado <= 0.01 && Math.abs(cand.total - filaPagada.total) < 0.05) {
              cambiosCobranza[cand.idx] = {
                abonado: 0,
                saldo: 0,
                estatus: "ANULADA",
                obs: (cand.obs ? cand.obs + " | " : "") + "Duplicado anulado en reconciliación (factura ya pagada)"
              };
              cand.saldo = 0;
              cand.estatus = "ANULADA";
              duplicadosCobCerrados++;
            }
          }
        }
      }
    }

    // 3B. Cruzar cada factura de Ventas contra Cobranza
    for (var pv in estadoVentasPorPar) {
      var infoV = estadoVentasPorPar[pv];
      var grupoCob = obtenerGrupoCob_(infoV.fac, infoV.cli, venClientesPorFac);

      // Si en Ventas toda la factura está ANULADA pero en Cobranza sigue con saldo > 0
      if (infoV.tieneAnulada && !infoV.tieneCredito && !infoV.tienePagado && grupoCob) {
        for (var ca = 0; ca < grupoCob.length; ca++) {
          if (grupoCob[ca].saldo > 0.01 || grupoCob[ca].estatus !== "ANULADA") {
            cambiosCobranza[grupoCob[ca].idx] = {
              abonado: grupoCob[ca].abonado,
              saldo: 0,
              estatus: "ANULADA",
              obs: (grupoCob[ca].obs ? grupoCob[ca].obs + " | " : "") + "Sincronizada ANULADA desde Ventas"
            };
            anuladasSincronizadasEnCob++;
          }
        }
        continue;
      }

      if (!infoV.tieneCredito) continue;

      if (!grupoCob || grupoCob.length === 0) {
        huerfanasCredito.push(infoV);
        continue;
      }

      // Verificar si en Cobranza ya está totalmente pagada o anulada (ninguna fila con saldo pendiente > 0.01)
      var saldoPendienteGrupo = 0;
      var tienePagadaCob = false;
      var todasAnuladasCob = true;
      var metodoCob = "";

      for (var cg = 0; cg < grupoCob.length; cg++) {
        var rc = grupoCob[cg];
        if (rc.estatus !== "ANULADA") {
          todasAnuladasCob = false;
          if (rc.estatus !== "PAGADO" && rc.saldo > 0.01) {
            saldoPendienteGrupo += rc.saldo;
          }
        }
        if (rc.estatus === "PAGADO" || (rc.total > 0 && rc.saldo <= 0.01 && rc.estatus !== "ANULADA")) {
          tienePagadaCob = true;
          if (rc.obs && !metodoCob) metodoCob = rc.obs;
        }
      }

      if (saldoPendienteGrupo <= 0.01 && (tienePagadaCob || todasAnuladasCob)) {
        var estadoDestino = todasAnuladasCob ? "ANULADA" : "PAGADO";
        facturasVentasSincronizadas[infoV.fac] = true;
        montoDescuadreCorregido += infoV.montoCredito;

        for (var fv = 0; fv < infoV.filas.length; fv++) {
          var rowIdx = infoV.filas[fv];
          var estFilaActual = normalizarClave_(datosVen[rowIdx][8]);
          if (estFilaActual === "CREDITO") {
            var metFilaActual = datosVen[rowIdx][9] ? datosVen[rowIdx][9].toString().trim() : "";
            var metNorm = normalizarClave_(metFilaActual);
            var nuevoMetodo = metFilaActual;
            if (estadoDestino === "PAGADO" && metodoCob && (!metFilaActual || metNorm === "CREDITO" || metNorm === "SIN ENTRADA")) {
              nuevoMetodo = metodoCob;
            }
            cambiosVentas[rowIdx] = {
              estado: estadoDestino,
              metodo: nuevoMetodo
            };
          }
        }
      }
    }

    var cantFacturasSinc = Object.keys(facturasVentasSincronizadas).length;
    var cantFilasVentas = Object.keys(cambiosVentas).length;
    var cantFilasCob = Object.keys(cambiosCobranza).length;

    if (cantFilasVentas === 0 && cantFilasCob === 0 && huerfanasCredito.length === 0) {
      ui.alert("✅ Sistema Cuadrado", "Las hojas Ventas y Cobranza ya están 100% sincronizadas. No se requieren ajustes.", ui.ButtonSet.OK);
      return;
    }

    var resumenMsg =
      "Diagnóstico encontrado:\n\n" +
      "• Facturas ya PAGADAS/ANULADAS en Cobranza que siguen como CREDITO en Ventas: " + cantFacturasSinc +
      " (" + cantFilasVentas + " líneas, $" + montoDescuadreCorregido.toFixed(2) + ")\n" +
      "• Filas duplicadas pendientes en Cobranza (con par ya pagado): " + duplicadosCobCerrados + "\n" +
      "• Facturas anuladas sincronizadas en Cobranza: " + anuladasSincronizadasEnCob + "\n" +
      "• Facturas antiguas en CREDITO en Ventas sin registro en Cobranza: " + huerfanasCredito.length + "\n\n" +
      "¿Desea aplicar ahora la sincronización en lote?";

    var resp = ui.alert("🔄 Reconciliación Cobranza ↔ Ventas", resumenMsg, ui.ButtonSet.YES_NO);
    if (resp !== ui.Button.YES) {
      return;
    }

    // Opción adicional para las facturas CREDITO antiguas que no tienen fila en Cobranza
    var huerfanasMarcadas = 0;
    if (huerfanasCredito.length > 0) {
      var sumaHuerfanas = huerfanasCredito.reduce(function(acc, h) { return acc + h.montoCredito; }, 0);
      var listaNums = huerfanasCredito.slice(0, 15).map(function(h) { return "#" + h.fac; }).join(", ");
      if (huerfanasCredito.length > 15) listaNums += "...";

      var respHuerfanas = ui.alert(
        "Facturas CREDITO sin registro en Cobranza",
        "Se detectaron " + huerfanasCredito.length + " facturas (" + listaNums + ") por un total de $" + sumaHuerfanas.toFixed(2) +
        " que figuran como CREDITO en Ventas pero no existen en Cobranza.\n\n" +
        "• Presione SÍ para marcarlas también como PAGADO en Ventas y cuadrar ambas hojas al 100%.\n" +
        "• Presione NO para dejarlas sin cambios y revisarlas manualmente.",
        ui.ButtonSet.YES_NO
      );

      if (respHuerfanas === ui.Button.YES) {
        huerfanasCredito.forEach(function(h) {
          huerfanasMarcadas++;
          h.filas.forEach(function(rIdx) {
            if (normalizarClave_(datosVen[rIdx][8]) === "CREDITO") {
              cambiosVentas[rIdx] = {
                estado: "PAGADO",
                metodo: datosVen[rIdx][9] ? datosVen[rIdx][9].toString().trim() : "Sincronizado"
              };
            }
          });
        });
      }
    }

    // 4. Escritura rápida en bloque sobre Ventas (solo Columnas I y J)
    var totalFilasVentasActualizadas = Object.keys(cambiosVentas).length;
    if (totalFilasVentasActualizadas > 0) {
      var rangoIJ = hojaVen.getRange(1, 9, datosVen.length, 2);
      var valoresIJ = rangoIJ.getValues();
      for (var idxStr in cambiosVentas) {
        var idxNum = Number(idxStr);
        valoresIJ[idxNum][0] = cambiosVentas[idxStr].estado;
        if (cambiosVentas[idxStr].metodo) {
          valoresIJ[idxNum][1] = cambiosVentas[idxStr].metodo;
        }
      }
      rangoIJ.setValues(valoresIJ);
    }

    // 5. Escritura puntual sobre Cobranza (Columnas G..K de las filas ajustadas)
    for (var cobIdxStr in cambiosCobranza) {
      var cobIdx = Number(cobIdxStr);
      var cambioC = cambiosCobranza[cobIdxStr];
      var fechaUlt = datosCob[cobIdx][9] || new Date();
      hojaCob.getRange(cobIdx + 1, 7, 1, 5).setValues([[
        cambioC.abonado,
        cambioC.saldo,
        cambioC.estatus,
        fechaUlt,
        cambioC.obs
      ]]);
    }

    SpreadsheetApp.flush();
    ui.alert(
      "✅ Reconciliación Completada",
      "• Facturas sincronizadas en Ventas: " + (cantFacturasSinc + huerfanasMarcadas) + " (" + totalFilasVentasActualizadas + " líneas actualizadas)\n" +
      "• Registros saneados en Cobranza: " + cantFilasCob + "\n\n" +
      "Ahora Resumen de Ventas, Consulta de Clientes y Resumen de Deudores reflejan la deuda real sincronizada.",
      ui.ButtonSet.OK
    );
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// FASE 5: ALTA RÁPIDA DE CLIENTES, MANTENIMIENTO DE HOJAS Y ARCHIVO HISTÓRICO
// ============================================================================

/**
 * Registra un nuevo cliente desde el formulario de Facturación sin perder la venta en curso.
 * Previene duplicados por nombre o C.I./RIF, asigna código correlativo si no se indica C.I./RIF
 * e inserta en la última fila real con datos de la hoja Clientes.
 */
function registrarNuevoClienteRapido(datos) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const nombreLimpio = (datos && datos.nombre)
      ? datos.nombre.toString().trim().toUpperCase().replace(/\s+/g, " ")
      : "";
    if (nombreLimpio.length < 2) {
      return { exito: false, mensaje: "Ingrese un nombre válido para el cliente." };
    }

    const ciInput = (datos && datos.ci)
      ? datos.ci.toString().trim().toUpperCase().replace(/\.0+$/, "")
      : "";
    const telInput = (datos && datos.telefono) ? datos.telefono.toString().trim() : "";
    const emailInput = (datos && datos.email) ? datos.email.toString().trim() : "";

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hojaCli = ss.getSheetByName("Clientes");
    if (!hojaCli) {
      hojaCli = ss.insertSheet("Clientes");
      hojaCli.getRange(1, 1, 1, 4).setValues([["CI / RIF", "NOMBRE", "EMAIL", "TELEFONO"]]).setFontWeight("bold");
    }

    const totalFilas = Math.max(1, hojaCli.getLastRow());
    const matriz = hojaCli.getRange(1, 1, totalFilas, 4).getValues();

    // Asegurar encabezado A1 si estaba en blanco o con espacios
    if (!matriz[0][0] || matriz[0][0].toString().trim() === "") {
      hojaCli.getRange(1, 1).setValue("CI / RIF");
    }

    const claveNuevoNombre = normalizarClave_(nombreLimpio);
    const claveNuevoCI = normalizarClave_(ciInput);
    let ultimaFilaConDatos = 1;
    let maxCodigoCorto = 0;

    for (let i = 1; i < matriz.length; i++) {
      const ciFilaRaw = (matriz[i][0] !== null && matriz[i][0] !== undefined)
        ? matriz[i][0].toString().trim().replace(/\.0+$/, "")
        : "";
      const nomFilaRaw = matriz[i][1] ? matriz[i][1].toString().trim() : "";
      const emailFilaRaw = matriz[i][2] ? matriz[i][2].toString().trim() : "";
      const telFilaRaw = matriz[i][3] ? matriz[i][3].toString().trim() : "";

      if (ciFilaRaw || nomFilaRaw || emailFilaRaw || telFilaRaw) {
        ultimaFilaConDatos = i + 1;
      } else {
        continue;
      }

      // Calcular el mayor código interno corto (< 100000) para asignar el siguiente cuando no se indique cédula
      if (/^\d+$/.test(ciFilaRaw)) {
        const numCod = parseInt(ciFilaRaw, 10);
        if (!isNaN(numCod) && numCod > 0 && numCod < 100000 && numCod > maxCodigoCorto) {
          maxCodigoCorto = numCod;
        }
      }

      const claveNomFila = normalizarClave_(nomFilaRaw);
      if (claveNomFila && claveNomFila === claveNuevoNombre) {
        let ciExistente = ciFilaRaw;
        if (!ciExistente) {
          ciExistente = String(ciInput || (maxCodigoCorto + 1));
          hojaCli.getRange(i + 1, 1).setValue(ciExistente);
        }
        return {
          exito: true,
          yaExistia: true,
          cliente: { ci: ciExistente, nombre: nomFilaRaw },
          mensaje: "ℹ️ El cliente '" + nomFilaRaw + "' ya estaba registrado (Cód/CI: " + ciExistente + ") y fue seleccionado automáticamente."
        };
      }

      if (claveNuevoCI && ciFilaRaw && normalizarClave_(ciFilaRaw) === claveNuevoCI) {
        return {
          exito: false,
          mensaje: "La C.I. / RIF '" + ciInput + "' ya pertenece al cliente registrado '" + nomFilaRaw + "'."
        };
      }
    }

    const ciFinal = ciInput !== "" ? ciInput : String(maxCodigoCorto + 1);
    const filaDestino = ultimaFilaConDatos + 1;

    // Formatear Columna D (Teléfono) como texto plano '@' antes de escribir para evitar notación científica o error por '+'
    hojaCli.getRange(filaDestino, 4).setNumberFormat("@");
    const valorCiCelda = /^\d+$/.test(ciFinal) ? Number(ciFinal) : ciFinal;

    hojaCli.getRange(filaDestino, 1, 1, 4).setValues([[
      valorCiCelda,
      nombreLimpio,
      emailInput,
      telInput
    ]]);

    SpreadsheetApp.flush();

    return {
      exito: true,
      yaExistia: false,
      cliente: { ci: String(ciFinal), nombre: nombreLimpio },
      mensaje: "✅ Cliente '" + nombreLimpio + "' registrado con C.I./Cód: " + ciFinal + " y seleccionado para esta venta."
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Estandariza encabezados faltantes y consolida duplicados exactos en Nomb_Proveedores y Clientes
 * solicitando confirmación explícita antes de escribir.
 */
function estandarizarYMantenerHojas() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("Operación en curso", "Otro proceso está modificando el documento. Intente de nuevo en unos segundos.", ui.ButtonSet.OK);
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaProd = ss.getSheetByName("Productos");
    const hojaGastos = ss.getSheetByName("Gastos");
    const hojaCli = ss.getSheetByName("Clientes");
    const hojaNombProv = ss.getSheetByName("Nomb_Proveedores");

    const encabezadosPorCorregir = [];
    if (hojaProd && (!hojaProd.getRange("A1").getValue() || hojaProd.getRange("A1").getValue().toString().trim() === "")) {
      encabezadosPorCorregir.push("Productos!A1 → 'CATEGORIA'");
    }
    if (hojaGastos && (!hojaGastos.getRange("A1").getValue() || hojaGastos.getRange("A1").getValue().toString().trim() === "")) {
      encabezadosPorCorregir.push("Gastos!A1 → 'FECHA'");
    }
    let limpiarComaClientesG1 = false;
    if (hojaCli) {
      const a1Cli = hojaCli.getRange("A1").getValue();
      if (!a1Cli || a1Cli.toString().trim() === "") {
        encabezadosPorCorregir.push("Clientes!A1 → 'CI / RIF'");
      }
      const g1Cli = hojaCli.getRange("G1").getValue();
      if (g1Cli && g1Cli.toString().trim() === ",") {
        limpiarComaClientesG1 = true;
        encabezadosPorCorregir.push("Clientes!G1 → limpiar coma suelta ','");
      }
    }

    // Analizar duplicados en Nomb_Proveedores (ej. "Aceite de coco" en fila 1 y fila 49)
    let provOriginalCount = 0;
    const provUnicos = [];
    const provDuplicados = [];
    if (hojaNombProv && hojaNombProv.getLastRow() >= 1) {
      const rawProv = hojaNombProv.getRange(1, 1, hojaNombProv.getLastRow(), 1).getValues();
      const vistosProv = {};
      for (let p = 0; p < rawProv.length; p++) {
        const nomP = rawProv[p][0] ? rawProv[p][0].toString().trim() : "";
        if (!nomP) continue;
        provOriginalCount++;
        const claveP = normalizarClave_(nomP);
        if (claveP === "PROVEEDOR" || claveP === "PROVEEDORES") continue;
        if (!vistosProv[claveP]) {
          vistosProv[claveP] = true;
          provUnicos.push([nomP]);
        } else {
          provDuplicados.push(nomP + " (fila " + (p + 1) + ")");
        }
      }
    }

    // Analizar nombres duplicados y filas vacías intermedias/finales en Clientes conservando todos sus datos
    let cliDuplicadosCount = 0;
    let cliFilasVaciasFin = 0;
    const clientesConsolidados = [];
    let totalFilasCliActual = 0;

    if (hojaCli && hojaCli.getLastRow() >= 2) {
      totalFilasCliActual = hojaCli.getLastRow();
      const rawCli = hojaCli.getRange(2, 1, totalFilasCliActual - 1, 4).getValues();
      const mapaIndicePorNombre = {};

      for (let c = 0; c < rawCli.length; c++) {
        const ciVal = (rawCli[c][0] !== null && rawCli[c][0] !== undefined) ? rawCli[c][0].toString().trim().replace(/\.0+$/, "") : "";
        const nomVal = rawCli[c][1] ? rawCli[c][1].toString().trim().replace(/\s+/g, " ") : "";
        const emailVal = rawCli[c][2] ? rawCli[c][2].toString().trim() : "";
        const telVal = rawCli[c][3] ? rawCli[c][3].toString().trim() : "";

        if (!ciVal && !nomVal && !emailVal && !telVal) {
          cliFilasVaciasFin++;
          continue;
        }

        const claveNom = normalizarClave_(nomVal);
        if (claveNom && claveNom !== "CLIENTE" && mapaIndicePorNombre[claveNom] !== undefined) {
          // Fusionar datos faltantes (teléfono/correo/CI) en el registro principal antes de descartar el duplicado
          const regPrincipal = clientesConsolidados[mapaIndicePorNombre[claveNom]];
          if (!regPrincipal[0] && ciVal) regPrincipal[0] = /^\d+$/.test(ciVal) ? Number(ciVal) : ciVal;
          if (!regPrincipal[2] && emailVal) regPrincipal[2] = emailVal;
          if (!regPrincipal[3] && telVal) regPrincipal[3] = telVal;
          cliDuplicadosCount++;
        } else {
          if (claveNom && claveNom !== "CLIENTE") {
            mapaIndicePorNombre[claveNom] = clientesConsolidados.length;
          }
          clientesConsolidados.push([
            /^\d+$/.test(ciVal) ? Number(ciVal) : ciVal,
            nomVal,
            emailVal,
            telVal
          ]);
        }
      }
    }

    if (
      encabezadosPorCorregir.length === 0 &&
      provDuplicados.length === 0 &&
      cliDuplicadosCount === 0 &&
      cliFilasVaciasFin === 0
    ) {
      ui.alert("✅ Hojas Estandarizadas", "Todos los encabezados están completos y no se detectaron proveedores ni clientes duplicados.", ui.ButtonSet.OK);
      return;
    }

    let resumen = "Diagnóstico de mantenimiento preventivo:\n\n";
    resumen += "• Encabezados por completar/limpiar: " + encabezadosPorCorregir.length +
      (encabezadosPorCorregir.length > 0 ? " (" + encabezadosPorCorregir.join(", ") + ")" : "") + "\n";
    resumen += "• Proveedores duplicados en Nomb_Proveedores: " + provDuplicados.length +
      (provDuplicados.length > 0 ? " (" + provDuplicados.join(", ") + ")" : "") + "\n";
    resumen += "• Nombres duplicados en Clientes (fusionando su CI/teléfono/correo): " + cliDuplicadosCount + "\n";
    resumen += "• Filas en blanco sobrantes en Clientes: " + cliFilasVaciasFin + "\n\n";
    resumen += "¿Desea aplicar esta estandarización ahora?";

    const resp = ui.alert("🧹 Estandarizar Hojas y Duplicados", resumen, ui.ButtonSet.YES_NO);
    if (resp !== ui.Button.YES) return;

    // 1. Aplicar encabezados
    if (hojaProd && (!hojaProd.getRange("A1").getValue() || hojaProd.getRange("A1").getValue().toString().trim() === "")) {
      hojaProd.getRange("A1").setValue("CATEGORIA");
    }
    if (hojaGastos && (!hojaGastos.getRange("A1").getValue() || hojaGastos.getRange("A1").getValue().toString().trim() === "")) {
      hojaGastos.getRange("A1").setValue("FECHA");
    }
    if (hojaCli) {
      const a1Cli = hojaCli.getRange("A1").getValue();
      if (!a1Cli || a1Cli.toString().trim() === "") {
        hojaCli.getRange("A1").setValue("CI / RIF");
      }
      if (limpiarComaClientesG1) {
        hojaCli.getRange("G1").clearContent();
      }
    }

    // 2. Limpiar duplicados en Nomb_Proveedores
    if (provDuplicados.length > 0 && hojaNombProv) {
      const maxProvRows = hojaNombProv.getLastRow();
      hojaNombProv.getRange(1, 1, maxProvRows, 1).clearContent();
      if (provUnicos.length > 0) {
        hojaNombProv.getRange(1, 1, provUnicos.length, 1).setValues(provUnicos);
      }
    }

    // 3. Consolidar Clientes sin duplicados ni huecos vacíos
    if ((cliDuplicadosCount > 0 || cliFilasVaciasFin > 0) && hojaCli && clientesConsolidados.length > 0) {
      hojaCli.getRange(2, 1, totalFilasCliActual - 1, 4).clearContent();
      hojaCli.getRange(2, 4, clientesConsolidados.length, 1).setNumberFormat("@");
      hojaCli.getRange(2, 1, clientesConsolidados.length, 4).setValues(clientesConsolidados);
    }

    // 4. Sincronizar Pagos_proveedor en bloque
    actualizarEstatusDias();
    SpreadsheetApp.flush();

    ui.alert(
      "✅ Mantenimiento Completado",
      "• Encabezados corregidos: " + encabezadosPorCorregir.length + "\n" +
      "• Proveedores duplicados eliminados: " + provDuplicados.length + "\n" +
      "• Clientes duplicados consolidados: " + cliDuplicadosCount + " (Total clientes únicos activos: " + clientesConsolidados.length + ")",
      ui.ButtonSet.OK
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * Herramienta segura de escalabilidad para archivar en 'Ventas_Historico' las facturas cerradas
 * (PAGADO o ANULADA en todas sus líneas y sin saldo pendiente en Cobranza) con más de 90 días de antigüedad.
 * Reporte de Caja, Resumen de Ventas y Consulta de Clientes siguen leyendo Ventas_Historico automáticamente.
 */
function archivarVentasHistoricas() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    ui.alert("Operación en curso", "Otro proceso está modificando el documento. Intente de nuevo en unos segundos.", ui.ButtonSet.OK);
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaVentas = ss.getSheetByName("Ventas");
    const hojaCob = ss.getSheetByName("Cobranza");

    if (!hojaVentas || hojaVentas.getLastRow() < 1) {
      ui.alert("Aviso", "La hoja 'Ventas' no tiene registros para evaluar.", ui.ButtonSet.OK);
      return;
    }

    const datosVentas = hojaVentas.getDataRange().getValues();
    const totalFilasActual = datosVentas.length;
    const UMBRAL_RECOMENDADO = 30000;
    const DIAS_RETENCION_ACTIVA = 90;

    const fechaCorte = new Date();
    fechaCorte.setHours(0, 0, 0, 0);
    fechaCorte.setDate(fechaCorte.getDate() - DIAS_RETENCION_ACTIVA);
    const tCorte = fechaCorte.getTime();
    const fechaCorteStr = Utilities.formatDate(fechaCorte, "GMT-4", "dd/MM/yyyy");

    // 1. Identificar cualquier factura con saldo abierto en Cobranza para protegerla al 100%
    const facturasAbiertasCob = {};
    if (hojaCob && hojaCob.getLastRow() >= 2) {
      const datosCob = hojaCob.getDataRange().getValues();
      for (let c = 1; c < datosCob.length; c++) {
        const facC = normalizarFacturaId_(datosCob[c][1]);
        if (!facC) continue;
        const estC = normalizarClave_(datosCob[c][8]);
        const salC = parseMontoSeguro_(datosCob[c][7]);
        if ((estC !== "PAGADO" && estC !== "ANULADA") || salC > 0.01) {
          facturasAbiertasCob[facC] = true;
        }
      }
    }

    // 2. Evaluar a nivel de factura completa (todas las líneas de una factura se mueven juntas o permanecen activas)
    const estadoPorGrupo = {};
    for (let i = 0; i < totalFilasActual; i++) {
      const fila = datosVentas[i];
      const facId = normalizarFacturaId_(fila[0]);
      if (facId.toUpperCase() === "FACTURA" || facId.toUpperCase() === "# FACTURA") continue;

      const cliNorm = normalizarClave_(fila[2]);
      const grupoKey = (facId || ("SIN_ID_" + i)) + "||" + cliNorm;
      if (!estadoPorGrupo[grupoKey]) {
        estadoPorGrupo[grupoKey] = {
          facId: facId,
          archivable: true,
          maxFecha: 0
        };
      }

      const grp = estadoPorGrupo[grupoKey];
      const fObj = (fila[1] instanceof Date) ? fila[1] : new Date(fila[1]);
      const est = normalizarClave_(fila[8]);

      if (isNaN(fObj.getTime())) {
        grp.archivable = false;
      } else if (fObj.getTime() > grp.maxFecha) {
        grp.maxFecha = fObj.getTime();
      }

      if (est !== "PAGADO" && est !== "ANULADA") {
        grp.archivable = false;
      }
      if (facId && facturasAbiertasCob[facId]) {
        grp.archivable = false;
      }
      if (grp.maxFecha >= tCorte) {
        grp.archivable = false;
      }
    }

    const filasArchivar = [];
    const filasMantener = [];
    const facturasArchivadasMap = {};

    for (let i = 0; i < totalFilasActual; i++) {
      const fila = datosVentas[i];
      const facId = normalizarFacturaId_(fila[0]);
      if (facId.toUpperCase() === "FACTURA" || facId.toUpperCase() === "# FACTURA") continue;
      if (!fila[0] && !fila[1] && !fila[2] && !fila[4]) continue;

      const fila11 = [];
      for (let col = 0; col < 11; col++) {
        fila11.push(fila[col] !== undefined ? fila[col] : "");
      }

      const grupoKey = (facId || ("SIN_ID_" + i)) + "||" + normalizarClave_(fila[2]);
      if (estadoPorGrupo[grupoKey] && estadoPorGrupo[grupoKey].archivable) {
        filasArchivar.push(fila11);
        facturasArchivadasMap[grupoKey] = true;
      } else {
        filasMantener.push(fila11);
      }
    }

    const cantFacturasArchivar = Object.keys(facturasArchivadasMap).length;

    if (filasArchivar.length === 0) {
      ui.alert(
        "🗄️ Sin Ventas Antiguas para Archivar",
        "La hoja 'Ventas' tiene actualmente " + totalFilasActual + " filas (umbral recomendado: " + UMBRAL_RECOMENDADO + ").\n\n" +
        "No hay facturas cerradas (PAGADO/ANULADA) anteriores al " + fechaCorteStr + " pendientes de archivar.",
        ui.ButtonSet.OK
      );
      return;
    }

    const notaUmbral = (totalFilasActual < UMBRAL_RECOMENDADO)
      ? ("Nota: 'Ventas' tiene " + totalFilasActual + " filas (aún por debajo de las " + UMBRAL_RECOMENDADO + " recomendadas, por lo que archivar ahora es opcional).\n\n")
      : ("Atención: 'Ventas' alcanzó " + totalFilasActual + " filas (superó el umbral recomendado de " + UMBRAL_RECOMENDADO + " filas).\n\n");

    const msgDiag =
      notaUmbral +
      "Resumen del archivado seguro (> " + DIAS_RETENCION_ACTIVA + " días, anteriores al " + fechaCorteStr + "):\n" +
      "• Líneas cerradas que pasarán a 'Ventas_Historico': " + filasArchivar.length + " (" + cantFacturasArchivar + " facturas)\n" +
      "• Líneas recientes o a CRÉDITO que permanecerán en 'Ventas': " + filasMantener.length + "\n\n" +
      "Nota contable: Reporte de Caja, Resumen de Ventas y Consulta de Clientes seguirán incluyendo 'Ventas_Historico' automáticamente.\n\n" +
      "¿Confirma mover estas " + filasArchivar.length + " líneas históricas a 'Ventas_Historico'?";

    const resp1 = ui.alert("🗄️ Archivar Ventas Históricas Cerradas", msgDiag, ui.ButtonSet.YES_NO);
    if (resp1 !== ui.Button.YES) return;

    // 3. Preparar hoja Ventas_Historico y copiar primero todas las filas a archivar
    let hojaHist = ss.getSheetByName("Ventas_Historico");
    if (!hojaHist) {
      hojaHist = ss.insertSheet("Ventas_Historico");
      hojaHist.getRange(1, 1, 1, 11).setValues([[
        "FACTURA",
        "FECHA",
        "CLIENTE",
        "CI / RIF",
        "PRODUCTO",
        "CANTIDAD",
        "PRECIO UNIT ($)",
        "SUBTOTAL ($)",
        "ESTADO",
        "METODO DE PAGO",
        "OBSERVACION"
      ]])
      .setFontWeight("bold")
      .setBackground("#5C230E")
      .setFontColor("white");
    }

    const filasHistAntes = Math.max(1, hojaHist.getLastRow());
    hojaHist.getRange(filasHistAntes + 1, 1, filasArchivar.length, 11).setValues(filasArchivar);
    SpreadsheetApp.flush();

    // Verificación estricta de integridad antes de limpiar las filas archivadas en Ventas
    const filasHistDespues = hojaHist.getLastRow();
    if (filasHistDespues < filasHistAntes + filasArchivar.length) {
      throw new Error("Verificación de seguridad detenida: 'Ventas_Historico' no confirmó el total de filas copiadas. 'Ventas' no fue modificada.");
    }

    // 4. Actualizar hoja Ventas conservando las ventas recientes y la totalidad de créditos abiertos
    const maxColsVentas = Math.max(11, hojaVentas.getLastColumn());
    hojaVentas.getRange(1, 1, hojaVentas.getLastRow(), maxColsVentas).clearContent();
    if (filasMantener.length > 0) {
      hojaVentas.getRange(1, 1, filasMantener.length, 11).setValues(filasMantener);
    }

    // Eliminar filas vacías excedentes para liberar celdas del límite de Google Sheets (dejando margen de 100 filas)
    const maxFilasHoja = hojaVentas.getMaxRows();
    const filaCorteBorrado = Math.max(100, filasMantener.length + 100);
    if (maxFilasHoja > filaCorteBorrado) {
      hojaVentas.deleteRows(filaCorteBorrado + 1, maxFilasHoja - filaCorteBorrado);
    }

    SpreadsheetApp.flush();

    ui.alert(
      "✅ Archivado Histórico Completado",
      "• Líneas respaldadas en 'Ventas_Historico': " + filasArchivar.length + " (" + cantFacturasArchivar + " facturas cerradas)\n" +
      "• Líneas activas actuales en 'Ventas': " + filasMantener.length + "\n\n" +
      "Todos los saldos de Reporte de Caja e historiales de clientes permanecen intactos.",
      ui.ButtonSet.OK
    );
  } finally {
    lock.releaseLock();
  }
}