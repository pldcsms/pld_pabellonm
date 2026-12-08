/*
 * PLD Pabellón M: crea en SharePoint las listas que la app necesita.
 *
 * Cómo se usa
 *   1. Entrar con la cuenta propietaria del sitio a
 *      https://pabellonm.sharepoint.com/sites/PLDPabellonM
 *   2. Abrir las herramientas del navegador (F12) y la pestaña Consola.
 *   3. Pegar este archivo completo y presionar Enter.
 *
 * Qué hace
 *   - Crea cada lista que falte, con el historial de versiones activo.
 *   - Agrega las columnas que falten: `Datos` (varias líneas, texto sin
 *     formato) y las columnas indexadas (una línea de texto, con índice).
 *   - Al final imprime una tabla con el estado de cada lista y columna.
 *
 * Qué no hace
 *   - No borra ni modifica nada que ya exista: se puede ejecutar varias veces.
 *   - No toca permisos ni grupos.
 *   - No envía datos fuera de SharePoint: solo llama a la API del propio sitio,
 *     con la sesión de quien lo ejecuta.
 *
 * Las listas y columnas salen de index.html: COLS_INDEXADAS, LISTAS_ESENCIALES
 * y las lecturas de cada módulo. Si la app agrega una columna indexada, hay
 * que agregarla también aquí.
 */
(async function () {
  'use strict';

  var SITIO = 'https://pabellonm.sharepoint.com/sites/PLDPabellonM';

  // Listas que solo llevan Title y Datos.
  var SOLO_DATOS = [
    'PLD_Config', 'PLD_Usuarios', 'PLD_Bitacora', 'PLD_HistorialRiesgo',
    'PLD_RevaluacionRiesgo', 'PLD_Screening', 'PLD_Blog', 'PLD_Capacitacion',
    'PLD_Evaluaciones', 'PLD_Resultados', 'PLD_Reportes'
  ];
  // Listas con columnas indexadas (espejo del JSON), todas de una línea de texto.
  var CON_INDICES = {
    PLD_Clientes:    ['num_cliente', 'rfc', 'entidad_id', 'tipo', 'riesgo', 'estatus'],
    PLD_Alertas:     ['id_cliente_ref', 'num_cliente', 'entidad_id'],
    PLD_Ops_Liq:     ['id_cliente_ref', 'num_cliente', 'entidad_id', 'inmueble_id', 'fraccion'],
    PLD_Operaciones: ['entidad_id', 'fraccion', 'id_cliente_ref', 'cotitular_ref']
  };

  // { nombre, columnas: [{ nombre, tipo: 'Note' | 'Text' | 'Number', indice }] }
  var LISTAS = [];
  Object.keys(CON_INDICES).forEach(function (nombre) {
    var cols = [{ nombre: 'Datos', tipo: 'Note', indice: false }];
    CON_INDICES[nombre].forEach(function (c) { cols.push({ nombre: c, tipo: 'Text', indice: true }); });
    LISTAS.push({ nombre: nombre, columnas: cols });
  });
  SOLO_DATOS.forEach(function (nombre) {
    LISTAS.push({ nombre: nombre, columnas: [{ nombre: 'Datos', tipo: 'Note', indice: false }] });
  });
  // Respaldo del tipo de cambio: la app la lee con columnas propias, sin Datos.
  LISTAS.push({ nombre: 'PLD_TipoCambio', columnas: [
    { nombre: 'fecha',  tipo: 'Text',   indice: false },
    { nombre: 'valor',  tipo: 'Number', indice: false },
    { nombre: 'fuente', tipo: 'Text',   indice: false }
  ] });

  if (location.href.toLowerCase().indexOf(SITIO.toLowerCase()) !== 0) {
    console.error('Este guion solo se ejecuta dentro de ' + SITIO + '. Abre ese sitio y vuelve a pegarlo.');
    return;
  }

  var JSONV = 'application/json;odata=verbose';
  var digest = '';

  async function api(ruta, metodo, cuerpo, extra) {
    var cab = { 'Accept': JSONV };
    // El sello de seguridad solo se manda cuando ya se tiene: mandarlo vacio hace que SharePoint rechace la llamada.
    if (metodo === 'POST') { cab['Content-Type'] = JSONV; if (digest) cab['X-RequestDigest'] = digest; }
    Object.keys(extra || {}).forEach(function (k) { cab[k] = extra[k]; });
    var r = await fetch(SITIO + '/_api/' + ruta, {
      method: metodo, headers: cab, credentials: 'same-origin',
      body: cuerpo ? JSON.stringify(cuerpo) : undefined
    });
    var texto = await r.text(), datos = null;
    try { datos = texto ? JSON.parse(texto) : null; } catch (e) {}
    var msg = datos && datos.error && datos.error.message ? datos.error.message.value : '';
    return { ok: r.ok, status: r.status, d: datos && datos.d, error: msg || (r.ok ? '' : 'HTTP ' + r.status) };
  }

  function xmlColumna(col) {
    var base = '<Field Type="' + col.tipo + '" Name="' + col.nombre + '" StaticName="' + col.nombre
      + '" DisplayName="' + col.nombre + '"';
    if (col.tipo === 'Note') return base + ' NumLines="6" RichText="FALSE" />';
    if (col.tipo === 'Text') return base + ' MaxLength="255"' + (col.indice ? ' Indexed="TRUE"' : '') + ' />';
    return base + ' />';
  }

  async function columnasDe(idLista) {
    var r = await api("web/lists(guid'" + idLista + "')/fields?$select=InternalName,TypeAsString,Indexed", 'GET');
    if (!r.ok) throw new Error('No se pudieron leer las columnas: ' + r.error);
    var mapa = {};
    r.d.results.forEach(function (f) { mapa[f.InternalName] = f; });
    return mapa;
  }

  var informe = [], problemas = [];
  function anotar(lista, columna, estado) {
    informe.push({ Lista: lista, Columna: columna, Estado: estado });
  }

  try {
    // Sello de seguridad para escribir: se pide a SharePoint y, si no lo da, se usa el de la pagina abierta.
    var c = await api('contextinfo', 'POST');
    if (c.ok && c.d && c.d.GetContextWebInformation) {
      digest = c.d.GetContextWebInformation.FormDigestValue;
    } else if (window._spPageContextInfo && window._spPageContextInfo.formDigestValue) {
      console.warn('contextinfo respondio ' + c.status + ' (' + c.error + '); se usa el sello de la pagina.');
      digest = window._spPageContextInfo.formDigestValue;
    } else {
      throw new Error('No se pudo obtener el sello de seguridad (HTTP ' + c.status + '): ' + c.error);
    }
    // Comprobacion de lectura antes de crear nada: quien ejecuta debe poder ver el sitio.
    var yo = await api('web?$select=Title,Url', 'GET');
    if (!yo.ok) throw new Error('No se pudo leer el sitio (HTTP ' + yo.status + '): ' + yo.error);
    console.log('Sitio: ' + yo.d.Title + ' | ' + yo.d.Url);

    for (var i = 0; i < LISTAS.length; i++) {
      var def = LISTAS[i];
      console.log('[' + (i + 1) + '/' + LISTAS.length + '] ' + def.nombre);

      // 1. La lista
      var l = await api("web/lists/getbytitle('" + def.nombre + "')?$select=Id,EnableVersioning", 'GET');
      var idLista, estadoLista;
      if (l.ok) {
        idLista = l.d.Id;
        estadoLista = 'ya existía' + (l.d.EnableVersioning ? '' : ' (SIN historial de versiones)');
        if (!l.d.EnableVersioning) problemas.push(def.nombre + ': activar el historial de versiones a mano');
      } else if (l.status === 404) {
        var n = await api('web/lists', 'POST', {
          __metadata: { type: 'SP.List' }, Title: def.nombre, BaseTemplate: 100,
          Description: 'PLD Pabellón M', EnableVersioning: true
        });
        if (!n.ok) { anotar(def.nombre, '(lista)', 'ERROR: ' + n.error); problemas.push(def.nombre + ': no se pudo crear'); continue; }
        idLista = n.d.Id;
        estadoLista = 'creada';
      } else {
        anotar(def.nombre, '(lista)', 'ERROR: ' + l.error); problemas.push(def.nombre + ': no se pudo consultar'); continue;
      }
      anotar(def.nombre, '(lista)', estadoLista);

      // 2. Las columnas
      var actuales = await columnasDe(idLista);
      for (var j = 0; j < def.columnas.length; j++) {
        var col = def.columnas[j], estado;
        if (actuales[col.nombre]) {
          estado = 'ya existía';
          if (actuales[col.nombre].TypeAsString !== col.tipo) {
            estado += ' (tipo ' + actuales[col.nombre].TypeAsString + ', se esperaba ' + col.tipo + ')';
            problemas.push(def.nombre + '.' + col.nombre + ': tipo distinto al esperado');
          }
        } else {
          var f = await api("web/lists(guid'" + idLista + "')/fields/createfieldasxml", 'POST', {
            parameters: {
              __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' },
              SchemaXml: xmlColumna(col),
              // 8 = respetar el nombre interno; 16 = mostrarla en la vista. Datos no se muestra.
              Options: col.tipo === 'Note' ? 8 : 24
            }
          });
          if (!f.ok) { anotar(def.nombre, col.nombre, 'ERROR: ' + f.error); problemas.push(def.nombre + '.' + col.nombre + ': no se pudo crear'); continue; }
          estado = 'creada';
          if (f.d.InternalName !== col.nombre) {
            estado += ' con nombre interno ' + f.d.InternalName;
            problemas.push(def.nombre + '.' + col.nombre + ': quedó con otro nombre interno (' + f.d.InternalName + ')');
          }
        }
        anotar(def.nombre, col.nombre, estado);
      }

      // 3. Los índices: se comprueban contra lo que SharePoint dice, no contra lo pedido.
      var conIndice = def.columnas.filter(function (x) { return x.indice; });
      if (conIndice.length) {
        actuales = await columnasDe(idLista);
        for (var k = 0; k < conIndice.length; k++) {
          var ci = conIndice[k], campo = actuales[ci.nombre];
          if (!campo) continue;
          if (!campo.Indexed) {
            var m = await api("web/lists(guid'" + idLista + "')/fields/getbyinternalnameortitle('" + ci.nombre + "')", 'POST',
              { __metadata: { type: campo.__metadata.type }, Indexed: true },
              { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
            if (!m.ok) { anotar(def.nombre, ci.nombre + ' (índice)', 'ERROR: ' + m.error); problemas.push(def.nombre + '.' + ci.nombre + ': falta el índice'); continue; }
          }
        }
        actuales = await columnasDe(idLista);
        conIndice.forEach(function (ci2) {
          var ok = actuales[ci2.nombre] && actuales[ci2.nombre].Indexed;
          anotar(def.nombre, ci2.nombre + ' (índice)', ok ? 'con índice' : 'SIN ÍNDICE');
          if (actuales[ci2.nombre] && !ok) problemas.push(def.nombre + '.' + ci2.nombre + ': falta el índice');
        });
      }
    }
  } catch (e) {
    problemas.push('El guion se detuvo: ' + (e && e.message ? e.message : e));
  }

  console.table(informe);
  // Los problemas repetidos (creación e índice de la misma columna) se muestran una vez.
  problemas = problemas.filter(function (p, idx) { return problemas.indexOf(p) === idx; });
  if (problemas.length) {
    console.error('TERMINÓ CON ' + problemas.length + ' PENDIENTE(S):\n- ' + problemas.join('\n- '));
  } else {
    console.log('%cLISTAS COMPLETAS: ' + LISTAS.length + ' listas, sin pendientes.', 'color:green;font-weight:bold');
  }
})();
