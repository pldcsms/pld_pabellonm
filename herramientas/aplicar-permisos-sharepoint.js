/*
 * PLD Pabellón M: aplica en SharePoint los permisos por lista (Fase 7 del plan).
 *
 * Cómo se usa
 *   1. Entrar con la cuenta propietaria del sitio a
 *      https://pabellonm.sharepoint.com/sites/PLDPabellonM
 *      (en el perfil del navegador de Pabellón M o en ventana privada).
 *   2. Abrir las herramientas del navegador (F12) y la pestaña Consola.
 *   3. Pegar este archivo completo, presionar Enter y aceptar la confirmación.
 *
 * Qué hace
 *   - Crea el nivel de permisos «Agregar sin modificar» (ver y agregar
 *     elementos, sin editar ni eliminar) si no existe.
 *   - Crea el grupo «PLD Supervisores» si no existe y le da «Editar» en el sitio.
 *   - En cada lista de la tabla: si lo que hereda del sitio no coincide con
 *     su fila, deja de heredar (copiando los permisos actuales) y ajusta solo
 *     a dos grupos: PLD Supervisores y los miembros del sitio (asesores).
 *   - Al final imprime una tabla con el permiso efectivo de cada grupo.
 *
 * Qué no hace
 *   - No agrega ni quita personas de ningún grupo.
 *   - No toca a los propietarios (control total) ni a los visitantes.
 *   - No borra listas, elementos ni niveles de permisos.
 *   - No envía datos fuera de SharePoint: solo llama a la API del propio sitio,
 *     con la sesión de quien lo ejecuta.
 *   Se puede ejecutar varias veces: solo cambia lo que no coincide con la tabla.
 */
(async function () {
  'use strict';

  var SITIO = 'https://pabellonm.sharepoint.com/sites/PLDPabellonM';
  var GRUPO_SUP = 'PLD Supervisores';
  var NIVEL_AGREGAR = 'Agregar sin modificar';

  // Permiso de cada grupo por lista: 'editar' | 'leer' | 'agregar' | 'ninguno'.
  //   sup = PLD Supervisores, ase = miembros del sitio (asesores).
  var TABLA = [
    { listas: ['PLD_Clientes', 'PLD_Ops_Liq', 'PLD_Alertas'], sup: 'editar', ase: 'editar' },
    { listas: ['PLD_Operaciones'], sup: 'editar', ase: 'leer' },
    { listas: ['PLD_RevaluacionRiesgo'], sup: 'editar', ase: 'ninguno' },
    { listas: ['PLD_Screening', 'PLD_HistorialRiesgo', 'PLD_Bitacora', 'PLD_Resultados'], sup: 'agregar', ase: 'agregar' },
    { listas: ['PLD_Config', 'PLD_Usuarios', 'PLD_Capacitacion', 'PLD_Evaluaciones', 'PLD_Blog',
               'PLD_Reportes', 'PLD_TipoCambio'], sup: 'leer', ase: 'leer' }
  ];
  // La biblioteca de documentos se localiza por su carpeta, no por su título (cambia con el idioma).
  var BIBLIOTECA = { carpetas: ['/Documentos compartidos', '/Shared Documents'], sup: 'editar', ase: 'editar' };

  if (location.href.toLowerCase().indexOf(SITIO.toLowerCase()) !== 0) {
    console.error('Este guion solo se ejecuta dentro de ' + SITIO + '. Abre ese sitio y vuelve a pegarlo.');
    return;
  }
  if (!confirm('Se van a aplicar los permisos por lista de PLD Pabellón M en:\n' + SITIO
      + '\n\nNo agrega ni quita personas y no toca a los propietarios.\n\n¿Continuar?')) {
    console.warn('Cancelado: no se cambió nada.');
    return;
  }

  var JSONV = 'application/json;odata=verbose';
  var digest = '';

  async function api(ruta, metodo, cuerpo) {
    var cab = { 'Accept': JSONV };
    if (metodo === 'POST') { cab['Content-Type'] = JSONV; if (digest) cab['X-RequestDigest'] = digest; }
    var r = await fetch(SITIO + '/_api/' + ruta, {
      method: metodo, headers: cab, credentials: 'same-origin',
      body: cuerpo ? JSON.stringify(cuerpo) : undefined
    });
    var texto = await r.text(), datos = null;
    try { datos = texto ? JSON.parse(texto) : null; } catch (e) {}
    var msg = datos && datos.error && datos.error.message ? datos.error.message.value : '';
    return { ok: r.ok, status: r.status, d: datos && datos.d, error: msg || (r.ok ? '' : 'HTTP ' + r.status) };
  }
  async function exigir(ruta, metodo, cuerpo, que) {
    var r = await api(ruta, metodo, cuerpo);
    if (!r.ok) throw new Error(que + ' (HTTP ' + r.status + '): ' + r.error);
    return r.d;
  }

  var informe = [], problemas = [];
  var nombreNivel = {};      // id del nivel -> nombre
  var LIMITADO = {};         // ids de «Acceso limitado»: SharePoint los pone y quita solo

  // Niveles reales de un grupo dentro de una colección de asignaciones.
  function nivelesDe(asignaciones, idGrupo) {
    var ids = [];
    asignaciones.forEach(function (a) {
      if (a.PrincipalId !== idGrupo) return;
      a.RoleDefinitionBindings.results.forEach(function (b) { if (!LIMITADO[b.Id]) ids.push(b.Id); });
    });
    return ids;
  }
  function coincide(ids, idDeseado) {
    return idDeseado ? (ids.length === 1 && ids[0] === idDeseado) : ids.length === 0;
  }
  function texto(ids) {
    return ids.length ? ids.map(function (i) { return nombreNivel[i] || ('nivel ' + i); }).join(' + ') : 'Sin acceso';
  }

  try {
    var c = await exigir('contextinfo', 'POST', null, 'No se pudo obtener el sello de seguridad');
    digest = c.GetContextWebInformation.FormDigestValue;

    // 1. El sitio y su grupo de miembros (los asesores)
    var web = await exigir('web?$select=Title,Url,AssociatedMemberGroup/Id,AssociatedMemberGroup/Title&$expand=AssociatedMemberGroup',
      'GET', null, 'No se pudo leer el sitio');
    if (!web.AssociatedMemberGroup || !web.AssociatedMemberGroup.Id) throw new Error('El sitio no tiene grupo de miembros asociado.');
    var idAse = web.AssociatedMemberGroup.Id;
    console.log('Sitio: ' + web.Title + ' | miembros: ' + web.AssociatedMemberGroup.Title);

    // 2. Niveles de permisos
    async function leerNiveles() {
      var d = await exigir('web/roledefinitions?$select=Id,Name,RoleTypeKind', 'GET', null, 'No se pudieron leer los niveles de permisos');
      return d.results;
    }
    var niveles = await leerNiveles();
    function porTipo(t) { return niveles.filter(function (n) { return n.RoleTypeKind === t; })[0]; }
    function porNombre(n) { return niveles.filter(function (x) { return x.Name === n; })[0]; }
    if (!porNombre(NIVEL_AGREGAR)) {
      // Ver elementos (1) + Agregar elementos (2) + Ver páginas de aplicación (128)
      // + Abrir (65536) + Ver páginas (131072) = 196739. Sin editar ni eliminar.
      await exigir('web/roledefinitions', 'POST', {
        __metadata: { type: 'SP.RoleDefinition' },
        BasePermissions: { __metadata: { type: 'SP.BasePermissions' }, High: '0', Low: '196739' },
        Name: NIVEL_AGREGAR,
        Description: 'Ver y agregar elementos, sin editar ni eliminar. PLD Pabellón M.',
        Order: 180
      }, 'No se pudo crear el nivel «' + NIVEL_AGREGAR + '»');
      niveles = await leerNiveles();
      informe.push({ Elemento: 'Nivel «' + NIVEL_AGREGAR + '»', Supervisores: '', Asesores: '', Estado: 'creado' });
    } else {
      informe.push({ Elemento: 'Nivel «' + NIVEL_AGREGAR + '»', Supervisores: '', Asesores: '', Estado: 'ya existía' });
    }
    niveles.forEach(function (n) { nombreNivel[n.Id] = n.Name; if (n.RoleTypeKind === 1) LIMITADO[n.Id] = true; });
    // Editar = tipo 6; si el sitio no lo tuviera, Colaborar (tipo 3). Leer = tipo 2.
    var nEditar = porTipo(6) || porTipo(3), nLeer = porTipo(2), nAgregar = porNombre(NIVEL_AGREGAR);
    if (!nEditar || !nLeer || !nAgregar) throw new Error('Faltan niveles de permisos base en el sitio (Editar, Leer o «' + NIVEL_AGREGAR + '»).');
    var ID_NIVEL = { editar: nEditar.Id, leer: nLeer.Id, agregar: nAgregar.Id, ninguno: 0 };

    // 3. Grupo de supervisores
    var g = await api("web/sitegroups/getbyname('" + GRUPO_SUP + "')?$select=Id,Title", 'GET');
    var idSup, estadoGrupo;
    if (g.ok && g.d && g.d.Id) { idSup = g.d.Id; estadoGrupo = 'ya existía'; }
    else {
      var ng = await exigir('web/sitegroups', 'POST', {
        __metadata: { type: 'SP.Group' }, Title: GRUPO_SUP,
        Description: 'Supervisores de PLD Pabellón M'
      }, 'No se pudo crear el grupo «' + GRUPO_SUP + '»');
      idSup = ng.Id; estadoGrupo = 'creado';
    }

    async function asignacionesDe(base) {
      var d = await exigir(base + '/roleassignments?$expand=RoleDefinitionBindings', 'GET', null, 'No se pudieron leer los permisos');
      return d.results;
    }

    // El grupo necesita permiso en el sitio para poder entrar: Editar, igual que los miembros.
    var delSitio = await asignacionesDe('web');
    if (!nivelesDe(delSitio, idSup).length) {
      await exigir('web/roleassignments/addroleassignment(principalid=' + idSup + ',roledefid=' + ID_NIVEL.editar + ')',
        'POST', null, 'No se pudo dar permiso en el sitio a «' + GRUPO_SUP + '»');
      delSitio = await asignacionesDe('web');
      estadoGrupo += ', se le dio ' + nombreNivel[ID_NIVEL.editar] + ' en el sitio';
    }
    informe.push({ Elemento: 'Grupo «' + GRUPO_SUP + '»', Supervisores: texto(nivelesDe(delSitio, idSup)),
      Asesores: texto(nivelesDe(delSitio, idAse)), Estado: estadoGrupo + ' (permisos en el sitio)' });

    // 4. Las listas
    var pendientes = [];
    TABLA.forEach(function (fila) {
      fila.listas.forEach(function (n) { pendientes.push({ nombre: n, sup: fila.sup, ase: fila.ase }); });
    });
    pendientes.push({ nombre: 'Biblioteca de documentos', biblioteca: true, sup: BIBLIOTECA.sup, ase: BIBLIOTECA.ase });

    // Deja a un grupo con exactamente el nivel pedido (o sin ninguno) en una lista con permisos propios.
    async function ajustar(base, asignaciones, idGrupo, idDeseado) {
      var actuales = nivelesDe(asignaciones, idGrupo);
      if (idDeseado && actuales.indexOf(idDeseado) < 0) {
        await exigir(base + '/roleassignments/addroleassignment(principalid=' + idGrupo + ',roledefid=' + idDeseado + ')',
          'POST', null, 'No se pudo asignar el permiso');
      }
      for (var k = 0; k < actuales.length; k++) {
        if (actuales[k] === idDeseado) continue;
        await exigir(base + '/roleassignments/removeroleassignment(principalid=' + idGrupo + ',roledefid=' + actuales[k] + ')',
          'POST', null, 'No se pudo retirar el permiso');
      }
    }

    for (var i = 0; i < pendientes.length; i++) {
      var p = pendientes[i];
      console.log('[' + (i + 1) + '/' + pendientes.length + '] ' + p.nombre);
      try {
        var lista = null;
        if (p.biblioteca) {
          var bs = await exigir('web/lists?$filter=BaseTemplate eq 101&$select=Id,Title,HasUniqueRoleAssignments,RootFolder/ServerRelativeUrl&$expand=RootFolder',
            'GET', null, 'No se pudieron leer las bibliotecas');
          lista = bs.results.filter(function (b) {
            var u = decodeURIComponent(b.RootFolder.ServerRelativeUrl || '');
            return BIBLIOTECA.carpetas.some(function (cz) { return u.slice(-cz.length) === cz; });
          })[0];
          if (!lista) throw new Error('no se encontró la biblioteca de documentos del sitio');
        } else {
          var l = await api("web/lists/getbytitle('" + p.nombre + "')?$select=Id,Title,HasUniqueRoleAssignments", 'GET');
          if (!l.ok) throw new Error(l.status === 404 ? 'la lista no existe' : l.error);
          lista = l.d;
        }
        var base = "web/lists(guid'" + lista.Id + "')";
        var dSup = ID_NIVEL[p.sup], dAse = ID_NIVEL[p.ase];
        var propios = lista.HasUniqueRoleAssignments;
        var asig = propios ? await asignacionesDe(base) : delSitio;
        var estado;

        if (coincide(nivelesDe(asig, idSup), dSup) && coincide(nivelesDe(asig, idAse), dAse)) {
          estado = propios ? 'ya estaba bien (permisos propios)' : 'ya estaba bien (hereda del sitio)';
        } else {
          if (!propios) {
            // Se copian los permisos actuales: propietarios y visitantes quedan como estaban.
            await exigir(base + '/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)',
              'POST', null, 'No se pudo dejar de heredar permisos');
            asig = await asignacionesDe(base);
            propios = true;
          }
          await ajustar(base, asig, idSup, dSup);
          await ajustar(base, asig, idAse, dAse);
          estado = 'ajustada';
        }

        // Comprobación contra lo que SharePoint dice, no contra lo pedido.
        var fin = propios ? await asignacionesDe(base) : delSitio;
        var okSup = coincide(nivelesDe(fin, idSup), dSup), okAse = coincide(nivelesDe(fin, idAse), dAse);
        if (!okSup || !okAse) { estado = 'NO COINCIDE con la tabla'; problemas.push(p.nombre + ': los permisos no quedaron como en la tabla'); }
        informe.push({ Elemento: p.biblioteca ? p.nombre + ' (' + lista.Title + ')' : p.nombre,
          Supervisores: texto(nivelesDe(fin, idSup)), Asesores: texto(nivelesDe(fin, idAse)), Estado: estado });
      } catch (e) {
        informe.push({ Elemento: p.nombre, Supervisores: '', Asesores: '', Estado: 'ERROR: ' + (e && e.message ? e.message : e) });
        problemas.push(p.nombre + ': ' + (e && e.message ? e.message : e));
      }
    }
  } catch (e) {
    problemas.push('El guion se detuvo: ' + (e && e.message ? e.message : e));
  }

  console.table(informe);
  if (problemas.length) {
    console.error('TERMINÓ CON ' + problemas.length + ' PENDIENTE(S):\n- ' + problemas.join('\n- '));
  } else {
    console.log('%cPERMISOS COMPLETOS: ' + (informe.length - 2) + ' listas revisadas, sin pendientes.', 'color:green;font-weight:bold');
  }
})();
