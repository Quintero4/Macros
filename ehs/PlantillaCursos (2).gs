const MT_TCO_PLANTILLA = '1JoGoLA5mjzYbhOTCFgZm2sTCEVENr6Gi';
const MT_TCO_MIME =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation';


const MT_INFORMES_PLANTILLA = {
  tco: {
    curso: 'TCO',
    diapositivas: [
      { numero: 3, etiqueta: 'TCO', fila: 2, columnas: 'BCDEFGHIJKL' }
    ]
  },
  safety: {
    curso: 'Safety Culture',
    diapositivas: [
      { numero: 5, etiqueta: 'Safety Culture WC', fila: 9, columnas: 'BCDEFGHIJKL' },
      { numero: 6, etiqueta: 'Safety Culture BC', fila: 2, columnas: 'BCDEF' }
    ]
  },
  fod: {
    curso: 'FOD',
    hoja: 'Resumen FOD',
    diapositivas: [
      { numero: 9, etiqueta: 'FOD', fila: 2, filas: 6, columnas: 'BCDEFGHIJKL' }
    ]
  },
  mantas: {
    curso: 'Formación de Mantas',
    hoja: 'Resumen Formación de mantas',
    diapositivas: [
      { numero: 8, etiqueta: 'Formación de Mantas', fila: 2, columnas: 'BCDEF' }
    ]
  },
  human: {
    curso: 'Human Factors',
    hojas: ['Resumen Human Factors', 'Resumen', 'Informes', 'Informe'],
    diapositivas: [
      { numero: 11, etiqueta: 'Human Factors', columnas: 'BCDEFGHIJKL' }
    ]
  },
  justFair: {
    curso: 'Just & Fair Aviation Safety',
    hoja: 'Resumen Formación Av_Safety',
    diapositivas: [{
      numero: 14,
      etiqueta: 'Just & Fair Aviation Safety',
      titulo: 'Just & Fair in practice',
      fila: 2,
      filas: 6,
      columnas: 'BCDEFGHIJKL'
    }]
  },
  crisis: {
    curso: 'Crisis Management',
    hoja: 'Resumen Crisis Management',
    diapositivas: [
      { numero: 7, etiqueta: 'Crisis Management', fila: 2, columnas: 'BCDEFG' }
    ]
  },
  onboarding: {
    curso: 'OnBoarding Aviation Safety',
    hoja: 'Resumen Formación OnBoarding',
    diapositivas: [{
      numero: 15,
      etiqueta: 'OnBoarding Aviation Safety',
      titulo: 'OnBoarding',
      fila: 2,
      filas: 6,
      columnas: 'BCDEFGHIJKL',
      retirarOle: true
    }]
  },
  health: {
    curso: 'CU H&S',
    hoja: 'Resumen',
    diapositivas: [
      {
        numero: 12,
        etiqueta: 'Health & Safety WC - Grupo 4',
        titulo: 'H&S For WC',
        tituloExcel: 'Grupo 4',
        fila: 10,
        columnas: 'BCDEFGHIJKL',
        retirarAviso2024: true
      },
      {
        numero: 13,
        etiqueta: 'Health & Safety BC - Grupo 1',
        titulo: 'H&S For BC',
        tituloExcel: 'Grupo 1',
        fila: 2,
        columnas: 'BCDEF',
        retirarAviso2024: true
      }
    ]
  },
  quality: {
    curso: 'Quality Essentials',
    hoja: 'Resumen',
    diapositivas: [
      {
        numero: 16,
        etiqueta: 'Quality Essentials Team Leaders',
        tituloExcel: 'Team Leaders',
        fila: 2,
        columnas: 'BCDEFGHIJKL',
        retirarOle: true
      },
      {
        numero: 17,
        etiqueta: 'Quality Essentials SteerCo',
        tituloExcel: 'SteerCo',
        fila: 10,
        columnas: 'BCDE',
        retirarOle: true
      }
    ]
  }
};


function generarTcoEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.tco, nombre, base64, fecha);
}


function generarSafetyEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.safety, nombre, base64, fecha);
}


function generarFodEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.fod, nombre, base64, fecha);
}


function generarMantasEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.mantas, nombre, base64, fecha);
}


function generarHumanFactorsEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.human, nombre, base64, fecha);
}


function generarJustFairEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.justFair, nombre, base64, fecha);
}


function generarCrisisEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.crisis, nombre, base64, fecha);
}


function generarOnBoardingEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.onboarding, nombre, base64, fecha);
}


function generarHealthSafetyEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.health, nombre, base64, fecha);
}


function generarQualityEnPlantilla(nombre, base64, fecha) {
  return mtGenerarEnPlantilla_(MT_INFORMES_PLANTILLA.quality, nombre, base64, fecha);
}


function mtGenerarEnPlantilla_(informe, nombre, base64, fecha) {
  if (!/\.xlsx$/i.test(nombre || '') || !base64) {
    throw new Error('Selecciona el Excel de ' + informe.curso + '.');
  }


  const fechaUtc = new Date(fecha + 'T00:00:00Z');


  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha || '') ||
      !Number.isFinite(fechaUtc.getTime()) ||
      fechaUtc.toISOString().slice(0, 10) !== fecha) {
    throw new Error('Indica la fecha del informe de ' + informe.curso + '.');
  }


  const excel = Utilities.newBlob(
    Utilities.base64Decode(base64), 'application/zip', nombre
  );


  const { leer, nombreHoja } = mtLeerResumen_(
    excel, informe.hojas || [informe.hoja || 'Resumen']
  );


  const secciones = informe.diapositivas.map(seccion => ({
    ...seccion,
    tabla: mtLeerTabla_(leer, seccion, nombreHoja)
  }));


  const plantilla = DriveApp.getFileById(MT_TCO_PLANTILLA).getBlob();
  const anio = fecha.slice(0, 4);
  const mes = Number(fecha.slice(5, 7)) - 1;
  const archivo = 'Mandatory Training - ' + informe.curso + ' ' + fecha + '.pptx';


  if (Number(anio) < 2027) {
    for (const seccion of secciones) {
      seccion.serie = Array(12).fill(null);
      seccion.serie[mes] = seccion.tabla[seccion.tabla.length - 1][1];
    }


    return mtCrearPpt_(plantilla, secciones, anio, archivo);
  }


  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(30000);


  try {
    const propiedades = PropertiesService.getScriptProperties();
    const cambios = {};


    for (const seccion of secciones) {
      const grupo = seccion.etiqueta.toLowerCase().replace(/ /g, '.');
      const clave = 'mandatoryTraining.' + grupo + '.' + anio;
      const historial = JSON.parse(propiedades.getProperty(clave) || '{}');


      if (!historial[mes] || fecha >= historial[mes].fecha) {
        historial[mes] = {
          fecha,
          valor: seccion.tabla[seccion.tabla.length - 1][1]
        };
      }


      seccion.serie = Array.from({ length: 12 }, (_, i) =>
        historial[i] ? historial[i].valor : null
      );


      cambios[clave] = JSON.stringify(historial);
    }


    const resultado = mtCrearPpt_(plantilla, secciones, anio, archivo);


    propiedades.setProperties(cambios);


    return resultado;
  } finally {
    bloqueo.releaseLock();
  }
}


function mtLeerResumen_(excel, nombresHoja) {
  const partes = new Map(
    Utilities.unzip(excel).map(blob => [blob.getName(), blob])
  );


  const libro = mtTcoRaizXml_(partes, 'xl/workbook.xml');
  const rels = mtTcoRaizXml_(partes, 'xl/_rels/workbook.xml.rels');
  const ns = libro.getNamespace();


  const nsRel = XmlService.getNamespace(
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  );


  const hojas = libro.getChild('sheets', ns).getChildren('sheet', ns);


  const hojasPorNombre = new Map(hojas.map(hoja => [
    hoja.getAttribute('name').getValue().trim().toLowerCase(),
    hoja
  ]));


  const nombreHoja = nombresHoja.find(
    nombre => hojasPorNombre.has(nombre.toLowerCase())
  );


  if (!nombreHoja) {
    throw new Error(
      'No encontré la hoja ' + nombresHoja.join(' o ') +
      '. Hojas del Excel: ' +
      hojas.map(hoja => hoja.getAttribute('name').getValue()).join(', ')
    );
  }


  const hoja = hojasPorNombre.get(nombreHoja.toLowerCase());
  const id = hoja.getAttribute('id', nsRel).getValue();


  const relacion = rels.getChildren().find(elemento =>
    elemento.getAttribute('Id').getValue() === id
  );


  if (!relacion) {
    throw new Error('No se pudo localizar el contenido de «' + nombreHoja + '».');
  }


  const destino = relacion.getAttribute('Target').getValue();
  const ruta = destino.startsWith('/') ? destino.slice(1) : 'xl/' + destino;
  const archivoHoja = mtTcoRaizXml_(partes, ruta);
  const nsHoja = archivoHoja.getNamespace();


  const cadenas = partes.has('xl/sharedStrings.xml')
    ? mtTcoRaizXml_(partes, 'xl/sharedStrings.xml').getChildren().map(mtTcoTextoExcel_)
    : [];


  const celdas = new Map();


  for (const fila of archivoHoja.getChild('sheetData', nsHoja).getChildren('row', nsHoja)) {
    for (const celda of fila.getChildren('c', nsHoja)) {
      celdas.set(celda.getAttribute('r').getValue(), celda);
    }
  }


  function valorGuardado(referencia) {
    const celda = celdas.get(referencia);
    if (!celda) return '';


    const atributoTipo = celda.getAttribute('t');
    const tipo = atributoTipo ? atributoTipo.getValue() : '';
    const valor = celda.getChildText('v', nsHoja);


    if (tipo === 's') return cadenas[Number(valor)];


    if (tipo === 'inlineStr') {
      return mtTcoTextoExcel_(celda.getChild('is', nsHoja));
    }


    if (tipo === 'e' ||
        ((valor === null || valor === '') && celda.getChild('f', nsHoja))) {
      throw new Error(
        nombreHoja + '!' + referencia +
        ' no tiene un valor calculado válido. Abre el Excel, actualiza sus fórmulas y guárdalo.'
      );
    }


    if (valor === null) return '';


    return !tipo || tipo === 'n' ? Number(valor) : valor;
  }


  const ultimaFila = Array.from(celdas.keys()).reduce((maxima, referencia) =>
    Math.max(maxima, Number(referencia.replace(/^[A-Z]+/i, '')) || 0), 0
  );

  return { leer: valorGuardado, nombreHoja, ultimaFila };
}


function mtLeerTabla_(leer, seccion, nombreHoja) {
  let { fila, filas = 5, columnas } = seccion;


  if (seccion.numero === 11) {
    ({ fila, filas } = mtRangoHuman_(leer, nombreHoja));
  }


  if (seccion.numero === 9 || seccion.numero === 11) {
    while (columnas.length > 2 &&
           !String(leer(columnas.slice(-1) + (fila + 1))).trim()) {
      columnas = columnas.slice(0, -1);
    }
  }


  const tabla = Array.from({ length: filas }, (_, i) =>
    Array.from(columnas, letra => leer(letra + (i + fila)))
  );


  const porcentaje = tabla[tabla.length - 1][1];


  if (String(tabla[1][1]).trim().toUpperCase() !== 'TAOA(X)' ||
      !Number.isFinite(porcentaje) ||
      porcentaje < 0 ||
      porcentaje > 1) {
    throw new Error(
      'La tabla de ' + seccion.etiqueta +
      ' en ' + nombreHoja + '!B' + fila +
      ' no tiene el encabezado TAOA(X) o un porcentaje total válido.'
    );
  }


  const encabezado = String(tabla[0][0]).trim();


  const encabezadoCorrecto = seccion.numero === 9
    ? /\bFOD\b/i.test(encabezado)
    : encabezado.toLowerCase().includes(
        (seccion.tituloExcel || seccion.titulo || seccion.etiqueta).toLowerCase()
      );


  if (seccion.numero !== 3 && seccion.numero !== 11 && !encabezadoCorrecto) {
    throw new Error(
      'El encabezado de ' + nombreHoja + '!B' + fila +
      ' no corresponde a ' + seccion.etiqueta + '.'
    );
  }


  return tabla;
}


function mtRangoHuman_(leer, nombreHoja) {
  for (let fila = 1; fila <= 30; fila++) {
    const titulo = String(leer('B' + fila));


    if (!/human\s+factors|factores\s+humanos/i.test(titulo) ||
        String(leer('C' + (fila + 1))).trim().toUpperCase() !== 'TAOA(X)') {
      continue;
    }


    for (let total = fila + 4; total <= fila + 12; total++) {
      if (/^total(?:\s|$)/i.test(String(leer('B' + total)).trim())) {
        return { fila, filas: total - fila + 1 };
      }
    }
  }


  throw new Error(
    'En «' + nombreHoja +
    '» no encontré la tabla Human Factors con TAOA(X) en la columna C y TOTAL en la B.'
  );
}


function mtTcoRaizXml_(partes, ruta) {
  const parte = partes.get(ruta);


  if (!parte) {
    throw new Error('El archivo no contiene ' + ruta + '.');
  }


  return XmlService.parse(
    parte.getDataAsString('UTF-8')
  ).getRootElement();
}


function mtTcoTextoExcel_(elemento) {
  if (!elemento) return '';


  const ns = elemento.getNamespace();


  return elemento.getChildren().map(hijo => {
    if (hijo.getName() === 't') return hijo.getText();
    if (hijo.getName() === 'r') return hijo.getChildText('t', ns) || '';
    return '';
  }).join('');
}


function mtCrearPpt_(plantilla, secciones, anio, nombre) {
  const partes = Utilities.unzip(
    plantilla.copyBlob().setContentType('application/zip')
  );


  for (const seccion of secciones) {
    const ruta = 'ppt/slides/slide' + seccion.numero + '.xml';
    const indice = partes.findIndex(parte => parte.getName() === ruta);


    if (indice < 0) {
      throw new Error('El PPTX no contiene la diapositiva ' + seccion.numero + '.');
    }


    let xml = partes[indice].getDataAsString('UTF-8');


    const texto = xml
      .replace(/<[^>]*>/g, '')
      .replace(/&amp;/g, '&')
      .replace(/\s+/g, ' ');


    const tituloEsperado = seccion.titulo || seccion.etiqueta;


    if (!texto.toLowerCase().includes(tituloEsperado.toLowerCase()) ||
        !xml.includes('</p:spTree>')) {
      throw new Error(
        'La diapositiva ' + seccion.numero +
        ' no coincide con ' + seccion.etiqueta + '.'
      );
    }


    let id = Math.max(0, ...Array.from(
      xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g),
      coincidencia => Number(coincidencia[1])
    ));


    const siguiente = () => ++id;


    if (seccion.numero === 3) {
      xml = xml.replace(
        /<a:t>TCO 20\d{2}<\/a:t>/,
        '<a:t>TCO ' + anio + '</a:t>'
      );


      xml = xml.replace(
        /<p:sp(?:\s[^>]*)?>[\s\S]*?<\/p:sp>/g,
        segmento => segmento.includes('To be finished at end of June 2026')
          ? ''
          : segmento
      );
    }


    if (seccion.retirarAviso2024) {
      xml = xml.replace(
        /<p:sp(?:\s[^>]*)?>[\s\S]*?<\/p:sp>/g,
        elemento => elemento.includes('To be finished at end of 2024')
          ? ''
          : elemento
      );
    }


    if (seccion.retirarOle) {
      xml = xml.replace(
        /<p:graphicFrame(?:\s[^>]*)?>[\s\S]*?<\/p:graphicFrame>/g,
        elemento => elemento.includes(
          'http://schemas.openxmlformats.org/presentationml/2006/ole'
        ) ? '' : elemento
      );
    }


    if (seccion.prepararXml) {
      xml = seccion.prepararXml(xml);
    }

    const contenido = seccion.renderizar
      ? seccion.renderizar(siguiente)
      : mtTcoTablaXml_(seccion.tabla, siguiente, seccion.etiqueta) +
        mtTcoGraficoXml_(seccion.serie, anio, siguiente, seccion.etiqueta);


    xml = xml.replace('</p:spTree>', () => contenido + '</p:spTree>');


    partes[indice] = Utilities.newBlob(xml, 'application/xml', ruta);
  }


  const salida = Utilities.zip(partes, nombre).setContentType(MT_TCO_MIME);


  return {
    nombre,
    mimeType: MT_TCO_MIME,
    base64: Utilities.base64Encode(salida.getBytes())
  };
}


function mtTcoTablaXml_(tabla, siguiente, etiqueta) {
  const esTco = etiqueta === 'TCO';


  const tablaAncha =
    tabla[0].length > 5 && etiqueta !== 'Crisis Management';


  const anchoDatos = tablaAncha ? 674000 : 1150000;


  const anchos = [
    1300000,
    ...Array(tabla[0].length - 1).fill(anchoDatos)
  ];


  const anchoTotal = anchos.reduce((total, ancho) => total + ancho, 0);


  const posicionX = tablaAncha
    ? 550000
    : Math.round((9144000 - anchoTotal) / 2);


  const alto = tabla.length > 5 ? 220000 : 240000;
  const filaTotal = tabla.length - 1;


  const columnas = anchos.map(ancho =>
    '<a:gridCol w="' + ancho + '"/>'
  ).join('');


  const borde = ['L', 'R', 'T', 'B'].map(lado =>
    '<a:ln' + lado + ' w="9000"><a:solidFill><a:srgbClr val="000000"/>' +
    '</a:solidFill></a:ln' + lado + '>'
  ).join('');


  const filas = tabla.map((fila, i) => {
    const celdas = fila.map((valor, j) => {
      const texto = i === filaTotal && typeof valor === 'number'
        ? mtTcoPorcentaje_(valor)
        : valor;


      const color = i === 0
        ? (esTco ? 'DCE6F1' : '144D62')
        : i === 1 && j > 0
          ? 'B8CC80'
          : i === filaTotal && j === 1
            ? (!esTco && valor === 1 ? '4FA225' : '00B0F0')
            : i === filaTotal && j > 1
              ? (valor === 1
                  ? (esTco ? '00B050' : '4FA225')
                  : (esTco ? '95B3D7' : 'FFFFFF'))
              : 'FFFFFF';


      const fusion = i !== 0
        ? ''
        : j === 0
          ? ' gridSpan="' + tabla[0].length + '"'
          : ' hMerge="1"';


      const negrita =
        (!esTco && (i === 0 || i === filaTotal) && (i === 0 || j > 0)) ||
        (i === 1 && j > 0) ||
        (i === filaTotal && j === 1);


      return '<a:tc' + fusion + '>' +
        mtTcoTextoXml_(
          'a', texto, 850,
          i === 0 && !esTco ? 'FFFFFF' : '000000',
          negrita
        ) +
        '<a:tcPr marL="22000" marR="22000" marT="12000" marB="12000" anchor="ctr">' +
        borde +
        '<a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill>' +
        '</a:tcPr></a:tc>';
    }).join('');


    return '<a:tr h="' + alto + '">' + celdas + '</a:tr>';
  }).join('');


  return '<p:graphicFrame><p:nvGraphicFramePr>' +
    '<p:cNvPr id="' + siguiente() + '" name="Tabla ' + mtTcoEscaparXml_(etiqueta) + '"/>' +
    '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
    '<p:xfrm><a:off x="' + posicionX + '" y="1150000"/>' +
    '<a:ext cx="' + anchoTotal + '" cy="' + alto * tabla.length + '"/></p:xfrm>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    '<a:tbl><a:tblPr/><a:tblGrid>' + columnas + '</a:tblGrid>' +
    filas + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
}


function mtTcoGraficoXml_(serie, anio, siguiente, etiqueta) {
  const formas = [];


  function agregar(nombre, x, y, w, h, color, texto, puntos) {
    formas.push(
      mtTcoFormaXml_(siguiente(), nombre, x, y, w, h, color, texto, puntos)
    );
  }


  agregar(
    'Fondo del gráfico ' + etiqueta,
    1150000, 2590000, 6840000, 3330000, '081E56'
  );


  agregar(
    'Título del gráfico',
    1460000, 2720000, 6220000, 350000, null,
    ('TOTAL ' + etiqueta + ' TAOA(X) · ' + anio).toUpperCase(),
    1200
  );


  const izquierda = 1840000;
  const arriba = 3240000;
  const alto = 2200000;
  const paso = 490000;


  for (let porcentaje = 0; porcentaje <= 100; porcentaje += 10) {
    const y = arriba + alto * (100 - porcentaje) / 100;


    agregar(
      'Escala ' + porcentaje,
      1210000, y - 95000, 555000, 190000,
      null, porcentaje + '%', 760
    );


    agregar(
      'Línea ' + porcentaje,
      izquierda, y, paso * 12, 6500, '7F99C6'
    );
  }


  const meses = [
    'ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN',
    'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'
  ];


  meses.forEach((mes, i) => {
    const x = izquierda + i * paso;


    agregar(
      'Mes ' + mes,
      x, 5490000, paso, 220000, null, mes, 760
    );


    const valor = serie[i];
    if (valor === null) return;


    const altura = Math.round(alto * valor);
    const y = arriba + alto - altura;


    if (altura > 0) {
      agregar(
        'Barra ' + mes,
        x + 120000, y, 250000, altura, '00B0F0'
      );
    }


    agregar(
      'Valor ' + mes,
      x - 10000, y - 175000, paso + 20000, 175000,
      null, mtTcoPorcentaje_(valor), 730
    );
  });


  return formas.join('');
}


function mtTcoFormaXml_(id, nombre, x, y, w, h, color, texto, puntos) {
  const relleno = color
    ? '<a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill>'
    : '<a:noFill/>';


  return '<p:sp><p:nvSpPr><p:cNvPr id="' + id +
    '" name="' + mtTcoEscaparXml_(nombre) + '"/>' +
    '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/>' +
    '<a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    relleno + '<a:ln><a:noFill/></a:ln></p:spPr>' +
    (texto === undefined
      ? ''
      : mtTcoTextoXml_('p', texto, puntos, 'FFFFFF', true)) +
    '</p:sp>';
}


function mtTcoTextoXml_(prefijo, texto, puntos, color, negrita) {
  return '<' + prefijo + ':txBody>' +
    '<a:bodyPr anchor="ctr" lIns="0" rIns="0" tIns="0" bIns="0"/>' +
    '<a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r>' +
    '<a:rPr lang="es-ES" sz="' + puntos + '" b="' + (negrita ? '1' : '0') + '">' +
    '<a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill>' +
    '<a:latin typeface="Arial"/></a:rPr>' +
    '<a:t>' + mtTcoEscaparXml_(texto) + '</a:t>' +
    '</a:r></a:p></' + prefijo + ':txBody>';
}


function mtTcoEscaparXml_(texto) {
  return String(texto ?? '').replace(/[&<>"']/g, caracter =>
    ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&apos;'
    })[caracter]
  );
}


function mtTcoPorcentaje_(valor) {
  return (valor * 100).toFixed(2).replace('.', ',') + '%';
}
