function generarEhsEnPlantilla(nombre, base64, fecha) {
  if (!/\.xlsx$/i.test(nombre || '') || !base64) {
    throw new Error('Selecciona el Excel de EHS.');
  }

  const fechaUtc = new Date(fecha + 'T00:00:00Z');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha || '') ||
      !Number.isFinite(fechaUtc.getTime()) || fechaUtc.toISOString().slice(0, 10) !== fecha) {
    throw new Error('Indica la fecha del informe de EHS.');
  }

  const libro = Utilities.newBlob(Utilities.base64Decode(base64), 'application/zip', nombre);
  const managers = mtEhsLeerDetalle_(libro, 'EHS MOD 1,2', 'ABCDEFG', 6300000);
  const senior = mtEhsLeerDetalle_(libro, 'EHS MOD 1,2,3,4', 'ABCDEFGHI', 7550000);
  const { leer } = mtLeerResumen_(libro, ['Resumen EHS']);

  const tablas = [
    { nombre: 'Senior & Middle Managers', filas: mtEhsLeerResumen_(leer, 2, 7), color: '00B0F0' },
    { nombre: 'Managers', filas: mtEhsLeerResumen_(leer, 10, 13), color: '6D96D3' }
  ];

  const anio = fecha.slice(0, 4);
  const mes = Number(fecha.slice(5, 7)) - 1;
  const plantilla = DriveApp.getFileById(MT_TCO_PLANTILLA).getBlob();
  const archivo = 'Mandatory Training - EHS ' + fecha + '.pptx';

  function exportar(historial) {
    for (const [i, tabla] of tablas.entries()) {
      if (!historial[i][mes] || fecha >= historial[i][mes].fecha) {
        historial[i][mes] = { fecha, valor: tabla.filas[tabla.filas.length - 1][1] };
      }
    }

    return mtCrearPpt_(plantilla, [
      {
        numero: 18, etiqueta: 'EHS MANAGERS',
        renderizar: siguiente => mtEhsTablaDetalleXml_(managers, siguiente)
      },
      {
        numero: 19, etiqueta: 'EHS SENIOR AND MIDDLE MANAGERS',
        prepararXml: xml => xml.replace(/<p:sp(?:\s[^>]*)?>[\s\S]*?<\/p:sp>/g, forma =>
          forma.includes('to be completed in 2024') && forma.includes('to be completed in 2025') ? '' : forma
        ),
        renderizar: siguiente => mtEhsTablaDetalleXml_(senior, siguiente)
      },
      {
        numero: 20,
        etiqueta: 'EHS GRAPH',
        titulo: 'Mod1 & Mod2 to be done in 2024 and Mod3 & Mod4 in 2025',
        prepararXml: mtEhsPrepararGrafico_,
        renderizar: siguiente => mtEhsResumenXml_(tablas, historial, siguiente)
      }
    ], anio, archivo);
  }

  if (Number(anio) < 2027) return exportar([{}, {}]);

  const bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(30000);
  try {
    const propiedades = PropertiesService.getScriptProperties();
    const clave = 'mandatoryTraining.ehs.' + anio;
    const historial = JSON.parse(propiedades.getProperty(clave) || '[{},{}]');
    const resultado = exportar(historial);
    propiedades.setProperty(clave, JSON.stringify(historial));
    return resultado;
  } finally {
    bloqueo.releaseLock();
  }
}

function mtEhsLeerDetalle_(libro, hoja, columnas, ancho) {
  const { leer, ultimaFila } = mtLeerResumen_(libro, [hoja]);
  const filas = [Array.from(columnas, letra => leer(letra + '3'))];
  if (!/employee\s*id/i.test(String(filas[0][2])) ||
      !/mod\s*1\b/i.test(String(filas[0][5]))) {
    throw new Error('No encontré las cabeceras de empleados y módulos en «' + hoja + '», fila 3.');
  }

  for (let fila = 4; fila <= ultimaFila; fila++) {
    if (String(leer('C' + fila)).trim() === '') continue;
    filas.push(Array.from(columnas, letra => leer(letra + fila)));
  }

  return { hoja, filas, ancho };
}

function mtEhsLeerResumen_(leer, desde, hasta) {
  const filas = [];
  for (let fila = desde; fila <= hasta; fila++) filas.push([leer('B' + fila), leer('C' + fila)]);
  const total = filas[filas.length - 1];
  const porcentaje = total[1];
  if (!/^total$/i.test(String(total[0]).trim()) ||
      !Number.isFinite(porcentaje) || porcentaje < 0 || porcentaje > 1) {
    throw new Error('Resumen EHS!C' + hasta + ' debe contener el porcentaje TOTAL.');
  }
  return filas;
}

function mtEhsPrepararGrafico_(xml) {
  return xml
    .replace(/<p:pic(?:\s[^>]*)?>[\s\S]*?<\/p:pic>/g, imagen =>
      imagen.includes('name="MI_IMAGEN_FIJA_EHS"') ? '' : imagen
    )
    .replace('<a:t>Mod1 &amp; Mod2 to be done in 2024 and Mod3 &amp; Mod4 in 2025</a:t>', '<a:t>EHS GRAPH</a:t>');
}

function mtEhsTablaDetalleXml_({ hoja, filas, ancho }, siguiente) {
  const pesos = [1.35, 1.15, .95, .75, 2.2, ...Array(filas[0].length - 5).fill(1.05)];
  const suma = pesos.reduce((a, b) => a + b, 0);
  const anchos = pesos.map(peso => Math.round(ancho * peso / suma));
  const alto = Math.min(163000, Math.floor(4800000 / filas.length));
  const fuente = Math.max(100, Math.min(610, Math.floor(alto / 210)));
  const coloresCabecera = ['0D7294', 'AD460E', '2A64A3', '3CA4CD'];

  return mtEhsTablaXml_(siguiente(), hoja, filas, anchos,
    Math.round((9144000 - ancho) / 2), 1160000, alto, (fila, i, j) => {
      if (i === 0) {
        return {
          fondo: j < 5 ? 'D9D9D9' : coloresCabecera[j - 5],
          color: j < 5 ? '000000' : 'FFFFFF',
          fuente, negrita: true
        };
      }
      const estados = fila.slice(5).map(mtEhsColorEstado_);
      const fondo = j >= 5 ? estados[j - 5]
        : estados.every(estado => estado === '00F000') ? '00F000' : 'FFFFFF';
      return { fondo, fuente };
    }
  );
}

function mtEhsColorEstado_(estado) {
  const valor = String(estado).trim().toLowerCase();
  if (/^(completed\b|exempt\b)/.test(valor)) return '00F000';
  if (valor === 'registered') return 'FFFF00';
  if (valor === 'pending') return 'FFC000';
  return valor ? 'E7E6E6' : 'FFFFFF';
}

function mtEhsResumenXml_(tablas, historial, siguiente) {
  const tablasXml = tablas.map((tabla, indice) => mtEhsTablaXml_(
    siguiente(), tabla.nombre, tabla.filas, [2020000, 700000],
    3212000, indice === 0 ? 1140000 : 2590000, 215000,
    (fila, i, j) => {
      const total = i === tabla.filas.length - 1 && j === 1;
      const anio = indice === 0 && i === 1 && j === 1;
      return {
        fondo: i === 0 ? (indice === 0 ? '215A9B' : 'A9BEDB')
          : total ? '00B0F0' : anio ? 'B8CC80' : 'FFFFFF',
        color: i === 0 && indice === 0 ? 'FFFFFF' : '000000',
        fuente: i === 0 || total ? 760 : 630,
        negrita: i === 0 || total || anio,
        texto: total ? mtTcoPorcentaje_(fila[j]) : fila[j]
      };
    }, true
  )).join('');

  return tablasXml + mtEhsGraficoXml_(tablas, historial, siguiente);
}

function mtEhsTablaXml_(id, nombre, filas, anchos, x, y, alto, formato, unirTitulo) {
  const borde = ['L', 'R', 'T', 'B'].map(lado =>
    '<a:ln' + lado + ' w="6000"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln' + lado + '>'
  ).join('');
  const grid = anchos.map(ancho => '<a:gridCol w="' + ancho + '"/>').join('');
  const ancho = anchos.reduce((total, valor) => total + valor, 0);
  const contenido = filas.map((fila, i) => {
    const celdas = fila.map((texto, j) => {
      const estilo = formato(fila, i, j);
      const fusion = unirTitulo && i === 0 ? (j === 0 ? ' gridSpan="2"' : ' hMerge="1"') : '';
      return '<a:tc' + fusion + '>' +
        mtTcoTextoXml_('a', estilo.texto ?? texto, estilo.fuente, estilo.color || '000000', estilo.negrita) +
        '<a:tcPr marL="9000" marR="9000" marT="0" marB="0" anchor="ctr">' +
        borde + '<a:solidFill><a:srgbClr val="' + estilo.fondo + '"/></a:solidFill></a:tcPr></a:tc>';
    }).join('');
    return '<a:tr h="' + alto + '">' + celdas + '</a:tr>';
  }).join('');

  return '<p:graphicFrame><p:nvGraphicFramePr>' +
    '<p:cNvPr id="' + id + '" name="' + mtTcoEscaparXml_(nombre) + '"/><p:cNvGraphicFramePr/><p:nvPr/>' +
    '</p:nvGraphicFramePr><p:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + ancho +
    '" cy="' + alto * filas.length + '"/></p:xfrm><a:graphic>' +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    '<a:tbl><a:tblPr/><a:tblGrid>' + grid + '</a:tblGrid>' + contenido +
    '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
}

function mtEhsGraficoXml_(tablas, historial, siguiente) {
  const formas = [];
  const agregar = (nombre, x, y, w, h, color, texto, fuente) => {
    formas.push(mtTcoFormaXml_(siguiente(), nombre, x, y, w, h, color, texto, fuente));
  };

  agregar('Fondo EHS', 1650000, 3690000, 5840000, 2370000, '081E56');
  agregar('Título gráfico', 1800000, 3790000, 5500000, 190000, null, 'EHS TOTAL', 950);
  for (const [i, tabla] of tablas.entries()) {
    const x = 2250000 + i * 2460000;
    agregar('Color ' + tabla.nombre, x, 4010000, 115000, 90000, tabla.color);
    agregar('Leyenda ' + tabla.nombre, x + 120000, 3970000, 1500000, 160000, null, tabla.nombre, 620);
  }

  const x = 2210000;
  const y = 4360000;
  const alto = 1390000;
  const paso = 421000;
  for (let porcentaje = 0; porcentaje <= 100; porcentaje += 20) {
    const nivel = y + alto * (100 - porcentaje) / 100;
    agregar('Eje ' + porcentaje, 1700000, nivel - 70000, 465000, 140000, null, porcentaje + '%', 620);
    agregar('Línea ' + porcentaje, x, nivel, paso * 12, 5500, '7F99C6');
  }

  const meses = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'];
  meses.forEach((mes, i) => {
    const inicio = x + i * paso;
    agregar('Mes ' + mes, inicio, 5790000, paso, 160000, null, mes, 650);

    tablas.forEach((tabla, j) => {
      const punto = historial[j][i];
      if (!punto) return;
      const altura = Math.round(punto.valor * alto);
      const arriba = y + alto - altura;
      const barraX = inicio + 65000 + j * 145000;
      if (altura > 0) agregar('Barra ' + tabla.nombre + ' ' + mes, barraX, arriba, 130000, altura, tabla.color);
      agregar('Porcentaje ' + tabla.nombre + ' ' + mes,
        barraX - 115000, arriba - 130000 - j * 125000,
        360000, 125000, null, mtTcoPorcentaje_(punto.valor), 530);
    });
  });
  return formas.join('');
}
