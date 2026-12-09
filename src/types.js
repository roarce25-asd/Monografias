/* ==========================================================================
   Definición de las planillas de monografía.
   Cada tipo dice: qué campos se muestran en el celular y en qué celda de la
   planilla original (plantillas/*.xlsx) se escribe cada uno al exportar.

   Tipos de campo:
     dm      número de Dm (entero)
     num     número (decimales)
     text    texto libre; "sug" = sugerencias que se tocan para llenar rápido
     area    texto largo (observaciones)
     lado    Derecho / Izquierdo → escribe D o I
     ladoX   Derecho / Izquierdo → marca X en la columna de cada lado
     one     elegir una opción. Si las opciones traen columna → marca X;
             si no, escribe el texto de la opción en la columna del campo
     many    marcar varias opciones (X en la columna de cada una)
     dscn    N° DSCN (se llena solo con la hora de la foto)

   x: columna donde se escribe, o [columna, filas hacia abajo desde la fila del elemento]
   ========================================================================== */
(function (g) {
  const LADO = { k: 'lado', t: 'lado', label: 'Lado', req: true };
  const EST = [['B', 'Bueno'], ['R', 'Regular'], ['M', 'Malo']];
  const estadoX = (b, r, m, label = 'Estado') => ({ k: 'estado', t: 'one', label, opts: [['B', 'Bueno', b], ['R', 'Regular', r], ['M', 'Malo', m]] });
  const estadoT = (x, k = 'estado', label = 'Estado') => ({ k, t: 'one', label, x, opts: EST });
  const DIST = x => ({ k: 'dist', t: 'num', label: 'Distancia al eje', unit: 'm', x });
  const DSCN = x => ({ k: 'dscn', t: 'dscn', label: 'N° DSCN', x });
  const OBS = x => ({ k: 'obs', t: 'area', label: 'Observaciones', x });
  const DM = x => ({ k: 'dm', t: 'dm', label: 'Ubicación (Dm)', req: true, x });
  const DMI = x => ({ k: 'dm', t: 'dm', label: 'Dm inicio', req: true, x });
  const DMF = x => ({ k: 'dm2', t: 'dm', label: 'Dm término', x });
  const SN = ['Sí', 'No'];

  const H = (proyecto, ruta, tramo, de, a, pagina, responsable) => ({ proyecto, ruta, tramo, de, a, pagina, responsable });

  const TYPES = [
    {
      id: 'postacion', name: 'Postación', ico: '⚡', file: 'postacion.xlsx', short: 'Poste',
      hdr: H('D5', 'D6', 'D7', 'N5', 'N6', 'R6', 'R8'),
      page: 45, first: 12, step: 1, per: 34,
      fields: [
        DM('A'), { ...LADO, x: 'B' },
        { k: 'material', t: 'one', label: 'Material del poste', opts: [['hormigon', 'Hormigón', 'C'], ['madera', 'Madera', 'D'], ['metal', 'Metal', 'E']] },
        DIST('F'),
        { k: 'tendido', t: 'many', label: 'Tipo de tendido', opts: [['bt', 'Eléctrico baja tensión (B.T.)', 'G'], ['mt', 'Eléctrico media tensión (M.T.)', 'H'], ['at', 'Eléctrico alta tensión (A.T.)', 'I'], ['tel', 'Teléfono', 'J'], ['otro', 'Otro', 'K']] },
        { k: 'extras', t: 'many', label: 'Otros elementos en el poste', opts: [['tirante', 'Tirante', 'L'], ['luminaria', 'Luminaria', 'M'], ['medidor', 'Medidor', 'N'], ['transformador', 'Transformador', 'O']] },
        DSCN('P'), OBS('Q')
      ]
    },
    {
      id: 'senales', name: 'Señalización', ico: '🚸', file: 'senales.xlsx', short: 'Señal',
      hdr: H('D4', 'D5', 'D6', 'L4', 'L5', 'O6', 'O8'),
      page: 52, first: 12, step: 2, per: 19,
      fields: [
        DM('A'), { ...LADO, x: 'B' },
        { k: 'tipo', t: 'text', label: 'Tipo de señal', x: 'C', sug: ['Reglamentaria', 'Preventiva', 'Informativa', 'Transitoria'] },
        { k: 'leyenda', t: 'text', label: 'Leyenda o código (signo)', x: 'D', ph: 'ej. RPI-1, PO-6, PARE' },
        { k: 'dim', t: 'text', label: 'Dimensiones de la placa (m)', x: 'E', ph: 'ej. 0.60 x 0.60', num: true },
        { k: 'npostes', t: 'num', label: 'Sustentación: N° de postes', x: 'H', int: true, sug: ['1', '2'] },
        { k: 'matpostes', t: 'text', label: 'Sustentación: material', x: 'I', sug: ['Acero', 'Madera', 'Hormigón'] },
        estadoT('J', 'estplaca', 'Estado de conservación de la placa'),
        estadoT('K', 'estpostes', 'Estado de conservación de los postes'),
        DIST('L'), DSCN('M'), OBS('N')
      ]
    },
    {
      id: 'cerco', name: 'Cercos', ico: '🪵', file: 'cerco.xlsx', short: 'Cerco',
      hdr: H('E5', 'E6', 'E7', 'L5', 'L6', 'O6', 'O8'),
      page: 52, first: 14, step: 1, per: 39,
      fields: [
        DMI('B'), DMF('C'), { ...LADO, x: 'D' },
        { k: 'tipo', t: 'many', label: 'Tipo de cerco', opts: [['pua', 'Alambre de púa', 'E'], ['bull', 'Malla bulldog', 'F'], ['gallinero', 'Malla gallinero', 'G'], ['acma', 'Malla ACMA', 'H'], ['otro', 'Otro', 'I']] },
        estadoX('J', 'K', 'L'), DSCN('M'), OBS('N')
      ]
    },
    {
      id: 'oat', name: 'Obras de arte transversales', ico: '🌀', file: 'oat.xlsx', short: 'OAT',
      hdr: H('G5', 'G6', 'G7', 'S5', 'S6', 'V6', 'V8'),
      page: 64, first: 11, step: 18, per: 3, numCol: 'A', clear: ['O30'],
      photos: [
        { k: 'be', label: 'Boca de entrada', area: ['A', 3, 'D', 17] },
        { k: 'bs', label: 'Boca de salida', area: ['K', 3, 'O', 17] },
        { k: 'pano', label: 'Vista panorámica', area: ['U', 3, 'V', 17] }
      ],
      fields: [
        DM('B'),
        { k: 'tipo', t: 'text', label: 'Tipo de obra de arte', x: 'C', sug: ['Tubo cemento', 'Tubo HDPE', 'Tubo corrugado acero', 'Cajón', 'Losa', 'Bóveda'] },
        { sec: 'Dimensiones' },
        { k: 'diam', t: 'num', label: 'Diámetro', unit: 'm', x: 'H' },
        { k: 'alto', t: 'num', label: 'Altura', unit: 'm', x: 'I' },
        { k: 'ancho', t: 'num', label: 'Ancho', unit: 'm', x: 'J' },
        { k: 'esviaje', t: 'num', label: 'Esviaje aproximado (grados)', x: 'K' },
        { sec: 'Largo' },
        { k: 'largo', t: 'num', label: 'Largo total', unit: 'm', x: 'L' },
        { k: 'largoI', t: 'num', label: 'Largo desde el eje hacia la izquierda', unit: 'm', x: 'M' },
        { k: 'largoD', t: 'num', label: 'Largo desde el eje hacia la derecha', unit: 'm', x: 'N' },
        { k: 'uso', t: 'one', label: 'Obra de arte de', opts: [['riego', 'Riego', 'O'], ['drenaje', 'Drenaje', 'P']] },
        { sec: 'Estado' },
        estadoT('Q', 'estducto', 'Estado del ducto'),
        estadoT('R', 'estmuros', 'Estado de los muros'),
        estadoT('S', 'estgr', 'Estado de los guardarruedas'),
        estadoT('T', 'estalas', 'Estado de las alas'),
        { k: 'emb', t: 'num', label: 'Embancamiento (%)', x: 'U', pct: true, sug: ['0', '25', '50', '75', '100'] },
        { k: 'agua', t: 'num', label: 'Altura de agua', unit: 'm', x: ['I', 1] },
        { k: 'nivel', t: 'num', label: 'Nivel máximo alcanzado', unit: 'm', x: ['O', 1] },
        { sec: 'Boca de entrada' },
        { k: 'beMA', t: 'num', label: 'Muro: altura a la clave', unit: 'm', x: ['F', 4] },
        { k: 'beML', t: 'num', label: 'Muro: largo', unit: 'm', x: ['F', 6] },
        { k: 'beME', t: 'num', label: 'Muro: espesor', unit: 'm', x: ['F', 8] },
        { k: 'beA1', t: 'num', label: 'Alas: altura 1', unit: 'm', x: ['F', 11] },
        { k: 'beA2', t: 'num', label: 'Alas: altura 2', unit: 'm', x: ['F', 13] },
        { k: 'beAE', t: 'num', label: 'Alas: espesor', unit: 'm', x: ['F', 15] },
        { k: 'beAL', t: 'num', label: 'Alas: largo', unit: 'm', x: ['F', 17] },
        { k: 'beDesc', t: 'area', label: 'Descripción boca de entrada', x: ['G', 4] },
        { sec: 'Boca de salida' },
        { k: 'bsMA', t: 'num', label: 'Muro: altura a la clave', unit: 'm', x: ['Q', 4] },
        { k: 'bsML', t: 'num', label: 'Muro: largo', unit: 'm', x: ['Q', 6] },
        { k: 'bsME', t: 'num', label: 'Muro: espesor', unit: 'm', x: ['Q', 8] },
        { k: 'bsA1', t: 'num', label: 'Alas: altura 1', unit: 'm', x: ['Q', 11] },
        { k: 'bsA2', t: 'num', label: 'Alas: altura 2', unit: 'm', x: ['Q', 13] },
        { k: 'bsAE', t: 'num', label: 'Alas: espesor', unit: 'm', x: ['Q', 15] },
        { k: 'bsAL', t: 'num', label: 'Alas: largo', unit: 'm', x: ['Q', 17] },
        { k: 'bsDesc', t: 'area', label: 'Descripción boca de salida', x: ['R', 4] }
      ]
    },
    {
      id: 'oal', name: 'Obras de arte longitudinales', ico: '💧', file: 'oal.xlsx', short: 'OAL',
      hdr: H('F4', 'F5', 'F6', 'M5', 'M6', 'P6', 'P8'),
      page: 19, first: 12, step: 1, per: 8,
      photos: [{ k: 'be', label: 'Boca de entrada' }, { k: 'bs', label: 'Boca de salida' }],
      fields: [
        DM('A'), { ...LADO, x: 'B' },
        { k: 'tipo', t: 'text', label: 'Tipo de obra de arte', x: 'C', sug: ['Tubo cemento', 'Tubo HDPE', 'Tubo corrugado acero', 'Cajón', 'Losa', 'Bóveda'] },
        { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'D', ph: 'ej. Ø 0.60', num: true },
        { k: 'long', t: 'num', label: 'Longitud', unit: 'm', x: 'E' },
        { sec: 'Muro de boca de entrada' },
        { k: 'beA', t: 'num', label: 'Altura a la clave', unit: 'm', x: 'F' },
        { k: 'beE', t: 'num', label: 'Espesor', unit: 'm', x: 'G' },
        { k: 'beL', t: 'num', label: 'Largo', unit: 'm', x: 'H' },
        estadoT('I', 'beEst', 'Estado'),
        { sec: 'Muro de boca de salida' },
        { k: 'bsA', t: 'num', label: 'Altura a la clave', unit: 'm', x: 'J' },
        { k: 'bsE', t: 'num', label: 'Espesor', unit: 'm', x: 'K' },
        { k: 'bsL', t: 'num', label: 'Largo', unit: 'm', x: 'L' },
        estadoT('M', 'bsEst', 'Estado'),
        DSCN('N'), OBS('O')
      ]
    },
    {
      id: 'acceso', name: 'Accesos', ico: '🚪', file: 'acceso.xlsx', short: 'Acceso',
      hdr: H('F4', 'F5', 'F6', 'N4', 'N5', 'R6', 'R8'),
      page: 27, first: 12, step: 1, per: 16,
      fields: [
        DM('A'), { ...LADO, x: 'B' },
        { k: 'esv', t: 'num', label: 'Esviaje (grados)', x: 'C' },
        { k: 'oal', t: 'one', label: '¿Tiene obra de arte longitudinal?', opts: [['si', 'Sí', 'D'], ['no', 'No', 'E']] },
        { k: 'ancho', t: 'num', label: 'Ancho del acceso', unit: 'm', x: 'F' },
        { k: 'material', t: 'one', label: 'Tipo de material', opts: [['granular', 'Granular', 'G'], ['asfalto', 'Asfalto', 'H'], ['otro', 'Otro', 'I']] },
        { k: 'portonMat', t: 'text', label: 'Portón: material', x: 'J', sug: ['Madera', 'Metal', 'Malla', 'Alambre de púas', 'Sin portón'] },
        { k: 'portonHojas', t: 'num', label: 'Portón: N° de hojas', x: 'K', int: true, sug: ['1', '2'] },
        { k: 'destino', t: 'one', label: 'Acceso a', opts: [['predio', 'Predio', 'L'], ['localidad', 'Localidad', 'M']] },
        { k: 'uso', t: 'many', label: 'Tipo de acceso', opts: [['vehicular', 'Vehicular', 'N'], ['peatonal', 'Peatonal', 'O']] },
        DSCN('P'), OBS('Q')
      ]
    },
    {
      id: 'defensa', name: 'Defensas camineras', ico: '🛡️', file: 'defensa.xlsx', short: 'Defensa',
      hdr: H('E4', 'E5', 'E6', 'K4', 'K5', 'O6', 'O8'),
      page: 43, first: 12, step: 1, per: 32,
      fields: [
        DMI('A'), DMF('B'), { ...LADO, x: 'C' },
        { k: 'tipo', t: 'one', label: 'Tipo', opts: [['metal', 'Metálica', 'D'], ['hormigon', 'Hormigón', 'E'], ['madera', 'Madera', 'F']] },
        { k: 'caract', t: 'one', label: 'Característica', opts: [['pintada', 'Pintada', 'G'], ['galvanizada', 'Galvanizada', 'H']] },
        { k: 'distPostes', t: 'num', label: 'Distancia entre postes', unit: 'm', x: 'I' },
        estadoX('J', 'K', 'L'),
        { k: 'distEje', t: 'num', label: 'Distancia al eje', unit: 'm', x: 'N' },
        DSCN('M'), OBS('O')
      ]
    },
    {
      id: 'sanea', name: 'Saneamiento', ico: '〰️', file: 'sanea.xlsx', short: 'Saneamiento',
      hdr: H('E4', 'E5', 'E6', 'J4', 'J5', 'N6', 'N8'),
      page: 33, first: 12, step: 1, per: 18,
      fields: [
        DMI('A'), DMF('B'), { ...LADO, x: 'C' },
        {
          k: 'tipo', t: 'one', label: 'Tipo (según simbología de la planilla)', x: 'D', fit: true, opts: [
            ['SA', 'SA (Solera tipo A)'], ['SZ', 'SZ (Solera con zarpa)'], ['SARZ', 'SARZ (Solera tipo A rebajada con zarpa)'],
            ['CT', 'CT (Cuneta en tierra)'], ['CR', 'CR (Cuneta revestida)'], ['CB', 'CB (Cuneta badén)'],
            ['FT', 'FT (Foso en tierra)'], ['FR', 'FR (Foso revestido)'],
            ['CFT', 'CFT (Contrafoso en tierra)'], ['CFR', 'CFR (Contrafoso revestido)'],
            ['EMB', 'EMB (Embudo)'], ['BAT', 'BAT (Bajada de agua en tierra)'], ['CA', 'CA (Canal)']]
        },
        { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'E', num: true },
        { k: 'escurr', t: 'one', label: 'Sentido de escurrimiento', x: 'F', write: 'key', big: true, opts: [['←', '← Hacia la izquierda'], ['→', 'Hacia la derecha →']] },
        { k: 'dist', t: 'num', label: 'Distancia promedio al eje', unit: 'm', x: 'H' },
        estadoX('I', 'J', 'K'), DSCN('L'), OBS('M')
      ]
    },
    {
      id: 'calzada', name: 'Calzada', ico: '🛣️', file: 'calzada.xlsx', short: 'Calzada',
      hdr: H('D4', 'D5', 'D6', 'K4', 'K5', 'O6', 'O8'),
      page: 49, first: 12, step: 1, per: 38,
      fields: [
        DMI('A'), DMF('B'),
        { k: 'material', t: 'text', label: 'Material', x: 'C', sug: ['Asfalto', 'Hormigón', 'Granular', 'Tratamiento superficial', 'Adocreto', 'Suelo natural'] },
        { ...LADO, x: 'D' },
        { k: 'anchoCalz', t: 'num', label: 'Ancho de calzada', unit: 'm', x: 'E' },
        { k: 'anchoBerma', t: 'num', label: 'Ancho de berma', unit: 'm', x: 'F' },
        { k: 'anchoLC', t: 'num', label: 'Ancho del eje a la línea de cerco', unit: 'm', x: 'G' },
        { k: 'anchoAcera', t: 'num', label: 'Ancho de acera', unit: 'm', x: 'H' },
        { k: 'desnivel', t: 'num', label: 'Desnivel', unit: 'm', x: 'I' },
        estadoX('J', 'K', 'L'), DSCN('M'), OBS('N')
      ]
    },
    {
      id: 'cruce', name: 'Cruces aéreos', ico: '🔌', file: 'cruce.xlsx', short: 'Cruce aéreo',
      hdr: H('B5', 'B6', 'B7', 'G5', 'G6', 'I6', 'I8'),
      page: 39, first: 12, step: 1, per: 28,
      fields: [
        DM('A'),
        { k: 'altura', t: 'num', label: 'Altura aproximada', unit: 'm', x: 'B' },
        { k: 'tipo', t: 'many', label: 'Tipo de cruce', opts: [['bt', 'Eléctrico baja tensión (B.T.)', 'C'], ['at', 'Eléctrico alta tensión (A.T.)', 'D'], ['tel', 'Teléfono', 'E'], ['otro', 'Otros', 'F']] },
        DSCN('G'), OBS('H')
      ]
    },
    {
      id: 'camara', name: 'Cámaras', ico: '⬛', file: 'camara.xlsx', short: 'Cámara',
      hdr: H('C5', 'C6', 'C7', 'K5', 'K6', 'N6', 'N8'),
      page: 27, first: 16, step: 1, per: 12,
      fields: [
        DM('A'), { k: 'lado', t: 'ladoX', label: 'Lado', req: true, opts: [['I', 'Izquierdo', 'B'], ['D', 'Derecho', 'C']] },
        DIST('D'),
        { k: 'tipo', t: 'one', label: 'Tipo', opts: [['alc', 'Alcantarillado', 'E'], ['ap', 'Agua potable', 'F'], ['otro', 'Otro', 'G']] },
        { k: 'tapa', t: 'one', label: 'Material de la tapa', opts: [['hormigon', 'Hormigón', 'H'], ['acero', 'Acero', 'I'], ['madera', 'Madera', 'J']] },
        { k: 'dim', t: 'text', label: 'Dimensiones de la tapa (m)', x: 'K', num: true },
        DSCN('L'), OBS('M')
      ]
    },
    {
      id: 'sumidero', name: 'Sumideros', ico: '🔳', file: 'sumidero.xlsx', short: 'Sumidero',
      hdr: H('C5', 'C6', 'C7', 'J5', 'J6', 'L6', 'L8'),
      page: 27, first: 16, step: 1, per: 12,
      fields: [
        DM('A'), { ...LADO, x: 'B' }, DIST('C'),
        { k: 'camara', t: 'text', label: 'Cámara', x: 'D', sug: SN },
        { k: 'rejilla', t: 'one', label: 'Tipo de rejilla', opts: [['h', 'Horizontal', 'E'], ['v', 'Vertical', 'F']] },
        { k: 'material', t: 'one', label: 'Material de la rejilla', opts: [['fundido', 'Fierro fundido', 'G'], ['acero', 'Acero', 'H']] },
        { k: 'dim', t: 'text', label: 'Dimensiones de la rejilla (m)', x: 'I', num: true },
        DSCN('J'), OBS('K')
      ]
    },
    {
      id: 'muro', name: 'Muros', ico: '🧱', file: 'muro.xlsx', short: 'Muro',
      hdr: H('D5', 'D6', 'D7', 'H5', 'H6', 'L6', 'L8'),
      page: 43, first: 12, step: 1, per: 32,
      fields: [
        DMI('A'), DMF('B'), { ...LADO, x: 'C' },
        { k: 'caract', t: 'one', label: 'Característica', opts: [['pintada', 'Pintada', 'D'], ['galvanizada', 'Galvanizada', 'E']] },
        { k: 'distJuntas', t: 'num', label: 'Distancia entre juntas', unit: 'm', x: 'F' },
        estadoX('G', 'H', 'I'),
        { k: 'distEje', t: 'num', label: 'Distancia al eje', unit: 'm', x: 'K' },
        DSCN('J'), OBS('L')
      ]
    },
    {
      id: 'valla', name: 'Valla peatonal', ico: '🚧', file: 'valla.xlsx', short: 'Valla',
      hdr: H('D5', 'D6', 'D7', 'H5', 'H6', 'L6', 'L8'),
      page: 43, first: 12, step: 1, per: 32,
      fields: [
        DMI('A'), DMF('B'), { ...LADO, x: 'C' },
        { k: 'caract', t: 'one', label: 'Característica', opts: [['pintada', 'Pintada', 'D'], ['galvanizada', 'Galvanizada', 'E']] },
        { k: 'distPostes', t: 'num', label: 'Distancia entre postes', unit: 'm', x: 'F' },
        estadoX('G', 'H', 'I'),
        { k: 'distEje', t: 'num', label: 'Distancia al eje', unit: 'm', x: 'K' },
        DSCN('J'), OBS('L')
      ]
    },
    {
      id: 'arboles', name: 'Árboles', ico: '🌳', file: 'arboles.xlsx', short: 'Árbol',
      hdr: H('B5', 'B6', 'B7', 'G5', 'G6', 'I6', 'I8'),
      page: 57, first: 12, step: 2, per: 23,
      fields: [DM('A'), { ...LADO, x: 'B' }, { k: 'diam', t: 'num', label: 'Diámetro', unit: 'm', x: 'C' }, DIST('D'), DSCN('F'), OBS('H')]
    },
    {
      id: 'grifo', name: 'Grifos', ico: '🚒', file: 'grifo.xlsx', short: 'Grifo',
      hdr: H('C5', 'C6', 'C7', 'G5', 'G6', 'I6', 'I8'),
      page: 47, first: 12, step: 4, per: 9,
      fields: [DM('A'), { ...LADO, x: 'B' }, DIST(['C', 1]), estadoT('D'), { k: 'camara', t: 'text', label: 'Cámara', x: 'E', sug: SN }, DSCN('G'), OBS('H')]
    },
    {
      id: 'lomo', name: 'Lomo de toro', ico: '🐂', file: 'lomo.xlsx', short: 'Lomo de toro',
      hdr: H('C5', 'C6', 'C7', 'G5', 'G6', 'I6', 'I8'),
      page: 47, first: 12, step: 4, per: 9,
      fields: [DM('A'), { ...LADO, x: 'B' }, DIST(['C', 1]), { k: 'ancho', t: 'num', label: 'Ancho', unit: 'm', x: 'D' }, estadoT('E'), DSCN('G'), OBS('H')]
    },
    {
      id: 'paradero', name: 'Paraderos de buses', ico: '🚏', file: 'paradero.xlsx', short: 'Paradero',
      hdr: H('C5', 'C6', 'C7', 'G5', 'G6', 'I6', 'I8'),
      page: 47, first: 12, step: 4, per: 9,
      fields: [
        DM('A'), { ...LADO, x: 'B' }, DIST(['C', 1]), estadoT('D'),
        { k: 'desc', t: 'text', label: 'Descripción', x: ['E', 1], sug: ['Caseta de hormigón', 'Caseta de mampostería', 'Caseta metálica', 'Caseta de madera', 'Solo señal'] },
        { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'F', num: true },
        DSCN('G'), OBS('H')
      ]
    },
    {
      id: 'quiosco', name: 'Quioscos', ico: '🏪', file: 'quiosco.xlsx', short: 'Quiosco',
      hdr: H('D5', 'D6', 'D7', 'H5', 'H6', 'J6', 'J8'),
      page: 23, first: 12, step: 4, per: 3,
      fields: [
        DM('A'), { ...LADO, x: 'B' }, DIST('C'),
        { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'D', num: true },
        estadoT('E'),
        { sec: 'Descripción' },
        { k: 'cubierta', t: 'text', label: 'Cubierta', x: ['F', 0], pre: 'Cubierta: ', sug: ['Zinc', 'Teja', 'Policarbonato'] },
        { k: 'estructura', t: 'text', label: 'Estructura', x: ['F', 1], pre: 'Estructura: ', sug: ['Madera', 'Metálica', 'Albañilería'] },
        { k: 'piso', t: 'text', label: 'Piso', x: ['F', 2], pre: 'Piso: ', sug: ['Hormigón', 'Tierra', 'Madera'] },
        { k: 'movil', t: 'one', label: 'Móvil o consolidado', x: ['F', 3], pre: 'Movil/Consolidado: ', opts: [['Móvil', 'Móvil'], ['Consolidado', 'Consolidado']] },
        DSCN('H'), OBS('I')
      ]
    },
    {
      id: 'animitas', name: 'Animitas', ico: '🕯️', file: 'animitas.xlsx', short: 'Animita',
      hdr: H('E4', 'E5', 'E6', 'K5', 'K6', 'N6', 'N8'),
      page: 41, first: 12, step: 1, per: 30,
      fields: [DM('A'), { ...LADO, x: 'C' }, DIST('E'), estadoT('G'), { k: 'desc', t: 'text', label: 'Descripción', x: 'I' }, DSCN('L'), OBS('M')]
    },
    {
      id: 'bancas', name: 'Bancas', ico: '🪑', file: 'bancas.xlsx', short: 'Banca',
      hdr: H('D5', 'D6', 'D7', 'H5', 'H6', 'J6', 'J8'),
      page: 61, first: 12, step: 2, per: 25,
      fields: [
        DM('A'), { ...LADO, x: 'B' }, { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'C', num: true },
        { k: 'material', t: 'one', label: 'Material', opts: [['hormigon', 'Hormigón', 'D'], ['madera', 'Madera', 'E'], ['metal', 'Metal', 'F']] },
        DIST('G'), DSCN('H'), OBS('I')
      ]
    },
    {
      id: 'basureros', name: 'Basureros', ico: '🗑️', file: 'basureros.xlsx', short: 'Basurero',
      hdr: H('D5', 'D6', 'D7', 'H5', 'H6', 'J6', 'J8'),
      page: 73, first: 12, step: 2, per: 31,
      fields: [
        DM('A'), { ...LADO, x: 'B' },
        { k: 'material', t: 'one', label: 'Material', opts: [['hormigon', 'Hormigón', 'C'], ['plastico', 'Plástico', 'D'], ['madera', 'Madera', 'E'], ['metal', 'Metal', 'F']] },
        DIST('G'), DSCN('H'), OBS('I')
      ]
    },
    {
      id: 'jardinera', name: 'Jardineras', ico: '🌷', file: 'jardinera.xlsx', short: 'Jardinera',
      hdr: H('D5', 'D6', 'D7', 'I5', 'I6', 'K6', 'K8'),
      page: 69, first: 12, step: 2, per: 29,
      fields: [
        DM('A'), { ...LADO, x: 'B' }, { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'C', num: true },
        { k: 'material', t: 'one', label: 'Material', opts: [['hormigon', 'Hormigón', 'D'], ['madera', 'Madera', 'E'], ['metal', 'Metal', 'F'], ['otro', 'Otro', 'G']] },
        DIST('H'), DSCN('I'), OBS('J')
      ]
    },
    {
      id: 'tope', name: 'Topes vehiculares', ico: '🛑', file: 'tope.xlsx', short: 'Tope',
      hdr: H('D5', 'D6', 'D7', 'I5', 'I6', 'K6', 'K8'),
      page: 69, first: 12, step: 2, per: 29,
      fields: [
        DM('A'), { ...LADO, x: 'B' }, { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'C', num: true },
        { k: 'material', t: 'one', label: 'Material', opts: [['hormigon', 'Hormigón', 'D'], ['madera', 'Madera', 'E'], ['metal', 'Metal', 'F'], ['otro', 'Otro', 'G']] },
        DIST('H'), DSCN('I'), OBS('J')
      ]
    },
    {
      id: 'mobiliario', name: 'Mobiliario urbano (varios)', ico: '🏙️', file: 'mobiliario.xlsx', short: 'Mobiliario',
      hdr: H('D5', 'D6', 'D7', 'J5', 'J6', 'L6', 'L8'),
      page: 69, first: 12, step: 2, per: 29,
      fields: [
        DM('A'), { ...LADO, x: 'B' },
        { k: 'tipo', t: 'text', label: 'Tipo', x: 'C', sug: ['Bebedero', 'Bicicletero', 'Escaño', 'Panel informativo'] },
        { k: 'dim', t: 'text', label: 'Dimensiones (m)', x: 'D', num: true },
        { k: 'material', t: 'one', label: 'Material', opts: [['hormigon', 'Hormigón', 'E'], ['plastico', 'Plástico', 'F'], ['madera', 'Madera', 'G'], ['metal', 'Metal', 'H']] },
        DIST('I'), DSCN('J'), OBS('K')
      ]
    }
  ];

  for (const t of TYPES) {
    t.photos = t.photos || [{ k: 'foto', label: 'Fotografía' }];
    t.dmKey = t.dmKey || 'dm';
    t.byKey = {};
    for (const f of t.fields) if (f.k) t.byKey[f.k] = f;
  }
  g.TYPES = TYPES;
  g.TYPE = Object.fromEntries(TYPES.map(t => [t.id, t]));
})(typeof window !== 'undefined' ? window : globalThis);
