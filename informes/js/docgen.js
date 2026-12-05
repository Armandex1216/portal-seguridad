/* Genera los informes Word (ejecutivo y mensual) desde las plantillas con docxtemplater y reemplaza imágenes. */
(function (root) {
'use strict';
const isNode = typeof module !== 'undefined' && module.exports;
const PizZip = isNode ? require('pizzip') : root.PizZip;
const Docxtemplater = isNode ? require('docxtemplater') : root.docxtemplater;

const n2 = v => { const n = Math.round(+v || 0); return n < 10 && n >= 0 ? '0' + n : String(n); };
const f2 = v => (+v || 0).toFixed(2);

/* tamaño (px) de un PNG/JPEG */
function imgSize(b) {
  if (b[0] === 0x89 && b[1] === 0x50) return { w: (b[16] << 24) | (b[17] << 16) | (b[18] << 8) | b[19], h: (b[20] << 24) | (b[21] << 16) | (b[22] << 8) | b[23] };
  let i = 2; while (i < b.length) { if (b[i] !== 0xFF) { i++; continue; } const m = b[i + 1]; const len = (b[i + 2] << 8) | b[i + 3];
    if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return { h: (b[i + 5] << 8) | b[i + 6], w: (b[i + 7] << 8) | b[i + 8] }; i += 2 + len; }
  return { w: 4, h: 3 };
}

/* imgs: { 'word/media/image3.png': Uint8Array | null }  (null = quitar la imagen y su párrafo) */
function reemplazarImagenes(zip, imgs) {
  if (!imgs) return;
  let doc = zip.file('word/document.xml').asText();
  const rels = zip.file('word/_rels/document.xml.rels').asText();
  for (const [target, bytes] of Object.entries(imgs)) {
    if (!target) continue;
    const name = target.replace(/^word\//, '');
    const m = new RegExp('<Relationship[^>]*Id="(rId\\d+)"[^>]*Target="' + name.replace(/[.]/g, '\\.') + '"|<Relationship[^>]*Target="' + name.replace(/[.]/g, '\\.') + '"[^>]*Id="(rId\\d+)"').exec(rels);
    if (!m) continue; const rid = m[1] || m[2];
    if (bytes === undefined) continue;
    if (bytes === null) {   // quitar el párrafo con la imagen
      doc = doc.replace(new RegExp('<w:p\\b(?:(?!<w:p\\b)[\\s\\S])*?r:embed="' + rid + '"[\\s\\S]*?</w:p>'), '');
      continue;
    }
    const isJpg = bytes[0] === 0xFF && bytes[1] === 0xD8;
    let file = target;
    if (isJpg && /\.png$/i.test(target)) {   // conserva el nombre pero con tipo correcto
      file = target.replace(/\.png$/i, '.jpeg');
      zip.remove(target);
      zip.file('word/_rels/document.xml.rels', zip.file('word/_rels/document.xml.rels').asText().replace('Target="' + name + '"', 'Target="' + file.replace(/^word\//, '') + '"'));
      let ct = zip.file('[Content_Types].xml').asText(); if (!/Extension="jpeg"/i.test(ct)) ct = ct.replace('<Default ', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default '); zip.file('[Content_Types].xml', ct);
    }
    zip.file(file, bytes);
    // ajusta el alto conservando el ancho del dibujo original
    const sz = imgSize(bytes); const ratio = sz.h / sz.w;
    doc = doc.replace(new RegExp('(<w:drawing>(?:(?!</w:drawing>)[\\s\\S])*?r:embed="' + rid + '"[\\s\\S]*?</w:drawing>)'), blk => {
      const ext = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(blk) || /<a:ext cx="(\d+)" cy="(\d+)"/.exec(blk); if (!ext) return blk;
      const cx = +ext[1], cy = Math.round(cx * ratio);
      return blk.replace(/(<wp:extent cx="\d+" cy=")\d+(")/, '$1' + cy + '$2').replace(/(<a:ext cx="\d+" cy=")\d+(")/g, '$1' + cy + '$2');
    });
  }
  zip.file('word/document.xml', doc);
}

function render(buf, data, imgs) {
  const zip = new PizZip(buf);
  const doc = new Docxtemplater(zip, { paragraphLoop: true, linebreaks: true, nullGetter: () => '' });
  doc.render(data);
  const z = doc.getZip();
  reemplazarImagenes(z, imgs);
  return z.generate({ type: isNode ? 'nodebuffer' : 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
}

/* datos comunes de indicadores (para ejecutivo y mensual) a partir de los totales del Anexo 28 */
function datosIndicadores(T, extra) {
  extra = extra || {};
  const d = {
    am_m: n2(T.mortal), am_a: n2(T.mortalA), atp_m: n2(T.incap), atp_a: n2(T.incapA), al_m: n2(T.leve), al_a: n2(T.leveA),
    inc_m: n2(T.inc), inc_a: n2(T.incA), incp_m: n2(T.incp), incp_a: n2(T.incpA), dap_m: n2(extra.dap || 0), dap_a: n2(extra.dapA || 0),
    eol_m: n2(extra.eol || 0), eol_a: n2(extra.eolA || 0), eo_m: n2(extra.eo || 0), eo_a: n2(extra.eoA || 0),
    if_m: f2(T.IF), if_a: f2(T.IFA), is_m: f2(T.IS), is_a: f2(T.ISA), ia_m: f2(T.IA), ia_a: f2(T.IAA),
    ef_m: extra.ef_m != null ? extra.ef_m : '0', ef_a: extra.ef_a != null ? extra.ef_a : '0', es_m: extra.es_m != null ? extra.es_m : '0', es_a: extra.es_a != null ? extra.es_a : '0'
  };
  return d;
}
function plural(n, s, p) { return n2(n) + ' ' + (n === 1 ? s : p); }
function resumenEjecutivo(mesNom, T, extra) {
  extra = extra || {};
  return 'Durante el mes de ' + mesNom.toLowerCase() + ' se reportó ' + plural(T.mortal, 'accidente mortal', 'accidentes mortales') + ', ' + plural(T.incap, 'accidente con tiempo perdido', 'accidentes con tiempo perdido') + ', ' +
    plural(T.leve, 'accidente leve', 'accidentes leves') + ', ' + plural(T.incp, 'incidente peligroso', 'incidentes peligrosos') + ', ' + plural(extra.dap || 0, 'accidente con daño a la propiedad', 'accidentes con daño a la propiedad') + ' y ' + plural(T.inc, 'incidente', 'incidentes') + '.';
}

const api = { render, datosIndicadores, resumenEjecutivo, imgSize, n2, f2 };
if (isNode) module.exports = api; else root.DocGen = api;
})(typeof window !== 'undefined' ? window : globalThis);
