/* Génération du rapport : remplit la trame Word (template.docx) et insère
   les photos + commentaires entre « Observations » et « Analyse ». */
(function (root) {
  'use strict';
  const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const esc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

  // Largeurs en dxa (1 cm = 567 dxa) ; zone utile de la trame = 9072 dxa
  const COL_L = 3900, COL_R = 5172, TABLE_W = COL_L + COL_R;
  const IMG_MAX_W = 6.3 * 360000, IMG_MAX_H = 8.0 * 360000; // en EMU (1 cm = 360000)

  function cellBorders(){
    const b = n => '<w:' + n + ' w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>';
    return '<w:tcBorders>' + b('top') + b('left') + b('bottom') + b('right') + '</w:tcBorders>';
  }

  function imageParagraph(rid, docPrId, name, cx, cy){
    return '<w:p><w:pPr><w:keepNext/><w:spacing w:before="60" w:after="40"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:docPr id="' + docPrId + '" name="' + esc(name) + '" descr="' + esc(name) + '"/>' +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="' + docPrId + '" name="' + esc(name) + '.jpg"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  function textParagraph(text, rpr, ppr){
    return '<w:p><w:pPr>' + (ppr || '') + '</w:pPr><w:r>' + (rpr ? '<w:rPr>' + rpr + '</w:rPr>' : '') +
      '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r></w:p>';
  }

  /* Remplace les zones surlignées en jaune (« Ouvrage », « intervenant », « Aujourd'hui ») */
  function fillPlaceholders(xml, values, deps){
    const dom = new deps.DOMParser().parseFromString(xml, 'application/xml');
    const isW = (n, name) => n.nodeType === 1 && n.namespaceURI === NS_W && n.localName === name;
    const kids = (n, name) => Array.from(n.childNodes).filter(c => isW(c, name));
    const isYellow = r => {
      const rpr = kids(r, 'rPr')[0];
      if (!rpr) return false;
      const h = kids(rpr, 'highlight')[0];
      return !!h && h.getAttributeNS(NS_W, 'val') === 'yellow';
    };
    const runText = r => kids(r, 't').map(t => t.textContent).join('');
    const keyOf = txt => txt.replace(/[«»\u00a0\s]/g, '').toLowerCase();
    const valueFor = key => {
      if (key === 'ouvrage') return values.ouvrage;
      if (key === 'intervenant') return values.intervenant;
      if (/^a?u?h?jourd/.test(key)) return values.date;
      return null;
    };
    const flush = group => {
      if (!group.length) return;
      const txt = group.map(runText).join('');
      const val = valueFor(keyOf(txt));
      if (val === null) return;
      const carrier = group.slice().sort((a, b) => runText(b).length - runText(a).length)[0];
      kids(carrier, 't').forEach(t => carrier.removeChild(t));
      const t = dom.createElementNS(NS_W, 'w:t');
      t.setAttribute('xml:space', 'preserve');
      t.appendChild(dom.createTextNode(val));
      carrier.appendChild(t);
      const rpr = kids(carrier, 'rPr')[0];
      if (rpr) kids(rpr, 'highlight').forEach(h => rpr.removeChild(h));
      group.forEach(r => { if (r !== carrier) r.parentNode.removeChild(r); });
    };
    Array.from(dom.getElementsByTagNameNS(NS_W, 'p')).forEach(p => {
      let group = [];
      Array.from(p.childNodes).forEach(n => {
        if (isW(n, 'r') && isYellow(n)) group.push(n);
        else if (isW(n, 'proofErr')) { /* transparent */ }
        else { flush(group); group = []; }
      });
      flush(group);
    });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new deps.XMLSerializer().serializeToString(dom.documentElement);
  }

  async function bytesOf(ph){
    if (ph.blob) return new Uint8Array(await ph.blob.arrayBuffer());
    return ph.data;
  }

  /* deps : { JSZip, DOMParser, XMLSerializer, outType } */
  async function buildReport(templateBuf, project, deps){
    const zip = await deps.JSZip.loadAsync(templateBuf, { createFolders: false });
    let doc = await zip.file('word/document.xml').async('string');
    let rels = await zip.file('word/_rels/document.xml.rels').async('string');
    let ct = await zip.file('[Content_Types].xml').async('string');

    if (!/Extension="jpg"/i.test(ct)) ct = ct.replace('<Default ', '<Default Extension="jpg" ContentType="image/jpeg"/><Default ');

    // --- tableau photos / commentaires ---
    let n = 0, docPr = 1000, rows = '';
    for (let i = 0; i < project.points.length; i++){
      const p = project.points[i];
      let left = '';
      for (const ph of p.photos){
        n++;
        const k = Math.min(IMG_MAX_W / ph.w, IMG_MAX_H / ph.h);
        const cx = Math.round(ph.w * k), cy = Math.round(ph.h * k);
        const rid = 'rIdDiag' + n;
        zip.file('word/media/diag' + n + '.jpg', await bytesOf(ph), { createFolders: false });
        rels = rels.replace('</Relationships>', '<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/diag' + n + '.jpg"/></Relationships>');
        left += imageParagraph(rid, docPr++, 'Photo ' + n, cx, cy);
        left += textParagraph('Photo ' + n, '<w:b/><w:bCs/><w:sz w:val="20"/><w:szCs w:val="20"/>', '<w:spacing w:after="140"/><w:jc w:val="center"/>');
      }
      const txt = (p.text || '').trim();
      let right = textParagraph('Point ' + (i + 1), '<w:b/><w:bCs/><w:color w:val="1F3864"/>', '<w:keepNext/><w:spacing w:after="100"/>');
      if (txt) txt.split(/\n+/).forEach(l => { right += textParagraph(l, '', '<w:spacing w:after="100"/>'); });
      else right += textParagraph('(pas de commentaire)', '<w:i/><w:color w:val="7F7F7F"/>', '<w:spacing w:after="100"/>');
      const trPr = p.photos.length <= 2 ? '<w:trPr><w:cantSplit/></w:trPr>' : '';
      const tcPr = w => '<w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + cellBorders() + '<w:tcMar><w:top w:w="80" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar></w:tcPr>';
      rows += '<w:tr>' + trPr + '<w:tc>' + tcPr(COL_L) + left + '</w:tc><w:tc>' + tcPr(COL_R) + right + '</w:tc></w:tr>';
    }
    const table = '<w:tbl><w:tblPr><w:tblW w:w="' + TABLE_W + '" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="' + COL_L + '"/><w:gridCol w:w="' + COL_R + '"/></w:tblGrid>' + rows + '</w:tbl>';

    // --- insertion juste après le titre « Observations » ---
    const at = doc.indexOf('Observations');
    if (at < 0) throw new Error("Titre « Observations » introuvable dans la trame.");
    const endP = doc.indexOf('</w:p>', at) + '</w:p>'.length;
    doc = doc.slice(0, endP) + '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>' + table + doc.slice(endP);

    // --- champs surlignés en jaune ---
    const d = new Date(project.date || Date.now());
    const values = { ouvrage: project.ouvrage || '', intervenant: project.auteur || '', date: d.toLocaleDateString('fr-FR') };
    doc = fillPlaceholders(doc, values, deps);
    zip.file('word/document.xml', doc);
    zip.file('word/_rels/document.xml.rels', rels);
    zip.file('[Content_Types].xml', ct);
    for (const name of Object.keys(zip.files)){
      if (/^word\/(header|footer)\d*\.xml$/.test(name)){
        zip.file(name, fillPlaceholders(await zip.file(name).async('string'), values, deps));
      }
    }
    // supprime les entrées de dossier (certains services cloud refusent de tels fichiers)
    Object.keys(zip.files).forEach(k => { if (zip.files[k].dir) delete zip.files[k]; });
    return zip.generateAsync({ type: deps.outType || 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }

  if (typeof module !== 'undefined' && module.exports) module.exports = { buildReport };
  else root.buildReport = buildReport;
})(typeof window !== 'undefined' ? window : globalThis);
