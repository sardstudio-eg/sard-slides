/* Sard package: assembles the .pptx zip (store-only, no dependencies). */
(function (root) {
  "use strict";
  var REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  var CT = "application/vnd.openxmlformats-officedocument";

  function b64(s) {
    var bin = (typeof atob === "function") ? atob(s) : Buffer.from(s, "base64").toString("binary");
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }
  function utf8(s) {
    if (typeof TextEncoder !== "undefined") return new TextEncoder().encode(s);
    return new Uint8Array(Buffer.from(s, "utf8"));
  }

  var CRC = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(buf) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < buf.length; i++) c = CRC[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function dosTime(d) {
    var time = ((d.getHours() & 31) << 11) | ((d.getMinutes() & 63) << 5) | ((d.getSeconds() / 2) & 31);
    var date = (((d.getFullYear() - 1980) & 127) << 9) | (((d.getMonth() + 1) & 15) << 5) | (d.getDate() & 31);
    return { time: time, date: date };
  }

  function zip(files) {
    // files: [{name, data: Uint8Array}]
    var now = dosTime(new Date());
    var chunks = [], central = [], offset = 0, i;
    function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
    function u16(v) { return [v & 255, (v >>> 8) & 255]; }
    for (i = 0; i < files.length; i++) {
      var f = files[i], name = utf8(f.name), crc = crc32(f.data), sz = f.data.length;
      var lh = [].concat([0x50, 0x4B, 0x03, 0x04], u16(20), u16(0x0800), u16(0), u16(now.time), u16(now.date),
        u32(crc), u32(sz), u32(sz), u16(name.length), u16(0));
      chunks.push(new Uint8Array(lh), name, f.data);
      central.push({ name: name, crc: crc, sz: sz, offset: offset });
      offset += lh.length + name.length + sz;
    }
    var cdStart = offset, cdSize = 0;
    for (i = 0; i < central.length; i++) {
      var c = central[i];
      var ch = [].concat([0x50, 0x4B, 0x01, 0x02], u16(20), u16(20), u16(0x0800), u16(0), u16(now.time), u16(now.date),
        u32(c.crc), u32(c.sz), u32(c.sz), u16(c.name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(c.offset));
      chunks.push(new Uint8Array(ch), c.name);
      cdSize += ch.length + c.name.length;
    }
    chunks.push(new Uint8Array([].concat([0x50, 0x4B, 0x05, 0x06], u16(0), u16(0),
      u16(central.length), u16(central.length), u32(cdSize), u32(cdStart), u16(0))));
    var total = 0;
    chunks.forEach(function (ch) { total += ch.length; });
    var out = new Uint8Array(total), pos = 0;
    chunks.forEach(function (ch) { out.set(ch, pos); pos += ch.length; });
    return out;
  }

  function contentTypes(n) {
    var s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="' + CT + '.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="' + CT + '.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="' + CT + '.theme+xml"/>' +
      '<Override PartName="/ppt/presProps.xml" ContentType="' + CT + '.presentationml.presProps+xml"/>' +
      '<Override PartName="/ppt/viewProps.xml" ContentType="' + CT + '.presentationml.viewProps+xml"/>' +
      '<Override PartName="/ppt/tableStyles.xml" ContentType="' + CT + '.presentationml.tableStyles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="' + CT + '.extended-properties+xml"/>';
    for (var i = 1; i <= 11; i++)
      s += '<Override PartName="/ppt/slideLayouts/slideLayout' + i + '.xml" ContentType="' + CT + '.presentationml.slideLayout+xml"/>';
    for (var j = 1; j <= n; j++)
      s += '<Override PartName="/ppt/slides/slide' + j + '.xml" ContentType="' + CT + '.presentationml.slide+xml"/>';
    return s + '</Types>';
  }

  function presentation(n) {
    var ids = "", rels = "";
    for (var i = 1; i <= n; i++) {
      ids += '<p:sldId id="' + (255 + i) + '" r:id="rId' + (6 + i) + '"/>';
      rels += '<Relationship Id="rId' + (6 + i) + '" Type="' + REL + '/slide" Target="slides/slide' + i + '.xml"/>';
    }
    return {
      xml: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1" autoCompressPictures="0">' +
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
        '<p:sldIdLst>' + ids + '</p:sldIdLst>' +
        '<p:sldSz cx="12192000" cy="6858000"/>' +
        '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
      rels: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + REL + '/slideMaster" Target="slideMasters/slideMaster1.xml"/>' +
        '<Relationship Id="rId2" Type="' + REL + '/presProps" Target="presProps.xml"/>' +
        '<Relationship Id="rId3" Type="' + REL + '/viewProps" Target="viewProps.xml"/>' +
        '<Relationship Id="rId4" Type="' + REL + '/theme" Target="theme/theme1.xml"/>' +
        '<Relationship Id="rId5" Type="' + REL + '/tableStyles" Target="tableStyles.xml"/>' +
        rels + '</Relationships>'
    };
  }

  var ROOT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + REL + '/officeDocument" Target="ppt/presentation.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="' + REL + '/extended-properties" Target="docProps/app.xml"/></Relationships>';

  var SLIDE_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + REL + '/slideLayout" Target="../slideLayouts/slideLayout7.xml"/></Relationships>';

  function core(spec) {
    var t = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    var title = (spec.meta && spec.meta.topic) || "Sard presentation";
    var author = (spec.meta && spec.meta.author) || "Sard";
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(title) + '</dc:title><dc:creator>' + esc(author) + '</dc:creator>' +
      '<cp:lastModifiedBy>' + esc(author) + '</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + t + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + t + '</dcterms:modified></cp:coreProperties>';
  }
  function esc(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function build(spec) {
    var deck = new root.SardRender.Deck(spec);
    var slides = deck.render();
    var files = [], tpl = root.SARD_TPL || {};
    Object.keys(tpl).forEach(function (p) { files.push({ name: p, data: b64(tpl[p]) }); });
    files.push({ name: "[Content_Types].xml", data: utf8(contentTypes(slides.length)) });
    files.push({ name: "_rels/.rels", data: utf8(ROOT_RELS) });
    var pres = presentation(slides.length);
    files.push({ name: "ppt/presentation.xml", data: utf8(pres.xml) });
    files.push({ name: "ppt/_rels/presentation.xml.rels", data: utf8(pres.rels) });
    files.push({ name: "docProps/core.xml", data: utf8(core(spec)) });
    slides.forEach(function (xml, i) {
      files.push({ name: "ppt/slides/slide" + (i + 1) + ".xml", data: utf8(xml) });
      files.push({ name: "ppt/slides/_rels/slide" + (i + 1) + ".xml.rels", data: utf8(SLIDE_RELS) });
    });
    return { bytes: zip(files), count: slides.length };
  }

  function filename(spec) {
    var t = (spec.meta && spec.meta.topic) || "sard";
    t = String(t).replace(/[\\/:*?"<>|\s]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 48);
    return (t || "sard") + ".pptx";
  }

  root.Sard = {
    generate: function (opts) {
      var spec = root.SardPlan.build(opts);
      var out = build(spec);
      out.spec = spec;
      out.filename = filename(spec);
      return out;
    },
    build: build, zip: zip
  };
})(typeof window !== "undefined" ? window : globalThis);
