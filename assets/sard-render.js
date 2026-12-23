/* Sard renderer: builds DrawingML slide XML and the .pptx package. */
(function (root) {
  "use strict";
  var SW = 12192000, SH = 6858000, MX = 838200, CW = SW - 2 * MX;
  var NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
           'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

  function esc(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function arText(t) {
    var s = String(t || ""), n = 0;
    for (var i = 0; i < s.length; i++) {
      var o = s.charCodeAt(i);
      if ((o >= 0x0600 && o <= 0x06FF) || (o >= 0x0750 && o <= 0x077F)) n++;
    }
    return n > s.length * 0.2;
  }

  function Deck(spec) {
    this.spec = spec;
    this.meta = spec.meta || {};
    this.rtl = !!this.meta.rtl;
    this.T = (root.SardPlan.THEMES[this.meta.theme] || root.SardPlan.THEMES.navy);
    this.brand = this.meta.brand || (this.rtl ? "سرد" : "Sard");
    this.slides = [];
    this.total = (spec.slides || []).length;
    this.M = root.SardPlan;
  }
  Deck.prototype.X = function (x, w) { return this.rtl ? SW - x - w : x; };
  Deck.prototype.algn = function () { return this.rtl ? "r" : "l"; };
  Deck.prototype.slide = function (bg) {
    this.n = this.slides.length + 1;
    this.parts = [];
    this.id = 1;
    this.bg = bg || this.T.bg;
  };
  Deck.prototype.nid = function () { return ++this.id; };

  Deck.prototype.rect = function (x, y, w, h, color, line) {
    var id = this.nid();
    this.parts.push(
      '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="Shape ' + id + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + Math.round(this.X(x, w)) + '" y="' + Math.round(y) + '"/>' +
      '<a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
      '<a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill>' +
      (line ? '<a:ln w="9525"><a:solidFill><a:srgbClr val="' + line + '"/></a:solidFill></a:ln>'
            : '<a:ln><a:noFill/></a:ln>') +
      '<a:effectLst/></p:spPr>' +
      '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody></p:sp>');
  };

  /* paragraphs: [[run,...], ...] where run = {t,size,color,bold,italic} */
  Deck.prototype.paras = function (x, y, w, h, paras, o) {
    o = o || {};
    var id = this.nid(), T = this.T, self = this;
    var anchor = o.anchor || "t";
    var body = paras.map(function (runs, pi) {
      var first = runs[0] || { t: "" };
      var lang = arText(first.t) ? "ar-EG" : "en-US";
      var pPr = '<a:pPr' + (self.rtl ? ' rtl="1"' : ' rtl="0"') + ' algn="' + (o.align || self.algn()) + '"' +
        (o.marL ? ' marL="' + Math.round(o.marL) + '" indent="' + Math.round(o.indent || 0) + '"' : '') + '>' +
        '<a:lnSpc><a:spcPct val="' + Math.round((o.spacing || 1.18) * 100000) + '"/></a:lnSpc>' +
        '<a:spcBef><a:spcPts val="' + Math.round((pi === 0 ? 0 : (o.gapPt || 0)) * 100) + '"/></a:spcBef>' +
        '<a:spcAft><a:spcPts val="0"/></a:spcAft>' +
        (o.bullet
          ? '<a:buClr><a:srgbClr val="' + (o.bulletColor || T.accent) + '"/></a:buClr>' +
            '<a:buFont typeface="Arial"/><a:buChar char="' + esc(o.bullet) + '"/>'
          : '<a:buNone/>') +
        '</a:pPr>';
      var runsXml = runs.map(function (r) {
        var rl = arText(r.t) ? "ar-EG" : "en-US";
        return '<a:r><a:rPr sz="' + Math.round((r.size || 18) * 100) + '" b="' + (r.bold ? 1 : 0) +
          '" i="' + (r.italic ? 1 : 0) + '" lang="' + rl + '">' +
          '<a:solidFill><a:srgbClr val="' + (r.color || T.ink) + '"/></a:solidFill>' +
          '<a:latin typeface="' + FONT + '"/><a:ea typeface="' + FONT + '"/><a:cs typeface="' + FONT + '"/>' +
          '</a:rPr><a:t>' + esc(r.t) + '</a:t></a:r>';
      }).join("");
      return '<a:p>' + pPr + runsXml + '</a:p>';
    }).join("");
    this.parts.push(
      '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="TextBox ' + id + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + Math.round(this.X(x, w)) + '" y="' + Math.round(y) + '"/>' +
      '<a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0" tIns="0" bIns="0" anchor="' + anchor + '"><a:spAutoFit/></a:bodyPr>' +
      '<a:lstStyle/>' + body + '</p:txBody></p:sp>');
  };
  var FONT = "Arial";

  Deck.prototype.text = function (x, y, w, h, t, o) {
    o = o || {};
    this.paras(x, y, w, h, [[{ t: t, size: o.size, color: o.color, bold: o.bold, italic: o.italic }]], o);
  };

  /* -------- shared pieces -------- */
  Deck.prototype.head = function (kicker, title, opts) {
    var T = this.T, M = this.M;
    var y = 786384;
    if (kicker) {
      this.text(MX, y, CW, 260000, kicker, { size: 12.5, color: T.accent, bold: true });
      y += 300000;
    }
    var size = M.fitSize([title], CW, 1500000, 34, 24, true, 1.15, 0);
    var lines = M.wrap(title, size, CW, true).length;
    var th = Math.max(560000, lines * size * 1.15 * 12700 + 120000);
    this.text(MX, y, CW, th, title, { size: size, color: T.ink, bold: true, spacing: 1.12 });
    y += th + 150000;
    this.rect(MX, y, 900000, 42000, T.accent);
    return y + 300000;
  };
  Deck.prototype.footer = function (num) {
    var T = this.T;
    this.text(SW - MX - 900000, SH - 520000, 900000, 240000, String(num), { size: 9, color: T.muted, align: this.rtl ? "l" : "r" });
    this.text(MX, SH - 520000, 900000, 240000, this.brand, { size: 9, color: T.muted });
  };
  Deck.prototype.leadBar = function (color) {
    this.rect(0, 0, 310896, SH, color || this.T.accent);
  };

  /* -------- slide types -------- */
  var TYPES = {
    title: function (d, s) {
      var T = d.T, M = d.M;
      d.slide();
      d.leadBar(T.accent);
      d.text(MX, 1508760, CW - 400000, 300000, s.kicker || "", { size: 13, color: T.accent, bold: true });
      var size = M.fitSize([s.title], CW - 600000, 2200000, 46, 28, true, 1.1, 0);
      d.text(MX, 1900000, CW - 600000, 2100000, s.title, { size: size, color: T.ink, bold: true, spacing: 1.1 });
      if (s.subtitle) {
        var ss = M.fitSize([s.subtitle], CW - 900000, 900000, 20, 13, false, 1.25, 0);
        d.text(MX, 4250000, CW - 900000, 850000, s.subtitle, { size: ss, color: T.muted, spacing: 1.3 });
      }
      var meta = [s.author, s.date].filter(Boolean).join("  ·  ");
      if (meta) d.text(MX, 5500000, CW - 600000, 300000, meta, { size: 12, color: T.muted });
      d.text(MX, 6100000, CW - 600000, 260000, d.brand, { size: 11, color: T.accent, bold: true });
      d.finish(s);
    },
    agenda: function (d, s) {
      var T = d.T, M = d.M;
      d.slide();
      var y = d.head(s.kicker, s.title);
      var items = s.items || [];
      var two = items.length > 6;
      var per = two ? Math.ceil(items.length / 2) : items.length;
      var colW = two ? (CW - 600000) / 2 : CW;
      var size = M.fitSize(items, colW - 600000, (SH - y - 700000) / Math.max(per, 1), 20, 12, false, 1.2, 8);
      for (var i = 0; i < items.length; i++) {
        var col = two ? Math.floor(i / per) : 0;
        var row = two ? i % per : i;
        var x = MX + col * (colW + 600000);
        var yy = y + row * ((SH - y - 700000) / Math.max(per, 1));
        d.text(x, yy, 560000, 380000, ("0" + (i + 1)).slice(-2), { size: size * 0.8, color: T.accent, bold: true });
        d.text(x + 620000, yy, colW - 700000, 380000, items[i], { size: size, color: T.ink });
      }
      d.footer(d.n);
      d.finish(s);
    },
    section: function (d, s) {
      var T = d.T, M = d.M;
      d.slide(T.bg);
      d.rect(0, 0, 210000, SH, T.accent);
      d.text(MX, 1900000, 1800000, 1500000, s.number || "", { size: 96, color: T.accent, bold: true });
      var size = M.fitSize([s.title], CW - 600000, 1600000, 40, 24, true, 1.1, 0);
      d.text(MX, 3350000, CW - 600000, 1500000, s.title, { size: size, color: T.ink, bold: true, spacing: 1.12 });
      if (s.subtitle) d.text(MX, 4900000, CW - 600000, 400000, s.subtitle, { size: 13, color: T.muted });
      d.footer(d.n);
      d.finish(s);
    },
    bullets: function (d, s) {
      var T = d.T, M = d.M;
      d.slide();
      var y = d.head(s.kicker, s.title);
      var avail = SH - y - 760000;
      var list = (s.bullets || []).filter(Boolean);
      var maxPt = list.length <= 2 ? 26 : list.length <= 4 ? 22 : 20;
      var size = M.fitSize(list, CW - 700000, avail, maxPt, 13, false, 1.34, 14);
      list = M.clipItems(list, CW - 700000, avail, size, false, 1.34, 14, 45);
      var used = M.blockHeight(list, size, CW - 700000, false, 1.34, 14) / 12700;
      var anchor = used < avail / 12700 * 0.62 ? "ctr" : "t";
      d.paras(MX, y, CW, avail, list.map(function (t) { return [{ t: t, size: size, color: T.ink }]; }),
        { bullet: "•", bulletColor: T.accent, marL: 340000, indent: -340000, spacing: 1.34, gapPt: 14, anchor: anchor });
      d.footer(d.n);
      d.finish(s);
    },
    stats: function (d, s) {
      var T = d.T, M = d.M;
      d.slide();
      var y = d.head(s.kicker, s.title);
      var st = (s.stats || []).slice(0, 4);
      var n = Math.max(1, st.length);
      var gap = 260000;
      var w = (CW - gap * (n - 1)) / n;
      var h = Math.min(2000000, SH - y - 900000);
      st.forEach(function (item, i) {
        var x = MX + i * (w + gap);
        d.rect(x, y, w, h, T.surface, T.line);
        var vs = M.fitSize([item.value], w - 400000, 800000, 40, 22, true, 1.05, 0);
        d.text(x + 200000, y + 260000, w - 400000, 800000, item.value, { size: vs, color: T.accent, bold: true });
        var ls = M.fitSize([item.label], w - 400000, h - 1100000, 13, 9, false, 1.25, 0);
        d.text(x + 200000, y + h - 1100000, w - 400000, h - 1250000, item.label, { size: ls, color: T.muted, spacing: 1.3 });
      });
      d.footer(d.n);
      d.finish(s);
    },
    closing: function (d, s) {
      var T = d.T, M = d.M;
      d.slide();
      d.leadBar(T.accent);
      d.text(MX, 2100000, CW - 600000, 1600000, s.title, { size: 46, color: T.ink, bold: true });
      if (s.subtitle) d.text(MX, 3750000, CW - 600000, 500000, s.subtitle, { size: 20, color: T.muted });
      if (s.contact) d.text(MX, 4600000, CW - 600000, 400000, s.contact, { size: 13, color: T.accent, bold: true });
      d.text(MX, 6100000, CW - 600000, 260000, d.brand, { size: 11, color: T.accent, bold: true });
      d.finish(s);
    }
  };

  Deck.prototype.finish = function (s) {
    var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld ' + NS + '><p:cSld>' +
      '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="' + this.bg + '"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>' +
      '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
      this.parts.join("") +
      '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
    this.slides.push(xml);
  };

  Deck.prototype.render = function () {
    var self = this;
    (this.spec.slides || []).forEach(function (s) {
      (TYPES[s.type] || TYPES.bullets)(self, s);
    });
    return this.slides;
  };

  root.SardRender = { Deck: Deck, esc: esc };
})(typeof window !== "undefined" ? window : globalThis);
