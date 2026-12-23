/* Sard slide engine - runs entirely in the browser.
   Topic -> outline -> Arabic RTL .pptx (real DrawingML, editable text). */
(function (root) {
  "use strict";

  var SW = 12192000, SH = 6858000, MX = 838200, CW = SW - 2 * MX;

  var THEMES = {
    navy:     { bg: "FFFFFF", ink: "16213E", muted: "5C6784", accent: "C8A24A", accent2: "1B2A4A", surface: "F4F6FA", line: "DCE1EA" },
    teal:     { bg: "FFFFFF", ink: "0F3D3E", muted: "4F6E6F", accent: "C9A227", accent2: "14504F", surface: "F2F6F5", line: "D6E1DF" },
    sand:     { bg: "FBF8F2", ink: "2E2A24", muted: "6B6357", accent: "B4552D", accent2: "3C362C", surface: "F1EADD", line: "E0D5C3" },
    graphite: { bg: "1C1C1E", ink: "F5F5F7", muted: "A9A9B0", accent: "4F8CFF", accent2: "2C2C30", surface: "26262A", line: "3A3A40" },
    crimson:  { bg: "FFFFFF", ink: "4A1420", muted: "7A5560", accent: "A8853F", accent2: "611B2B", surface: "F8F3F4", line: "E6D8DB" },
    ocean:    { bg: "FFFFFF", ink: "0B2A4A", muted: "4A6B88", accent: "E0A33E", accent2: "123B63", surface: "F1F5FA", line: "D8E2EC" }
  };
  var FONT = "Arial";

  /* ---------- measurement ---------- */
  var W = root.SARD_W || {};
  function isArabic(t) {
    var n = 0, s = String(t || "");
    for (var i = 0; i < s.length; i++) {
      var o = s.charCodeAt(i);
      if ((o >= 0x0600 && o <= 0x06FF) || (o >= 0x0750 && o <= 0x077F) || (o >= 0xFB50 && o <= 0xFEFF)) n++;
    }
    return n > s.length * 0.2;
  }
  function charW(ch) {
    var w = W[ch];
    if (w != null) return w;
    var o = ch.charCodeAt(0);
    if (o >= 0x0600 && o <= 0x06FF) return 0.55;   // unknown Arabic: conservative
    if (o > 0x2000 && o < 0x2100) return 0.6;
    return 0.58;
  }
  function textW(t, size, bold) {
    var s = String(t || ""), w = 0;
    for (var i = 0; i < s.length; i++) w += charW(s[i]);
    return w * size * (bold ? 1.045 : 1);
  }
  function wrap(text, size, widthPt, bold) {
    var s = String(text || "");
    if (!s) return [""];
    var out = [], cur = "";
    s.split(/\s+/).forEach(function (word) {
      if (!word) return;
      var trial = cur ? cur + " " + word : word;
      if (textW(trial, size, bold) <= widthPt || !cur) cur = trial;
      else { out.push(cur); cur = word; }
    });
    if (cur) out.push(cur);
    var fixed = [];
    out.forEach(function (line) {
      if (textW(line, size, bold) <= widthPt || line.length <= 2) { fixed.push(line); return; }
      var chunk = "";
      for (var i = 0; i < line.length; i++) {
        if (textW(chunk + line[i], size, bold) > widthPt && chunk) { fixed.push(chunk); chunk = line[i]; }
        else chunk += line[i];
      }
      if (chunk) fixed.push(chunk);
    });
    return fixed.length ? fixed : [""];
  }
  function lineCount(t, size, w, bold) { return wrap(t, size, w, bold).length; }
  function blockHeight(items, size, w, bold, spacing, gap) {
    var total = 0;
    items.forEach(function (t) { total += lineCount(t, size, w, bold) * size * spacing + gap; });
    return total;
  }
  function fitSize(texts, w, h, maxPt, minPt, bold, spacing, gap) {
    spacing = spacing || 1.3; gap = gap == null ? 13 : gap;
    for (var size = maxPt; size >= minPt; size -= 1) {
      var total = 0, ok = true;
      for (var i = 0; i < texts.length; i++) {
        var t = texts[i];
        total += lineCount(t, size, w, bold) * size * spacing + gap;
        var longest = 0;
        String(t).split(/\s+/).forEach(function (wd) { longest = Math.max(longest, textW(wd, size, bold)); });
        if (longest > w * 1.02) ok = false;
      }
      if (ok && total <= h) return size;
    }
    return minPt;
  }
  function clipItems(items, w, h, size, bold, spacing, gap, minChars) {
    spacing = spacing || 1.3; gap = gap == null ? 13 : gap; minChars = minChars || 60;
    var out = items.map(function (i) { return String(i); }), guard = 0;
    while (out.length && blockHeight(out, size, w, bold, spacing, gap) > h) {
      if (++guard > 200) { out = out.slice(0, 1); break; }
      var idx = 0;
      for (var i = 1; i < out.length; i++) if (out[i].length > out[idx].length) idx = i;
      var t = out[idx];
      if (t.length <= minChars) out.splice(idx, 1);
      else {
        var cut = t.slice(0, Math.floor(t.length * 0.82));
        cut = cut.lastIndexOf(" ") > 0 ? cut.slice(0, cut.lastIndexOf(" ")) : cut;
        out[idx] = cut.replace(/[،,.;:\s]+$/, "") + "…";
      }
    }
    return out;
  }

  /* ---------- planning ---------- */
  var ARCH = {
    profile: { ar: ["من نحن", "الرؤية والرسالة", "خدماتنا", "السوق والعملاء", "أرقام تتحدث", "مشاريعنا", "فريق العمل", "خطتنا القادمة"],
               en: ["Who we are", "Vision & mission", "Our services", "Market & clients", "By the numbers", "Selected work", "The team", "What comes next"] },
    pitch:   { ar: ["المشكلة", "الحل", "المنتج", "السوق المستهدف", "نموذج العمل", "الأرقام", "المنافسون", "الفريق", "المطلوب"],
               en: ["The problem", "Our solution", "The product", "Target market", "Business model", "Traction", "Competition", "The team", "The ask"] },
    lesson:  { ar: ["مقدمة", "المفاهيم الأساسية", "شرح الخطوات", "أمثلة تطبيقية", "أخطاء شائعة", "تمرين عملي", "الخلاصة"],
               en: ["Introduction", "Key concepts", "Step by step", "Worked examples", "Common mistakes", "Practice", "Summary"] },
    report:  { ar: ["ملخص تنفيذي", "المنهجية", "النتائج", "الأرقام الرئيسية", "التحديات", "التوصيات", "الخطوات القادمة"],
               en: ["Executive summary", "Method", "Results", "Key figures", "Challenges", "Recommendations", "Next steps"] },
    plan:    { ar: ["الملخص التنفيذي", "وصف المشروع", "السوق", "المنتج أو الخدمة", "خطة التسويق", "الجدول الزمني", "التكاليف والإيرادات", "المخاطر", "الخلاصة"],
               en: ["Executive summary", "The venture", "Market", "Product or service", "Go-to-market", "Timeline", "Costs & revenue", "Risks", "Conclusion"] },
    event:   { ar: ["عن الفعالية", "المتحدثون", "الجدول", "المكان", "التسجيل", "الأسئلة"],
               en: ["About the event", "Speakers", "Agenda", "Venue", "Registration", "Q&A"] }
  };
  /* Auto type: weighted scoring over the form's type options.
     Keys match the <select id="kind"> values ("profile" = ملف تعريفي / شركة).
     Phrases weigh 3 and are consumed, so a phrase cannot also count as a word;
     the highest score wins, and ties fall back to the first rule listed. */
  var KIND_RULES = {
    report:  { phrases: [], words: ["تقرير", "دراسة", "تحليل", "أثر", "نتائج", "إحصاء", "إحصائيات", "بحث", "مراجعة", "تقييم", "مقارنة", "بيانات", "مسح", "مؤشر", "اتجاهات", "مخاطر", "توقعات", "أداء",
                                    "report", "results", "review", "analysis", "study"] },
    profile: { phrases: ["من نحن", "تعريف بالشركة", "سابقة أعمال", "نبذة عن الشركة"], words: ["شركتنا", "خدماتنا", "رؤيتنا", "رسالتنا", "قيمنا", "فريقنا", "عملاؤنا", "الملف التعريفي", "مقاولات", "شركة", "مؤسسة",
                                    "company", "profile", "agency"] },
    pitch:   { phrases: ["عرض استثماري", "جولة تمويل"], words: ["مستثمرين", "تمويل", "pitch", "استثمار", "startup", "investor", "funding"] },
    plan:    { phrases: ["خطة عمل", "دراسة جدوى", "خطة تسويق", "خطة تشغيل", "business plan"], words: ["خطة", "feasibility"] },
    lesson:  { phrases: ["دورة تدريبية"], words: ["درس", "دورة", "تدريب", "ورشة", "محاضرة", "منهج", "تعليم",
                                    "lesson", "course", "lecture", "training", "tutorial"] },
    event:   { phrases: ["مؤتمر", "فعالية", "ندوة", "ملتقى"], words: ["حدث",
                                    "event", "conference", "webinar", "workshop"] }
  };
  function autoType(text) {
    var work = String(text || "").toLowerCase();
    var scores = { report: 0, profile: 0, pitch: 0, plan: 0, lesson: 0, event: 0 };
    var k, i, list;
    for (k in KIND_RULES) {
      list = KIND_RULES[k].phrases;
      for (i = 0; i < list.length; i++)
        if (work.indexOf(list[i]) >= 0) { scores[k] += 3; work = work.split(list[i]).join(" "); }
    }
    for (k in KIND_RULES) {
      list = KIND_RULES[k].words;
      for (i = 0; i < list.length; i++)
        if (work.indexOf(list[i]) >= 0) scores[k] += 1;
    }
    var best = "profile", bestScore = 0;
    for (k in scores) if (scores[k] > bestScore) { best = k; bestScore = scores[k]; }
    return { type: bestScore > 0 ? best : "profile", scores: scores };
  }
  function guessKind(topic, text) {
    return autoType(String(topic || "") + " " + String(text || "")).type;
  }
  var META_RE = /(تعديل مصدري|تعديل ويكي بيانات|تصنيف:|ملف:|File:|Category:)/;
  function cleanPoint(text, maxChars) {
    maxChars = maxChars || 185;
    var t = String(text || "").replace(/\[\s*\d+\s*\]/g, "").replace(/\s+/g, " ").trim();
    t = t.replace(/^[\s،,.:؛\-–•*]+|[\s،,.:؛\-–]+$/g, "");
    if (META_RE.test(t) || t.length < 12) return "";
    if (t.length > maxChars) {
      var cut = t.slice(0, maxChars);
      var pos = Math.max(cut.lastIndexOf(" "), cut.lastIndexOf("،"), cut.lastIndexOf("؛"), cut.lastIndexOf("."));
      if (pos > maxChars / 2) cut = cut.slice(0, pos);
      t = cut.replace(/[\s،,.;]+$/, "") + "…";
    }
    return t;
  }
  function splitPoints(points, n) {
    var pts = points.filter(function (p) { return String(p).trim(); });
    var buckets = [], i;
    for (i = 0; i < n; i++) buckets.push([]);
    if (!pts.length) return buckets;
    var per = Math.max(1, Math.ceil(pts.length / n));
    for (i = 0; i < pts.length; i++) buckets[Math.min(n - 1, Math.floor(i / per))].push(pts[i]);
    return buckets;
  }
  var NUM_RE = /(\d[\d.,]*\s*%|\$[\d.,]+|\d[\d.,]*\s*(?:مليون|ألف|مليار|million|billion|k)\b)/g;
  function statsFrom(text) {
    var out = [], m;
    NUM_RE.lastIndex = 0;
    while ((m = NUM_RE.exec(text || "")) !== null) {
      var tail = text.slice(m.index + m[0].length, m.index + m[0].length + 60).split(/[.\n]/)[0].replace(/^[\s،,:\-]+/, "");
      if (tail.length > 6) out.push({ value: m[0].trim(), label: tail.slice(0, 60) });
      if (out.length >= 4) break;
    }
    return out;
  }

  function build(opts) {
    opts = opts || {};
    var topic = String(opts.topic || "").trim();
    var src = String(opts.text || "").trim();
    var lang = opts.lang || "ar";
    var ar = String(lang).indexOf("ar") === 0;
    var kind = (!opts.kind || opts.kind === "auto") ? guessKind(topic, src) : opts.kind;
    var theme = opts.theme && opts.theme !== "auto" ? opts.theme
      : ({ profile: "navy", pitch: "graphite", lesson: "teal", report: "ocean", plan: "sand", event: "crimson" }[kind] || "navy");
    var author = String(opts.author || "").trim();
    var date = String(opts.date || "").trim();
    var brand = String(opts.brand || "").trim() || (ar ? "سرد" : "Sard");
    var subtitle = String(opts.subtitle || "").trim();

    // points: pasted lines, or sentences from pasted text
    var points = [];
    if (src) {
      src.split(/\n+/).forEach(function (line) {
        line = line.trim();
        if (!line) return;
        if (line.length > 220) {
          line.split(/(?<=[.!?؟])\s+/).forEach(function (s) { var c = cleanPoint(s); if (c) points.push(c); });
        } else { var c = cleanPoint(line); if (c) points.push(c); }
      });
    }
    if (opts.points && opts.points.length) points = opts.points.map(function (p) { return cleanPoint(p); }).filter(Boolean);

    var names = (ARCH[kind] || ARCH.profile)[ar ? "ar" : "en"].slice();
    var maxSections = Math.min(names.length, opts.maxSections || 6);
    names = names.slice(0, maxSections);

    // short pasted content -> fewer sections, so dividers don't outnumber substance
    if (points.length && points.length < 6) names = names.slice(0, Math.max(3, Math.min(maxSections, points.length + 1)));

    var buckets = points.length ? splitPoints(points, names.length) : names.map(function () { return []; });
    while (buckets.length < names.length) buckets.push([]);

    var stats = (src && points.length > 3) ? [] : statsFrom(points.join(" "));
    var slides = [{
      type: "title",
      kicker: ar ? "عرض تقديمي" : "Presentation",
      title: topic || (ar ? "عرض تقديمي" : "Presentation"),
      subtitle: subtitle, author: author, date: date, brand: brand
    }];
    slides.push({
      type: "agenda", kicker: ar ? "المحتوى" : "Contents",
      title: ar ? "ما سنتناوله" : "What we will cover",
      items: names, brand: brand
    });
    names.forEach(function (name, i) {
      slides.push({
        type: "section", number: ("0" + (i + 1)).slice(-2), title: name,
        subtitle: ar ? "القسم " + (i + 1) + " من " + names.length : "Section " + (i + 1) + " of " + names.length,
        brand: brand
      });
      var pts = buckets[i] || [];
      if (!pts.length) {
        slides.push({
          type: "bullets", kicker: name, title: name, brand: brand,
          bullets: [ar ? "اكتب هنا نقطتك الأولى عن " + name : "Write your first point about " + name,
                    ar ? "أضف رقماً أو مثالاً يدعم الفكرة" : "Add a number or example that supports it",
                    ar ? "اختم بالنتيجة التي تريد أن يتذكرها الحضور" : "Close with what the audience should remember"]
        });
      } else {
        for (var k = 0; k < pts.length; k += 4) {
          slides.push({
            type: "bullets", kicker: name, brand: brand,
            title: k === 0 ? name : name + (ar ? " (تكملة)" : " (cont.)"),
            bullets: pts.slice(k, k + 4)
          });
        }
      }
    });
    if (stats.length >= 2) {
      slides.splice(slides.length - 1, 0, {
        type: "stats", kicker: ar ? "أرقام" : "Numbers",
        title: ar ? "أرقام تتحدث" : "By the numbers", stats: stats, brand: brand
      });
    }
    slides.push({
      type: "closing", title: ar ? "شكرًا لكم" : "Thank you",
      subtitle: ar ? "أسئلتكم مرحّب بها" : "Questions are welcome",
      contact: author, brand: brand
    });
    return { meta: { lang: ar ? "ar" : "en", rtl: ar, theme: theme, kind: kind, brand: brand, author: author, date: date, topic: topic }, slides: slides };
  }

  root.SardPlan = { build: build, guessKind: guessKind, autoType: autoType, THEMES: THEMES,
    fitSize: fitSize, wrap: wrap, clipItems: clipItems, blockHeight: blockHeight,
    textW: textW, lineCount: lineCount, isArabic: isArabic };
})(typeof window !== "undefined" ? window : globalThis);
