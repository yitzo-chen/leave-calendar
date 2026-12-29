/**
 * 日報 xlsx 產生器（純字串處理，不依賴任何 zip / XML 函式庫）。
 *
 * 目的：以「洲際 LNG 日報格式.xlsx」為範本，直接改寫 sheet XML，
 * 每天產生一個分頁（分頁名＝民國年.月.日），並組成一個工作簿。
 * 直接改 XML 才能完整保留範本的合併儲存格、框線、A4 列印設定。
 *
 * 寫成 ES5 風格，Node（測試）與 Google Apps Script（正式）共用同一份。
 * 欄位對應請看 cellmap.json。
 */
var XlsxBuilder = (function () {
  // ---------- 常數（來自 cellmap.json，範本原狀） ----------
  var CAP = { labor: 11, equipment: 13, material: 12, today: 13, tomorrow: 7, crew: 8 }; // 2026-11-18：機具 10→13 列、材料 15→12 列
  var ROWS = {
    labor: 8, equipment: 20, material: 34, today: 8, tomorrow: 22, // 材料標題列在第 33 列
    crewAm: 30, crewPm: 38, // 2026-11-10：本工上午/下午各 8 列（原 6 列），明日施工項目縮為 7 列
  };
  var TEXT_LINE_UNITS = 58; // H:S 合併寬約 64 個字寬單位，保守取 58（中文字算 2）
  var CATEGORY_KEY = { "工種": "labor", "機具": "equipment", "材料": "material" };

  // ---------- 小工具 ----------
  function escapeText(s) {
    return String(s)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }
  function escapeAttr(s) {
    return escapeText(s).replace(/"/g, "&quot;");
  }
  function round2(n) { return Math.round(n * 100) / 100; }
  function colToNum(col) {
    var n = 0;
    for (var i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
    return n;
  }
  function parseRef(ref) {
    var m = /^([A-Z]+)(\d+)$/.exec(ref);
    return { col: colToNum(m[1]), row: Number(m[2]) };
  }
  function parseRange(range) {
    var p = range.split(":");
    var a = parseRef(p[0]), b = parseRef(p[1] || p[0]);
    return { c1: a.col, r1: a.row, c2: b.col, r2: b.row };
  }

  /** 民國分頁名：2026-09-20 → 115.9.20 */
  function sheetNameForDate(date) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
    if (!m) throw new Error("日期格式錯誤：" + date);
    return (Number(m[1]) - 1911) + "." + Number(m[2]) + "." + Number(m[3]);
  }
  /** 分頁名 → 可排序的 yyyy-mm-dd；不是日期分頁則回傳 null */
  function dateForSheetName(name) {
    var m = /^(\d+)\.(\d+)\.(\d+)$/.exec(name);
    if (!m) return null;
    function p(n) { return ("0" + n).slice(-2); }
    return (Number(m[1]) + 1911) + "-" + p(m[2]) + "-" + p(m[3]);
  }

  /** 顯示寬度：全形字算 2、其餘算 1 */
  function charUnits(ch) {
    var c = ch.charCodeAt(0);
    var wide = (c >= 0x1100 && c <= 0x115f) || (c >= 0x2e80 && c <= 0xa4cf) ||
      (c >= 0xac00 && c <= 0xd7a3) || (c >= 0xf900 && c <= 0xfaff) ||
      (c >= 0xfe30 && c <= 0xfe6f) || (c >= 0xff00 && c <= 0xff60) ||
      (c >= 0xffe0 && c <= 0xffe6) || c === 0x25a1 || c === 0x25a0;
    return wide ? 2 : 1;
  }
  function textUnits(s) {
    var u = 0;
    for (var i = 0; i < s.length; i++) u += charUnits(s.charAt(i));
    return u;
  }
  /** 把一段文字依換行與寬度折成多行 */
  function wrapLines(text, maxUnits) {
    var out = [];
    var paras = String(text || "").replace(/\r/g, "").split("\n");
    for (var i = 0; i < paras.length; i++) {
      var line = "", units = 0, para = paras[i].replace(/\s+$/, "");
      if (para === "") { out.push(""); continue; }
      for (var j = 0; j < para.length; j++) {
        var ch = para.charAt(j), w = charUnits(ch);
        if (units + w > maxUnits) { out.push(line); line = ""; units = 0; }
        line += ch; units += w;
      }
      out.push(line);
    }
    while (out.length && out[out.length - 1] === "") out.pop();
    return out;
  }

  // ---------- sheet XML 儲存格操作 ----------
  function cellRegex(ref) {
    return new RegExp('<c r="' + ref + '"((?:\\s+[A-Za-z:]+="[^"]*")*)\\s*(?:/>|>[\\s\\S]*?</c>)');
  }
  /** 寫入儲存格；保留原有樣式(s)。value：數字 / 字串 / 空值(清空) */
  function setCell(xml, ref, value, styleOverride) {
    var m = cellRegex(ref).exec(xml);
    if (!m) throw new Error("範本找不到儲存格 " + ref);
    var sm = /\ss="(\d+)"/.exec(m[1]);
    var s = styleOverride != null ? styleOverride : (sm ? sm[1] : null);
    var sAttr = s !== null ? ' s="' + s + '"' : "";
    var out;
    if (value === null || value === undefined || value === "") {
      out = '<c r="' + ref + '"' + sAttr + "/>";
    } else if (typeof value === "number") {
      if (!isFinite(value)) throw new Error("非有限數字：" + ref);
      out = '<c r="' + ref + '"' + sAttr + "><v>" + String(value) + "</v></c>";
    } else {
      out = '<c r="' + ref + '"' + sAttr + ' t="inlineStr"><is><t xml:space="preserve">' + escapeText(value) + "</t></is></c>";
    }
    return xml.slice(0, m.index) + out + xml.slice(m.index + m[0].length);
  }
  function styleOfCell(xml, ref) {
    var m = cellRegex(ref).exec(xml);
    if (!m) throw new Error("範本找不到儲存格 " + ref);
    var sm = /\ss="(\d+)"/.exec(m[1]);
    return sm ? sm[1] : null;
  }

  /** 範本沒有這個儲存格時建立（依列號、欄號順序插入，必要時連列一起建立）；已存在則原樣回傳 */
  function ensureCell(xml, ref, style) {
    if (cellRegex(ref).test(xml)) return xml;
    var p = parseRef(ref);
    var newCell = '<c r="' + ref + '"' + (style != null ? ' s="' + style + '"' : "") + "/>";
    var rm = new RegExp('<row r="' + p.row + '"((?:\\s+[A-Za-z:]+="[^"]*")*)\\s*(?:/>|>([\\s\\S]*?)</row>)').exec(xml);
    if (!rm) {
      // 整列都沒有：插在第一個列號比它大的 <row> 之前，沒有就放在 </sheetData> 之前
      var at = xml.indexOf("</sheetData>"), re = /<row r="(\d+)"/g, x;
      while ((x = re.exec(xml))) {
        if (Number(x[1]) > p.row) { at = x.index; break; }
      }
      return xml.slice(0, at) + '<row r="' + p.row + '">' + newCell + "</row>" + xml.slice(at);
    }
    var attrs = rm[1].replace(/\s+spans="[^"]*"/, ""), inner = rm[2] || "", pos = inner.length, cre = /<c r="([A-Z]+)\d+"/g, y;
    while ((y = cre.exec(inner))) {
      if (colToNum(y[1]) > p.col) { pos = y.index; break; }
    }
    var rowXml = '<row r="' + p.row + '"' + attrs + ">" + inner.slice(0, pos) + newCell + inner.slice(pos) + "</row>";
    return xml.slice(0, rm.index) + rowXml + xml.slice(rm.index + rm[0].length);
  }
  /** 寫入儲存格；不存在就先建立（style 只用在新建立的儲存格，已存在的保留原樣式） */
  function putCell(xml, ref, value, style) {
    return setCell(ensureCell(xml, ref, style), ref, value);
  }
  /** 寫入公式儲存格（同時寫入計算後的快取值，不依賴開檔時重算）；保留原樣式 */
  function setFormulaCell(xml, ref, formula, value) {
    var m = cellRegex(ref).exec(xml);
    if (!m) throw new Error("範本找不到儲存格 " + ref);
    var sm = /\ss="(\d+)"/.exec(m[1]);
    var out = '<c r="' + ref + '"' + (sm ? ' s="' + sm[1] + '"' : "") + "><f>" + escapeText(formula) + "</f><v>" + String(value) + "</v></c>";
    return xml.slice(0, m.index) + out + xml.slice(m.index + m[0].length);
  }

  // ---------- 合併儲存格 ----------
  function replaceMerges(xml, mutate) {
    var m = /<mergeCells count="\d+">([\s\S]*?)<\/mergeCells>/.exec(xml);
    if (!m) throw new Error("範本找不到 mergeCells");
    var refs = [], re = /<mergeCell ref="([^"]+)"\/>/g, x;
    while ((x = re.exec(m[1]))) refs.push(x[1]);
    refs = mutate(refs);
    var body = "";
    for (var i = 0; i < refs.length; i++) body += '<mergeCell ref="' + refs[i] + '"/>';
    return xml.slice(0, m.index) + '<mergeCells count="' + refs.length + '">' + body + "</mergeCells>" + xml.slice(m.index + m[0].length);
  }

  // ---------- 樣式：由範本既有樣式衍生新樣式（只改指定屬性，框線等一律保留） ----------
  function parseXfs(stylesXml) {
    var cm = /<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
    if (!cm) throw new Error("styles.xml 找不到 cellXfs");
    var xfs = cm[2].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
    if (Number(cm[1]) !== xfs.length) throw new Error("cellXfs 數量與 count 不符");
    return { cm: cm, xfs: xfs };
  }
  function xfFontId(stylesXml, index) {
    return Number(/fontId="(\d+)"/.exec(parseXfs(stylesXml).xfs[index])[1]);
  }
  /**
   * 複製 baseIndex 的樣式並修改：
   *   mods.fontId：換字型；mods.align：對齊屬性 {名稱: 值}，值為 null 代表移除
   * @return {xml, index} 新的 styles.xml 與新樣式編號
   */
  function cloneXf(stylesXml, baseIndex, mods) {
    var p = parseXfs(stylesXml);
    var xm = /^<xf ([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)$/.exec(p.xfs[baseIndex]);
    var attrs = xm[1].replace(/\/$/, ""), inner = xm[2] || "";
    if (mods.fontId != null) {
      attrs = attrs.replace(/fontId="\d+"/, 'fontId="' + mods.fontId + '"');
      if (!/applyFont="1"/.test(attrs)) attrs += ' applyFont="1"';
    }
    var alignAttrs = {};
    var am = /<alignment([^>]*?)\/>/.exec(inner);
    if (am) {
      var re = /([A-Za-z]+)="([^"]*)"/g, x;
      while ((x = re.exec(am[1]))) alignAttrs[x[1]] = x[2];
    }
    var k;
    for (k in (mods.align || {})) {
      if (mods.align[k] === null) delete alignAttrs[k]; else alignAttrs[k] = mods.align[k];
    }
    var alignXml = "";
    for (k in alignAttrs) alignXml += " " + k + '="' + alignAttrs[k] + '"';
    alignXml = alignXml ? "<alignment" + alignXml + "/>" : "";
    inner = am ? inner.replace(am[0], alignXml) : alignXml + inner;
    if (alignXml && !/applyAlignment="1"/.test(attrs)) attrs += ' applyAlignment="1"';
    var neu = "<xf " + attrs + ">" + inner + "</xf>";
    var newXml = stylesXml.slice(0, p.cm.index) + '<cellXfs count="' + (p.xfs.length + 1) + '">' + p.cm[2] + neu + "</cellXfs>" + stylesXml.slice(p.cm.index + p.cm[0].length);
    return { xml: newXml, index: p.xfs.length };
  }
  /** 複製一個字型並改字級，回傳 {xml, index} */
  function cloneFont(stylesXml, baseId, size) {
    var m = /<fonts([^>]*)>([\s\S]*?)<\/fonts>/.exec(stylesXml);
    var fonts = m[2].match(/<font\/>|<font>[\s\S]*?<\/font>/g);
    var neu = fonts[baseId].replace(/<sz val="[^"]*"\/>/, '<sz val="' + size + '"/>');
    var attrs = m[1].replace(/count="\d+"/, 'count="' + (fonts.length + 1) + '"');
    var block = "<fonts" + attrs + ">" + m[2] + neu + "</fonts>";
    return { xml: stylesXml.slice(0, m.index) + block + stylesXml.slice(m.index + m[0].length), index: fonts.length };
  }
  /** 只改儲存格的樣式編號（不動內容） */
  function restyleCell(xml, ref, styleIndex) {
    var m = cellRegex(ref).exec(xml);
    if (!m) throw new Error("範本找不到儲存格 " + ref);
    var head = m[0].replace(/^<c r="[A-Z]+\d+"/, "");
    var attrs = /^((?:\s+[A-Za-z:]+="[^"]*")*)/.exec(head)[1];
    var newAttrs = /\ss="\d+"/.test(attrs) ? attrs.replace(/\ss="\d+"/, ' s="' + styleIndex + '"') : attrs + ' s="' + styleIndex + '"';
    return xml.slice(0, m.index) + '<c r="' + ref + '"' + newAttrs + head.slice(attrs.length) + xml.slice(m.index + m[0].length);
  }

  function refsOf(col, from, to) {
    var out = [];
    for (var r = from; r <= to; r++) out.push(col + r);
    return out;
  }

  /**
   * 範本前處理（只需做一次，結果存成「已處理範本」供之後每天的分頁使用）：
   *  1. （已移除）舊的備註方塊 A46 靠左上樣式；A46 現在是請款表「區域」標題，維持範本原樣
   *  2. 工種/機具/材料名稱格：字型統一成範本多數名稱格使用的字型（原本 A9、A10 等是 8pt，其餘 12pt，看起來不一致），
   *     並加上「縮小字型以符合儲存格」，名稱太長時自動縮小而不是被截斷
   *  3. 人員姓名、主任/工安、加班原因、填表人：同樣加上縮小字型以符合
   *  4. 日期格 J5（與 K5、L5 併成一格）：靠右對齊並縮小字型以符合，緊貼 M5 的「年」
   * @param parts 範本套件 {路徑: 文字}
   * @return 新的套件（不修改傳入的物件）
   */
  function prepareTemplate(parts) {
    var out = {}, k;
    for (k in parts) out[k] = parts[k];
    var styles = out["xl/styles.xml"], sheet = out["xl/worksheets/sheet1.xml"];
    var cache = {};
    function derive(baseIndex, key, mods) {
      var ck = baseIndex + "|" + key;
      if (!(ck in cache)) {
        var r = cloneXf(styles, baseIndex, mods);
        styles = r.xml;
        cache[ck] = r.index;
      }
      return cache[ck];
    }
    function apply(ref, key, mods) {
      var base = Number(styleOfCell(sheet, ref));
      sheet = restyleCell(sheet, ref, derive(base, key, mods));
    }
    var shrink = { align: { shrinkToFit: "1", wrapText: null } };

    // 名稱格的統一字型 = 名稱格中最常用的字型
    var nameRefs = refsOf("A", 8, 18).concat(refsOf("A", 20, 32), refsOf("A", 34, 45));
    var count = {}, best = null;
    nameRefs.forEach(function (ref) {
      var f = xfFontId(styles, Number(styleOfCell(sheet, ref)));
      count[f] = (count[f] || 0) + 1;
      if (best === null || count[f] > count[best]) best = f;
    });
    nameRefs.forEach(function (ref) {
      apply(ref, "name" + best, { fontId: best, align: shrink.align });
    });

    var shrinkRefs = refsOf("M", 30, 45).concat(refsOf("P", 30, 45), ["J30", "J34", "J38", "J42", "R53"],
      refsOf("C", 47, 51), refsOf("R", 47, 51)); // 後兩組＝請款表的期別/發票(R:S)
    shrinkRefs.forEach(function (ref) { apply(ref, "shrink", shrink); });

    // 請款表的區域(A:B)、備註(P:Q)：小字分兩行。「縮小字型以符合」在部分開檔軟體無效，文字會被切掉
    var smallFont = {};
    refsOf("A", 47, 51).concat(refsOf("P", 47, 51)).forEach(function (ref) {
      var f = xfFontId(styles, Number(styleOfCell(sheet, ref)));
      if (!(f in smallFont)) {
        var r = cloneFont(styles, f, 7);
        styles = r.xml;
        smallFont[f] = r.index;
      }
      apply(ref, "billingSmall" + smallFont[f], { fontId: smallFont[f], align: { shrinkToFit: null, wrapText: "1", horizontal: "center", vertical: "center" } });
    });

    apply("J5", "date", { align: { horizontal: "right", shrinkToFit: "1", wrapText: null } });

    out["xl/styles.xml"] = styles;
    out["xl/worksheets/sheet1.xml"] = sheet;
    return out;
  }

  // ---------- 逐日累計 ----------
  /**
   * 算出「每一天」的累計（= 當天 + 之前所有日期），供各日期分頁的累計欄使用。
   * 算法與後端 cumulative 相同：材料＝(上午+下午) 直接加總；工種/機具＝(上午+下午)/2 累加。
   * @param records [{date, name, am, pm}]（全部日期）
   * @param categoryByName {項目名稱: "工種"|"機具"|"材料"}
   * @param warnings 選填陣列；項目不在 categoryByName（清單）時略過該筆，並把警告訊息 push 進來
   * @return {日期: {項目名稱: 累計}}，只含有紀錄的日期；其他日期用 cumulativeAsOf 取值
   */
  function computeCumulatives(records, categoryByName, warnings) {
    var sorted = records.slice().sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    // 項目名稱當 key：一律用無原型物件，避免 constructor / __proto__ 等名稱汙染
    var running = Object.create(null), byDate = Object.create(null), skipped = Object.create(null), i;
    for (i = 0; i < sorted.length; i++) {
      var r = sorted[i];
      if (!Object.prototype.hasOwnProperty.call(categoryByName, r.name)) {
        if (!skipped[r.name]) {
          skipped[r.name] = true;
          if (warnings) warnings.push("累計略過不在清單的項目：" + r.name);
        }
        continue;
      }
      var sum = Number(r.am || 0) + Number(r.pm || 0);
      var v = categoryByName[r.name] === "材料" ? sum : sum / 2;
      running[r.name] = (running[r.name] || 0) + v;
      var snap = Object.create(null);
      for (var n in running) snap[n] = running[n];
      byDate[r.date] = snap;
    }
    return byDate;
  }
  /** 某日期的累計：取「不晚於該日的最近一天」的累計快照（該日沒有紀錄時延續前一天） */
  function cumulativeAsOf(byDate, date) {
    var best = null;
    for (var d in byDate) if (d <= date && (best === null || d > best)) best = d;
    return best === null ? {} : byDate[best];
  }

  // ---------- 挑選要放進範本的項目（容量有限） ----------
  function pickItems(list, capacity, label, warnings) {
    if (list.length <= capacity) return list.slice();
    var withData = [], without = [];
    for (var i = 0; i < list.length; i++) {
      (list[i].am || list[i].pm ? withData : without).push(i);
    }
    var chosen = withData.slice(0, capacity);
    if (withData.length > capacity) {
      warnings.push(label + "有數字的項目共 " + withData.length + " 項，超過範本容量 " + capacity + " 列，多出的項目未列入 xlsx");
    } else {
      warnings.push(label + "項目共 " + list.length + " 項，超過範本容量 " + capacity + " 列，沒有數字的部分項目未列入 xlsx");
      for (var k = 0; k < without.length && chosen.length < capacity; k++) chosen.push(without[k]);
    }
    chosen.sort(function (a, b) { return a - b; });
    return chosen.map(function (idx) { return list[idx]; });
  }

  // ---------- 請款表（A46:S52）與備註（U 欄）----------
  var BILLING = { firstRow: 47, cap: 5, totalRow: 52 };

  /** 試算表來的金額/進度：數字照用；字串去掉千分位逗號、空白、%、「元」後轉數字；空值回傳 0；不是數字回傳 null */
  function toNumber(v) {
    if (typeof v === "number") return isFinite(v) ? v : null;
    var s = String(v == null ? "" : v).replace(/[,\s%元]/g, "");
    if (s === "") return 0;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }

  /**
   * 目前進度 → 比例（請款表 N 欄是 0.00% 格式）：含 % 的字串「35%」→0.35；數字 >1 視為百分點（35→0.35），
   * ≤1 視為比例（0.35→0.35，1→100%，即試算表百分比格式欄位的原值）；空值回傳 ""；不是數字回傳 null
   */
  function toProgress(v) {
    if (v === "" || v == null) return "";
    var pct = typeof v === "string" && /%/.test(v), n = toNumber(v);
    if (n === null) return null;
    return (pct || n > 1) ? Math.round(n * 100) / 10000 : n;
  }

  /**
   * 某一天分頁的請款表內容。
   * @param rows 該案場「請款資料」全部列（試算表順序）[{date:"yyyy-mm-dd", zone, period, amount, progress, remark, invoice}]
   * @param date 該分頁的日期；只取請款日期 ≤ 此日期的列（舊日期的分頁不受之後新增的請款資料影響）
   * @param warnings 警告陣列
   * @return {shown:[{zone,period,amount,prev,progress,remark,invoice}], totalAmount, totalPrev}
   *   prev（累計至上期）＝同區域、排在它之前（請款日期較早，同日依試算表順序）的各列本期金額加總；
   *   超過 CAP 列時只顯示最新的列，但累計仍計入被省略的列
   */
  function computeBilling(rows, date, warnings) {
    var eligible = [];
    (rows || []).forEach(function (r, i) {
      if (r && r.date && r.date <= date) eligible.push({ r: r, i: i });
    });
    eligible.sort(function (a, b) {
      return a.r.date < b.r.date ? -1 : a.r.date > b.r.date ? 1 : a.i - b.i;
    });
    var byZone = Object.create(null), all = eligible.map(function (e, n) {
      var amount = toNumber(e.r.amount), progress = toProgress(e.r.progress), zone = String(e.r.zone == null ? "" : e.r.zone).trim();
      if (amount === null) { warnings.push("請款資料「" + zone + " " + (e.r.period || "") + "」的本期請款金額不是數字，以 0 計"); amount = 0; }
      if (progress === null) { warnings.push("請款資料「" + zone + " " + (e.r.period || "") + "」的目前進度不是數字，已略過"); progress = ""; }
      var prev = byZone[zone] || 0;
      byZone[zone] = round2(prev + amount);
      return {
        zone: zone, period: String(e.r.period == null ? "" : e.r.period).trim(), amount: round2(amount), prev: round2(prev),
        progress: progress, remark: String(e.r.remark == null ? "" : e.r.remark), invoice: String(e.r.invoice == null ? "" : e.r.invoice),
      };
    });
    var shown = all;
    if (all.length > BILLING.cap) {
      shown = all.slice(all.length - BILLING.cap);
      warnings.push("請款資料共 " + all.length + " 列，超過範本 " + BILLING.cap + " 列，只顯示最新 " + BILLING.cap + " 列（請自行合併成累加金額）");
    }
    var totalAmount = 0, totalPrev = 0;
    shown.forEach(function (s) { totalAmount += s.amount; totalPrev += s.prev; });
    return { shown: shown, totalAmount: round2(totalAmount), totalPrev: round2(totalPrev) };
  }

  /**
   * 備註累加（方案A）：到該分頁日期為止所有日期的備註，依日期排序；每一行一列、前綴民國日期（同分頁名格式），
   * 例如「115.10.6 測量人員:…」。同一天重複日期只取最後一筆。
   * @param remarks [{date, text}]；text 內的換行會拆成多列
   */
  function remarkLines(remarks, date) {
    var byDate = Object.create(null);
    (remarks || []).forEach(function (r) {
      if (r && r.date && r.date <= date) byDate[r.date] = r.text;
    });
    var out = [];
    Object.keys(byDate).sort().forEach(function (d) {
      String(byDate[d] == null ? "" : byDate[d]).replace(/\r/g, "").split("\n").forEach(function (line) {
        line = line.replace(/\s+$/, "");
        if (line.replace(/\s/g, "") !== "") out.push(sheetNameForDate(d) + " " + line);
      });
    });
    return out;
  }

  function box(on) { return on ? "■" : "□"; }

  // ---------- 主要：由範本 sheet XML 產生某一天的 sheet XML ----------
  /**
   * @param templateSheetXml 範本分頁的 XML 字串
   * @param data {date, basic, header, items, attendance, billing, remarks}
   *   basic: {公司名稱, 業主, 工程名稱, "合約金額（元）", "開工日期（YYYY/MM/DD）"}
   *   header: {weather,status,todayWork,tomorrowPlan,remark,reporter,directorAm,directorPm,safetyAm,safetyPm}
   *   billing: 該案場「請款資料」全部列 [{date,zone,period,amount,progress,remark,invoice}]（只取日期 ≤ 本日者）
   *   remarks: 該案場各日備註 [{date,text}]（只取日期 ≤ 本日者，逐日累加寫到 U 欄）；沒給時退回只用 header.remark（當天）
   *   items: [{category:"工種"|"機具"|"材料", name, am, pm, cumulative}]（依清單順序）
   *   attendance: [{name, am, pm, amHours, pmHours, reason}]
   * @param opts 保留（目前未使用）；templateSheetXml 需先經 prepareTemplate 處理
   * @return {xml, warnings}
   */
  function buildDaySheet(templateSheetXml, data, opts) {
    opts = opts || {};
    var warnings = [];
    var xml = templateSheetXml;
    var b = data.basic || {}, h = data.header || {};
    var dm = /^(\d{4})-(\d{2})-(\d{2})$/.exec(data.date);
    if (!dm) throw new Error("日期格式錯誤：" + data.date);

    // 表頭
    xml = setCell(xml, "A1", b["公司名稱"] || "");
    xml = setCell(xml, "A3", "業主：" + (b["業主"] || ""));
    xml = setCell(xml, "A4", "工程名稱：" + (b["工程名稱"] || ""));
    xml = setCell(xml, "A5", "合約金額：" + (b["合約金額（元）"] || ""));
    xml = setCell(xml, "A6", "開工日期：" + (b["開工日期（YYYY/MM/DD）"] || ""));
    // 「日期：」標籤與民國年併在 J5:L5 一格（靠右，緊貼 M5 的「年」）。原本 J5 只有 4.9 個字寬，
    // 標籤會被 K5 的年份擋住，且 L5 是多餘的空格
    xml = setCell(xml, "J5", "日期：" + (Number(dm[1]) - 1911));
    xml = setCell(xml, "N5", Number(dm[2]));
    xml = setCell(xml, "P5", Number(dm[3]));
    xml = setCell(xml, "J6", "    天氣：  " + box(h.weather === "晴") + "晴 " + box(h.weather === "陰") + "陰   " +
      box(h.weather === "雨") + "雨   施工狀況：" + box(h.status === "施工") + "施工  " + box(h.status === "休息") + "休息");

    // 工種 / 機具 / 材料
    var groups = { labor: [], equipment: [], material: [] };
    var items = data.items || [];
    for (var i = 0; i < items.length; i++) {
      var key = CATEGORY_KEY[items[i].category];
      if (key) groups[key].push(items[i]);
    }
    var labels = { labor: "工種", equipment: "機具", material: "材料" };
    ["labor", "equipment", "material"].forEach(function (g) {
      var picked = pickItems(groups[g], CAP[g], labels[g], warnings);
      for (var r = 0; r < CAP[g]; r++) {
        var row = ROWS[g] + r, it = picked[r];
        xml = setCell(xml, "A" + row, it ? it.name : "");
        if (g === "material") {
          xml = setCell(xml, "D" + row, it && it.am ? round2(it.am) : "");
        } else {
          xml = setCell(xml, "D" + row, it && it.am ? round2(it.am) : "");
          xml = setCell(xml, "E" + row, it && it.pm ? round2(it.pm) : "");
        }
        xml = setCell(xml, "F" + row, it ? round2(it.cumulative || 0) : "");
      }
    });

    // 本日 / 明日施工項目：逐行寫入 H 欄
    function fillLines(text, startRow, cap, label) {
      var lines = wrapLines(text, TEXT_LINE_UNITS);
      if (lines.length > cap) {
        warnings.push(label + "共 " + lines.length + " 行，超過範本 " + cap + " 行，多出的內容已併入最後一行");
        lines = lines.slice(0, cap - 1).concat([lines.slice(cap - 1).join(" ")]);
      }
      for (var r = 0; r < cap; r++) xml = setCell(xml, "H" + (startRow + r), lines[r] || "");
    }
    fillLines(h.todayWork, ROWS.today, CAP.today, "本日施工項目");
    fillLines(h.tomorrowPlan, ROWS.tomorrow, CAP.tomorrow, "預計明日施工項目");

    // 人員與加班（上午、下午各 8 列）
    var att = data.attendance || [];
    function fillCrew(startRow, shift, director, safety) {
      var hoursKey = shift === "am" ? "amHours" : "pmHours";
      var people = att.filter(function (a) { return a[shift] || a[hoursKey] > 0; });
      var shown = people;
      var extraNames = "";
      if (people.length > CAP.crew) {
        var ot = people.filter(function (a) { return a[hoursKey] > 0; });
        var rest = people.filter(function (a) { return !(a[hoursKey] > 0); });
        var ordered = ot.concat(rest);
        shown = ordered.slice(0, CAP.crew);
        extraNames = ordered.slice(CAP.crew).map(function (a) { return a.name; }).join("、");
        warnings.push((shift === "am" ? "上午" : "下午") + "人員共 " + people.length + " 人，超過範本 " + CAP.crew + " 列，多出的姓名併入最後一列");
      }
      for (var r = 0; r < CAP.crew; r++) {
        var row = startRow + r, p = shown[r];
        var name = p ? p.name : "";
        if (r === CAP.crew - 1 && extraNames) name += "、" + extraNames;
        var hrs = p && p[hoursKey] > 0 ? round2(p[hoursKey]) : "";
        xml = setCell(xml, "M" + row, name);
        xml = setCell(xml, "O" + row, hrs);
        xml = setCell(xml, "P" + row, hrs && p.reason ? p.reason : "");
      }
      xml = setCell(xml, "J" + startRow, director || "");
      xml = setCell(xml, "J" + (startRow + 4), safety || "");
      xml = setCell(xml, "L" + startRow, "本工");
    }
    fillCrew(ROWS.crewAm, "am", h.directorAm, h.safetyAm);
    fillCrew(ROWS.crewPm, "pm", h.directorPm, h.safetyPm);
    xml = setCell(xml, "P29", "加班原因");

    // 請款表（A46:S52，範本已含框線與合併）：請款日期 ≤ 本日的列，最多 5 列；總合計保留公式並寫入快取值
    var bill = computeBilling(data.billing, data.date, warnings);
    for (var br = 0; br < BILLING.cap; br++) {
      var brow = BILLING.firstRow + br, bl = bill.shown[br];
      if (!bl) continue;
      xml = setCell(xml, "A" + brow, bl.zone);
      xml = setCell(xml, "C" + brow, bl.period);
      xml = setCell(xml, "E" + brow, bl.amount);
      xml = setCell(xml, "H" + brow, "元");
      xml = setCell(xml, "I" + brow, bl.prev);
      xml = setCell(xml, "M" + brow, "元");
      if (bl.progress !== "") xml = setCell(xml, "N" + brow, bl.progress); // N 欄是 0.00% 格式，不另寫「%」單位
      xml = setCell(xml, "P" + brow, bl.remark);
      xml = setCell(xml, "R" + brow, bl.invoice);
    }
    xml = setFormulaCell(xml, "E" + BILLING.totalRow, "SUM(E" + BILLING.firstRow + ":G" + (BILLING.firstRow + BILLING.cap - 1) + ")", bill.totalAmount);
    xml = setFormulaCell(xml, "I" + BILLING.totalRow, "SUM(I" + BILLING.firstRow + ":L" + (BILLING.firstRow + BILLING.cap - 1) + ")", bill.totalPrev);

    // 備註：列印範圍（A:S）之外的 U 欄，U7 為「註：」標題（範本已有），U8 起每則一列、逐日累加
    var remarks = data.remarks || (h.remark ? [{ date: data.date, text: h.remark }] : []);
    var remStyle = styleOfCell(xml, "U7");
    var remLines = remarkLines(remarks, data.date);
    for (var ri = 0; ri < remLines.length; ri++) xml = putCell(xml, "U" + (8 + ri), remLines[ri], remStyle);
    if (remLines.length + 7 > 54) {
      xml = xml.replace(/<dimension ref="A1:([A-Z]+)\d+"\/>/, '<dimension ref="A1:$1' + (remLines.length + 7) + '"/>');
    }

    xml = setCell(xml, "R53", h.reporter || "");

    // 合併儲存格：日期 J5:L5、加班原因欄 P:S 逐列合併（請款表區的合併已在範本內）
    xml = replaceMerges(xml, function (refs) {
      refs.push("J5:L5");
      for (var row = 29; row <= 45; row++) refs.push("P" + row + ":S" + row);
      return refs;
    });

    // 只留單一分頁被選取（多個 tabSelected 會讓 Excel 進入「群組」編輯）
    xml = xml.replace(/\s+tabSelected="1"/g, "");
    return { xml: xml, warnings: warnings };
  }

  // ---------- 組成工作簿（所有零件皆為 XML 文字） ----------
  function partMap(parts) { return parts; }

  /** 分頁排序鍵：日期＋序號（日報 0、同日工項 1），這樣「工項.xxx」會緊接在同日期的日報分頁後面；其他名稱照名稱排 */
  function sheetSortKey(name) {
    var d = dateForSheetName(name);
    if (d) return d + "0";
    var m = /^工項\.(\d+)\.(\d+)\.(\d+)$/.exec(name);
    if (m) return dateForSheetName(m[1] + "." + m[2] + "." + m[3]) + "1";
    return String(name);
  }

  /**
   * @param base 範本套件（含 styles 等共用零件）的 {路徑: 文字}
   * @param sheets [{name, xml}]，會依日期由舊到新排序；「工項.xxx」分頁緊接在同日期的日報分頁之後
   * @param activeName 要設為開啟時選取的分頁名（預設最新一天的日報分頁，不是工項分頁）
   * @return {路徑: 文字}
   */
  function assembleWorkbook(base, sheets, activeName) {
    var sorted = sheets.slice().sort(function (a, b) {
      return sheetSortKey(a.name) < sheetSortKey(b.name) ? -1 : 1;
    });
    if (!sorted.length) throw new Error("至少需要一個分頁");
    var active = activeName;
    if (!active) { // 預設開啟最新一天的日報分頁；只有工項分頁時才退而求其次用最後一張
      for (var k = sorted.length - 1; k >= 0; k--) {
        if (dateForSheetName(sorted[k].name)) { active = sorted[k].name; break; }
      }
      if (!active) active = sorted[sorted.length - 1].name;
    }
    var out = {};
    var keep = ["_rels/.rels", "docProps/core.xml", "xl/styles.xml", "xl/sharedStrings.xml", "xl/theme/theme1.xml"];
    keep.forEach(function (p) { if (base[p] !== undefined) out[p] = base[p]; });

    var i, sheetTags = "", relTags = "", ctTags = "", names = "", defs = "", activeIdx = 0;
    for (i = 0; i < sorted.length; i++) {
      var n = i + 1, nm = escapeAttr(sorted[i].name);
      var sx = sorted[i].xml.replace(/\s+r:id="rId\d+"(?=\s*\/>)/, "") // 拿掉指向 printerSettings 的參照
        .replace(/\s+tabSelected="1"/g, ""); // 先清掉舊的選取標記，再只標記目前要開啟的分頁
      if (sorted[i].name === active) {
        activeIdx = i;
        sx = sx.replace(/<sheetView /, '<sheetView tabSelected="1" ');
      }
      out["xl/worksheets/sheet" + n + ".xml"] = sx;
      sheetTags += '<sheet name="' + nm + '" sheetId="' + n + '" r:id="rIdSheet' + n + '"/>';
      relTags += '<Relationship Id="rIdSheet' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + n + '.xml"/>';
      ctTags += '<Override PartName="/xl/worksheets/sheet' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      names += "<vt:lpstr>" + escapeText(sorted[i].name) + "</vt:lpstr>";
      defs += '<definedName name="_xlnm.Print_Area" localSheetId="' + i + '">\'' + nm.replace(/'/g, "''") + "'!$A$1:$S$55</definedName>";
    }

    // workbook.xml
    var wb = base["xl/workbook.xml"];
    wb = wb.replace(/<sheets>[\s\S]*?<\/sheets>/, "<sheets>" + sheetTags + "</sheets>");
    wb = wb.replace(/<definedNames>[\s\S]*?<\/definedNames>/, "<definedNames>" + defs + "</definedNames>");
    wb = wb.replace(/<workbookView ([^>]*?)(\/?)>/, function (all, attrs, close) {
      attrs = attrs.replace(/\s*activeTab="\d+"/, "");
      return "<workbookView " + attrs + ' activeTab="' + activeIdx + '"' + close + ">";
    });
    out["xl/workbook.xml"] = wb;

    // workbook.xml.rels：去掉舊的 worksheet 關聯，加入新的
    var rels = base["xl/_rels/workbook.xml.rels"].replace(/<Relationship [^>]*relationships\/worksheet"[^>]*\/>/g, "");
    out["xl/_rels/workbook.xml.rels"] = rels.replace("</Relationships>", relTags + "</Relationships>");

    // [Content_Types].xml：去掉舊的 sheet 與 printerSettings 宣告，加入新的
    var ct = base["[Content_Types].xml"]
      .replace(/<Override PartName="\/xl\/worksheets\/[^>]*\/>/g, "")
      .replace(/<Default Extension="bin"[^>]*\/>/g, "");
    out["[Content_Types].xml"] = ct.replace("</Types>", ctTags + "</Types>");

    // docProps/app.xml：分頁清單要與工作簿一致
    var app = base["docProps/app.xml"];
    if (app) {
      var total = sorted.length;
      app = app.replace(/<vt:lpstr>工作表<\/vt:lpstr><\/vt:variant><vt:variant><vt:i4>\d+<\/vt:i4>/, "<vt:lpstr>工作表</vt:lpstr></vt:variant><vt:variant><vt:i4>" + total + "</vt:i4>")
        .replace(/<vt:lpstr>具名範圍<\/vt:lpstr><\/vt:variant><vt:variant><vt:i4>\d+<\/vt:i4>/, "<vt:lpstr>具名範圍</vt:lpstr></vt:variant><vt:variant><vt:i4>" + total + "</vt:i4>");
      var titles = "";
      for (i = 0; i < sorted.length; i++) titles += "<vt:lpstr>" + escapeText(sorted[i].name) + "</vt:lpstr>";
      for (i = 0; i < sorted.length; i++) titles += "<vt:lpstr>'" + escapeText(sorted[i].name) + "'!Print_Area</vt:lpstr>";
      app = app.replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/, '<TitlesOfParts><vt:vector size="' + (total * 2) + '" baseType="lpstr">' + titles + "</vt:vector></TitlesOfParts>");
      out["docProps/app.xml"] = app;
    }
    return out;
  }

  /** 讀出既有工作簿的所有分頁 → [{name, xml}]（用於覆蓋單日分頁或重寫後續分頁） */
  function readSheets(parts) {
    var wb = parts["xl/workbook.xml"], rels = parts["xl/_rels/workbook.xml.rels"];
    var out = [], re = /<sheet name="([^"]*)" sheetId="\d+" r:id="([^"]+)"\/>/g, m;
    while ((m = re.exec(wb))) {
      var rm = new RegExp('<Relationship Id="' + m[2] + '"[^>]*Target="([^"]+)"').exec(rels) ||
        new RegExp('<Relationship [^>]*Target="([^"]+)"[^>]*Id="' + m[2] + '"').exec(rels);
      if (!rm) throw new Error("找不到分頁關聯 " + m[2]);
      var name = m[1].replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"');
      out.push({ name: name, xml: parts["xl/" + rm[1]] });
    }
    return out;
  }

  // ---------- 工項完成量分頁（供文書人員對照填入 DPR 清理版；一天一頁，分頁名「工項.115.11.07」）----------
  // 月、日補 0：assembleWorkbook 依分頁名排序，補 0 後字串排序就是日期順序，且不會被 dateForSheetName 誤認成日報分頁。
  var ITEMS_SHEET_PREFIX = "工項.";
  function itemsSheetNameForDate(date) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
    if (!m) throw new Error("日期格式錯誤：" + date);
    return ITEMS_SHEET_PREFIX + (Number(m[1]) - 1911) + "." + m[2] + "." + m[3];
  }
  function isItemsSheetName(name) { return String(name).indexOf(ITEMS_SHEET_PREFIX) === 0; }

  /**
   * 產生一天的「工項完成量」分頁 XML（不依賴範本的分頁內容，只借用範本的樣式編號）。
   * @param st {title, note, header, body, left} 樣式編號（從範本既有儲存格取得）
   * @param data {date, projectName, items:[{seq, name, unit, qty, prev, today, cum, formula?}]}
   *   欄位對應 DPR 清理版：預估數量(L)、前日完成(S)、本日完成(N)、累計(O)；I 欄「本日計算式」為量體類工項的計算式文字（可空）
   */
  function buildItemsSheet(st, data) {
    var cols = [7, 54, 8, 13, 13, 13, 13, 22, 36];
    var labels = ["序號", "項目", "單位", "預估數量", "前日完成", "本日完成", "累計", "備註", "本日計算式"];
    var letters = ["A", "B", "C", "D", "E", "F", "G", "H", "I"];
    function sa(s) { return s !== null && s !== undefined ? ' s="' + s + '"' : ""; }
    function tcell(ref, text, s) {
      if (text === "" || text === null || text === undefined) return '<c r="' + ref + '"' + sa(s) + "/>";
      return '<c r="' + ref + '"' + sa(s) + ' t="inlineStr"><is><t xml:space="preserve">' + escapeText(text) + "</t></is></c>";
    }
    function ncell(ref, n, s) {
      if (n === "" || n === null || n === undefined) return '<c r="' + ref + '"' + sa(s) + "/>";
      if (!isFinite(n)) throw new Error("非有限數字：" + ref);
      return '<c r="' + ref + '"' + sa(s) + "><v>" + String(round2(n)) + "</v></c>";
    }
    function nz(n) { return n ? n : ""; } // 0 不顯示，版面比較乾淨
    var rows = [];
    rows.push('<row r="1" ht="22" customHeight="1">' + tcell("A1", "工項完成量　日期：" + sheetNameForDate(data.date) + "（供填入 DPR 清理版）", st.title) + "</row>");
    if (data.projectName) rows.push('<row r="2">' + tcell("A2", "工程名稱：" + data.projectName, st.note) + "</row>");
    var hdr = "";
    for (var c = 0; c < 9; c++) hdr += tcell(letters[c] + "4", labels[c], st.header);
    rows.push('<row r="4" ht="22" customHeight="1">' + hdr + "</row>");
    var warnings = [];
    (data.items || []).forEach(function (it, i) {
      var r = 5 + i, over = it.qty > 0 && it.cum > it.qty + 1e-9;
      rows.push('<row r="' + r + '" ht="20" customHeight="1">' +
        ncell("A" + r, it.seq, st.body) + tcell("B" + r, it.name, st.left) + tcell("C" + r, it.unit, st.body) +
        ncell("D" + r, it.qty, st.body) + ncell("E" + r, nz(it.prev), st.body) + ncell("F" + r, nz(it.today), st.body) + ncell("G" + r, nz(it.cum), st.body) +
        tcell("H" + r, over ? "超出預估 +" + round2(it.cum - it.qty) : "", st.left) + tcell("I" + r, it.formula || "", st.left) + "</row>");
      if (over) warnings.push("工項 " + it.seq + " 累計超出預估數量");
    });
    var last = 4 + (data.items || []).length;
    var notes = ["說明：前日完成＝期初已完成＋之前各日加總；累計＝前日完成＋本日完成。預估數量為目前合約總量，超過只提醒。",
      "資料來源：日報網頁「工項完成量」頁；本分頁由系統自動產生，請勿手動修改（下次更新會被覆蓋）。"];
    notes.forEach(function (t, k) { rows.push('<row r="' + (last + 2 + k) + '">' + tcell("A" + (last + 2 + k), t, st.note) + "</row>"); });
    var colsXml = "";
    for (var k = 0; k < 9; k++) colsXml += '<col min="' + (k + 1) + '" max="' + (k + 1) + '" width="' + cols[k] + '" customWidth="1"/>';
    var xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:I' + (last + 3) + '"/>' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="16.5"/><cols>' + colsXml + "</cols><sheetData>" + rows.join("") + "</sheetData>" +
      '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" fitToHeight="1"/></worksheet>';
    return { xml: xml, warnings: warnings };
  }

  return {
    CAP: CAP,
    itemsSheetNameForDate: itemsSheetNameForDate,
    isItemsSheetName: isItemsSheetName,
    buildItemsSheet: buildItemsSheet,
    sheetNameForDate: sheetNameForDate,
    dateForSheetName: dateForSheetName,
    wrapLines: wrapLines,
    textUnits: textUnits,
    setCell: setCell,
    putCell: putCell,
    ensureCell: ensureCell,
    computeBilling: computeBilling,
    toProgress: toProgress,
    remarkLines: remarkLines,
    styleOfCell: styleOfCell,
    prepareTemplate: prepareTemplate,
    computeCumulatives: computeCumulatives,
    cumulativeAsOf: cumulativeAsOf,
    buildDaySheet: buildDaySheet,
    assembleWorkbook: assembleWorkbook,
    readSheets: readSheets,
  };
})();

if (typeof module !== "undefined" && module.exports) module.exports = XlsxBuilder;
