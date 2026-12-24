// Turns the supplier's weekly menu image into days and dishes.
// 1. split(): cuts the image into one column per day, along the vertical lines.
// 2. The server reads the text of each column (Google text recognition).
// 3. parse(): sorts the lines of one column into date, chef's corner, mains and salad.
var MenuParser = {
  async load(file){
    const url = URL.createObjectURL(file);
    try{
      const img = new Image(); img.src = url; await img.decode();
      const scale = Math.min(1, 4000 / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement("canvas");
      c.width = Math.round(img.naturalWidth * scale); c.height = Math.round(img.naturalHeight * scale);
      const g = c.getContext("2d", { willReadFrequently: true });
      g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
      return c;
    }catch(e){ throw new Error("לא ניתן לפתוח את הקובץ כתמונה") }
    finally{ URL.revokeObjectURL(url) }
  },

  // x positions of the column borders, right to left order doesn't matter
  borders(data, w, h){
    const hits = [];
    for(let x = 0; x < w; x++){
      let run = 0, best = 0;
      for(let y = 0; y < h; y++){
        const i = (y * w + x) * 4;
        if(data[i] * .3 + data[i+1] * .59 + data[i+2] * .11 < 215){ if(++run > best) best = run } else run = 0;
      }
      if(best > h * .45) hits.push(x);
    }
    const lines = [];
    hits.forEach(x => { const l = lines[lines.length-1]; if(l && x - l[1] <= 3) l[1] = x; else lines.push([x, x]) });
    const cols = []; let from = 0;
    [...lines, [w, w]].forEach(([a, b]) => { if(a - from > w * .08) cols.push([from, a]); from = b + 1 });
    if(cols.length > 1) return cols;
    return [0,1,2,3,4].map(i => [Math.round(w*i/5), Math.round(w*(i+1)/5)]);   // no lines found: five equal days
  },

  split(canvas){
    const { width: w, height: h } = canvas;
    const data = canvas.getContext("2d").getImageData(0, 0, w, h).data;
    return MenuParser.borders(data, w, h).map(([a, b]) => {
      const pad = 2, cw = b - a - pad * 2, zoom = Math.max(1, Math.min(3, 660 / cw));   // small text reads better enlarged
      const c = document.createElement("canvas"); c.width = Math.round(cw * zoom); c.height = Math.round(h * zoom);
      const g = c.getContext("2d"); g.imageSmoothingQuality = "high";
      g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height);
      g.drawImage(canvas, a + pad, 0, cw, h, 0, 0, c.width, c.height);
      return c;
    });
  },

  // Google joins lines that sit close together into one paragraph ("פלאפל בצלחת לאפות"). So every
  // text line is cut out and placed again with a wide gap, which keeps each dish on its own line.
  spread(canvas){
    const { width: w, height: h } = canvas, g = canvas.getContext("2d");
    const { data } = g.getImageData(0, 0, w, h);
    const dark = (x, y) => { const i = (y * w + x) * 4; return data[i] * .3 + data[i+1] * .59 + data[i+2] * .11 < 185 };
    // Drawn lines aren't text: ignore x positions with a long vertical stroke and rows inked almost all across
    const skip = new Uint8Array(w);
    for(let x = 0; x < w; x++) for(let y = 0, run = 0; y < h; y++) if(dark(x, y)){ if(++run > h * .05) { skip[x] = 1; break } } else run = 0;
    const lines = []; let from = -1;
    for(let y = 0; y <= h; y++){
      let ink = 0;
      if(y < h) for(let x = 0; x < w; x++) if(!skip[x] && dark(x, y)) ink++;
      const text = ink > 1 && ink < w * .7;
      if(text && from < 0) from = y;
      if(!text && from >= 0){ if(y - from > h * .004) lines.push([from, y]); from = -1 }
    }
    if(lines.length < 3) return canvas;
    const size = lines.map(([a, b]) => b - a).sort((a, b) => a - b)[lines.length >> 1], gap = Math.round(size * 2.5);
    const c = document.createElement("canvas"); c.width = w;
    c.height = lines.reduce((sum, [a, b]) => sum + b - a + gap, gap);
    const o = c.getContext("2d"); o.fillStyle = "#fff"; o.fillRect(0, 0, c.width, c.height);
    let y = gap;
    lines.forEach(([a, b], i) => {
      const top = Math.max(i ? Math.ceil((lines[i-1][1] + a) / 2) : 0, a - Math.round(size * .3));
      const end = Math.min(i < lines.length - 1 ? Math.floor((b + lines[i+1][0]) / 2) : h, b + Math.round(size * .3));
      o.drawImage(canvas, 0, top, w, end - top, 0, y - (a - top), w, end - top);
      y += b - a + gap;
    });
    o.fillStyle = "#fff"; skip.forEach((s, x) => { if(s) o.fillRect(x - 2, 0, 5, c.height) });
    c.lines = lines.length;
    return c;
  },

  // The menu has no year: take the one that puts the date closest to today
  date(day, month, today){
    const [y, m, d] = today.split("-").map(Number), now = Date.UTC(y, m-1, d);
    const all = [y-1, y, y+1].map(yy => new Date(Date.UTC(yy, month-1, day))).filter(x => x.getUTCMonth() === month-1);
    if(!all.length) return "";
    return all.sort((a, b) => Math.abs(a - now) - Math.abs(b - now))[0].toISOString().slice(0, 10);
  },

  // Small header dates are the easiest thing to misread. A date counts only if it falls on
  // the weekday written next to it; the other days are then filled in from the weekday names.
  WEEKDAYS: ["ראשון", "שני", "שלישי", "רביעי", "חמישי", "שישי"],
  fixDates(days){
    const ms = k => Date.parse(k + "T00:00:00Z"), sunday = {};
    days.forEach(d => {
      if(!d.date || d.weekday < 0) return;
      if(new Date(ms(d.date)).getUTCDay() !== d.weekday){ d.date = ""; return }
      const s = ms(d.date) - d.weekday * 864e5; sunday[s] = (sunday[s] || 0) + 1;
    });
    const best = Object.keys(sunday).sort((a, b) => sunday[b] - sunday[a])[0];
    if(best) days.forEach(d => { if(d.weekday >= 0) d.date = new Date(+best + d.weekday * 864e5).toISOString().slice(0, 10) });
    // A header that couldn't be read at all: columns run right to left, one day each,
    // so its place in the image gives the date, if all the other columns fit that order.
    const base = days.map((d, i) => d.date ? ms(d.date) + i * 864e5 : null).filter(x => x !== null);
    if(base.length > 1 && base.every(x => x === base[0])) days.forEach((d, i) => { if(!d.date) d.date = new Date(base[0] - i * 864e5).toISOString().slice(0, 10) });
    return days;
  },

  // First guess for a chef's corner line; the admin can change it before publishing
  chefKind(t){
    if(/^(צ'יפס|סלט|ירקות|שעועית|תפו|חציל|חצאי עגבני|אורז|פירה)/.test(t)) return "side";
    if(/^(לחמני|פיתות|לאפות|באגטים|בייגל|רוטב|רטבים|חצאי|ביצ|גרגירי|זיתים|חמוצים|פסטו|נפוליטנה|טונה, ביצ)/.test(t)) return "info";
    return "main";
  },

  parse(text, today){
    const out = { date: "", weekday: -1, items: [] };
    let section = "";
    String(text).split(/\r?\n/).forEach(raw => {
      const line = raw.replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, "").replace(/[׳’‘`´]/g, "'").replace(/[״“”]/g, '"')
        .replace(/^[^א-ת\d]+|[^א-ת\d'")]+$/g, "").replace(/\s+/g, " ").trim();
      if(!line) return;
      const words = line.replace(/[^א-ת ]/g, "");
      if(/^פינת/.test(words)){ section = "chef"; return }
      if(/^מנות|^עיקריות$/.test(words)){ section = "mains"; return }
      if(/בהרכבה/.test(words)){ section = "salad"; return }
      if(!section){
        const wd = MenuParser.WEEKDAYS.findIndex(n => words.split(" ").includes(n));
        const m = line.match(/(\d{1,2})\s?[\/.]\s?(\d{1,2})/);
        if(wd >= 0 && out.weekday < 0) out.weekday = wd;
        if(m && !out.date) out.date = MenuParser.date(+m[1], +m[2], today);
        if(wd >= 0 || m || (out.weekday < 0 && !out.date)) return;   // the day header, or the title above it
        section = "chef";   // the first heading wasn't recognised: don't lose the dishes under it
      }
      if(words.replace(/ /g, "").length < 2) return;
      out.items.push({ section, text: line, kind: section === "chef" ? MenuParser.chefKind(line) : "main" });
    });
    return out;
  }
};
if(typeof module !== "undefined") module.exports = MenuParser;
