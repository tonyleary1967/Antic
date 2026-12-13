// Converting values between the panel (Excel-style: dates as serial numbers, TRUE/FALSE, blank = null) and the
// database (date, timestamptz, boolean, numeric, jsonb). Shared by the workbook loader and the API.
const EPOCH = Date.UTC(1899, 11, 30), DAY = 86400000;
const blank = v => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');

/** Excel serial -> 'YYYY-MM-DD' or ISO timestamp */
const serialToDate = s => new Date(EPOCH + Math.round(s * DAY));
/** 'YYYY-MM-DD' (pg date) or a Date (pg timestamptz) -> Excel serial */
function toSerial(v) {
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return (v.getTime() - EPOCH) / DAY;
  const m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / DAY : null;
}

/** A panel value -> the database value for a column type. problems (optional) collects what had to be left blank. */
function toDb(v, type, where, problems) {
  if (blank(v)) return null;
  const note = msg => { if (problems) problems.push(`${where}: ${msg}`); else throw Object.assign(new Error(`${where}: ${msg}`), { status: 400 }); return null; };
  switch (type) {
    case 'text': return String(v);
    case 'num': {
      const n = typeof v === 'number' ? v : Number(String(v).replace(/,/g, ''));
      return Number.isFinite(n) ? n : note(`"${v}" isn't a number`);
    }
    case 'date': case 'datetime': {
      const n = typeof v === 'number' ? v : Number(v);
      if (!Number.isFinite(n)) return note(`"${v}" isn't a date`);
      const d = serialToDate(n);
      return type === 'date' ? d.toISOString().slice(0, 10) : d.toISOString();
    }
    case 'bool': {
      if (v === true || v === false) return v;
      const s = String(v).trim().toUpperCase();
      if (s === 'TRUE') return true; if (s === 'FALSE') return false;
      return note(`"${v}" isn't TRUE or FALSE`);
    }
    case 'json': {
      if (typeof v !== 'string') return JSON.stringify(v);
      try { JSON.parse(v); return v; } catch (e) { return JSON.stringify(v); }
    }
    case 'value': return JSON.stringify(v);
    default: throw new Error('Unknown type ' + type);
  }
}

/** A database value -> the panel value */
function fromDb(v, type) {
  if (v === null || v === undefined) return null;
  switch (type) {
    case 'date': case 'datetime': return toSerial(v);
    case 'json': return typeof v === 'string' ? v : JSON.stringify(v);   // the panel stores JSON as text, as in Excel
    default: return v;   // num is parsed by the pg type parser; value (jsonb) comes back as its number or text
  }
}

module.exports = { toDb, fromDb, toSerial, serialToDate, blank };
