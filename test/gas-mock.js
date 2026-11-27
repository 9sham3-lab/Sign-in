/**
 * Minimal in-memory stand-ins for the Apps Script services Code.gs uses,
 * so the backend can be tested with plain Node (see test/run.js).
 * Works in Node and in a browser.
 */
(function (root) {
  function makeGas(opts) {
    opts = opts || {};
    const tz = opts.timeZone || 'Europe/London';
    const sheets = {};
    const props = {};
    const cache = {};

    function Sheet(name) {
      this.name = name;
      this.data = []; // array of rows (arrays)
    }
    Sheet.prototype.getLastRow = function () {
      for (let r = this.data.length - 1; r >= 0; r--) {
        if ((this.data[r] || []).some(function (v) { return v !== '' && v !== undefined && v !== null; })) return r + 1;
      }
      return 0;
    };
    Sheet.prototype.getMaxRows = function () { return Math.max(1000, this.data.length); };
    Sheet.prototype.setFrozenRows = function () { return this; };
    Sheet.prototype.getRange = function (row, col, nr, nc) {
      return new Range(this, row, col, nr || 1, nc || 1);
    };

    function Range(sheet, row, col, nr, nc) {
      this.sheet = sheet; this.row = row; this.col = col; this.nr = nr; this.nc = nc;
    }
    Range.prototype.getValues = function () {
      const out = [];
      for (let r = 0; r < this.nr; r++) {
        const src = this.sheet.data[this.row - 1 + r] || [];
        const line = [];
        for (let c = 0; c < this.nc; c++) {
          const v = src[this.col - 1 + c];
          line.push(v === undefined || v === null ? '' : v);
        }
        out.push(line);
      }
      return out;
    };
    Range.prototype.setValues = function (vals) {
      if (vals.length !== this.nr || vals[0].length !== this.nc) throw new Error('setValues size mismatch');
      for (let r = 0; r < this.nr; r++) {
        const idx = this.row - 1 + r;
        this.sheet.data[idx] = this.sheet.data[idx] || [];
        for (let c = 0; c < this.nc; c++) this.sheet.data[idx][this.col - 1 + c] = vals[r][c];
      }
      return this;
    };
    Range.prototype.setValue = function (v) { return this.setValues([[v]]); };
    Range.prototype.setNumberFormat = function () { return this; };
    Range.prototype.setNumberFormats = function () { return this; };
    Range.prototype.setFontWeight = function () { return this; };

    const ss = {
      getSheetByName: function (n) { return sheets[n] || null; },
      insertSheet: function (n) { sheets[n] = new Sheet(n); return sheets[n]; },
      getSpreadsheetTimeZone: function () { return tz; },
    };

    function formatDate(d, zone, pattern) {
      const parts = {};
      new Intl.DateTimeFormat('en-GB', {
        timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit',
        minute: '2-digit', second: '2-digit', weekday: 'short', hourCycle: 'h23',
      }).formatToParts(d).forEach(function (p) { parts[p.type] = p.value; });
      const dow = { Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7 }[parts.weekday];
      const month = new Intl.DateTimeFormat('en-GB', { timeZone: zone, month: 'short' }).format(d);
      return pattern.replace(/yyyy|MMM|MM|dd|EEE|HH|H|mm|m|ss|s|u|d/g, function (t) {
        switch (t) {
          case 'yyyy': return parts.year;
          case 'MMM': return month;
          case 'MM': return parts.month;
          case 'dd': return parts.day;
          case 'd': return String(Number(parts.day));
          case 'EEE': return parts.weekday;
          case 'HH': return parts.hour;
          case 'H': return String(Number(parts.hour));
          case 'mm': return parts.minute;
          case 'm': return String(Number(parts.minute));
          case 'ss': return parts.second;
          case 's': return String(Number(parts.second));
          case 'u': return String(dow);
        }
        return t;
      });
    }

    return {
      sheets: sheets,
      SpreadsheetApp: { getActive: function () { return ss; }, getUi: function () { throw new Error('no UI'); } },
      Utilities: { formatDate: formatDate },
      LockService: { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } },
      CacheService: {
        getScriptCache: function () {
          return {
            get: function (k) { return k in cache ? cache[k] : null; },
            put: function (k, v) { cache[k] = v; },
            remove: function (k) { delete cache[k]; },
          };
        },
      },
      PropertiesService: {
        getScriptProperties: function () {
          return {
            getProperty: function (k) { return k in props ? props[k] : null; },
            setProperty: function (k, v) { props[k] = String(v); },
          };
        },
      },
      HtmlService: {},
    };
  }

  if (typeof module !== 'undefined') module.exports = makeGas;
  else root.makeGas = makeGas;
})(this);
