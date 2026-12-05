/* WGS84 <-> UTM (northern hemisphere) and small geometry helpers. Shared by the field app and the backend tests. */
(function (root) {
  const a = 6378137, f = 1 / 298.257223563, k0 = 0.9996;
  const e2 = f * (2 - f), ep2 = e2 / (1 - e2), D2R = Math.PI / 180;
  function zoneOf(lon) { return Math.floor((lon + 180) / 6) + 1; }
  function toUTM(lat, lon, zone) {
    zone = zone || zoneOf(lon);
    const phi = lat * D2R, lam = lon * D2R, lam0 = ((zone - 1) * 6 - 180 + 3) * D2R;
    const s = Math.sin(phi), c = Math.cos(phi), t = Math.tan(phi);
    const N = a / Math.sqrt(1 - e2 * s * s), T = t * t, C = ep2 * c * c, A = c * (lam - lam0);
    const e4 = e2 * e2, e6 = e4 * e2;
    const M = a * ((1 - e2 / 4 - 3 * e4 / 64 - 5 * e6 / 256) * phi - (3 * e2 / 8 + 3 * e4 / 32 + 45 * e6 / 1024) * Math.sin(2 * phi)
      + (15 * e4 / 256 + 45 * e6 / 1024) * Math.sin(4 * phi) - (35 * e6 / 3072) * Math.sin(6 * phi));
    const x = k0 * N * (A + (1 - T + C) * A ** 3 / 6 + (5 - 18 * T + T * T + 72 * C - 58 * ep2) * A ** 5 / 120) + 500000;
    const y = k0 * (M + N * t * (A * A / 2 + (5 - T + 9 * C + 4 * C * C) * A ** 4 / 24 + (61 - 58 * T + T * T + 600 * C - 330 * ep2) * A ** 6 / 720));
    return { zone, easting: x, northing: y };
  }
  function fromUTM(easting, northing, zone) {
    const e4 = e2 * e2, e6 = e4 * e2, lam0 = ((zone - 1) * 6 - 180 + 3) * D2R;
    const M = northing / k0, mu = M / (a * (1 - e2 / 4 - 3 * e4 / 64 - 5 * e6 / 256));
    const e1 = (1 - Math.sqrt(1 - e2)) / (1 + Math.sqrt(1 - e2));
    const p1 = mu + (3 * e1 / 2 - 27 * e1 ** 3 / 32) * Math.sin(2 * mu) + (21 * e1 * e1 / 16 - 55 * e1 ** 4 / 32) * Math.sin(4 * mu)
      + (151 * e1 ** 3 / 96) * Math.sin(6 * mu) + (1097 * e1 ** 4 / 512) * Math.sin(8 * mu);
    const s = Math.sin(p1), c = Math.cos(p1), t = Math.tan(p1);
    const N1 = a / Math.sqrt(1 - e2 * s * s), T1 = t * t, C1 = ep2 * c * c, R1 = a * (1 - e2) / Math.pow(1 - e2 * s * s, 1.5);
    const D = (easting - 500000) / (N1 * k0);
    const lat = p1 - (N1 * t / R1) * (D * D / 2 - (5 + 3 * T1 + 10 * C1 - 4 * C1 * C1 - 9 * ep2) * D ** 4 / 24
      + (61 + 90 * T1 + 298 * C1 + 45 * T1 * T1 - 252 * ep2 - 3 * C1 * C1) * D ** 6 / 720);
    const lon = lam0 + (D - (1 + 2 * T1 + C1) * D ** 3 / 6 + (5 - 2 * C1 + 28 * T1 - 3 * C1 * C1 + 8 * ep2 + 24 * T1 * T1) * D ** 5 / 120) / c;
    return { lat: lat / D2R, lon: lon / D2R };
  }
  function areaHa(pts) {
    if (pts.length < 3) return 0;
    const lat0 = pts.reduce((s, p) => s + p.lat, 0) / pts.length * D2R;
    const xy = pts.map(p => [p.lon * 111320 * Math.cos(lat0), p.lat * 110574]);
    let s = 0; for (let i = 0; i < xy.length; i++) { const j = (i + 1) % xy.length; s += xy[i][0] * xy[j][1] - xy[j][0] * xy[i][1]; }
    return Math.round(Math.abs(s) / 2) / 10000;
  }
  function inside(pt, poly) {
    let c = false;
    for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) {
      const p = poly[i], q = poly[j];
      if ((p.lat > pt.lat) !== (q.lat > pt.lat) && pt.lon < (q.lon - p.lon) * (pt.lat - p.lat) / (q.lat - p.lat) + p.lon) c = !c;
    }
    return c;
  }
  const inNepal = (lat, lon) => lat >= 26.2 && lat <= 30.6 && lon >= 79.9 && lon <= 88.3;
  root.GEO = { zoneOf, toUTM, fromUTM, areaHa, inside, inNepal };
  if (typeof module !== 'undefined') module.exports = root.GEO;
})(typeof window !== 'undefined' ? window : globalThis);
