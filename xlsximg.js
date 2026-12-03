// Photos contenues dans un fichier Excel (.xlsx) : images posées sur une cellule (Insertion > Image)
// et images « placées dans la cellule » (Excel 365). Renvoie { ligne0: {col, mime, data} } pour la 1re feuille.
const P = require('path').posix;
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp', gif: 'image/gif', bmp: 'image/bmp' };
const colNum = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
const attr = (tag, n) => (new RegExp('\\b' + n + '="([^"]*)"').exec(tag) || [])[1];

module.exports = function xlsxImages(XLSX, buf) {
  let cfb; try { cfb = XLSX.CFB.read(buf, { type: 'buffer' }) } catch (e) { return {} }
  const F = {}; cfb.FullPaths.forEach((p, i) => { const f = cfb.FileIndex[i]; if (f && f.type === 2 && f.content) F[p.replace(/^Root Entry\//, '')] = Buffer.from(f.content) });
  const txt = p => F[p] ? F[p].toString('utf8') : '';
  const rels = p => { const r = {}, x = txt(P.join(P.dirname(p), '_rels', P.basename(p) + '.rels'));
    for (const m of x.matchAll(/<Relationship\b[^>]*>/g)) { const t = attr(m[0], 'Target') || ''; r[attr(m[0], 'Id')] = { type: attr(m[0], 'Type') || '', path: t.startsWith('/') ? t.slice(1) : P.normalize(P.join(P.dirname(p), t)) } }
    return r };
  const img = p => { const ext = (P.extname(p).slice(1) || '').toLowerCase(); return F[p] && MIME[ext] ? { mime: MIME[ext], data: F[p].toString('base64') } : null };
  const wb = 'xl/workbook.xml', first = /<sheet\b[^>]*>/.exec(txt(wb)); if (!first) return {};
  const sheet = rels(wb)[attr(first[0], 'r:id')]?.path; if (!sheet || !F[sheet]) return {};
  const out = {}, put = (row, col, im) => { if (im && !(row in out)) out[row] = { col, ...im } };
  // 1. images posées sur la feuille (ancrées à une cellule)
  for (const r of Object.values(rels(sheet))) {
    if (!/\/drawing$/.test(r.type) || !F[r.path]) continue;
    const dr = rels(r.path), x = txt(r.path);
    for (const m of x.matchAll(/<(?:xdr:)?(twoCellAnchor|oneCellAnchor)\b[\s\S]*?<\/(?:xdr:)?\1>/g)) {
      const a = m[0], fr = /<(?:xdr:)?from>([\s\S]*?)<\/(?:xdr:)?from>/.exec(a); if (!fr) continue;
      const row = +(/<(?:xdr:)?row>(\d+)</.exec(fr[1]) || [])[1], col = +(/<(?:xdr:)?col>(\d+)</.exec(fr[1]) || [])[1];
      const emb = /<a:blip\b[^>]*r:embed="([^"]+)"/.exec(a); if (!emb || isNaN(row)) continue;
      // une image posée à cheval sur deux lignes est rattachée à la ligne où se trouve son centre
      const to = /<(?:xdr:)?to>([\s\S]*?)<\/(?:xdr:)?to>/.exec(a), toRow = to ? +(/<(?:xdr:)?row>(\d+)</.exec(to[1]) || [])[1] : row;
      const rowOff = +(/<(?:xdr:)?rowOff>(\d+)</.exec(fr[1]) || [0, 0])[1];
      const r0 = toRow > row && rowOff > 120000 ? row + 1 : row;
      put(r0, col, img(dr[emb[1]]?.path || ''));
    }
  }
  // 2. images placées dans la cellule (Excel 365 : xl/richData)
  const rv = txt('xl/richData/rdrichvalue.xml');
  if (rv) {
    const struct = [...txt('xl/richData/rdrichvaluestructure.xml').matchAll(/<s\b[^>]*>([\s\S]*?)<\/s>/g)].map(s => [...s[1].matchAll(/<k\b[^>]*n="([^"]+)"/g)].map(k => k[1]));
    const vals = [...rv.matchAll(/<rv\b([^>]*)>([\s\S]*?)<\/rv>/g)].map(m => ({ s: +(attr(m[1], 's') || 0), v: [...m[2].matchAll(/<v\b[^>]*>([^<]*)<\/v>/g)].map(v => v[1]) }));
    const relIds = [...txt('xl/richData/richValueRel.xml').matchAll(/<rel\b[^>]*r:id="([^"]+)"/g)].map(m => m[1]), rr = rels('xl/richData/richValueRel.xml');
    const md = txt('xl/metadata.xml'), fut = [...(/<futureMetadata\b[^>]*name="XLRICHVALUE"[^>]*>([\s\S]*?)<\/futureMetadata>/.exec(md) || [, ''])[1].matchAll(/<xlrd:rvb\b[^>]*i="(\d+)"/g)].map(m => +m[1]);
    const vmd = [...(/<valueMetadata\b[^>]*>([\s\S]*?)<\/valueMetadata>/.exec(md) || [, ''])[1].matchAll(/<bk>[\s\S]*?<rc\b[^>]*v="(\d+)"[\s\S]*?<\/bk>/g)].map(m => +m[1]);
    for (const m of txt(sheet).matchAll(/<c\b[^>]*\br="([A-Z]+)(\d+)"[^>]*\bvm="(\d+)"[^>]*>/g)) {
      const vm = +m[3] - 1, rvi = vmd.length ? fut[vmd[vm]] ?? vm : vm, val = vals[rvi]; if (!val) continue;
      const keys = struct[val.s] || [], k = keys.indexOf('_rvRel:LocalImageIdentifier'), li = +val.v[k >= 0 ? k : 0];
      put(+m[2] - 1, colNum(m[1]), img(rr[relIds[li]]?.path || ''));
    }
  }
  return out;
};
