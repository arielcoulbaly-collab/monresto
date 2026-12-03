// Imprimante de cuisine en réseau (ticket thermique ESC/POS, port 9100) : le bon de cuisine sort tout seul
// quand la caisse envoie une commande de plats. Fonctionne avec la plupart des imprimantes 58/80 mm à prise réseau.
const net = require('net');

// sans accents : les petites imprimantes n'ont pas toutes la bonne table de caractères
const ascii = s => String(s ?? '').replace(/[œŒ]/g, m => m === 'œ' ? 'oe' : 'OE').replace(/[æÆ]/g, 'ae').replace(/[’‘]/g, "'").replace(/[«»“”]/g, '"')
  .replace(/[×]/g, 'x').replace(/[–—]/g, '-').replace(/…/g, '...').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^\x20-\x7e\n]/g, '');

// toque de chef (64 x 48 points, monochrome) imprimée comme une image : les emojis ne passent pas sur une imprimante thermique
const TOQUE = Buffer.from('AAAAAAAAAAAAAAAAgAAAAAAAAB/8AAAAAAAAP/4AAAAAAAD//4AAAAAAAf//wAAAAAAD///gAAAAABP//+QAAAAB/////8AAAAf/////8AAAD//////4AAAf//////wAAD///////gAAf///////AAB///////8AAP///////4AA////////gAD///////+AAP///////4AB////////wAD///////+AAP///////4AA////////gAD///////+AAH//z/n//wAAf//P+f//AAA//8/5//4AAB//z/n//AAAD//P+f/4AAAH/8/5//AAAAP/z/n/4AAAA//P+f/gAAAD/8/5/+AAAAP/z/n/4AAAA//P+f/gAAAD/8/5/+AAAAP/z/n/4AAAA//////gAAAAAAAAAAAAAAAAAAAAAAAAD//////4AAAP//////gAAA//////+AAAD//////4AAAP//////gAAA//////+AAAD//////4AAAAAAAAAAAA', 'base64');
const toque = () => Buffer.concat([Buffer.from([0x1d, 0x76, 0x30, 0x00, 8, 0, 48, 0]), TOQUE]);   // GS v 0 : 8 octets de large (64 pts) x 48 lignes

// décembre : petit sapin de Noël (64 x 76 points) en bas du bon. Une imprimante thermique imprime ligne par ligne : il ne peut pas passer
// DERRIÈRE le texte comme à la caisse, il est donc imprimé sous la signature.
const decembre = () => new Date().getMonth() === 11;
const SAPIN = Buffer.from('AAAAAYAAAAAAAAABwAAAAAAAAAPgAAAAAAAAB/AAAAAAAAAP+AAAAAAAAH//AAAAAAAAD/gAAAAAAAAH8AAAAAAAAAPgAAAAAAAAAcAAAAAAAAABgAAAAAAAAAGAAAAAAAAAAcAAAAAAAAADaAAAAAAAAAN+AAAAAAAABj4AAAAAAAAMfwAAAAAAAAw+AAAAAAAAGD4AAAAAAAAwDgAAAAAAAGADAAAAAAAAYAMAAAAAAADAAYAAAAAAAYgAwAAAAAABvgDAAAAAAAM+AGAAAAAABn8AMAAAAAAGPgAwAAAAAAw+ABgAAAAAH////AAAAAA////+AAAAAADAAYAAAAAAAYAAwAAAAAADAABgAAAAAAYAADAAAAAABgAAMAAAAAAMAAAYAAAAABgAgAwAAAAAMAPgBgAAAABgA+ADAAAAAMAH8AGAAAABgAPgAMAAAAMAA+AAYAAABgAAgAAwAAAMAAAAABgAAB///////AAAP//////+AAAADIAAGAAAAAAb4AAMAAAAADPgACYAAAAAZ/AA+wAAAADD4AD5gAAAAYPgAfzAAAADAICA+GAAAA4AA+D4OAAAHCAD4CAcAAAw+AfwAAYAAGD4A+ACAwAAwfwD4A+BgAGA+ACAD4DAAwD4AAAfwGAH////////8B/////////8AAAAGAwCAAAAAAAYDAAAAAAAABgMAAAAAAAAGAwAAAAAAAAYDAAAAAAAABgMAAAAAAAAGAwAAAAAAAAYDAAAAAAAABgMAAAAAAAAH/wAAAAAAAAf/AAAAAAAAAAAAAAAAAAAAAAAAAA=', 'base64');
const sapin = () => Buffer.concat([Buffer.from([0x1d, 0x76, 0x30, 0x00, 8, 0, 76, 0]), SAPIN]);

// frise de Noël (sapin, étoile, boule, flocon) : motif de 112 x 24 points répété sur toute la largeur du papier
const FR = Buffer.from('AAAAAAAAAAAPgAAAAAAAAgAAAAAAAA+AAAAAAAACAAAAAAAAD4AADADAAAcAAABgAAAPgAAOAYAABwAAAGAAAAAAAAcDgAAPgAAAYAAAH8AABwMAAB/AAADwAAB/8AADhwAAH8AAAPAAAP/4AAOGAAA/4AAA8AABj/wAAcwAAH/wAH//4AMH/gAAzAAAf/AAP//AAwf+AAD4AAD/+AAP/wAHB/8AAHgAAf/8AAf+AAeP/wH///4AP+AAA/wAB///Af///AB/8AAD/AAH//8AAHgAAP/4AAf+AAf//wAA3AAA//gAB/4AB///AADMAAH//AAHDgAH//8AAY4AA//+AA4HAAP//gADhwAH//8ACAEAA//+AAMHAA///4AAAAAB//wABwOAAA8AAAAAAAD/+AAGA4AADwAAAAAAAH/wAAwBwAAPAAAAAAAAH8AACACA', 'base64');
const frise = cols => { const N = Math.ceil((cols || 48) * 12 / 8), rows = [];
  for (let r = 0; r < 24; r++) { const row = FR.subarray(r * 14, r * 14 + 14), b = Buffer.alloc(N); for (let i = 0; i < N; i++) b[i] = row[i % 14]; rows.push(b) }
  return Buffer.concat([Buffer.from([0x1d, 0x76, 0x30, 0x00, N & 255, N >> 8, 24, 0]), ...rows]) };

function ticket(o, opt) {
  const W = opt.cols || 48, ESC = '\x1b', GS = '\x1d', out = [];
  const t = s => out.push(Buffer.from(ascii(s), 'latin1')), raw = s => out.push(Buffer.from(s, 'latin1'));
  const line = (c = '-') => t(c.repeat(W) + '\n');
  const wrap = (s, w, ind = '') => { const words = ascii(s).split(' '), L = []; let cur = '';
    for (const x of words) { if ((cur + ' ' + x).trim().length > w) { if (cur) L.push(cur); cur = x } else cur = (cur ? cur + ' ' : '') + x }
    if (cur) L.push(cur); return L.map((l, i) => (i ? ind : '') + l) };
  const big = opt.cols >= 40 ? Math.floor(W / 2) : W;   // largeur en double taille
  raw(ESC + '@'); raw(ESC + 't' + '\x00');
  if (decembre()) { out.push(frise(W)); raw('\n') }   // décembre : frise de Noël en haut du bon
  raw(ESC + 'a\x01'); raw(GS + '!\x11'); t(opt.ajout ? '*** AJOUT ***\n' : 'BON DE CUISINE\n'); raw(GS + '!\x00');
  if (opt.copy) { raw(GS + '!\x11'); raw(ESC + 'E\x01'); t('[ ' + opt.copy + ' ]\n'); raw(ESC + 'E\x00'); raw(GS + '!\x00') }   // exemplaire : CUISINE ou CAISSE
  if (opt.copy === 'CUISINE' && opt.cook) { out.push(toque()); raw('\n'); raw(GS + '!\x11'); raw(ESC + 'E\x01'); for (const s of wrap('Cuisiniere : ' + opt.cook, Math.floor(W / 2))) t(s + '\n'); raw(ESC + 'E\x00'); raw(GS + '!\x00') }   // toque + nom de la cuisiniere
  raw(GS + '!\x33'); t((opt.ajout ? new Date().toTimeString().slice(0, 5) : String(o.created_at || '').slice(11, 16)) + '\n'); raw(GS + '!\x00');   // l'heure en très grand
  t(opt.brand + '\n'); raw(ESC + 'a\x00'); line('=');
  raw(GS + '!\x11'); t(('N° ' + o.id + '  ' + o.table_name).slice(0, big) + '\n'); raw(GS + '!\x00');
  if (o.client) { raw(GS + '!\x01'); t('Client : ' + o.client + '\n'); raw(GS + '!\x00') }
  if (opt.ajout) t('Ajout a la commande de ' + String(o.created_at || '').slice(11, 16) + ' (meme client)\n');
  const sentHM = opt.ajout ? new Date().toTimeString().slice(0, 5) : String(o.kitchen_at || o.created_at || '').slice(11, 16);   // heure d'envoi en cuisine par la caissière
  t('Envoye en cuisine a ' + sentHM + (o.cashier ? ' par ' + o.cashier : '') + '\n');
  if (o.cashier) t('Caisse : ' + o.cashier + '\n');
  if (o.waiter_name) t('Serveur : ' + o.waiter_name + '\n');
  if (o.prepaid) { raw(ESC + 'E\x01'); t('*** DEJA PAYE ***\n'); raw(ESC + 'E\x00') }
  if (opt.reprint) t('(reimpression)\n');
  line();
  // le prix de chaque plat (quantite x prix) est imprime a droite, sur les deux exemplaires ; un accompagnement payant aussi
  const F = n => String(Math.round(n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + ' F';
  const priced = (txt, amt, ind) => { const a = amt === null ? '' : ascii(amt), L = wrap(txt, Math.max(10, W - (a ? a.length + 1 : 0)), ind);
    return L.map((s, i) => i === L.length - 1 && a ? s.padEnd(W - a.length) + a : s) };
  let totPlats = 0;
  for (const l of o.lines.filter(l => l.category === 'plat')) {
    const sides = o.lines.filter(c => c.side_of === l.id); totPlats += (l.qty || 0) * (l.price || 0) + sides.reduce((a, c) => a + (c.qty || 0) * (c.price || 0), 0);
    raw(GS + '!\x01'); raw(ESC + 'E\x01');
    for (const s of priced(l.qty + ' x ' + l.name, (l.price || 0) > 0 ? F(l.qty * l.price) : 'offert', '    ')) t(s + '\n');
    raw(ESC + 'E\x00'); raw(GS + '!\x00');
    for (const c of sides) for (const s of priced('   + ' + c.qty + ' x ' + c.name, (c.price || 0) > 0 ? F(c.qty * c.price) : null, '     ')) t(s + '\n');
    if (+l.prep_min > 0) t('   Preparation : ~' + l.prep_min + ' min\n');
    if (l.note) for (const s of wrap('   ! ' + l.note, W, '     ')) t(s + '\n');
  }
  const prepMax = o.lines.filter(l => l.category === 'plat' && !l.side_of && +l.prep_min > 0).reduce((m, l) => Math.max(m, +l.prep_min), 0);
  if (prepMax && /^\d\d:\d\d$/.test(sentHM)) { const [hh, mm] = sentHM.split(':').map(Number), tt = (hh * 60 + mm + prepMax) % 1440; raw(ESC + 'E\x01'); t('Pret vers ' + String(Math.floor(tt / 60)).padStart(2, '0') + ':' + String(tt % 60).padStart(2, '0') + ' (~' + prepMax + ' min)\n'); raw(ESC + 'E\x00') }
  line();
  raw(GS + '!\x01'); raw(ESC + 'E\x01'); t('TOTAL PLATS'.padEnd(W - F(totPlats).length) + F(totPlats) + '\n'); raw(ESC + 'E\x00'); raw(GS + '!\x00'); line();
  if (o.note) { for (const s of wrap('Note : ' + o.note, W)) t(s + '\n'); line() }
  if (opt.copy !== 'CAISSE') t('\nCuisinier : ____________________\n');
  if (decembre()) { raw(ESC + 'a\x01'); raw('\n'); out.push(frise(W)); raw('\n'); raw(GS + '!\x11'); raw(ESC + 'E\x01'); t('JOYEUX MOIS\n'); t('DE DECEMBRE !\n'); raw(ESC + 'E\x00'); raw(GS + '!\x00'); raw('\n'); out.push(frise(W)); raw('\n'); out.push(sapin()); raw(ESC + 'a\x00') }   // décembre : message + frises + sapin
  raw('\n\n\n\n'); raw(GS + 'V\x42\x00');   // avance + coupe (ignoré si l'imprimante n'a pas de massicot)
  return Buffer.concat(out);
}

// envoi brut sur le port 9100 ; résout {ok:true} ou {ok:false,error}
function send(ip, port, buf, timeout = 5000) {
  return new Promise(res => {
    let done = false; const end = r => { if (!done) { done = true; try { s.destroy() } catch (e) { } res(r) } };
    const s = net.createConnection({ host: ip, port: port || 9100 });
    s.setTimeout(timeout, () => end({ ok: false, error: "L'imprimante ne répond pas (" + ip + ')' }));
    s.on('error', e => end({ ok: false, error: e.code === 'ECONNREFUSED' ? "Connexion refusée par l'imprimante (" + ip + ':' + (port || 9100) + ')' : e.code === 'EHOSTUNREACH' || e.code === 'ENETUNREACH' ? 'Imprimante introuvable sur le réseau (' + ip + ')' : 'Erreur imprimante : ' + (e.code || e.message) }));
    s.on('connect', () => s.end(buf, () => setTimeout(() => end({ ok: true }), 150)));
  });
}

// alerte d'attente imprimée en cuisine : « AWA ! LA TABLE 3 ATTEND SON ALLOCO POULET DEPUIS 10 MIN »
function alert(a, opt) {
  const W = opt.cols || 48, ESC = '\x1b', GS = '\x1d', out = [], t = s => out.push(Buffer.from(ascii(s), 'latin1')), raw = s => out.push(Buffer.from(s, 'latin1'));
  const wrap = (s, w) => { const L = []; let cur = ''; for (const x of ascii(s).split(' ')) { if ((cur + ' ' + x).trim().length > w) { if (cur) L.push(cur); cur = x } else cur = (cur ? cur + ' ' : '') + x } if (cur) L.push(cur); return L };
  const big = Math.floor(W / 2), dish = (a.dishes || []).map(d => (d.qty > 1 ? 'ses ' + d.qty + ' ' : 'son ') + d.name).join(' et ') || 'son repas';
  raw(ESC + '@'); raw(ESC + 'a\x01'); raw(GS + '!\x11'); t('!!! ALERTE !!!\n'); raw(GS + '!\x00'); t('='.repeat(W) + '\n');
  raw(GS + '!\x11'); for (const l of wrap((a.cook || 'Cuisine').toUpperCase() + ' !', big)) t(l + '\n');
  for (const l of wrap('LA ' + String(a.table).toUpperCase() + ' ATTEND ' + dish.toUpperCase(), big)) t(l + '\n'); raw(GS + '!\x00');
  t('\ndepuis\n'); raw(GS + '!\x33'); t(a.min + ' min\n'); raw(GS + '!\x00');
  t('Commande N ' + a.id + '   ' + new Date().toTimeString().slice(0, 5) + '\n'); t('='.repeat(W) + '\n'); raw('\n\n\n\n'); raw(GS + 'V\x42\x00');
  return Buffer.concat(out);
}

// note pour la cuisine : plat annulé (le client a changé d'avis) ou commande changée de table
function note(n, opt) {
  const W = opt.cols || 48, ESC = '\x1b', GS = '\x1d', out = [], t = s => out.push(Buffer.from(ascii(s), 'latin1')), raw = s => out.push(Buffer.from(s, 'latin1'));
  const ann = n.kind === 'annul';
  raw(ESC + '@'); raw(ESC + 'a\x01'); raw(GS + '!\x11'); t((ann ? '*** ANNULATION ***' : '*** CHANGEMENT DE TABLE ***') + '\n'); raw(GS + '!\x00');
  raw(GS + '!\x33'); t(new Date().toTimeString().slice(0, 5) + '\n'); raw(GS + '!\x00'); raw(ESC + 'a\x00'); t('='.repeat(W) + '\n');
  raw(GS + '!\x11'); t(('N° ' + n.id + '  ' + (ann ? n.table : n.table)).slice(0, Math.floor(W / 2)) + '\n'); raw(GS + '!\x00');
  if (!ann) { raw(ESC + 'E\x01'); t('Avant : ' + n.from + '\nMaintenant : ' + n.table + '\n'); raw(ESC + 'E\x00') }
  if (n.client) t('Client : ' + n.client + '\n');
  t('-'.repeat(W) + '\n');
  if (ann) { raw(ESC + 'E\x01'); t('NE PAS PREPARER :\n'); raw(ESC + 'E\x00') } else t('Plats a servir a la nouvelle table :\n');
  for (const l of n.lines || []) { raw(GS + '!\x01'); t((ann ? 'X ' : '') + l.qty + ' x ' + l.name + '\n'); raw(GS + '!\x00'); for (const x of l.subs || []) t('   + ' + x + '\n') }
  if (ann && n.reason) t('Motif : ' + n.reason + '\n');
  t('='.repeat(W) + '\n'); raw('\n\n\n\n'); raw(GS + 'V\x42\x00');
  return Buffer.concat(out);
}
const testTicket = opt => { const o = { id: 0, table_name: 'TEST', created_at: new Date().toLocaleString('sv'), cashier: 'MonResto+', lines: [{ id: 1, qty: 2, name: 'Garba (exemple)', category: 'plat', price: 2500 }, { id: 2, qty: 1, name: 'Attieke', category: 'accomp', side_of: 1 }] }; return ticket(o, { ...opt, copy: 'CUISINE', cook: opt.cook || 'Awa (test)' }) };

// rapport de vente d'une caissière (imprimante de la caisse) : données de cashierData() du serveur
function report(r, opt) {
  const W = opt.cols || 48, ESC = '\x1b', GS = '\x1d', out = [];
  const t = s => out.push(Buffer.from(ascii(s), 'latin1')), raw = s => out.push(Buffer.from(s, 'latin1'));
  const F = n => String(Math.round(n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + ' F';
  const line = (c = '-') => t(c.repeat(W) + '\n');
  const row = (l, rt) => { l = ascii(l); rt = ascii(rt); const room = Math.max(1, W - rt.length - 1); t(l.slice(0, room).padEnd(room) + ' ' + rt + '\n') };
  const dd = x => String(x).slice(8, 10) + '/' + String(x).slice(5, 7) + ' ' + String(x).slice(11, 16);
  const ML = { wave: 'Wave', om: 'Orange Money', cash: 'Especes' };
  const sum = f => (r.pays || []).filter(f).reduce((a, x) => a + x.amount, 0);
  raw(ESC + '@'); raw(ESC + 't' + '\x00'); raw(ESC + 'a\x01');
  raw(GS + '!\x11'); t(String(opt.brand || '') + '\n'); raw(GS + '!\x00');
  raw(ESC + 'E\x01'); t('RAPPORT DE VENTE\n'); raw(ESC + 'E\x00');
  t('Caissiere : ' + r.cashier + '\n'); t('Du ' + dd(r.from) + ' au ' + dd(r.to) + '\n'); raw(ESC + 'a\x00'); line('=');
  raw(GS + '!\x01'); row('TOTAL ENCAISSE', F(r.total)); raw(GS + '!\x00'); line();
  const modes = [...new Set(['wave', 'om', 'cash', ...(r.pays || []).map(x => x.mode)])].filter(k => (r.pays || []).some(x => x.mode === k));
  for (const k of modes) row(ML[k] || k, F(sum(x => x.mode === k)));
  line();
  const nz = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim(), isTir = x => +x.tirs > 0 || nz(x.subcat) === 'tir' || nz(x.subcat) === 'tirs', isVin = x => /^(vin|champagne)/.test(nz(x.subcat));
  const fam = x => x.category === 'plat' || x.category === 'accomp' ? 'Plats' : x.category === 'boisson' ? (isTir(x) ? 'Tirs' : isVin(x) ? 'Vins' : 'Boissons') : x.category === 'glace' ? 'Glaces' : 'Autres', G = { Plats: {}, Boissons: {}, Tirs: {}, Vins: {}, Glaces: {}, Autres: {} };
  for (const x of r.items || []) { const g = G[fam(x)], k = String(x.name).toLowerCase(); g[k] = g[k] || { name: x.name, qty: 0, ca: 0 }; g[k].qty += x.qty; g[k].ca += x.ca }
  const np = Object.values(G.Plats).reduce((a, x) => a + x.qty, 0);
  row('Commandes', String(r.n || 0)); row('Plats vendus', String(np));
  if (r.swap && r.swap.c) row('Monnaie rendue par Wave', F(r.swap.c));
  for (const [label, g] of Object.entries(G)) { const L = Object.values(g).sort((a, b) => b.qty - a.qty || b.ca - a.ca); if (!L.length) continue;
    line('='); raw(ESC + 'E\x01'); t(label.toUpperCase() + '\n'); raw(ESC + 'E\x00'); for (const x of L) row(x.qty + ' x ' + x.name, F(x.ca)) }
  const sa = r.stockAfter || { products: [], ingredients: [] }, un = x => x.unit && x.unit !== 'unite' && x.unit !== 'unité' ? ' ' + x.unit : '';
  if (sa.products.length) { line('='); raw(ESC + 'E\x01'); t('STOCK RESTANT - PRODUITS\n'); raw(ESC + 'E\x00'); t('(vendu / reste)\n'); for (const x of sa.products) row(x.name, x.sold + ' / ' + x.left) }
  if (sa.ingredients.length) { line('='); raw(ESC + 'E\x01'); t('STOCK RESTANT - INGREDIENTS\n'); raw(ESC + 'E\x00'); t('(consomme / reste)\n'); for (const x of sa.ingredients) row(x.name, x.used + un(x) + ' / ' + x.left + un(x)) }
  const ed = r.edits || [], sk = r.stkActs || [];
  if (ed.length || sk.length) { line('='); raw(ESC + 'E\x01'); t('ACTIONS A VERIFIER\n'); raw(ESC + 'E\x00');
    for (const x of ed) row(dd(x.at) + ' cde ' + x.id, String(x.who || '')); for (const x of ed) t('  ' + String(x.detail || '').slice(0, W - 2) + '\n');
    for (const x of sk) row(dd(x.at) + ' ' + x.reason + ' ' + x.name, String(x.qty) + ' (' + (x.who || '') + ')') }
  const cr = r.credits || {};
  if ((cr.given || []).length || (cr.repaid || []).length || (cr.open || []).length) { line('='); raw(ESC + 'E\x01'); t('CREDITS\n'); raw(ESC + 'E\x00');
    row('Accordes (' + cr.given.length + ')', F(cr.givenTotal)); row('Rembourses (' + cr.repaid.length + ')', F(cr.repaidTotal)); raw(ESC + 'E\x01'); row('Reste a recouvrer (' + cr.open.length + ')', F(cr.openTotal)); raw(ESC + 'E\x00');
    for (const x of cr.open) row(dd(x.at).slice(0, 5) + ' ' + (x.client || ''), F(x.v)) }
  const tps = r.tips || [];
  if (tps.length) { line('='); raw(ESC + 'E\x01'); t('POURBOIRES DES SERVEUSES (hors ventes)\n'); raw(ESC + 'E\x00');
    for (const x of tps) row(x.name + ' (' + x.n + ')', F(x.total)); row('Especes a remettre', F(tps.reduce((a, x) => a + x.cash, 0))) }
  line('=');
  t('Imprime le ' + new Date().toLocaleDateString('fr-FR') + ' a ' + new Date().toTimeString().slice(0, 5) + '\n');
  t('\nCaissiere : ____________  Responsable : ________\n');
  raw('\n\n\n\n'); raw(GS + 'V\x42\x00');
  return Buffer.concat(out);
}
const testReport = opt => report({ cashier: 'MonResto+ (test)', from: new Date().toLocaleDateString('sv') + ' 08:00:00', to: new Date().toLocaleDateString('sv') + ' 23:59:59', total: 45500, n: 3,
  pays: [{ mode: 'cash', amount: 25500 }, { mode: 'wave', amount: 20000 }], items: [{ name: 'Garba (exemple)', category: 'plat', qty: 5, ca: 25000 }, { name: 'Jus (exemple)', category: 'boisson', qty: 4, ca: 20500 }], swap: { c: 0, f: 0 }, credits: { given: [], repaid: [], open: [] }, tips: [] }, opt);

module.exports = { ticket, send, testTicket, ascii, alert, note, report, testReport };
