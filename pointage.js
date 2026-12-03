// ===== Pointage du personnel : code personnel sur une borne, ou empreinte / visage sur le téléphone de chacun (WebAuthn) =====
// Module indépendant du module Employés. Branché dans server.js par : require('./pointage')({app,db,auth,H,setting,setSetting,brand,XLSX,crypto,bcrypt,ck,hashTok,today})
module.exports = function (ctx) {
  const { app, db, auth, H, brand, XLSX, crypto, bcrypt, ck, hashTok } = ctx;
  db.exec(`CREATE TABLE IF NOT EXISTS clock_staff(id INTEGER PRIMARY KEY,name TEXT NOT NULL,job TEXT,pin_hash TEXT,active INTEGER DEFAULT 1,deleted INTEGER DEFAULT 0,created_at TEXT DEFAULT(datetime('now','localtime')));
  CREATE TABLE IF NOT EXISTS clock_events(id INTEGER PRIMARY KEY,staff_id INTEGER,kind TEXT,at TEXT,method TEXT,note TEXT,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
  CREATE TABLE IF NOT EXISTS clock_creds(id INTEGER PRIMARY KEY,staff_id INTEGER,cred_id TEXT UNIQUE,jwk TEXT,alg INTEGER,sign_count INTEGER DEFAULT 0,label TEXT,created_at TEXT DEFAULT(datetime('now','localtime')),last_used TEXT);
  CREATE TABLE IF NOT EXISTS clock_kiosks(token TEXT PRIMARY KEY,label TEXT,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
  CREATE TABLE IF NOT EXISTS clock_invites(token TEXT PRIMARY KEY,staff_id INTEGER,expires_at TEXT);
  CREATE INDEX IF NOT EXISTS ix_clock_ev ON clock_events(staff_id,at);`);

  const now = () => db.prepare("SELECT datetime('now','localtime') t").get().t;
  const err = (m, st = 400) => { const e = new Error(m); e.status = st; return e };
  const staffOf = id => { const s = db.prepare('SELECT * FROM clock_staff WHERE id=? AND deleted=0').get(+id); if (!s) throw err('Personne introuvable'); return s };
  const isKiosk = q => { const t = ck(q).mr_kiosk; return !!(t && db.prepare('SELECT 1 FROM clock_kiosks WHERE token=?').get(hashTok(t))) };
  const lastToday = sid => db.prepare("SELECT kind,at FROM clock_events WHERE staff_id=? AND date(at)=date(?) ORDER BY at DESC,id DESC LIMIT 1").get(sid, now());
  function record(sid, method, userId, note, at) {   // arrivée si pas encore arrivé aujourd'hui (ou déjà reparti), départ sinon
    const t = at || now(), last = db.prepare("SELECT kind,at FROM clock_events WHERE staff_id=? AND date(at)=date(?) AND at<=? ORDER BY at DESC,id DESC LIMIT 1").get(sid, t, t);
    const kind = last && last.kind === 'in' ? 'out' : 'in';
    if (!at && last && (Date.parse(t.replace(' ', 'T')) - Date.parse(last.at.replace(' ', 'T'))) < 60000) throw err('Pointage déjà enregistré il y a moins d\'une minute');
    db.prepare('INSERT INTO clock_events(staff_id,kind,at,method,note,user_id) VALUES(?,?,?,?,?,?)').run(sid, kind, t, method, note || null, userId || null);
    return { kind, at: t }
  }
  // ---------- blocage après plusieurs codes faux ----------
  const FAILS = new Map();
  const locked = sid => { const f = FAILS.get(sid); return f && f.until > Date.now() ? Math.ceil((f.until - Date.now()) / 60000) : 0 };
  const fail = sid => { const f = FAILS.get(sid) || { n: 0, until: 0 }; f.n++; if (f.n >= 5) { f.until = Date.now() + 5 * 60000; f.n = 0 } FAILS.set(sid, f) };

  // ---------- borne de pointage (appareil partagé, code personnel) ----------
  app.get('/api/clock/status', (q, s) => {
    const kiosk = isKiosk(q), b = brand();
    s.json({ kiosk, brand: b.name, hasLogo: b.hasLogo, v: b.v, now: now(),
      staff: kiosk ? db.prepare('SELECT id,name,job FROM clock_staff WHERE active=1 AND deleted=0 ORDER BY name').all().map(x => ({ ...x, last: lastToday(x.id) || null })) : [] })
  });
  app.post('/api/clock/pin', (q, s) => {
    try {
      if (!isKiosk(q)) throw err("Cet appareil n'est pas une borne de pointage. Le gérant doit l'activer (menu Pointage).", 403);
      const st = staffOf(q.body.staff_id); if (!st.active) throw err('Ce compte de pointage est désactivé');
      const m = locked(st.id); if (m) throw err(`Trop d'essais : réessayez dans ${m} minute(s) ou demandez au gérant`, 429);
      if (!st.pin_hash || !bcrypt.compareSync(String(q.body.pin || ''), st.pin_hash)) { fail(st.id); throw err('Code incorrect', 401) }
      FAILS.delete(st.id);
      const r = record(st.id, 'code'); s.json({ ok: 1, name: st.name, ...r })
    } catch (e) { s.status(e.status || 400).json({ error: e.message }) }
  });

  // ---------- empreinte / visage (WebAuthn) ----------
  const b64u = b => Buffer.from(b).toString('base64url'), fromB64u = t => Buffer.from(String(t || ''), 'base64url');
  function cbor(buf) {   // décodeur CBOR minimal (suffisant pour WebAuthn)
    let i = 0;
    const len = ai => { if (ai < 24) return ai; if (ai === 24) return buf[i++]; if (ai === 25) { const v = buf.readUInt16BE(i); i += 2; return v } if (ai === 26) { const v = buf.readUInt32BE(i); i += 4; return v } if (ai === 27) { const v = Number(buf.readBigUInt64BE(i)); i += 8; return v } throw err('CBOR invalide') };
    const item = () => {
      const b = buf[i++], mt = b >> 5, ai = b & 31;
      if (mt === 0) return len(ai);
      if (mt === 1) return -1 - len(ai);
      if (mt === 2) { const n = len(ai), v = buf.subarray(i, i + n); i += n; return v }
      if (mt === 3) { const n = len(ai), v = buf.subarray(i, i + n).toString('utf8'); i += n; return v }
      if (mt === 4) { const n = len(ai), a = []; for (let k = 0; k < n; k++) a.push(item()); return a }
      if (mt === 5) { const n = len(ai), m = new Map(); for (let k = 0; k < n; k++) { const key = item(); m.set(key, item()) } return m }
      if (mt === 7) { if (ai === 20) return false; if (ai === 21) return true; if (ai === 22) return null; }
      throw err('CBOR non pris en charge')
    };
    const v = item(); return { v, end: i }
  }
  const coseToJwk = m => {
    const kty = m.get(1), alg = m.get(3);
    if (kty === 2 && m.get(-1) === 1) return { alg: alg || -7, jwk: { kty: 'EC', crv: 'P-256', x: b64u(m.get(-2)), y: b64u(m.get(-3)) } };
    if (kty === 3) return { alg: alg || -257, jwk: { kty: 'RSA', n: b64u(m.get(-1)), e: b64u(m.get(-2)) } };
    throw err('Type de clé non pris en charge par cet appareil')
  };
  const rpOf = q => String(q.headers['x-forwarded-host'] || q.headers.host || '').split(',')[0].trim().replace(/:\d+$/, '');
  const originOk = (q, o) => { try { const u = new URL(o); return u.hostname === rpOf(q) && (u.protocol === 'https:' || u.hostname === 'localhost' || u.hostname === '127.0.0.1') } catch (e) { return false } };
  const CH = new Map(), newCh = data => { const c = b64u(crypto.randomBytes(32)); CH.set(c, { ...data, exp: Date.now() + 5 * 60000 }); for (const [k, x] of CH) if (x.exp < Date.now()) CH.delete(k); return c };
  const takeCh = c => { const x = CH.get(c); CH.delete(c); if (!x || x.exp < Date.now()) throw err('Délai dépassé : recommencez'); return x };
  const clientData = (q, raw, type) => { const cd = JSON.parse(fromB64u(raw).toString('utf8')); if (cd.type !== type) throw err('Réponse invalide'); if (!originOk(q, cd.origin)) throw err("Adresse non autorisée : l'empreinte demande l'application en HTTPS"); return cd };
  const authData = (q, ad) => {
    if (!ad.subarray(0, 32).equals(crypto.createHash('sha256').update(rpOf(q)).digest())) throw err('Appareil enregistré pour une autre adresse');
    const flags = ad[32]; if (!(flags & 1)) throw err('Présence non confirmée'); if (!(flags & 4)) throw err("L'empreinte ou le visage n'a pas été vérifié");
    return { flags, count: ad.readUInt32BE(33) }
  };
  const inviteOf = t => { const x = db.prepare("SELECT * FROM clock_invites WHERE token=? AND expires_at>datetime('now','localtime')").get(hashTok(String(t || ''))); if (!x) throw err("Lien d'inscription invalide ou expiré : demandez un nouveau lien au gérant", 403); return x };

  app.post('/api/clock/webauthn/reg-options', (q, s) => {
    try { const inv = inviteOf(q.body.invite), st = staffOf(inv.staff_id), challenge = newCh({ type: 'reg', staff: st.id, invite: q.body.invite });
      s.json({ name: st.name, publicKey: { challenge, rp: { name: brand().name, id: rpOf(q) }, user: { id: b64u(Buffer.from('staff-' + st.id)), name: st.name, displayName: st.name },
        pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }], timeout: 120000, attestation: 'none',
        authenticatorSelection: { residentKey: 'required', requireResidentKey: true, userVerification: 'required' },
        excludeCredentials: db.prepare('SELECT cred_id FROM clock_creds WHERE staff_id=?').all(st.id).map(c => ({ type: 'public-key', id: c.cred_id })) } })
    } catch (e) { s.status(e.status || 400).json({ error: e.message }) }
  });
  app.post('/api/clock/webauthn/register', (q, s) => {
    try { const c = q.body.credential || {}, r = c.response || {}, cd = clientData(q, r.clientDataJSON, 'webauthn.create'), ch = takeCh(cd.challenge);
      if (ch.type !== 'reg' || ch.invite !== q.body.invite) throw err('Réponse invalide'); const inv = inviteOf(q.body.invite); if (inv.staff_id !== ch.staff) throw err('Réponse invalide');
      const att = cbor(fromB64u(r.attestationObject)).v, ad = att.get('authData'); authData(q, ad);
      if (!(ad[32] & 0x40)) throw err('Clé absente de la réponse');
      const idLen = ad.readUInt16BE(53), credId = ad.subarray(55, 55 + idLen), key = coseToJwk(cbor(ad.subarray(55 + idLen)).v);
      if (b64u(credId) !== c.id) throw err('Identifiant de clé incohérent');
      db.prepare('INSERT INTO clock_creds(staff_id,cred_id,jwk,alg,sign_count,label) VALUES(?,?,?,?,?,?)').run(ch.staff, c.id, JSON.stringify(key.jwk), key.alg, ad.readUInt32BE(33), String(q.body.label || '').slice(0, 60) || null);
      db.prepare('DELETE FROM clock_invites WHERE token=?').run(hashTok(String(q.body.invite)));
      s.json({ ok: 1, name: staffOf(ch.staff).name })
    } catch (e) { s.status(e.status || 400).json({ error: e.message }) }
  });
  app.post('/api/clock/webauthn/auth-options', (q, s) => s.json({ publicKey: { challenge: newCh({ type: 'auth' }), rpId: rpOf(q), timeout: 60000, userVerification: 'required', allowCredentials: [] } }));
  app.post('/api/clock/webauthn/clock', (q, s) => {
    try { const c = q.body.credential || {}, r = c.response || {}, cd = clientData(q, r.clientDataJSON, 'webauthn.get'), ch = takeCh(cd.challenge); if (ch.type !== 'auth') throw err('Réponse invalide');
      const cr = db.prepare('SELECT * FROM clock_creds WHERE cred_id=?').get(String(c.id || '')); if (!cr) throw err("Empreinte inconnue : inscrivez d'abord ce téléphone avec le lien du gérant", 401);
      const st = staffOf(cr.staff_id); if (!st.active) throw err('Ce compte de pointage est désactivé');
      const ad = fromB64u(r.authenticatorData), { count } = authData(q, ad), data = Buffer.concat([ad, crypto.createHash('sha256').update(fromB64u(r.clientDataJSON)).digest()]);
      const key = crypto.createPublicKey({ key: JSON.parse(cr.jwk), format: 'jwk' });
      const ok = cr.alg === -257 ? crypto.verify('sha256', data, { key, padding: crypto.constants.RSA_PKCS1_PADDING }, fromB64u(r.signature)) : crypto.verify('sha256', data, key, fromB64u(r.signature));
      if (!ok) throw err('Signature invalide', 401);
      if (cr.sign_count > 0 && count > 0 && count <= cr.sign_count) throw err('Clé suspecte (compteur incohérent) : prévenez le gérant', 401);
      db.prepare("UPDATE clock_creds SET sign_count=?,last_used=datetime('now','localtime') WHERE id=?").run(count, cr.id);
      const res = record(st.id, 'empreinte'); s.json({ ok: 1, name: st.name, ...res })
    } catch (e) { s.status(e.status || 400).json({ error: e.message }) }
  });

  // ---------- gestion par le gérant ----------
  const admin = auth('admin');
  const pinOk = p => /^\d{4,6}$/.test(String(p || ''));
  app.get('/api/clock/admin', admin, (q, s) => s.json({
    kiosk: isKiosk(q), https: q.secure || q.headers['x-forwarded-proto'] === 'https', host: q.headers.host,
    lan: (() => { try { const port = String(q.headers.host || '').split(':')[1]; return Object.values(require('os').networkInterfaces()).flat().filter(i => i && i.family === 'IPv4' && !i.internal).map(i => `http://${i.address}${port ? ':' + port : ''}/pointage`) } catch (e) { return [] } })(),
    staff: db.prepare('SELECT s.id,s.name,s.job,s.active,(s.pin_hash IS NOT NULL) has_pin,(SELECT COUNT(*) FROM clock_creds c WHERE c.staff_id=s.id) creds FROM clock_staff s WHERE s.deleted=0 ORDER BY s.active DESC,s.name').all().map(x => ({ ...x, last: lastToday(x.id) || null })),
    today: db.prepare("SELECT e.id,e.kind,e.at,e.method,e.note,s.name FROM clock_events e JOIN clock_staff s ON s.id=e.staff_id WHERE date(e.at)=date(?) ORDER BY e.at DESC").all(now())
  }));
  app.post('/api/clock/staff', admin, H(q => { const name = String(q.body.name || '').trim().replace(/\s+/g, ' ').slice(0, 50); if (name.length < 2) throw err('Indiquez le nom');
    if (!pinOk(q.body.pin)) throw err('Le code doit faire 4 à 6 chiffres');
    if (db.prepare('SELECT 1 FROM clock_staff WHERE lower(name)=lower(?) AND deleted=0').get(name)) throw err('Cette personne existe déjà');
    return { id: db.prepare('INSERT INTO clock_staff(name,job,pin_hash) VALUES(?,?,?)').run(name, String(q.body.job || '').trim().slice(0, 40) || null, bcrypt.hashSync(String(q.body.pin), 8)).lastInsertRowid } }));
  app.put('/api/clock/staff/:id', admin, H(q => { const st = staffOf(q.params.id), b = q.body;
    if (b.active !== undefined) db.prepare('UPDATE clock_staff SET active=? WHERE id=?').run(b.active ? 1 : 0, st.id);
    if (b.name !== undefined) { const name = String(b.name).trim().replace(/\s+/g, ' ').slice(0, 50); if (name.length < 2) throw err('Indiquez le nom');
      if (db.prepare('SELECT 1 FROM clock_staff WHERE lower(name)=lower(?) AND deleted=0 AND id<>?').get(name, st.id)) throw err('Ce nom existe déjà');
      db.prepare('UPDATE clock_staff SET name=?,job=? WHERE id=?').run(name, String(b.job || '').trim().slice(0, 40) || null, st.id) }
    if (b.pin !== undefined && b.pin !== '') { if (!pinOk(b.pin)) throw err('Le code doit faire 4 à 6 chiffres'); db.prepare('UPDATE clock_staff SET pin_hash=? WHERE id=?').run(bcrypt.hashSync(String(b.pin), 8), st.id); FAILS.delete(st.id) }
    if (b.forget_devices) db.prepare('DELETE FROM clock_creds WHERE staff_id=?').run(st.id) }));
  app.delete('/api/clock/staff/:id', admin, H(q => { const st = staffOf(q.params.id); db.prepare('UPDATE clock_staff SET deleted=1,active=0 WHERE id=?').run(st.id); db.prepare('DELETE FROM clock_creds WHERE staff_id=?').run(st.id) }));   // l'historique des présences est gardé
  app.post('/api/clock/staff/:id/invite', admin, H(q => { const st = staffOf(q.params.id), t = crypto.randomBytes(18).toString('base64url');
    db.prepare("INSERT INTO clock_invites(token,staff_id,expires_at) VALUES(?,?,datetime('now','localtime','+2 days'))").run(hashTok(t), st.id); return { token: t, name: st.name } }));
  app.post('/api/clock/kiosk', admin, (q, s) => { const on = q.body.on !== false;
    const old = ck(q).mr_kiosk; if (old) db.prepare('DELETE FROM clock_kiosks WHERE token=?').run(hashTok(old));
    if (!on) { s.setHeader('Set-Cookie', 'mr_kiosk=; Path=/; Max-Age=0; SameSite=Lax'); return s.json({ ok: 1 }) }
    const t = crypto.randomBytes(24).toString('base64url'); db.prepare('INSERT INTO clock_kiosks(token,label,user_id) VALUES(?,?,?)').run(hashTok(t), String(q.body.label || 'Borne').slice(0, 40), q.user.id);
    s.setHeader('Set-Cookie', `mr_kiosk=${t}; HttpOnly; Path=/; SameSite=Lax; Max-Age=${5 * 365 * 86400}${q.secure || q.headers['x-forwarded-proto'] === 'https' ? '; Secure' : ''}`); s.json({ ok: 1 }) });
  app.post('/api/clock/events', admin, H(q => { const st = staffOf(q.body.staff_id), at = String(q.body.at || '').replace('T', ' ');
    if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(at)) throw err('Date et heure invalides'); if (!['in', 'out'].includes(q.body.kind)) throw err('Choisissez arrivée ou départ');
    db.prepare('INSERT INTO clock_events(staff_id,kind,at,method,note,user_id) VALUES(?,?,?,?,?,?)').run(st.id, q.body.kind, at + ':00', 'gérant', String(q.body.note || 'Correction du gérant').slice(0, 120), q.user.id) }));
  app.delete('/api/clock/events/:id', admin, H(q => { db.prepare('DELETE FROM clock_events WHERE id=?').run(+q.params.id) }));

  // ---------- liste des présences du mois ----------
  function report(month) {
    if (!/^\d{4}-\d{2}$/.test(month || '')) throw err('Mois invalide');
    const [y, m] = month.split('-').map(Number), nd = new Date(y, m, 0).getDate(), days = Array.from({ length: nd }, (_, i) => `${month}-${String(i + 1).padStart(2, '0')}`);
    const ev = db.prepare("SELECT staff_id,kind,at,method FROM clock_events WHERE substr(at,1,7)=? ORDER BY at,id").all(month);
    const people = db.prepare(`SELECT id,name,job FROM clock_staff WHERE deleted=0 OR id IN(SELECT DISTINCT staff_id FROM clock_events WHERE substr(at,1,7)=?) ORDER BY name`).all(month);
    const rows = people.map(p => { let present = 0, minutes = 0, open = 0;
      const per = days.map(d => { const E = ev.filter(e => e.staff_id === p.id && e.at.startsWith(d)); if (!E.length) return null; present++;
        let mins = 0, inAt = null, miss = false; for (const e of E) { const t = Date.parse(e.at.replace(' ', 'T')); if (e.kind === 'in') { if (inAt !== null) miss = true; inAt = t } else if (inAt !== null) { mins += (t - inAt) / 60000; inAt = null } else miss = true }
        if (inAt !== null) { miss = true; open++ } minutes += mins;
        const first = E.find(e => e.kind === 'in'), last = [...E].reverse().find(e => e.kind === 'out');
        return { in: first ? first.at.slice(11, 16) : null, out: last ? last.at.slice(11, 16) : null, minutes: Math.round(mins), miss, bio: E.some(e => e.method === 'empreinte') } });
      return { id: p.id, name: p.name, job: p.job, days: per, present, minutes: Math.round(minutes), open } });
    return { month, days, rows }
  }
  const hm = mn => `${Math.floor(mn / 60)} h ${String(mn % 60).padStart(2, '0')}`;
  app.get('/api/clock/report', admin, (q, s) => { try { s.json(report(q.query.month)) } catch (e) { s.status(400).json({ error: e.message }) } });
  app.get('/api/clock/report.xlsx', admin, (q, s) => { try { const r = report(q.query.month), b = brand();
      const head = ['Nom', 'Poste', ...r.days.map(d => d.slice(8)), 'Jours présents', 'Heures'];
      const aoa = [[`${b.name} : liste de présence ${r.month.slice(5)}/${r.month.slice(0, 4)}`], [], head,
        ...r.rows.map(x => [x.name, x.job || '', ...x.days.map(c => c ? `${c.in || '?'}-${c.out || '?'}` : ''), x.present, hm(x.minutes)])];
      const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = [{ wch: 24 }, { wch: 14 }, ...r.days.map(() => ({ wch: 11 })), { wch: 14 }, { wch: 10 }];
      const det = [['Nom', 'Date', 'Arrivée', 'Départ', 'Durée', 'Remarque']]; r.rows.forEach(x => x.days.forEach((c, i) => { if (c) det.push([x.name, r.days[i].split('-').reverse().join('/'), c.in || '', c.out || '', hm(c.minutes), c.miss ? 'Pointage incomplet' : '']) }));
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Présences'); const w2 = XLSX.utils.aoa_to_sheet(det); w2['!cols'] = [{ wch: 24 }, { wch: 12 }, { wch: 9 }, { wch: 9 }, { wch: 9 }, { wch: 20 }]; XLSX.utils.book_append_sheet(wb, w2, 'Détail');
      s.set({ 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': `attachment; filename="presences-${r.month}.xlsx"` });
      s.send(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' })) } catch (e) { s.status(400).json({ error: e.message }) } });
};
