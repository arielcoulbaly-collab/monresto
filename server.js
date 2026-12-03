{const v=process.versions.node.split('.').map(Number);if(v[0]<22||(v[0]===22&&v[1]<13)){console.error('\nERREUR : MonResto+ demande Node.js 22.13 ou plus récent. Version installée : '+process.versions.node+'.\nInstallez Node 22 LTS (https://nodejs.org) puis relancez.\n');process.exit(1)}}
const express=require('express'),{DatabaseSync}=require('node:sqlite'),bcrypt=require('bcryptjs'),crypto=require('crypto'),path=require('path'),fs=require('fs'),XLSX=require('xlsx'),xlsxImages=require('./xlsximg'),KP=require('./kprint'),compression=require('compression');
const PROD=process.env.NODE_ENV==='production',DATA_DIR=process.env.DATA_DIR||__dirname;fs.mkdirSync(DATA_DIR,{recursive:true});
const DBFILE=process.env.DB_PATH||path.join(DATA_DIR,'resto.db');
// restauration demandée depuis Paramètres › Sauvegardes : la base actuelle est mise de côté puis remplacée
{const RS=DBFILE+'.restore';if(fs.existsSync(RS)){try{const bd=process.env.BACKUP_DIR||path.join(DATA_DIR,'backups');fs.mkdirSync(bd,{recursive:true});
 const keep=path.join(bd,'resto-avant-restauration-'+new Date().toISOString().slice(0,16).replace(/[T:]/g,'-')+'.db');
 if(fs.existsSync(DBFILE)){const old=new DatabaseSync(DBFILE);try{old.exec('PRAGMA wal_checkpoint(TRUNCATE)')}catch(e){}old.close();fs.copyFileSync(DBFILE,keep)}
 for(const x of['-wal','-shm'])try{fs.unlinkSync(DBFILE+x)}catch(e){}
 fs.renameSync(RS,DBFILE);console.log('Sauvegarde restaurée. Ancienne base conservée : '+path.basename(keep))}catch(e){console.log('Restauration impossible : '+e.message)}}}
const db=new DatabaseSync(DBFILE);db.exec('PRAGMA journal_mode=WAL;');
db.transaction=fn=>()=>{db.exec('BEGIN');try{const r=fn();db.exec('COMMIT');return r}catch(e){db.exec('ROLLBACK');throw e}};
const tbl=t=>!!db.prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?").get(t);
const has=(t,c)=>tbl(t)&&db.prepare(`PRAGMA table_info(${t})`).all().some(x=>x.name===c);
const r3=n=>Math.round(n*1000)/1000,r6=n=>Math.round(n*1e6)/1e6,r2=n=>Math.round(n*100)/100,inl=ids=>ids.length?ids.map(Number).join(','):'0',today=()=>new Date().toLocaleDateString('sv');
// ===== Schéma (nouvelle structure par activité) =====
const OLD=tbl('ingredients')&&!has('ingredients','act_id');
if(OLD){try{db.exec('PRAGMA wal_checkpoint(TRUNCATE)');const b=path.join(path.dirname(DBFILE),'resto.backup-avant-activites.db');if(!fs.existsSync(b)){fs.copyFileSync(DBFILE,b);console.log('Sauvegarde de vos données : resto.backup-avant-activites.db')}}catch(e){console.log('Sauvegarde impossible : '+e.message)}}
db.exec(`
CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY,username TEXT UNIQUE,name TEXT,hash TEXT,role TEXT,active INTEGER DEFAULT 1,can_override INTEGER DEFAULT 0,can_stock INTEGER DEFAULT 0,must_change INTEGER DEFAULT 0,can_expense INTEGER DEFAULT 0,can_hr INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS activities(id INTEGER PRIMARY KEY,code TEXT UNIQUE,name TEXT,active INTEGER DEFAULT 1);
CREATE TABLE IF NOT EXISTS user_acts(user_id INTEGER,act_id INTEGER,PRIMARY KEY(user_id,act_id));
CREATE TABLE IF NOT EXISTS ingredients(id INTEGER PRIMARY KEY,name TEXT,unit TEXT DEFAULT 'unité',kind TEXT,cost REAL DEFAULT 0,ref TEXT,act_id INTEGER);
CREATE TABLE IF NOT EXISTS items(id INTEGER PRIMARY KEY,name TEXT,category TEXT,price INTEGER,active INTEGER DEFAULT 1,ref TEXT,act_id INTEGER);
CREATE TABLE IF NOT EXISTS recipes(item_id INTEGER,ing_id INTEGER,qty REAL,PRIMARY KEY(item_id,ing_id));
CREATE TABLE IF NOT EXISTS stock(act_id INTEGER,ing_id INTEGER,qty REAL DEFAULT 0,min_qty REAL DEFAULT 0,PRIMARY KEY(act_id,ing_id));
CREATE TABLE IF NOT EXISTS orders(id INTEGER PRIMARY KEY,table_name TEXT,status TEXT,user_id INTEGER,mode TEXT,reason TEXT,created_at TEXT DEFAULT(datetime('now','localtime')),paid_at TEXT,act_id INTEGER,override INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS order_lines(id INTEGER PRIMARY KEY,order_id INTEGER,item_id INTEGER,qty INTEGER,price INTEGER);
CREATE TABLE IF NOT EXISTS stock_moves(id INTEGER PRIMARY KEY,ing_id INTEGER,qty REAL,reason TEXT,order_id INTEGER,item_id INTEGER,user_id INTEGER,note TEXT,created_at TEXT DEFAULT(datetime('now','localtime')),act_id INTEGER,cost REAL);
CREATE TABLE IF NOT EXISTS payments(id INTEGER PRIMARY KEY,order_id INTEGER,act_id INTEGER,user_id INTEGER,mode TEXT,amount INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS closures(id INTEGER PRIMARY KEY,user_id INTEGER,act_id INTEGER,last_payment_id INTEGER,n INTEGER,total INTEGER,wave INTEGER,om INTEGER,cash INTEGER,other INTEGER,counted_cash INTEGER,note TEXT,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS imports(id INTEGER PRIMARY KEY,act_id INTEGER,supplier TEXT,origin TEXT,ref TEXT,transport REAL DEFAULT 0,customs REAL DEFAULT 0,note TEXT,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS import_lines(id INTEGER PRIMARY KEY,import_id INTEGER,ing_id INTEGER,qty REAL,unit_cost REAL,landed_cost REAL);
CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY,user_id INTEGER,expires_at TEXT);
CREATE TABLE IF NOT EXISTS tips(id INTEGER PRIMARY KEY,order_id INTEGER,waiter_name TEXT NOT NULL,amount INTEGER NOT NULL,mode TEXT NOT NULL,user_id INTEGER,act_id INTEGER,created_at TEXT DEFAULT (datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS user_logins(id INTEGER PRIMARY KEY,user_id INTEGER,tok TEXT,login_at TEXT DEFAULT (datetime('now','localtime')),logout_at TEXT);
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY,value TEXT);
CREATE TABLE IF NOT EXISTS expenses(id INTEGER PRIMARY KEY,act_id INTEGER,category TEXT,label TEXT,amount INTEGER,date TEXT,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS employees(id INTEGER PRIMARY KEY,name TEXT,phone TEXT,job TEXT,act_id INTEGER,salary INTEGER DEFAULT 0,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS emp_adjust(id INTEGER PRIMARY KEY,employee_id INTEGER,kind TEXT,amount INTEGER,date TEXT,label TEXT,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS payslips(id INTEGER PRIMARY KEY,employee_id INTEGER,employee_name TEXT,job TEXT,act_id INTEGER,month TEXT,salary INTEGER,bonuses INTEGER,advances INTEGER,deductions INTEGER,cost INTEGER,net INTEGER,paid_date TEXT,expense_id INTEGER,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS attendance(id INTEGER PRIMARY KEY,employee_id INTEGER,date TEXT,status TEXT,note TEXT,user_id INTEGER);
CREATE TABLE IF NOT EXISTS shifts(id INTEGER PRIMARY KEY,employee_id INTEGER,date TEXT,label TEXT,h_start TEXT,h_end TEXT,user_id INTEGER);
CREATE UNIQUE INDEX IF NOT EXISTS ux_att ON attendance(employee_id,date);CREATE UNIQUE INDEX IF NOT EXISTS ux_shift ON shifts(employee_id,date);
CREATE UNIQUE INDEX IF NOT EXISTS ux_slip ON payslips(employee_id,month);CREATE UNIQUE INDEX IF NOT EXISTS ux_emp_user ON employees(user_id) WHERE user_id IS NOT NULL;`);
for(const a of ['ALTER TABLE users ADD COLUMN can_hr INTEGER DEFAULT 0','ALTER TABLE users ADD COLUMN can_expense INTEGER DEFAULT 0','ALTER TABLE users ADD COLUMN must_change INTEGER DEFAULT 0','ALTER TABLE users ADD COLUMN can_stock INTEGER DEFAULT 0','ALTER TABLE users ADD COLUMN can_override INTEGER DEFAULT 0','ALTER TABLE orders ADD COLUMN act_id INTEGER','ALTER TABLE orders ADD COLUMN override INTEGER DEFAULT 0','ALTER TABLE stock_moves ADD COLUMN act_id INTEGER','ALTER TABLE stock_moves ADD COLUMN cost REAL','ALTER TABLE imports ADD COLUMN act_id INTEGER','ALTER TABLE ingredients ADD COLUMN cost REAL DEFAULT 0'])try{db.exec(a)}catch(e){}
db.exec("INSERT OR IGNORE INTO activities(id,code,name) VALUES(1,'bar','Bar'),(2,'resto','Restaurant et Maquis'),(3,'glacier','Glacier')");
// ===== Migration des anciennes données : tout est rattaché à « Restaurant et Maquis » =====
if(OLD)db.transaction(()=>{
 const src=tbl('stock')?db.prepare('SELECT ing_id,SUM(qty) q,MAX(min_qty) m FROM stock GROUP BY ing_id').all():db.prepare('SELECT id ing_id,qty q,min_qty m FROM ingredients').all();
 db.exec(`CREATE TABLE ingredients_n(id INTEGER PRIMARY KEY,name TEXT,unit TEXT DEFAULT 'unité',kind TEXT,cost REAL DEFAULT 0,ref TEXT,act_id INTEGER);
  INSERT INTO ingredients_n(id,name,unit,kind,cost,ref,act_id) SELECT id,name,'unité',kind,COALESCE(cost,0),'STK-'||printf('%03d',id),2 FROM ingredients;
  DROP TABLE ingredients;ALTER TABLE ingredients_n RENAME TO ingredients;
  CREATE TABLE items_n(id INTEGER PRIMARY KEY,name TEXT,category TEXT,price INTEGER,active INTEGER DEFAULT 1,ref TEXT,act_id INTEGER);
  INSERT INTO items_n(id,name,category,price,active,ref,act_id) SELECT id,name,category,price,active,'PRD-'||printf('%03d',id),2 FROM items;
  DROP TABLE items;ALTER TABLE items_n RENAME TO items;
  DROP TABLE IF EXISTS stock;CREATE TABLE stock(act_id INTEGER,ing_id INTEGER,qty REAL DEFAULT 0,min_qty REAL DEFAULT 0,PRIMARY KEY(act_id,ing_id));`);
 const S=db.prepare('INSERT OR REPLACE INTO stock VALUES(2,?,?,?)');src.forEach(r=>S.run(r.ing_id,r.q||0,r.m||0));
 for(const t of ['orders','stock_moves','imports'])db.exec(`UPDATE ${t} SET act_id=2`);
 db.exec(`INSERT OR IGNORE INTO user_acts SELECT id,2 FROM users WHERE role IN('caisse','cuisine','serveur');
  UPDATE orders SET mode=CASE lower(COALESCE(mode,'')) WHEN 'wave' THEN 'wave' WHEN 'orange' THEN 'om' WHEN 'om' THEN 'om' WHEN 'mtn' THEN 'mtn' ELSE 'cash' END WHERE status='paye';
  INSERT INTO payments(order_id,act_id,user_id,mode,amount,created_at) SELECT o.id,o.act_id,o.user_id,o.mode,(SELECT COALESCE(SUM(qty*price),0) FROM order_lines WHERE order_id=o.id),COALESCE(o.paid_at,o.created_at) FROM orders o WHERE o.status='paye';
  DROP TABLE IF EXISTS establishments;`);
  console.log('Anciennes données migrées vers l\'activité « Restaurant et Maquis ».')})();
db.exec(`CREATE TABLE IF NOT EXISTS kits(id INTEGER PRIMARY KEY,item_id INTEGER,name TEXT,qty INTEGER,price INTEGER,active INTEGER DEFAULT 1,UNIQUE(item_id,qty));
CREATE TABLE IF NOT EXISTS dining_tables(id INTEGER PRIMARY KEY,name TEXT UNIQUE COLLATE NOCASE,seats INTEGER DEFAULT 0,active INTEGER DEFAULT 1,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS import_pays(id INTEGER PRIMARY KEY,import_id INTEGER,amount INTEGER,mode TEXT,date TEXT,note TEXT,user_id INTEGER,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS expense_cats(name TEXT PRIMARY KEY COLLATE NOCASE,locked INTEGER DEFAULT 0);`);
for(const a of ['ALTER TABLE ingredients ADD COLUMN per_bac REAL','ALTER TABLE items ADD COLUMN role TEXT','ALTER TABLE items ADD COLUMN image TEXT','ALTER TABLE users ADD COLUMN can_tables INTEGER DEFAULT 0','ALTER TABLE orders ADD COLUMN prepaid INTEGER DEFAULT 0','ALTER TABLE order_lines ADD COLUMN kit_id INTEGER','ALTER TABLE order_lines ADD COLUMN units INTEGER DEFAULT 1','ALTER TABLE order_lines ADD COLUMN label TEXT',
 "ALTER TABLE imports ADD COLUMN status TEXT DEFAULT 'valide'",'ALTER TABLE imports ADD COLUMN validated_at TEXT','ALTER TABLE imports ADD COLUMN settled INTEGER DEFAULT 1',
 "ALTER TABLE expenses ADD COLUMN status TEXT DEFAULT 'paye'",'ALTER TABLE expenses ADD COLUMN paid_date TEXT','ALTER TABLE expenses ADD COLUMN pay_mode TEXT'])try{db.exec(a)}catch(e){}
db.exec("INSERT OR IGNORE INTO activities(id,code,name) VALUES(4,'mixte','Ventes multi-activités')");
// ===== Stock commun à toutes les activités : fusion des produits en double (une seule fois, avec sauvegarde) =====
const gdone=db.prepare("SELECT value FROM settings WHERE key='stock_global'").get();
if(!gdone&&tbl('ingredients')&&db.prepare('SELECT 1 FROM ingredients').get()){
 try{db.exec('PRAGMA wal_checkpoint(TRUNCATE)');const b=path.join(path.dirname(DBFILE),'resto.backup-avant-stock-commun.db');if(!fs.existsSync(b)){fs.copyFileSync(DBFILE,b);console.log('Sauvegarde de vos données : resto.backup-avant-stock-commun.db')}}catch(e){console.log('Sauvegarde impossible : '+e.message)}}
if(!gdone)db.transaction(()=>{
 const I=db.prepare('SELECT * FROM ingredients ORDER BY id').all(),by=new Map();
 I.forEach(g=>{const k=String(g.name).trim().toLowerCase()+'|'+g.kind;(by.get(k)||by.set(k,[]).get(k)).push(g)});
 const sq=ing=>db.prepare('SELECT COALESCE(SUM(qty),0) q,COALESCE(MAX(min_qty),0) m FROM stock WHERE ing_id=?').get(ing);
 for(const L of by.values()){if(L.length<2)continue;const keep=L[0];let q=0,m=0,cv=0;L.forEach(g=>{const x=sq(g.id);q+=x.q;m=Math.max(m,x.m);cv+=x.q*(g.cost||0)});
  const cost=q>0?cv/q:keep.cost;
  for(const g of L.slice(1)){db.prepare('UPDATE stock_moves SET ing_id=? WHERE ing_id=?').run(keep.id,g.id);db.prepare('UPDATE import_lines SET ing_id=? WHERE ing_id=?').run(keep.id,g.id);
   db.prepare('UPDATE OR IGNORE recipes SET ing_id=? WHERE ing_id=?').run(keep.id,g.id);db.prepare('DELETE FROM recipes WHERE ing_id=?').run(g.id);db.prepare('DELETE FROM stock WHERE ing_id=?').run(g.id);db.prepare('DELETE FROM ingredients WHERE id=?').run(g.id)}
  db.prepare('DELETE FROM stock WHERE ing_id=?').run(keep.id);db.prepare('INSERT INTO stock(act_id,ing_id,qty,min_qty) VALUES(0,?,?,?)').run(keep.id,Math.round(q*1000)/1000,m);db.prepare('UPDATE ingredients SET cost=? WHERE id=?').run(Math.round(cost*100)/100,keep.id)}
 db.exec('UPDATE stock SET act_id=0');
 db.exec('INSERT OR IGNORE INTO stock(act_id,ing_id,qty,min_qty) SELECT 0,id,0,0 FROM ingredients');
 const It=db.prepare('SELECT * FROM items ORDER BY id').all(),bi=new Map();It.forEach(i=>{const k=String(i.name).trim().toLowerCase();(bi.get(k)||bi.set(k,[]).get(k)).push(i)});
 for(const L of bi.values()){if(L.length<2)continue;const keep=L[0];for(const i of L.slice(1)){db.prepare('UPDATE order_lines SET item_id=? WHERE item_id=?').run(keep.id,i.id);db.prepare('UPDATE stock_moves SET item_id=? WHERE item_id=?').run(keep.id,i.id);db.prepare('DELETE FROM recipes WHERE item_id=?').run(i.id);db.prepare('DELETE FROM items WHERE id=?').run(i.id)}}
 db.exec("INSERT OR REPLACE INTO settings(key,value) VALUES('stock_global','1')");
 console.log('Stock commun à toutes les activités : produits en double fusionnés.')})();
db.exec("DROP INDEX IF EXISTS ux_ing_name;DROP INDEX IF EXISTS ux_ing_ref;DROP INDEX IF EXISTS ux_item_name;DROP INDEX IF EXISTS ux_item_ref");
for(const t of['ingredients','items'])db.exec(`UPDATE ${t} SET ref=ref||'-'||id WHERE ref IS NOT NULL AND id NOT IN(SELECT MIN(id) FROM ${t} WHERE ref IS NOT NULL GROUP BY lower(ref))`);
for(const t of['ingredients','items'])try{db.exec(`ALTER TABLE ${t} ADD COLUMN deleted INTEGER DEFAULT 0`)}catch(e){}
if(!db.prepare("SELECT 1 FROM settings WHERE key='del_idx'").get()){db.exec("DROP INDEX IF EXISTS ux_ing_gname;DROP INDEX IF EXISTS ux_item_gname;INSERT OR REPLACE INTO settings(key,value) VALUES('del_idx','1')")}
db.exec(`CREATE UNIQUE INDEX IF NOT EXISTS ux_ing_gname ON ingredients(lower(name),kind) WHERE deleted=0;CREATE UNIQUE INDEX IF NOT EXISTS ux_ing_gref ON ingredients(lower(ref)) WHERE ref IS NOT NULL;
CREATE UNIQUE INDEX IF NOT EXISTS ux_item_gname ON items(lower(name)) WHERE deleted=0;CREATE UNIQUE INDEX IF NOT EXISTS ux_item_gref ON items(lower(ref)) WHERE ref IS NOT NULL;
UPDATE stock_moves SET cost=(SELECT cost FROM ingredients WHERE id=ing_id) WHERE cost IS NULL;UPDATE ingredients SET unit='unité' WHERE unit<>'unité';`);
// ===== Outils métier =====
const move=(act,ing,q,reason,order,item,uid,note,cost)=>{
 db.prepare('UPDATE stock SET qty=ROUND(qty+?,6) WHERE ing_id=?').run(q,ing);
 const c=cost??db.prepare('SELECT cost FROM ingredients WHERE id=?').get(ing)?.cost??0;
 db.prepare('INSERT INTO stock_moves(act_id,ing_id,qty,reason,order_id,item_id,user_id,note,cost) VALUES(?,?,?,?,?,?,?,?,?)').run(act,ing,q,reason,order,item,uid,note||null,c)};
const KINDS={boisson:'boisson',glace:'glace',plat:'plat',ingredient:'ingredient'};
function mkIng(act,name,kind,cost,qty,min,ref){const id=db.prepare('INSERT INTO ingredients(name,unit,kind,cost,ref,act_id) VALUES(?,?,?,?,?,?)').run(name,'unité',kind,+cost||0,ref||null,act).lastInsertRowid;
 db.prepare('INSERT INTO stock(act_id,ing_id,qty,min_qty) VALUES(0,?,?,?)').run(id,+qty||0,+min||0);return id}
function mkItem(act,name,cat,price,ref,recipe){const id=db.prepare('INSERT INTO items(name,category,price,ref,act_id) VALUES(?,?,?,?,?)').run(name,cat,Math.round(+price||0),ref||null,act).lastInsertRowid;
 recipe.forEach(r=>db.prepare('INSERT OR REPLACE INTO recipes VALUES(?,?,?)').run(id,r.ing_id,r.qty));return id}
// --- Sous-catégories des boissons (liste modifiable par le gérant)
const SUBDEF='Sucreries|Eaux|Bières|Liqueurs|Vin rouge sec|Vin rouge moelleux|Vin rouge sans alcool|Vin blanc|Vin mousseux alcoolisé|Vin mousseux sans alcool|Champagne|Tirs';
const SUBS=()=>setting('drink_subcats',SUBDEF).split('|').map(x=>x.trim()).filter(Boolean);
const nrmS=x=>String(x||'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim();
const subOf=v=>{const k=nrmS(v);return k?SUBS().find(x=>nrmS(x)===k)||null:null};
const guessSub=n=>{n=nrmS(n);return /schweppes|sheppes|schwepps|fanta/.test(n)?'Sucreries':/champagne/.test(n)?'Champagne':/mousseux|prosecco|cremant|asti/.test(n)?(/sans alcool|0[.,]0/.test(n)?'Vin mousseux sans alcool':'Vin mousseux alcoolisé'):/sans alcool|0[.,]0/.test(n)&&/vin/.test(n)?'Vin rouge sans alcool':/liqueur|whisky|whiskey|martini|rhum|vodka|\bgin\b|cognac|jack daniel|baileys|pastis/.test(n)?'Liqueurs':/vin blanc|\bblanc\b/.test(n)&&/vin/.test(n)?'Vin blanc':/moelleux|doux/.test(n)&&/vin/.test(n)?'Vin rouge moelleux':/vin rouge|\bvin\b|bordeaux|merlot|cabernet/.test(n)?'Vin rouge sec':/\beau\b|eaux|awa|cristaline/.test(n)?'Eaux':/bock|biere|flag|castel|guinness|heineken|beaufort|33 export|tuborg|desperados|beer|ivoire|mutzig|kadji/.test(n)?'Bières':/coca|fanta|sprite|youki|malta|jus|bissap|gnamakoudji|gingembre|limonade|soda|tonic|orangina|energ|red bull|pepsi|schweppes|top/.test(n)?'Sucreries':null};
try{db.exec('ALTER TABLE items ADD COLUMN subcat TEXT')}catch(e){}try{db.exec('ALTER TABLE items ADD COLUMN tirs INTEGER')}catch(e){}
{const v=db.prepare("SELECT value FROM settings WHERE key='drink_subcats'").get()?.value;if(v&&!v.split('|').some(x=>x.trim().toLowerCase()==='tirs')&&!db.prepare("SELECT 1 FROM settings WHERE key='subcat_tirs_v1'").get())db.prepare("UPDATE settings SET value=? WHERE key='drink_subcats'").run(v+'|Tirs');db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('subcat_tirs_v1','1')").run()}
// sucreries et bières : une seule sous-catégorie chacune (Schweppes, Fanta… vont dans Sucreries)
if(!db.prepare("SELECT 1 FROM settings WHERE key='subcat_sf_v2'").get()){try{db.prepare("UPDATE items SET subcat='Sucreries' WHERE category='boisson' AND lower(subcat) IN('schweppes','fanta')").run()}catch(e){}
 const v=db.prepare("SELECT value FROM settings WHERE key='drink_subcats'").get()?.value;if(v)db.prepare("UPDATE settings SET value=? WHERE key='drink_subcats'").run(v.split('|').filter(x=>!/^(schweppes|fanta)$/i.test(x.trim())).join('|'));
 db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('subcat_sf_v2','1')").run()}
// vins organisés comme au Zokou : mousseux alcoolisé / sans alcool, rouge sans alcool
if(!db.prepare("SELECT 1 FROM settings WHERE key='subcat_vins_v3'").get()){const MAP={'vin mousseux':'Vin mousseux alcoolisé','vin sans alcool':'Vin rouge sans alcool'};
 try{for(const[o,nw]of Object.entries(MAP))db.prepare('UPDATE items SET subcat=? WHERE lower(subcat)=?').run(nw,o)}catch(e){}
 const v=db.prepare("SELECT value FROM settings WHERE key='drink_subcats'").get()?.value;if(v){let L=v.split('|').map(x=>x.trim()).filter(Boolean).map(x=>MAP[x.toLowerCase()]||x);for(const x of['Liqueurs','Vin rouge sans alcool','Vin mousseux alcoolisé','Vin mousseux sans alcool'])if(!L.some(y=>y.toLowerCase()===x.toLowerCase()))L.push(x);
  db.prepare("UPDATE settings SET value=? WHERE key='drink_subcats'").run([...new Set(L)].join('|'))}
 db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('subcat_vins_v3','1')").run()}
{const v=db.prepare("SELECT value FROM settings WHERE key='drink_subcats'").get()?.value;if(v&&!v.split('|').some(x=>x.trim().toLowerCase()==='liqueurs')&&!db.prepare("SELECT 1 FROM settings WHERE key='subcat_liq_v1'").get())db.prepare("UPDATE settings SET value=? WHERE key='drink_subcats'").run(v+'|Liqueurs');db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('subcat_liq_v1','1')").run()}
// familles de boissons des rapports : les TIRS et les VINS ont leur propre rubrique (comme les glaces), séparée des autres boissons
const isTirRow=r=>(+r.tirs>0)||['tir','tirs'].includes(nrmS(r.subcat)),isVinRow=r=>/^(vin|champagne)/.test(nrmS(r.subcat));
// Vente au tir (au verre) : le stock reste en bouteilles ; chaque tir vendu retire 1/N de bouteille (N = tirs par bouteille)
const tirName=n=>/\btirs?\b/i.test(n)?n:n+' (tir)';
function mkProd(act,p,uid,seed){const tirs=p.category==='boisson'&&+p.tirs>1?Math.round(+p.tirs):0,ing=mkIng(act,p.name,KINDS[p.category]||'ingredient',p.buy,seed?p.qty:0,p.min||0,p.ref);
 if(tirs)db.prepare("UPDATE ingredients SET unit='bouteille' WHERE id=?").run(ing);
 if(p.category!=='ingredient'){const it=mkItem(act,tirs?tirName(p.name):p.name,p.category,p.sell,p.ref,[{ing_id:ing,qty:tirs?1/tirs:1}]);if(p.category==='boisson')db.prepare('UPDATE items SET subcat=?,tirs=? WHERE id=?').run(tirs?(subOf(p.subcat)||subOf('Tirs')||p.subcat||guessSub(p.name)):(p.subcat||guessSub(p.name)),tirs||null,it)}
 if(!seed&&p.qty>0)move(act,ing,p.qty,'reception',null,null,uid,'Import fichier',p.buy);return ing}
// ===== Glacier à la boule : parfums (stock en bacs) et contenants (cornets, bols) =====
function mkFlavor(act,p,uid,seed){const per=Math.max(1,Math.round(+p.per_bac)||45),ing=db.prepare('INSERT INTO ingredients(name,unit,kind,cost,ref,act_id,per_bac) VALUES(?,?,?,?,?,?,?)').run('Glace '+p.name,'bac','glace',+p.buy||0,p.ref||null,act,per).lastInsertRowid;
 db.prepare('INSERT INTO stock(act_id,ing_id,qty,min_qty) VALUES(0,?,?,?)').run(ing,seed?(+p.qty||0):0,+p.min||0);
 const it=mkItem(act,p.name,'glace',p.sell,p.ref,[{ing_id:ing,qty:1/per}]);db.prepare("UPDATE items SET role='boule' WHERE id=?").run(it);
 if(!seed&&p.qty>0)move(act,ing,+p.qty,'reception',null,null,uid,'Stock initial (bacs)',+p.buy||0);return ing}
function mkContainer(act,p,uid,seed){const ing=mkIng(act,p.name,'ingredient',p.buy,seed?p.qty:0,p.min||0,p.ref),it=mkItem(act,p.name,'glace',p.sell||0,p.ref,[{ing_id:ing,qty:1}]);db.prepare("UPDATE items SET role='contenant' WHERE id=?").run(it);
 if(!seed&&p.qty>0)move(act,ing,+p.qty,'reception',null,null,uid,'Stock initial',+p.buy||0);return ing}
const PRESETS={bar:{label:'Bar uniquement',codes:['bar']},resto:{label:'Restaurant et Maquis',codes:['resto']},resto_glacier:{label:'Restaurant, Maquis et Glacier',codes:['resto','glacier']}};
const setPreset=(uid,key)=>{const p=PRESETS[key];if(!p)throw new Error('Affectation invalide');db.prepare('DELETE FROM user_acts WHERE user_id=?').run(uid);p.codes.forEach(c=>db.prepare('INSERT INTO user_acts SELECT ?,id FROM activities WHERE code=?').run(uid,c))};
const presetOf=uid=>{const c=db.prepare('SELECT a.code FROM user_acts u JOIN activities a ON a.id=u.act_id WHERE u.user_id=?').all(uid).map(x=>x.code).sort().join(',');return Object.keys(PRESETS).find(k=>[...PRESETS[k].codes].sort().join(',')===c)||null};
function firstAdmin(){const u=(process.env.ADMIN_USERNAME||'admin').trim();let pw=process.env.ADMIN_PASSWORD,gen=false;
 if(!pw){pw=crypto.randomBytes(9).toString('base64url');gen=true}else if(pw.length<8)throw new Error('ADMIN_PASSWORD doit contenir au moins 8 caractères');
 db.prepare('INSERT INTO users(username,name,hash,role,must_change) VALUES(?,?,?,?,1)').run(u,'Gérant',bcrypt.hashSync(pw,10),'admin');
 console.log('\n================ PREMIER DÉMARRAGE ================\n Compte gérant créé : '+u+(gen?'\n MOT DE PASSE INITIAL (à changer à la première connexion) : '+pw:'\n Mot de passe défini par ADMIN_PASSWORD (à changer à la première connexion)')+'\n===================================================\n')}
const noUsers=!db.prepare('SELECT 1 FROM users').get();
const EMPTY_START=noUsers&&process.env.SEED_DEMO!=='1';
if(EMPTY_START&&PROD)firstAdmin();
else if(EMPTY_START){ // base neuve en local : seul le compte gérant (admin / admin123, à changer à la première connexion)
 db.prepare('INSERT INTO users(username,name,hash,role,must_change) VALUES(?,?,?,?,1)').run('admin','Gérant',bcrypt.hashSync('admin123',10),'admin');
 console.log('\n================ PREMIER DÉMARRAGE ================\n Compte gérant : admin / admin123 (à changer à la première connexion)\n Créez ensuite vos produits, utilisateurs, serveurs et formules dans Paramètres.\n===================================================\n')}
if(EMPTY_START)for(const k of['gl_formulas_v1','gl_nocreate'])db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES(?,'1')").run(k);   // pas de formules ni de cornets créés d'office
else if(noUsers){ // SEED_DEMO=1 : données de démonstration (tests, présentation)
 const U=db.prepare('INSERT INTO users(username,name,hash,role) VALUES(?,?,?,?)'),mk=(u,n,p,r,preset)=>{const id=U.run(u,n,bcrypt.hashSync(p,8),r).lastInsertRowid;if(preset)setPreset(id,preset)};
 mk('admin','Gérant','admin123','admin');mk('principale','Caissière principale','1234','principal');
 mk('caissebar','Caissière Bar','1234','caisse','bar');mk('caisse','Caissière Restaurant','1234','caisse','resto');mk('caisseglacier','Caissière Resto + Glacier','1234','caisse','resto_glacier');mk('cuisine','Cuisinier','1234','cuisine','resto');mk('serveur','Serveuse Aïcha','1234','serveur','resto');
 [['BAR-001','Bock 65cl','boisson',500,1000,48,12],['BAR-002','Coca-Cola','boisson',350,700,36,12],['BAR-003','Eau minérale','boisson',200,500,60,20],['BAR-004','Bissap','boisson',100,500,30,10],['BAR-005','Jus d\'orange','boisson',300,700,24,8]]
  .forEach(([ref,name,category,buy,sell,qty,min])=>mkProd(1,{ref,name,category,buy,sell,qty,min},null,true));
 const g={};[['Poisson',2500,12,4],['Poulet',2200,15,5],['Attiéké',800,20,6],['Banane plantain',600,10,3],['Riz',700,25,8],['Huile',1500,8,3],['Oignon',600,6,2],['Tomate',700,6,2],['Sauce graine',2000,5,2]].forEach(([n,c,q,m],i)=>g[n]=mkIng(2,n,'ingredient',c,q,m,'ING-00'+(i+1)));
 [['PLT-001','Attiéké poisson',3000,{Poisson:.3,'Attiéké':.25,Oignon:.05,Tomate:.05,Huile:.03}],['PLT-002','Alloco poulet',3500,{Poulet:.3,'Banane plantain':.3,Oignon:.05,Huile:.1}],['PLT-003','Garba',1500,{Poisson:.2,'Attiéké':.3,Huile:.05,Oignon:.03}],['PLT-004','Riz sauce graine',2500,{Riz:.25,'Sauce graine':.15,Poulet:.2}]]
  .forEach(([ref,n,p,r])=>mkItem(2,n,'plat',p,ref,Object.entries(r).map(([k,q])=>({ing_id:g[k],qty:q}))));
 [['GLA-001','Vanille'],['GLA-002','Chocolat'],['GLA-003','Fraise']].forEach(([ref,name])=>mkFlavor(3,{ref,name,buy:8000,sell:500,per_bac:45,qty:4,min:1},null,true));
 mkContainer(3,{ref:'CTN-001',name:'Cornet',buy:25,sell:0,qty:200,min:40},null,true);mkContainer(3,{ref:'CTN-002',name:'Bol',buy:40,sell:100,qty:150,min:30},null,true);
}
// ===== Glacier : formules à prix fixe (boules, parfums, cornet / bol, biscuit inclus) =====
// Une formule = un article de vente (role 'formule'). Le cornet, le bol et le biscuit sont inclus dans le prix :
// ils ne se vendent pas à part mais sortent du stock à chaque glace vendue.
db.exec(`CREATE TABLE IF NOT EXISTS glace_formulas(id INTEGER PRIMARY KEY,item_id INTEGER UNIQUE,scoops INTEGER DEFAULT 1,max_flavors INTEGER DEFAULT 1,container TEXT DEFAULT 'choix',biscuit INTEGER DEFAULT 0,sort INTEGER DEFAULT 0)`);
const GL_ACT=()=>db.prepare("SELECT id FROM activities WHERE code='glacier'").get()?.id||3;
const GL_SLOTS={cornet:'Cornet',bol:'Bol',biscuit:'Biscuit'},GL_CONT={choix:'Cornet ou bol au choix',cornet_verre:'Cornet ou verre au choix',cornet:'Cornet',bol:'Bol',verre:'Verre'};
const contOpts=c=>c==='choix'?['cornet','bol']:c==='cornet_verre'?['cornet','verre']:[c];
try{db.exec("ALTER TABLE glace_formulas ADD COLUMN biscuit_mode TEXT DEFAULT 'toujours'")}catch(e){}
const glConsRaw=()=>{try{return JSON.parse(db.prepare("SELECT value FROM settings WHERE key='gl_cons'").get()?.value||'{}')}catch(e){return{}}};
const glConsSet=c=>db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('gl_cons',?)").run(JSON.stringify(c));
const consItem=id=>id?db.prepare("SELECT i.id,i.name,i.role,r.ing_id,g.name ing_name,st.qty,st.min_qty FROM items i JOIN recipes r ON r.item_id=i.id JOIN ingredients g ON g.id=r.ing_id LEFT JOIN stock st ON st.ing_id=r.ing_id WHERE i.id=? AND i.deleted=0 AND i.role IN('contenant','biscuit')").get(+id)||null:null;
const glCons=()=>{const c=glConsRaw(),o={};for(const k in GL_SLOTS)o[k]=consItem(c[k]);return o};
function ensureCons(slot){const nm=GL_SLOTS[slot],act=GL_ACT();
 const it=db.prepare("SELECT id FROM items WHERE deleted=0 AND role IN('contenant','biscuit') AND lower(name) LIKE ? ORDER BY id").get(nm.toLowerCase()+'%');if(it)return it.id;
 const ing=db.prepare('SELECT id FROM ingredients WHERE deleted=0 AND lower(name)=lower(?)').get(nm);
 const name=db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0').get(nm)?nm+' (glace)':nm;
 const id=mkItem(act,name,'glace',0,null,[{ing_id:ing?ing.id:mkIng(act,nm,'ingredient',0,0,0,null),qty:1}]);
 db.prepare('UPDATE items SET role=? WHERE id=?').run(slot==='biscuit'?'biscuit':'contenant',id);return id}
const gfOf=id=>db.prepare("SELECT id fid,scoops,max_flavors,container,biscuit,COALESCE(biscuit_mode,'toujours') biscuit_mode,sort FROM glace_formulas WHERE item_id=?").get(id);
function glClean(b){const name=String(b.name||'').trim().slice(0,40),price=Math.round(+b.price),scoops=Math.round(+b.scoops),mx=Math.round(+b.max_flavors),biscuit=Math.round(+b.biscuit||0),container=String(b.container||'');
 if(!name)throw new Error('Donnez un nom à la formule');if(!(price>0))throw new Error('Indiquez le prix de la formule');
 if(!(scoops>=1&&scoops<=10))throw new Error('Nombre de boules invalide (1 à 10)');if(!(mx>=1&&mx<=scoops))throw new Error('Nombre de parfums invalide (1 à '+scoops+')');
 if(!GL_CONT[container])throw new Error('Choisissez le contenant : cornet, bol, verre ou au choix');if(!(biscuit>=0&&biscuit<=5))throw new Error('Nombre de biscuits invalide (0 à 5)');
 return{name,price,scoops,max_flavors:mx,container,biscuit,biscuit_mode:b.biscuit_mode==='sauf_cornet'?'sauf_cornet':'toujours',active:b.active===undefined?1:(+b.active?1:0)}}
function mkFormula(p){const name=db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0').get(p.name)?p.name+' (formule)':p.name;
 const it=mkItem(GL_ACT(),name,'glace',p.price,null,[]);db.prepare("UPDATE items SET role='formule' WHERE id=?").run(it);
 db.prepare('INSERT INTO glace_formulas(item_id,scoops,max_flavors,container,biscuit,biscuit_mode,sort) VALUES(?,?,?,?,?,?,?)').run(it,p.scoops,p.max_flavors,p.container,p.biscuit,p.biscuit_mode||'toujours',p.sort??(db.prepare('SELECT COALESCE(MAX(sort),0)+1 n FROM glace_formulas').get().n));return it}
// mise en place (une seule fois) : cornet, bol et biscuit reliés au stock + formules de départ
const glSetup=()=>db.transaction(()=>{const c=glConsRaw(),noc=db.prepare("SELECT 1 FROM settings WHERE key='gl_nocreate'").get();let ch=0;for(const k in GL_SLOTS)if(!consItem(c[k])){const ex=db.prepare("SELECT id FROM items WHERE deleted=0 AND role IN('contenant','biscuit') AND lower(name) LIKE ? ORDER BY id").get(GL_SLOTS[k].toLowerCase()+'%');const id=ex?ex.id:noc?null:ensureCons(k);if(id){c[k]=id;ch=1}}if(ch)glConsSet(c);
 if(!db.prepare("SELECT 1 FROM settings WHERE key='gl_formulas_v1'").get()){
  if(!db.prepare('SELECT 1 FROM glace_formulas').get())[['Petite glace',500,1,1,'choix',0],['Glace à emporter',1000,3,3,'choix',0],['Glace sur place adulte',1000,3,3,'bol',1],['Glace sur place enfant',1000,3,3,'cornet',0]]
   .forEach(([name,price,scoops,max_flavors,container,biscuit],sort)=>mkFormula({name,price,scoops,max_flavors,container,biscuit,sort}));
  db.exec("INSERT OR REPLACE INTO settings(key,value) VALUES('gl_formulas_v1','1')")}})();
if(db.prepare('SELECT 1 FROM ingredients WHERE per_bac IS NOT NULL AND deleted=0').get())glSetup();
if(!db.prepare("SELECT 1 FROM settings WHERE key='gl_adulte_v2'").get()){db.prepare("UPDATE items SET price=1000 WHERE role='formule' AND name='Glace sur place adulte' AND price=1500").run();db.exec("INSERT OR REPLACE INTO settings(key,value) VALUES('gl_adulte_v2','1')")}
// ===== Reçu imprimé une seule fois, serveur associé à la commande =====
for(const c of['kprint TEXT','kprint_at TEXT','kitchen_at TEXT','served_at TEXT','kalerts INTEGER DEFAULT 0','cancel_reason TEXT'])try{db.exec('ALTER TABLE orders ADD COLUMN '+c)}catch(e){}
for(const c of['receipt_n INTEGER DEFAULT 0','dup_n INTEGER DEFAULT 0','receipt_at TEXT','waiter_name TEXT','waiter_uid INTEGER','waiter_eid INTEGER'])try{db.exec('ALTER TABLE orders ADD COLUMN '+c)}catch(e){}
const WAITER_JOB=/serveu|h[oô]tesse/i;
// liste des serveurs gérée par le gérant (Paramètres › Serveurs) + comptes de connexion « Serveur(se) »
db.exec("CREATE TABLE IF NOT EXISTS waiters(id INTEGER PRIMARY KEY,name TEXT NOT NULL,phone TEXT,active INTEGER DEFAULT 1,created_at TEXT DEFAULT(datetime('now','localtime')))");
db.exec("CREATE UNIQUE INDEX IF NOT EXISTS ux_waiter_name ON waiters(lower(name))");
try{db.exec('ALTER TABLE orders ADD COLUMN waiter_wid INTEGER')}catch(e){}
if(!db.prepare("SELECT 1 FROM settings WHERE key='waiters_v1'").get()){   // reprise unique des employés « Serveur / Hôtesse » déjà saisis
 const U=db.prepare("SELECT id FROM users WHERE role='serveur'").all().map(x=>x.id);
 db.prepare('SELECT id,name,job,phone,user_id FROM employees').all().filter(e=>WAITER_JOB.test(e.job||'')&&!U.includes(e.user_id)).forEach(e=>{let wid=null;try{wid=db.prepare('INSERT INTO waiters(name,phone) VALUES(?,?)').run(e.name,e.phone||null).lastInsertRowid}catch(x){wid=db.prepare('SELECT id FROM waiters WHERE lower(name)=lower(?)').get(e.name)?.id}if(wid)db.prepare('UPDATE orders SET waiter_wid=? WHERE waiter_eid=?').run(wid,e.id)});
 db.exec("INSERT OR REPLACE INTO settings(key,value) VALUES('waiters_v1','1')")}
const waiterList=()=>{const U=db.prepare("SELECT id,name FROM users WHERE role='serveur' AND active=1").all(),W=db.prepare('SELECT id,name FROM waiters WHERE active=1').all();
 return[...U.map(u=>({key:'u'+u.id,name:u.name})),...W.filter(w=>!U.some(u=>u.name.toLowerCase()===w.name.toLowerCase())).map(w=>({key:'w'+w.id,name:w.name}))].sort((a,b)=>a.name.localeCompare(b.name,'fr'))};
function setWaiter(oid,q){let key=q.user.role==='serveur'?'u'+q.user.id:String(q.body.waiter||'');if(!key)return;
 if(key[0]==='e'){const e=db.prepare('SELECT name FROM employees WHERE id=?').get(+key.slice(1)),w=e&&db.prepare('SELECT id FROM waiters WHERE lower(name)=lower(?)').get(e.name);if(w)key='w'+w.id}   // ancienne clé (vente hors ligne gardée avant la mise à jour)
 let w=q.user.role==='serveur'?{key,name:q.user.name}:waiterList().find(x=>x.key===key);
 if(!w&&key[0]==='w'){const x=db.prepare('SELECT id,name FROM waiters WHERE id=?').get(+key.slice(1));if(x)w={key,name:x.name}}   // serveur désactivé entre-temps : la vente garde son nom
 if(!w)throw new Error('Serveur introuvable : choisissez-le dans la liste');
 db.prepare('UPDATE orders SET waiter_name=?,waiter_uid=?,waiter_wid=? WHERE id=?').run(w.name,key[0]==='u'?+key.slice(1):null,key[0]==='w'?+key.slice(1):null,oid)}
// lignes d'une glace vendue en formule : boules par parfum + contenant + biscuit (prix 0, inclus dans la formule)
function glaceFor(oid,lineId,itemId,n,sel){const f=gfOf(itemId);if(!f){if(sel)throw new Error('Formule de glace introuvable');return}
 const fname=db.prepare('SELECT name FROM items WHERE id=?').get(itemId).name;
 if(!sel||!Array.isArray(sel.flavors))throw new Error('Choisissez le ou les parfums de « '+fname+' »');
 const fl=new Map();for(const x of sel.flavors){const id=+x.item_id,k=Math.round(+x.qty);if(!(k>0))continue;fl.set(id,(fl.get(id)||0)+k)}
 const tot=[...fl.values()].reduce((a,x)=>a+x,0);
 if(tot!==f.scoops)throw new Error(`« ${fname} » : ${f.scoops} boule(s) à servir, ${tot} choisie(s)`);
 if(fl.size>f.max_flavors)throw new Error(`« ${fname} » : ${f.max_flavors} parfum(s) au maximum`);
 const tn=(db.prepare('SELECT table_name FROM orders WHERE id=?').get(oid)||{}).table_name||'',surPlace=!!tn&&tn!=='À emporter';   // glace servie à une table
 let opts=contOpts(f.container);if(surPlace&&!opts.includes('cornet'))opts=['cornet',...opts];   // à table : le cornet est toujours proposé
 const cont=opts.length>1?sel.container:opts[0];if(!opts.includes(cont))throw new Error('« '+fname+' » : choisissez '+opts.join(' ou '));
 const nb=surPlace?1:f.biscuit>0&&(f.biscuit_mode!=='sauf_cornet'||cont!=='cornet')?f.biscuit:0;   // à table : 1 biscuit (01) avec le cornet, le bol ou le verre ; à emporter : selon la formule
 const cs=glCons();if(cont!=='verre'&&!cs[cont])throw new Error('Aucun '+cont+' relié au stock : Paramètres › Formules glace');   // le verre (sur place) est réutilisé : pas de stock
 if(nb>0&&!cs.biscuit)throw new Error('Aucun biscuit relié au stock : Paramètres › Formules glace');
 const ins=db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,label,side_of,side_kind) VALUES(?,?,?,0,?,?,?)');
 for(const[id,k]of fl){const it=db.prepare("SELECT name FROM items WHERE id=? AND role='boule' AND active=1 AND deleted=0").get(id);if(!it)throw new Error('Parfum introuvable ou retiré de la vente');
  ins.run(oid,id,k*n,'Glace '+it.name+' (boule)',lineId,'gl_boule')}
 if(cont!=='verre')ins.run(oid,cs[cont].id,n,cs[cont].name+' (inclus)',lineId,'gl_cont');
 if(nb>0)ins.run(oid,cs.biscuit.id,nb*n,cs.biscuit.name+' (inclus)',lineId,'gl_bisc')}
// ===== Accès et sessions =====
const app=express();app.disable('x-powered-by');app.set('trust proxy',PROD?1:false);
app.use(compression({filter:(q,s)=>q.path==='/api/events'?false:compression.filter(q,s)}));
app.use((q,s,n)=>{s.setHeader('X-Content-Type-Options','nosniff');s.setHeader('X-Frame-Options','DENY');s.setHeader('Referrer-Policy','same-origin');if(PROD&&q.secure)s.setHeader('Strict-Transport-Security','max-age=31536000');if(q.path.startsWith('/api/'))s.setHeader('Cache-Control','no-store');n()});
app.get('/healthz',(q,s)=>{try{db.prepare('SELECT 1').get();s.json({ok:true})}catch(e){s.status(500).json({ok:false})}});const J12=express.json({limit:'12mb'}),JBIG=express.json({limit:'90mb'});app.use((q,s,n)=>(/^\/api\/products\/(preview|import|sync-preview|sync-apply)$/.test(q.path)?JBIG:J12)(q,s,n));   // fichiers d'import avec photos : plus lourds
// ===== Personnalisation : nom, thème, logo (public pour la page de connexion) =====
const THEMES={orange:'#0e2748',ocean:'#0e2748',forest:'#0d3b2e',violet:'#231650',rubis:'#3d0f1d',ardoise:'#1f2937',sombre:'#0b0b0e',nuit:'#0c1733'};
const setting=(k,d='')=>db.prepare('SELECT value FROM settings WHERE key=?').get(k)?.value??d;
const setSetting=(k,v)=>db.prepare('INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)').run(k,String(v));
// Logo par défaut (Restaurant ZOKOU) : installé une seule fois, remplaçable ou supprimable ensuite
if(EMPTY_START){setSetting('setup_pending','1');const an=String(process.env.APP_NAME||'').trim().slice(0,40);if(an)setSetting('app_name',an)}
try{if(!setting('logo_seeded')&&(!PROD||process.env.SEED_DEMO==='1'||process.env.DEFAULT_LOGO==='1')){setSetting('logo_seeded','1');const fs=require('fs'),D=require('path').join(__dirname,'defaults'),rd=n=>'data:image/png;base64,'+fs.readFileSync(require('path').join(D,n)).toString('base64');
 if(!setting('logo')&&fs.existsSync(require('path').join(D,'logo.png'))){setSetting('logo',rd('logo.png'));setSetting('logo192',rd('icon-192.png'));setSetting('logo512',rd('icon-512.png'));setSetting('logo_v',Date.now());if(!db.prepare("SELECT 1 FROM settings WHERE key='app_name'").get())setSetting('app_name','Restaurant ZOKOU')}}}catch(e){console.error('logo par défaut:',e.message)}
if(!db.prepare("SELECT 1 FROM settings WHERE key='theme_nuit_v1'").get()){setSetting('theme','nuit');setSetting('theme_nuit_v1','1')}
const brand=()=>{const t=setting('theme','nuit');return{wave_fee_pct:+setting('wave_fee_pct','1')||0,name:setting('app_name','MonResto+'),theme:THEMES[t]?t:'orange',hasLogo:!!setting('logo'),v:setting('logo_v','0'),setup:setting('setup_pending')==='1',role_design:setting('role_design','1')!=='0',drink_subcats:SUBS(),water_on:setting('water_on','0')==='1',kitchen_paper:setting('kitchen_mode','papier')==='papier',kprint_caisse:setting('kprint_caisse','1')==='1',cprinter:!!setting('cprinter_ip',''),kscreen:setting('kscreen','0')==='1',kprinter:!!setting('kprinter_ip',''),hasWave:!!setting('wave_qr'),wave_label:setting('wave_label',''),wave_v:setting('wave_v','0')}};
const escH=t=>String(t).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const brandHtml=n=>{const sp=n.includes(' '),w=(sp?n:n.replace(/([a-zà-ÿ])([A-Z])/g,'$1\u0001$2')).split(sp?' ':'\u0001');return w.length>1?escH(w[0])+(sp?' ':'')+'<span>'+escH(w.slice(1).join(sp?' ':''))+'</span>':escH(n)};
const dataImg=k=>{const m=/^data:image\/(png|jpeg|webp);base64,(.+)$/.exec(setting(k));return m?{type:'image/'+m[1],buf:Buffer.from(m[2],'base64')}:null};
for(const[pth,k]of[['/branding/wave-qr','wave_qr'],['/branding/logo','logo'],['/branding/icon-192.png','logo192'],['/branding/icon-512.png','logo512']])app.get(pth,(q,s)=>{const d=dataImg(k);if(!d)return s.status(404).end();s.set({'Content-Type':d.type,'Cache-Control':'public, max-age=300'});s.send(d.buf)});
app.get('/api/branding',(q,s)=>s.json(brand()));
app.get('/manifest.webmanifest',(q,s)=>{const b=brand(),c=THEMES[b.theme];s.set({'Content-Type':'application/manifest+json','Cache-Control':'no-cache'});
 s.send(JSON.stringify({id:'/',name:b.name,short_name:b.name.slice(0,12),description:b.name+' : gestion de bar, restaurant, maquis et glacier',start_url:'/',scope:'/',display:'standalone',orientation:'any',lang:'fr',dir:'ltr',background_color:c,theme_color:c,categories:['business','productivity','food'],
  icons:b.hasLogo?[{src:'/branding/icon-192.png?v='+b.v,sizes:'192x192',type:'image/png',purpose:'any'},{src:'/branding/icon-512.png?v='+b.v,sizes:'512x512',type:'image/png',purpose:'any'}]:[{src:'/icons/icon-192.png',sizes:'192x192',type:'image/png',purpose:'any'},{src:'/icons/icon-512.png',sizes:'512x512',type:'image/png',purpose:'any'},{src:'/icons/icon-maskable-512.png',sizes:'512x512',type:'image/png',purpose:'maskable'},{src:'/icon.svg',sizes:'any',type:'image/svg+xml',purpose:'any'}]}))});
const INDEX=fs.readFileSync(path.join(__dirname,'public','index.html'),'utf8');
const DEFSVG='<svg viewBox="0 0 64 64"><defs><linearGradient id="lg0" x1="0" y1="0" x2="1" y2="1"><stop offset="0" style="stop-color:var(--acl)"/><stop offset="1" style="stop-color:var(--ac)"/></linearGradient></defs><rect width="64" height="64" rx="18" fill="url(#lg0)"/><g fill="none" stroke="#fff" stroke-width="3.2" stroke-linecap="round"><path d="M16 41a16 16 0 0 1 32 0"/><path d="M12 46h40"/><path d="M32 22v-3"/></g><circle cx="32" cy="16.5" r="2.6" fill="#fff"/></svg>';
app.get(['/','/index.html'],(q,s)=>{const b=brand();s.set({'Content-Type':'text/html; charset=utf-8','Cache-Control':'no-cache'});
 s.send(INDEX.replace(/\{\{NAME_HTML\}\}/g,()=>brandHtml(b.name)).replace(/\{\{NAME\}\}/g,()=>escH(b.name)).replace(/\{\{THEME\}\}/g,b.theme).replace(/\{\{TCOLOR\}\}/g,THEMES[b.theme]).replace('{{BRAND_JSON}}',()=>JSON.stringify(b).replace(/</g,'\\u003c')).replace(/\{\{ICON\}\}/g,b.hasLogo?'/branding/icon-192.png?v='+b.v:'/icons/apple-touch-icon.png').replace('{{SPLASH_LOGO}}',()=>b.hasLogo?`<img src="/branding/logo?v=${b.v}" alt="">`:DEFSVG))});
app.use(express.static(path.join(__dirname,'public'),{setHeaders:(s,f)=>{if(/sw\.js$|manifest\.webmanifest$|offline\.html$/.test(f))s.setHeader('Cache-Control','no-cache')}}));
const clients=new Set(),SESSION_H=+process.env.SESSION_HOURS||12,hashTok=t=>crypto.createHash('sha256').update(t).digest('hex');
const getSess=sid=>sid?db.prepare("SELECT u.id,u.name,u.role,u.username FROM sessions s JOIN users u ON u.id=s.user_id WHERE s.token=? AND s.expires_at>datetime('now') AND u.active=1").get(hashTok(sid)):null;
const fails=new Map(),LIMIT=8,WINDOW=15*60*1000,tooMany=k=>{const f=fails.get(k);return !!f&&f.n>=LIMIT&&Date.now()-f.t<WINDOW};
const bump=k=>{const f=fails.get(k);fails.set(k,f&&Date.now()-f.t<WINDOW?{n:f.n+1,t:Date.now()}:{n:1,t:Date.now()})};
const pwErr=p=>!p||String(p).length<6?'Le mot de passe doit contenir au moins 6 caractères':null;
const ck=r=>Object.fromEntries((r.headers.cookie||'').split(';').map(s=>s.trim().split('=')).filter(a=>a[0]));
const auth=(...roles)=>(q,s,n)=>{const u=getSess(ck(q).sid);if(!u)return s.status(401).json({error:'Non connecté'});if(roles.length&&u.role!=='admin'&&!roles.includes(u.role))return s.status(403).json({error:'Accès refusé'});q.user=u;n()};
const ROLEALL=r=>r==='admin'||r==='principal',SEE=r=>ROLEALL(r)||r==='cuisine',MIX=()=>db.prepare("SELECT id FROM activities WHERE code='mixte'").get().id;
const allowedIds=u=>SEE(u.role)?db.prepare('SELECT id FROM activities WHERE active=1').all().map(x=>x.id):db.prepare('SELECT a.id FROM user_acts ua JOIN activities a ON a.id=ua.act_id WHERE ua.user_id=? AND a.active=1').all(u.id).map(x=>x.id);
const canOv=u=>u.role==='admin'||!!db.prepare('SELECT can_override c FROM users WHERE id=?').get(u.id)?.c;
const canStock=u=>u.role==='admin'||!!db.prepare('SELECT can_stock c FROM users WHERE id=?').get(u.id)?.c;
const canExpense=u=>u.role==='admin'||!!db.prepare('SELECT can_expense c FROM users WHERE id=?').get(u.id)?.c;
const needExpense=q=>{if(!canExpense(q.user)){const e=new Error("Vous n'avez pas le droit de saisir les charges. Demandez-le au gérant (Gestion > Utilisateurs).");e.status=403;throw e}};
const canTables=u=>u.role==='admin'||!!db.prepare('SELECT can_tables c FROM users WHERE id=?').get(u.id)?.c;
const needTables=q=>{if(!canTables(q.user)){const e=new Error("Vous n'avez pas le droit de gérer les tables. Demandez-le au gérant (Gestion > Utilisateurs).");e.status=403;throw e}};
const canHr=u=>u.role==='admin'||!!db.prepare('SELECT can_hr c FROM users WHERE id=?').get(u.id)?.c;
const needStock=q=>{if(!canStock(q.user)){const e=new Error("Vous n'avez pas le droit de modifier les quantités. Demandez-le au gérant (Gestion > Utilisateurs).");e.status=403;throw e}};
const meOf=u=>({hr_on:setting('hr_module','0')==='1',id:u.id,name:u.name,role:u.role,username:u.username,all:SEE(u.role),can_override:canOv(u),can_tables:canTables(u),can_stock:canStock(u),can_expense:canExpense(u),can_hr:canHr(u),must_change:!!db.prepare('SELECT must_change m FROM users WHERE id=?').get(u.id)?.m,acts:db.prepare(`SELECT id,code,name FROM activities WHERE id IN(${inl(allowedIds(u))}) AND code<>'mixte' ORDER BY id`).all()});
const actOf=q=>{const al=allowedIds(q.user);if(q.query.all==='1'&&SEE(q.user.role))return null;const v=parseInt(q.query.act||q.headers['x-act'],10);if(v&&al.includes(v))return v;return SEE(q.user.role)?null:(al[0]||0)};
const actsOf=q=>{const a=actOf(q);return a?[a]:allowedIds(q.user)};
const needAct=q=>{const a=actOf(q);if(!a){if(ROLEALL(q.user.role))return MIX();throw new Error("Aucune activité ne vous est affectée")}return a};
const actName=id=>db.prepare('SELECT name FROM activities WHERE id=?').get(id)?.name;
const push=()=>clients.forEach(c=>c.write('data: change\n\n'));
const H=f=>(q,s)=>{try{const r=db.transaction(()=>f(q))();push();s.json(r??{ok:1})}catch(e){s.status(e.status||(e.stock?409:400)).json({error:e.message,stock:!!e.stock,can_override:e.stock?canOv(q.user):false})}};
const fmt=n=>Math.round(n).toLocaleString('fr-FR')+' F';
// ===== Plats composés, accompagnements et suppléments =====
db.exec(`CREATE TABLE IF NOT EXISTS sides(id INTEGER PRIMARY KEY,name TEXT,unit TEXT DEFAULT 'portion',price INTEGER DEFAULT 0,free INTEGER DEFAULT 0,ing_id INTEGER,qty_per REAL DEFAULT 1,item_id INTEGER,active INTEGER DEFAULT 1,created_at TEXT DEFAULT(datetime('now','localtime')));
CREATE TABLE IF NOT EXISTS item_sides(item_id INTEGER,side_id INTEGER,incl_qty INTEGER DEFAULT 0,extra_price INTEGER,required INTEGER DEFAULT 0,max_qty INTEGER,deduct TEXT DEFAULT 'selected',active INTEGER DEFAULT 1,sort INTEGER DEFAULT 0,PRIMARY KEY(item_id,side_id))`);
for(const c of['side_of INTEGER','nostock INTEGER DEFAULT 0','side_id INTEGER','side_kind TEXT','done INTEGER DEFAULT 0'])try{db.exec('ALTER TABLE order_lines ADD COLUMN '+c)}catch(e){}
for(const c of['client TEXT','edited INTEGER DEFAULT 0','credit INTEGER DEFAULT 0','credit_at TEXT'])try{db.exec('ALTER TABLE orders ADD COLUMN '+c)}catch(e){}
try{db.exec('ALTER TABLE orders ADD COLUMN k_paid_ok INTEGER DEFAULT 0');db.exec('UPDATE orders SET k_paid_ok=1')}catch(e){}
try{db.exec('ALTER TABLE orders ADD COLUMN credit_by INTEGER');db.exec("UPDATE orders SET credit_by=(SELECT e.user_id FROM order_edits e WHERE e.order_id=orders.id AND e.detail LIKE 'Mise en crédit%' ORDER BY e.id DESC LIMIT 1) WHERE credit=1")}catch(e){}
db.exec(`CREATE TABLE IF NOT EXISTS order_edits(id INTEGER PRIMARY KEY,order_id INTEGER,user_id INTEGER,detail TEXT,created_at TEXT DEFAULT(datetime('now','localtime')))`);
// reprise : on marque « déjà sorties du stock » les lignes des commandes existantes, d'après les mouvements de stock
if(!db.prepare("SELECT 1 FROM settings WHERE key='line_done_v1'").get()){db.exec("UPDATE order_lines SET done=1 WHERE order_id IN(SELECT id FROM orders WHERE status NOT IN('attente','accepte','pret','refuse','ouvert'))");
 for(const o of db.prepare("SELECT id FROM orders WHERE status IN('attente','accepte','pret','refuse','ouvert')").all()){const mv={};db.prepare("SELECT item_id,ing_id,-SUM(qty) q FROM stock_moves WHERE order_id=? AND reason='vente' GROUP BY item_id,ing_id").all(o.id).forEach(m=>{mv[m.item_id]=Math.max(mv[m.item_id]||0,m.q)});
  for(const l of db.prepare('SELECT l.id,l.item_id,l.qty,COALESCE(l.units,1) u,(SELECT MAX(r.qty) FROM recipes r WHERE r.item_id=l.item_id) rq FROM order_lines l WHERE l.order_id=? ORDER BY l.id').all(o.id)){const q=(l.rq||0)*l.qty*l.u;if(!l.rq||(mv[l.item_id]||0)>=q-1e-9){if(l.rq)mv[l.item_id]-=q;db.prepare('UPDATE order_lines SET done=1 WHERE id=?').run(l.id)}}}
 db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('line_done_v1','1')").run()}
try{db.exec('ALTER TABLE item_sides ADD COLUMN choice INTEGER DEFAULT 0')}catch(e){}   // 1 = « l'un ou l'autre » : un seul accompagnement gratuit parmi ceux marqués au choix, les autres sont en supplément payant
const DEDUCT={selected:'Déduire tout ce qui est servi (inclus + suppléments)',extra:'Déduire seulement les suppléments (l\'inclus est déjà dans la recette du plat)',none:'Ne rien déduire du stock'};
const sideAvail=x=>{if(!x.ing_id)return null;const st=db.prepare('SELECT qty FROM stock WHERE ing_id=?').get(x.ing_id);return st?Math.max(0,Math.floor((st.qty+1e-9)/(x.qty_per||1))):0};
const sideCfg=(itemId,all)=>db.prepare(`SELECT x.*,s.name,s.unit,s.price,s.free,s.ing_id,s.qty_per,s.active side_active FROM item_sides x JOIN sides s ON s.id=x.side_id WHERE x.item_id=? ${all?'':'AND x.active=1 AND s.active=1'} ORDER BY x.sort,s.name`).all(itemId)
 .map(c=>({side_id:c.side_id,name:c.name,unit:c.unit,choice:c.choice?1:0,incl:c.choice?0:c.incl_qty,raw_price:c.extra_price,extra_price:c.free?0:(c.extra_price??c.price),required:c.required,max:c.max_qty||null,deduct:c.deduct,active:c.active&&c.side_active?1:0,free:c.free,avail:sideAvail(c)}));
function sidesFor(oid,lineId,itemId,n,sel){const cfg=db.prepare(`SELECT x.*,s.name,s.price,s.free,s.item_id sitem FROM item_sides x JOIN sides s ON s.id=x.side_id WHERE x.item_id=? AND x.active=1 AND s.active=1 ORDER BY x.sort,s.name`).all(itemId);
 if(!cfg.length){if(Array.isArray(sel)&&sel.length)throw new Error("Ce plat n'a pas d'accompagnements configurés");return}
 const want=new Map((Array.isArray(sel)?sel:[]).map(x=>[+x.side_id,Math.round(+x.qty)]));for(const k of want.keys())if(!cfg.some(c=>c.side_id===k))throw new Error('Accompagnement non disponible pour ce plat');
 const ins=db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,label,side_of,side_id,side_kind,nostock) VALUES(?,?,?,?,?,?,?,?,?)');
 // « L'un ou l'autre » : parmi les accompagnements marqués « au choix », UN SEUL est gratuit par plat (attribué au plus cher des choix faits : le client n'est jamais pénalisé) ; le reste est en supplément payant
 const grp=cfg.filter(c=>c.choice),pr0=c=>c.free?0:(c.extra_price??c.price),noneAsked=!grp.some(c=>want.has(c.side_id)),svOf=c=>want.has(c.side_id)?want.get(c.side_id):c.choice?(noneAsked&&c===grp[0]?1:0):c.incl_qty;
 let freeSide=null;for(const c of grp){const v=svOf(c);if(v>0&&(!freeSide||pr0(c)>pr0(freeSide)))freeSide=c}
 if(grp.some(c=>c.required)&&!freeSide)throw new Error('Choisissez un accompagnement : '+grp.map(c=>c.name).join(' ou '));
 for(const c of cfg){const sv=svOf(c);if(!Number.isInteger(sv)||sv<0)throw new Error("Quantité d'accompagnement invalide");
  const min=c.choice?0:c.required?Math.max(1,c.incl_qty):0,max=c.max_qty||50;if(sv<min)throw new Error('« '+c.name+' » est obligatoire (minimum '+min+')');if(sv>max)throw new Error('« '+c.name+' » : maximum '+max+' par plat');
  const inc=c.choice?(c===freeSide?Math.min(sv,1):0):Math.min(sv,c.incl_qty),ext=sv-inc,price=c.free?0:(c.extra_price??c.price);
  if(inc>0)ins.run(oid,c.sitem,inc*n,0,c.name+' (inclus)',lineId,c.side_id,'incl',c.deduct==='selected'?0:1);
  if(ext>0)ins.run(oid,c.sitem,ext*n,price,c.name+(price?' (supplément)':' (supplément offert)'),lineId,c.side_id,'extra',c.deduct==='none'?1:0)}}
// ===== Commandes, stock, paiements =====
const full=(w,...p)=>db.prepare(`SELECT o.*,u.name cashier,u.role by_role,a.name act_name FROM orders o LEFT JOIN users u ON u.id=o.user_id LEFT JOIN activities a ON a.id=o.act_id WHERE ${w} ORDER BY o.id DESC`).all(...p).map(o=>({...o,
 lines:db.prepare('SELECT l.*,COALESCE(l.label,i.name) name,i.category,i.prep_min FROM order_lines l JOIN items i ON i.id=l.item_id WHERE order_id=?').all(o.id),
 need:db.prepare(`SELECT g.name,g.unit,s.qty have,ROUND(SUM(r.qty*l.qty*COALESCE(l.units,1)),3) need FROM order_lines l JOIN items i ON i.id=l.item_id AND i.category IN('plat','accomp') JOIN recipes r ON r.item_id=i.id JOIN ingredients g ON g.id=r.ing_id JOIN stock s ON s.ing_id=g.id WHERE l.order_id=? AND COALESCE(l.nostock,0)=0 AND COALESCE(l.side_kind,'')<>'offert' GROUP BY g.id`).all(o.id)}));
const total=o=>o.lines.reduce((a,l)=>a+l.qty*l.price,0);
const need=(o,food)=>{const out=[];for(const l of o.lines){if(l.nostock)continue;if((l.category==='plat'||l.category==='accomp')!==food)continue;for(const r of db.prepare('SELECT * FROM recipes WHERE item_id=?').all(l.item_id))out.push({ing:r.ing_id,item:l.item_id,q:r.qty*l.qty*(l.units||1),off:l.side_kind==='offert'})}return out};
function lacking(act,list){const t={};list.forEach(n=>t[n.ing]=(t[n.ing]||0)+n.q);
 return Object.keys(t).map(id=>{const s=db.prepare("SELECT s.qty,g.name,COALESCE(g.no_block,CASE g.kind WHEN 'ingredient' THEN 1 ELSE 0 END) nb FROM stock s JOIN ingredients g ON g.id=s.ing_id WHERE s.ing_id=?").get(id);if(s&&s.nb)return null;return !s||s.qty<t[id]-1e-9?{name:s?.name||'Article '+id,have:s?s.qty:0,need:r3(t[id])}:null}).filter(Boolean)}
const stockErr=l=>{const e=new Error('Stock insuffisant : '+l.map(x=>`${x.name} (${x.have} unité(s) disponible(s), ${x.need} demandée(s))`).join(', '));e.stock=true;return e};
// chaque ligne ne sort du stock qu'une fois (order_lines.done) : ajout, modification et paiement ne comptent jamais deux fois
function consume(o,food,uid){const L=o.lines.filter(l=>!l.done&&(l.category==='plat'||l.category==='accomp')===food);if(!L.length)return;const all=need({...o,lines:L},food),list=all.filter(n=>!n.off);if(!o.override){const l=lacking(o.act_id,list);if(l.length)throw stockErr(l)}list.forEach(n=>move(o.act_id,n.ing,-n.q,'vente',o.id,n.item,uid));
 all.filter(n=>n.off).forEach(n=>{if(!lacking(o.act_id,[n]).length)move(o.act_id,n.ing,-n.q,'vente',o.id,n.item,uid)});   // eau offerte : jamais bloquante
 const up=db.prepare('UPDATE order_lines SET done=1 WHERE id=?');L.forEach(l=>{up.run(l.id);l.done=1})}
const MODES=['wave','om','cash'];
function cleanPayments(tot,pays){const m={};(pays||[]).forEach(p=>{const a=Math.round(+p.amount||0);if(a>0)m[p.mode]=(m[p.mode]||0)+a});const P=Object.entries(m).map(([mode,amount])=>({mode,amount}));
 if(!P.length)throw new Error('Indiquez le mode de paiement (Wave, OM ou Espèces)');if(P.some(p=>!MODES.includes(p.mode)))throw new Error('Mode de paiement invalide');
 const sum=P.reduce((a,p)=>a+p.amount,0);if(sum!==tot)throw new Error(`La somme des paiements (${fmt(sum)}) doit être égale au total de la vente (${fmt(tot)})`);return P}
const pay=(o,P,uid)=>{P.forEach(p=>db.prepare('INSERT INTO payments(order_id,act_id,user_id,mode,amount) VALUES(?,?,?,?,?)').run(o.id,o.act_id,uid,p.mode,p.amount));
 db.prepare("UPDATE orders SET status='paye',mode=?,paid_at=datetime('now','localtime') WHERE id=?").run(P.length>1?'mixte':P[0].mode,o.id)};
const stockRows=acts=>db.prepare(`SELECT g.id,g.name,g.ref,g.unit,g.kind,g.cost,g.per_bac,COALESCE(g.no_block,CASE g.kind WHEN 'ingredient' THEN 1 ELSE 0 END) noblock,(SELECT MAX(i.tirs) FROM recipes r JOIN items i ON i.id=r.item_id WHERE r.ing_id=g.id AND i.deleted=0) tirs,(SELECT i.price*1.0/r.qty FROM recipes r JOIN items i ON i.id=r.item_id WHERE r.ing_id=g.id AND i.deleted=0 AND r.qty>0 ORDER BY (r.qty>=1) DESC,i.price*1.0/r.qty DESC LIMIT 1) pv,g.act_id,a.name act_name,s.qty,s.min_qty FROM ingredients g JOIN stock s ON s.ing_id=g.id JOIN activities a ON a.id=g.act_id WHERE g.deleted=0 ORDER BY g.kind,g.name`).all();
// --- Auth
try{if(!db.prepare('SELECT 1 FROM user_logins LIMIT 1').get())db.prepare("INSERT INTO user_logins(user_id,tok,login_at) SELECT user_id,token,datetime(expires_at,?,'localtime') FROM sessions WHERE expires_at>datetime('now')").run('-'+SESSION_H+' hours')}catch(e){}
app.post('/api/login',(q,s)=>{const un=String(q.body.username||'').trim(),key=q.ip+'|'+un.toLowerCase();
 if(tooMany(key))return s.status(429).json({error:'Trop de tentatives. Réessayez dans 15 minutes.'});
 const u=db.prepare('SELECT * FROM users WHERE username=? AND active=1').get(un);
 if(!u||!bcrypt.compareSync(String(q.body.password||''),u.hash)){bump(key);return s.status(401).json({error:'Identifiants incorrects'})}
 fails.delete(key);const sid=crypto.randomBytes(24).toString('hex');db.prepare("INSERT INTO sessions(token,user_id,expires_at) VALUES(?,?,datetime('now',?))").run(hashTok(sid),u.id,'+'+SESSION_H+' hours');db.prepare('INSERT INTO user_logins(user_id,tok) VALUES(?,?)').run(u.id,hashTok(sid));
 s.setHeader('Set-Cookie',`sid=${sid}; HttpOnly; Path=/; SameSite=Lax; Max-Age=${SESSION_H*3600}${process.env.COOKIE_SECURE==='1'||q.secure||q.headers['x-forwarded-proto']==='https'?'; Secure':''}`);
 s.json(meOf({id:u.id,name:u.name,role:u.role,username:u.username}))});
app.post('/api/logout',(q,s)=>{const c=ck(q).sid;if(c){db.prepare('DELETE FROM sessions WHERE token=?').run(hashTok(c));db.prepare("UPDATE user_logins SET logout_at=datetime('now','localtime') WHERE tok=? AND logout_at IS NULL").run(hashTok(c))}s.json({ok:1})});
// connexions d'une caissière (de la connexion à la déconnexion) : base de son rapport de vente
// sans déconnexion (navigateur fermé) : fin = sa connexion suivante, ou maintenant si elle est encore connectée
app.get('/api/my-shifts',auth('caisse','principal','admin'),(q,s)=>{const uid=q.user.role==='admin'&&+q.query.uid?+q.query.uid:q.user.id;
 const L=db.prepare('SELECT l.id,l.login_at,l.logout_at,(SELECT 1 FROM sessions x WHERE x.token=l.tok AND x.expires_at>datetime(\'now\')) live,(SELECT MIN(n.login_at) FROM user_logins n WHERE n.user_id=l.user_id AND n.login_at>l.login_at) nxt FROM user_logins l WHERE l.user_id=? ORDER BY l.login_at DESC LIMIT 15').all(uid);
 s.json(L.map(x=>({id:x.id,from:x.login_at,to:x.logout_at||(x.live&&!x.nxt?null:x.nxt||x.login_at),open:!x.logout_at&&!!x.live,closed:!!x.logout_at})))});
app.post('/api/me/password',auth(),(q,s)=>{if(q.user.role!=='admin')return s.status(403).json({error:'Seul le gérant crée et modifie les mots de passe'});const{current,password}=q.body,u=db.prepare('SELECT * FROM users WHERE id=?').get(q.user.id);
 if(!bcrypt.compareSync(String(current||''),u.hash))return s.status(400).json({error:'Mot de passe actuel incorrect'});
 const e=pwErr(password);if(e)return s.status(400).json({error:e});if(password===current)return s.status(400).json({error:'Le nouveau mot de passe doit être différent de l\'ancien'});
 db.prepare('UPDATE users SET hash=?,must_change=0 WHERE id=?').run(bcrypt.hashSync(String(password),10),u.id);db.prepare('DELETE FROM sessions WHERE user_id=? AND token<>?').run(u.id,hashTok(ck(q).sid));s.json({ok:1})});
app.get('/api/report/waiters',auth('admin'),(q,s)=>{const d=today(),from=/^\d{4}-\d{2}-\d{2}$/.test(q.query.from||'')?q.query.from:d,to=/^\d{4}-\d{2}-\d{2}$/.test(q.query.to||'')?q.query.to:d;
 s.json(withTips(from,to,q,db.prepare("SELECT w.name,COUNT(*) n,SUM(w.ca) ca,SUM(w.art) art,ROUND(SUM(w.ca)*1.0/COUNT(*)) avg FROM (SELECT COALESCE(o.waiter_name,CASE WHEN u.role='serveur' THEN u.name END) name,(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id) ca,(SELECT COALESCE(SUM(l.qty),0) FROM order_lines l WHERE l.order_id=o.id AND l.side_of IS NULL) art FROM orders o LEFT JOIN users u ON u.id=o.user_id WHERE o.status='paye' AND o.paid_at BETWEEN ? AND ? AND o.act_id IN("+inl(actsOf(q))+")) w WHERE w.name IS NOT NULL GROUP BY w.name ORDER BY ca DESC").all(...winRange(from,to,q.query.win))))});
// statistiques des serveurs par table, sur la période : commandes, articles, ventes, durée moyenne d'occupation
app.get('/api/report/waiter-tables',auth('admin'),(q,s)=>{const d=today(),from=/^\d{4}-\d{2}-\d{2}$/.test(q.query.from||'')?q.query.from:d,to=/^\d{4}-\d{2}-\d{2}$/.test(q.query.to||'')?q.query.to:d;
 s.json(db.prepare("SELECT w.name,w.tbl,COUNT(*) n,SUM(w.ca) ca,SUM(w.art) art,ROUND(SUM(w.ca)*1.0/COUNT(*)) avg,ROUND(AVG(w.mins)) mins FROM (SELECT COALESCE(o.waiter_name,CASE WHEN u.role='serveur' THEN u.name END,'(sans serveur)') name,o.table_name tbl,(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id) ca,(SELECT COALESCE(SUM(l.qty),0) FROM order_lines l WHERE l.order_id=o.id AND l.side_of IS NULL) art,(julianday(o.paid_at)-julianday(o.created_at))*1440 mins FROM orders o LEFT JOIN users u ON u.id=o.user_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN("+inl(actsOf(q))+")) w GROUP BY w.name,w.tbl ORDER BY w.name,ca DESC").all(from,to))});
app.get('/api/report/waiter-days',auth('admin'),(q,s)=>{const d=today(),from=/^\d{4}-\d{2}-\d{2}$/.test(q.query.from||'')?q.query.from:d,to=/^\d{4}-\d{2}-\d{2}$/.test(q.query.to||'')?q.query.to:d;
 s.json(db.prepare("SELECT w.day,w.name,COUNT(*) n,SUM(w.ca) ca,COUNT(DISTINCT w.tbl) tables FROM (SELECT date(o.paid_at) day,COALESCE(o.waiter_name,CASE WHEN u.role='serveur' THEN u.name END,'(sans serveur)') name,o.table_name tbl,(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id) ca FROM orders o LEFT JOIN users u ON u.id=o.user_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN("+inl(actsOf(q))+")) w GROUP BY w.day,w.name ORDER BY w.day DESC").all(from,to))});
app.get('/api/waiters',auth('caisse','principal','serveur'),(q,s)=>s.json(waiterList()));
app.get('/api/me',auth(),(q,s)=>s.json(meOf(q.user)));
app.get('/api/events',auth(),(q,s)=>{s.set({'Content-Type':'text/event-stream','Cache-Control':'no-cache',Connection:'keep-alive'});s.write('retry: 2000\n\n');clients.add(s);q.on('close',()=>clients.delete(s))});
// --- Menu & stock
const AVAIL="(SELECT MIN(CAST(st.qty/r.qty+0.000001 AS INT)) FROM recipes r JOIN stock st ON st.ing_id=r.ing_id JOIN ingredients g ON g.id=r.ing_id WHERE r.item_id=i.id AND COALESCE(g.no_block,CASE g.kind WHEN 'ingredient' THEN 1 ELSE 0 END)=0)";
// seuil d'alerte exprimé en unités vendables (le plus contraignant des ingrédients de la recette)
const LOWQ="(SELECT MAX(CAST(st.min_qty/r.qty+0.000001 AS INT)) FROM recipes r JOIN stock st ON st.ing_id=r.ing_id JOIN ingredients g ON g.id=r.ing_id WHERE r.item_id=i.id AND COALESCE(g.no_block,CASE g.kind WHEN 'ingredient' THEN 1 ELSE 0 END)=0)";
const okImg=v=>{if(v===undefined)return undefined;if(v===null||v==='')return null;if(typeof v!=='string'||!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(v)||v.length>450000)throw new Error('Image invalide ou trop lourde');return v};
const setImg=(id,v)=>{v=okImg(v);if(v!==undefined)db.prepare('UPDATE items SET image=? WHERE id=?').run(v,id)};
const noImg=i=>{const{image,...r}=i;return{...r,img:image?1:0}};
app.get('/api/items/:id/img',auth(),(q,s)=>{const m=/^data:image\/(png|jpeg|webp);base64,(.+)$/.exec(db.prepare('SELECT image FROM items WHERE id=?').get(q.params.id)?.image||'');if(!m)return s.status(404).end();s.set({'Content-Type':'image/'+m[1],'Cache-Control':'private, max-age=86400'});s.send(Buffer.from(m[2],'base64'))});
app.get('/api/menu',auth(),(q,s)=>{const items=db.prepare(`SELECT i.*,${AVAIL} avail,${LOWQ} lowq,CASE WHEN i.sold_out=date('now','localtime') THEN 1 ELSE 0 END sold FROM items i WHERE i.active=1 AND i.category<>'accomp' ORDER BY category,name`).all().map(i=>{if(i.sold)i.avail=0;const sd=i.category==='plat'?sideCfg(i.id):[];if(i.role==='formule')i.gf=gfOf(i.id);return noImg(sd.length?{...i,sides:sd}:i)}),
 kits=db.prepare(`SELECT k.id kit_id,k.name,k.qty kit_qty,k.price,i.id item_id,i.act_id,(i.image IS NOT NULL AND i.image<>'') img,${AVAIL} mavail FROM kits k JOIN items i ON i.id=k.item_id WHERE k.active=1 AND i.active=1 ORDER BY i.name,k.qty`).all()
  .map(k=>({id:-k.kit_id,kit:1,name:k.name,category:'kit',price:k.price,kit_qty:k.kit_qty,item_id:k.item_id,img:k.img,act_id:k.act_id,mavail:k.mavail,avail:k.mavail===null?null:Math.floor(k.mavail/k.kit_qty)}));
 s.json([...items,...kits])});
app.get('/api/stock',auth(),(q,s)=>s.json(stockRows(actsOf(q))));
const ingOf=(q,id)=>{const g=db.prepare('SELECT * FROM ingredients WHERE id=?').get(id);if(!g)throw new Error('Produit introuvable');return g};
const qty=v=>{v=+v;if(!(v>0))throw new Error('Quantité invalide');return v};
app.post('/api/stock/:id/receive',auth(),H(q=>{needStock(q);const g=ingOf(q,q.params.id);move(g.act_id,g.id,qty(q.body.qty),'reception',null,null,q.user.id,q.body.note)}));
app.post('/api/stock/:id/loss',auth(),H(q=>{needStock(q);const g=ingOf(q,q.params.id),v=qty(q.body.qty),cur=db.prepare('SELECT qty FROM stock WHERE ing_id=?').get(g.id).qty;if(v>cur)throw new Error('La perte dépasse le stock disponible ('+cur+' unité(s))');move(g.act_id,g.id,-v,'perte',null,null,q.user.id,q.body.note||'Perte/casse')}));
db.exec(`CREATE TABLE IF NOT EXISTS inventories(id INTEGER PRIMARY KEY,user_id INTEGER,note TEXT,lines TEXT,created_at TEXT DEFAULT(datetime('now','localtime')))`);try{db.exec('ALTER TABLE inventories ADD COLUMN kind TEXT')}catch(e){}
const noPrincipal=q=>{if(q.user.role==='principal'){const e=new Error("Accès réservé au gérant");e.status=403;throw e}};
const INV_KINDS={boisson:'des boissons',ingredient:'des ingrédients',glace:'des glaces'};
const invReport=id=>{const r=db.prepare('SELECT i.*,u.name cashier FROM inventories i LEFT JOIN users u ON u.id=i.user_id WHERE i.id=?').get(id);if(!r)throw new Error('Inventaire introuvable');const b=brand();const L=JSON.parse(r.lines),kd=r.kind||(L[0]&&L.every(x=>x.kind===L[0].kind)?L[0].kind:'');return{id:r.id,kind:kd,kindLabel:INV_KINDS[kd]||'',date:r.created_at,cashier:r.cashier||'',note:r.note||'',brand:b.name,hasLogo:b.hasLogo,v:b.v,lines:L}};
app.post('/api/stock/inventory',auth(),H(q=>{noPrincipal(q);needStock(q);const KD=String(q.body.kind||'');if(KD&&!INV_KINDS[KD])throw new Error("Les plats ne font pas l'objet d'un inventaire : leur vente est suivie dans le tableau de bord");const cs=Array.isArray(q.body.counts)?q.body.counts:[];const lines=[];
 if(q.body.mode==='add'){let n=0;   // ajout : la quantité tapée s'AJOUTE au stock (elle ne remplace pas l'ancien)
  for(const c of cs){if(c.qty===''||c.qty===null||c.qty===undefined)continue;const v=+c.qty;if(!(v>=0))throw new Error('Quantité invalide');if(!v)continue;const g=db.prepare('SELECT * FROM ingredients WHERE id=? AND deleted=0').get(c.id);if(!g||g.kind==='plat'||(KD&&g.kind!==KD))continue;
   move(g.act_id,g.id,r6(v),'reception',null,null,q.user.id,'Ajout au stock : +'+v+(g.per_bac?' bac(s)':' unité(s)'));n++}
  if(!n)throw new Error('Saisissez au moins une quantité à ajouter');return{added:n}}
 for(const c of cs){if(c.qty===''||c.qty===null||c.qty===undefined)continue;const v=+c.qty;if(!(v>=0))throw new Error('Quantité invalide');const g=db.prepare('SELECT * FROM ingredients WHERE id=? AND deleted=0').get(c.id);if(!g||g.kind==='plat'||(KD&&g.kind!==KD))continue;const cur=db.prepare('SELECT qty FROM stock WHERE ing_id=?').get(g.id)?.qty;if(cur===undefined)continue;const d=r6(v-cur);
  if(d!==0)move(g.act_id,g.id,d,'inventaire',null,null,q.user.id,'Inventaire général : '+v+(g.per_bac?' bac(s)':' unité(s)')+' compté(s)');lines.push({name:g.name,kind:g.kind,before:r2(cur),counted:v,diff:r2(d),cost:g.cost||0})}
 if(!lines.length)throw new Error('Saisissez au moins une quantité comptée');
 const id=Number(db.prepare('INSERT INTO inventories(user_id,note,lines,kind) VALUES(?,?,?,?)').run(q.user.id,String(q.body.note||'').slice(0,200),JSON.stringify(lines),KD||null).lastInsertRowid);return{id}}));
app.get('/api/stock/inventories',auth(),(q,s)=>{try{noPrincipal(q);needStock(q);s.json(db.prepare('SELECT i.id,i.created_at,u.name cashier,i.lines,i.kind FROM inventories i LEFT JOIN users u ON u.id=i.user_id ORDER BY i.id DESC LIMIT 30').all().map(r=>{const L=JSON.parse(r.lines);return{id:r.id,created_at:r.created_at,cashier:r.cashier,kindLabel:INV_KINDS[r.kind||(L[0]&&L[0].kind)]||'',n:L.length,ecarts:L.filter(x=>x.diff!==0).length}}))}catch(e){s.status(e.status||400).json({error:e.message})}});
app.get('/api/stock/inventories/:id',auth(),(q,s)=>{try{noPrincipal(q);needStock(q);s.json(invReport(+q.params.id))}catch(e){s.status(e.status||404).json({error:e.message})}});
app.get('/api/stock/inventories/:id/pdf',auth(),(q,s)=>{try{noPrincipal(q);needStock(q);const r=invReport(+q.params.id),L=r.lines,pad=(a,b)=>String(a).slice(0,34).padEnd(36)+b,fx=n=>String(n).padStart(9);
 const cu=[{t:'RAPPORT D\'INVENTAIRE '+(r.kindLabel||'').toUpperCase().replace(/É/g,'E'),b:1,size:12,lh:16},{t:'Fait par : '+r.cashier+' - '+r.date.slice(8,10)+'/'+r.date.slice(5,7)+'/'+r.date.slice(0,4)+' '+r.date.slice(11,16)},{sp:6},{rule:1},{t:pad('Produit','')+fx('Systeme')+fx('Compte')+fx('Ecart'),b:1},{rule:1},
  ...L.map(x=>({t:pad(x.name,'')+fx(x.before)+fx(x.counted)+fx((x.diff>0?'+':'')+x.diff),b:x.diff!==0})),{rule:1},
  {t:'Produits comptes : '+L.length+' - avec ecart : '+L.filter(x=>x.diff!==0).length,b:1},
  {t:'Valeur manquante : '+fF(L.filter(x=>x.diff<0).reduce((a,x)=>a-x.diff*x.cost,0))+'   Valeur en exces : '+fF(L.filter(x=>x.diff>0).reduce((a,x)=>a+x.diff*x.cost,0))},{sp:30},{t:'Le responsable                          Le gerant'}];
 s.set({'Content-Type':'application/pdf','Content-Disposition':'attachment; filename="inventaire.pdf"'});s.send(makePdf({brand:r.brand,hasLogo:r.hasLogo,custom:cu}))}catch(e){s.status(e.status||404).json({error:e.message})}});
app.post('/api/stock/:id/count',auth(),H(q=>{noPrincipal(q);needStock(q);const g=ingOf(q,q.params.id),v=+q.body.qty;if(!(v>=0))throw new Error('Quantité invalide');const cur=db.prepare('SELECT qty FROM stock WHERE ing_id=?').get(g.id).qty;if(r6(v-cur)!==0)move(g.act_id,g.id,r6(v-cur),'inventaire',null,null,q.user.id,'Inventaire : '+v+' unité(s) comptée(s)')}));
// --- Commandes
const ACTIVE="o.status IN ('attente','accepte','pret','refuse','ouvert')";
// --- Impayés / crédits : commande pas encore payée, mise en crédit par la caissière, ou d'une journée de service passée.
// La journée de service commence à 6 h (réglage day_start) : une commande de 1 h du matin appartient encore à la veille au soir.
const dayStart=()=>{const h=/^\d{1,2}:\d{2}$/.test(setting('day_start','06:00'))?setting('day_start','06:00'):'06:00';return db.prepare("SELECT CASE WHEN time('now','localtime')<time(?) THEN datetime(date('now','localtime','-1 day')||' '||?) ELSE datetime(date('now','localtime')||' '||?) END d").get(h+':00',h+':00',h+':00').d};
const IMPAYE=()=>`(COALESCE(o.credit,0)=1 OR o.created_at<'${dayStart()}')`;
const PENDING="o.status IN ('accepte','pret','ouvert') AND COALESCE(o.prepaid,0)=0";
app.get('/api/orders',auth(),(q,s)=>{const ds=dayStart();s.json(full(ACTIVE+` AND o.act_id IN(${inl(actsOf(q))})`).map(o=>({...o,impaye:['accepte','pret','ouvert'].includes(o.status)&&!o.prepaid&&(!!o.credit||String(o.created_at)<ds)})))});
// Le crédit est réservé à quelques personnes (par défaut : Madame, Monsieur, Informaticien). Le gérant peut changer la liste dans Paramètres › Crédits.
const CREDIT_PEOPLE=()=>[...new Set(String(setting('credit_people','Madame,Monsieur,Informaticien')).split(/[,;\n]/).map(x=>x.replace(/\s+/g,' ').trim().slice(0,30)).filter(Boolean))].slice(0,10);
const credKey=v=>String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
const CREDIT_LIMIT=()=>Math.max(0,Math.round(+setting('credit_limit','10000')||0));
const nameKey=v=>String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-z0-9]+/gi,' ').trim().toLowerCase().replace(/^(m|mr|mme|mlle|monsieur|madame|mademoiselle) /,'');
const creditOrders=()=>db.prepare(`SELECT o.id,o.client,o.created_at,o.table_name,(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id) v FROM orders o WHERE ${PENDING} AND ${IMPAYE()} AND o.client IS NOT NULL AND o.client<>''`).all();
const creditDue=(name,except)=>{const k=nameKey(name);return creditOrders().filter(x=>x.id!==except&&nameKey(x.client)===k).reduce((a,x)=>a+x.v,0)};
// clients en crédit : regroupés par nom (« M. Yao » = « yao »), avec ce qu'ils doivent et ce qui leur reste
app.get('/api/credits/clients',auth('caisse','principal','admin'),(q,s)=>{const lim=CREDIT_LIMIT(),G={};for(const x of creditOrders()){const k=nameKey(x.client);const g=G[k]=G[k]||{name:x.client,due:0,n:0,oldest:x.created_at};g.due+=x.v;g.n++;if(x.created_at<g.oldest)g.oldest=x.created_at}
 s.json({limit:lim,people:CREDIT_PEOPLE(),clients:Object.values(G).map(g=>({...g,left:lim?Math.max(0,lim-g.due):null,over:lim>0&&g.due>lim})).sort((a,b)=>b.due-a.due)})});
app.get('/api/settings/credit',auth('admin'),(q,s)=>s.json({limit:CREDIT_LIMIT(),people:CREDIT_PEOPLE()}));
app.post('/api/settings/credit',auth('admin'),H(q=>{const v=Math.round(+q.body.limit);if(!(v>=0)||v>100000000)throw new Error('Plafond invalide');setSetting('credit_limit',String(v));
 if(q.body.people!==undefined){const L=[...new Set((Array.isArray(q.body.people)?q.body.people:String(q.body.people).split(/[,;\n]/)).map(x=>String(x).replace(/\s+/g,' ').trim().slice(0,30)).filter(Boolean))].slice(0,10);if(!L.length)throw new Error('Indiquez au moins une personne autorisée au crédit');setSetting('credit_people',L.join(','))}
 return{limit:v,people:CREDIT_PEOPLE()}}));
app.get('/api/settings/free-dish-caisse',auth('admin'),(q,s)=>s.json({on:setting('free_dish_caisse','0')==='1'}));
app.post('/api/settings/free-dish-caisse',auth('admin'),H(q=>{setSetting('free_dish_caisse',q.body.on?'1':'0');return{on:!!q.body.on}}));
app.post('/api/settings/wavefee',auth('admin'),H(q=>{const v=+q.body.pct;if(!(v>=0&&v<=10))throw new Error('Pourcentage invalide (0 à 10)');setSetting('wave_fee_pct',String(v));return{pct:v}}));
// --- Échange de boisson APRÈS paiement : le client change 1 ou 2 boissons avant de partir.
// L'ancienne boisson revient en stock, la nouvelle sort du stock, la différence de prix est encaissée (ou remboursée) ;
// la commande reste payée, son total et ses paiements restent égaux, et l'échange est tracé dans les modifications.
app.post('/api/orders/:id/exchange',auth('caisse','principal'),H(q=>{const o=get(q,q.params.id);
 if(o.status!=='paye')throw new Error("Seule une commande déjà payée peut faire l'objet d'un échange");
 const l=o.lines.find(x=>x.id===+q.body.line_id&&!x.side_of);if(!l)throw new Error('Article introuvable : rechargez la page');
 if(l.category!=='boisson')throw new Error('Seules les boissons peuvent être échangées');
 if(l.kit_id)throw new Error('Cette boisson fait partie d\'une promotion (kit) : demandez au gérant');
 const n=Math.round(+q.body.qty||1);if(!(n>=1)||n>l.qty)throw new Error('Quantité invalide (maximum '+l.qty+')');
 const it=db.prepare("SELECT * FROM items WHERE id=? AND active=1 AND deleted=0 AND category='boisson'").get(+q.body.to_item);if(!it)throw new Error('Choisissez la nouvelle boisson');
 if(it.id===l.item_id)throw new Error('Choisissez une autre boisson');
 const diff=n*(it.price-l.price),mode=q.body.mode;
 if(diff!==0&&!MODES.includes(mode))throw new Error(diff>0?'Choisissez comment le client paie la différence (Wave, OM ou Espèces)':'Choisissez comment la différence est remboursée');
 need({...o,lines:[{...l,qty:n}]},false).forEach(x=>move(o.act_id,x.ing,x.q,'echange',o.id,x.item,q.user.id,'Échange après paiement : retour en stock'));
 const out=need({...o,lines:[{item_id:it.id,qty:n,units:1,category:'boisson'}]},false);
 if(!o.override){const lack=lacking(o.act_id,out);if(lack.length)throw stockErr(lack)}
 out.forEach(x=>move(o.act_id,x.ing,-x.q,'vente',o.id,x.item,q.user.id,'Échange après paiement'));
 if(n===l.qty)db.prepare('UPDATE order_lines SET item_id=?,price=?,label=NULL,done=1 WHERE id=?').run(it.id,it.price,l.id);
 else{db.prepare('UPDATE order_lines SET qty=qty-? WHERE id=?').run(n,l.id);db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,done) VALUES(?,?,?,?,1)').run(o.id,it.id,n,it.price)}
 if(diff!==0)db.prepare('INSERT INTO payments(order_id,act_id,user_id,mode,amount) VALUES(?,?,?,?,?)').run(o.id,o.act_id,q.user.id,mode,diff);
 const ML={wave:'Wave',om:'Orange Money',cash:'espèces'};
 db.prepare('INSERT INTO order_edits(order_id,user_id,detail) VALUES(?,?,?)').run(o.id,q.user.id,'Échange après paiement : '+n+' × '+l.name+' → '+n+' × '+it.name+(diff>0?' (+'+fmt(diff)+' encaissés en '+ML[mode]+')':diff<0?' ('+fmt(-diff)+' remboursés en '+ML[mode]+')':' (même prix)'));
 db.prepare('UPDATE orders SET edited=COALESCE(edited,0)+1 WHERE id=?').run(o.id);
 return{id:o.id,diff}}));
// --- Plat épuisé : la cuisine (ou la caisse) marque un plat comme épuisé pour la journée ; il se remet en vente tout seul le lendemain
app.post('/api/items/:id/soldout',auth('caisse','principal','cuisine'),H(q=>{const it=db.prepare("SELECT id,name FROM items WHERE id=? AND deleted=0 AND category<>'accomp'").get(q.params.id);if(!it)throw new Error('Article introuvable');
 db.prepare("UPDATE items SET sold_out=? WHERE id=?").run(q.body.on?db.prepare("SELECT date('now','localtime') d").get().d:null,it.id);return{id:it.id,name:it.name,on:!!q.body.on}}));
app.post('/api/orders/:id/credit',auth('caisse','principal'),H(q=>{const o=get(q,q.params.id);if(!['accepte','pret','ouvert'].includes(o.status)||o.prepaid)throw new Error('Seule une commande pas encore payée peut être mise en crédit');
 let c=cleanClient(q.body.client)||(/^Client \d+$/.test(o.client||'')?'':o.client||'');if(!c)throw new Error('Indiquez le nom du client qui doit payer');const on=q.body.off?0:1;
 if(on){const P=CREDIT_PEOPLE(),p=P.find(x=>credKey(x)===credKey(c));if(!p)throw new Error('Le crédit est réservé à : '+P.join(', ')+'. Choisissez l\'une de ces personnes.');c=p}   // seules ces personnes ont droit au crédit
 // plafond de crédit par personne (par nom) : ce qu'elle doit déjà + cette commande
 const lim=CREDIT_LIMIT(),due=creditDue(c,o.id),amt=total(o);if(on&&lim>0&&due+amt>lim)throw new Error(`Limite de crédit dépassée : ${c} doit déjà ${fmt(due)} (limite ${fmt(lim)} par personne). Cette commande de ${fmt(amt)} ferait ${fmt(due+amt)}. Il reste ${fmt(Math.max(0,lim-due))} de crédit possible.`);
 db.prepare("UPDATE orders SET credit=?,credit_by=CASE WHEN ?=1 THEN ? END,credit_at=CASE WHEN ?=1 THEN datetime('now','localtime') ELSE NULL END,client=?,served_at=COALESCE(served_at,CASE WHEN ?=1 THEN datetime('now','localtime') END) WHERE id=?").run(on,on,q.user.id,on,c,on,o.id);
 db.prepare('INSERT INTO order_edits(order_id,user_id,detail) VALUES(?,?,?)').run(o.id,q.user.id,on?'Mise en crédit au nom de '+c:'Retirée des crédits');return{id:o.id,client:c,credit:on}}));
// --- Plat saisi à la caisse (pas d'inventaire en cuisine) : la caissière tape le nom et le prix ; la ligne va sur
// l'addition et le bon de cuisine comme un plat, sans aucun stock. Toutes ces lignes s'appuient sur un article caché.
const FREE_NAME='Plat saisi à la caisse';
function FREE_ID(){const r=db.prepare("SELECT id FROM items WHERE ref='__PLAT_LIBRE__'").get();if(r)return r.id;
 return Number(db.prepare("INSERT INTO items(name,category,price,active,ref,deleted) VALUES(?,'plat',0,0,'__PLAT_LIBRE__',1)").run(FREE_NAME).lastInsertRowid)}
function freeDish(l,u){if(u&&u.role!=='admin'&&setting('free_dish_caisse','0')!=='1')throw new Error('Plat saisi à la main : réservé au gérant. Choisissez le plat dans la liste.');const name=String(l.name||'').replace(/\s+/g,' ').trim().slice(0,60),price=Math.round(+l.price);
 if(name.length<2)throw new Error('Plat saisi : écrivez le nom du plat');if(!(price>=0)||price>1000000)throw new Error('Plat saisi : prix invalide pour « '+name+' »');
 if(setting('free_dish','1')==='0')throw new Error('La saisie libre des plats est désactivée');return{name,price}}
const insLines=(id,u)=>{const ins=db.prepare("INSERT INTO order_lines(order_id,item_id,qty,price) SELECT ?,id,?,price FROM items WHERE id=? AND active=1 AND category<>'accomp'"),
  insK=db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,units,kit_id,label) SELECT ?,k.item_id,?,k.price,k.qty,k.id,k.name FROM kits k JOIN items i ON i.id=k.item_id WHERE k.id=? AND k.active=1 AND i.active=1');
 return lines=>{for(const l of lines){const n=Math.max(1,Math.round(+l.qty||1));if(l.free){const f=freeDish(l,u);db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,label) VALUES(?,?,?,?,?)').run(id,FREE_ID(),n,f.price,f.name);continue}if(l.kit_id){if(!insK.run(id,n,+l.kit_id).changes)throw new Error('Article ou kit introuvable ou retiré de la vente')}
  else{const so=db.prepare("SELECT name FROM items WHERE id=? AND sold_out=date('now','localtime')").get(+l.item_id);if(so)throw new Error(so.name+' est épuisé : choisissez autre chose');const r=ins.run(id,n,+l.item_id);if(!r.changes)throw new Error('Article ou kit introuvable ou retiré de la vente');const lid=Number(r.lastInsertRowid);sidesFor(id,lid,+l.item_id,n,l.sides);glaceFor(id,lid,+l.item_id,n,l.glace)}}}};
// --- Kit automatique : sur UNE commande, les bouteilles d'une même boisson sont regroupées en kits dès qu'on atteint
// la quantité du kit (ex. 7 Guinness avec un kit de 3 = 2 kits + 1 Guinness). Même calcul que le panier de la caisse.
const KIT_AUTO=()=>setting('kit_auto','1')!=='0';
function kitify(oid){if(!KIT_AUTO())return false;let ch=false;
 const L=db.prepare("SELECT l.*,i.price unit_price FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=? AND i.category='boisson' AND l.side_of IS NULL AND l.side_kind IS NULL").all(oid);
 const groups={};for(const l of L){const k=l.item_id+'|'+(l.done?1:0);(groups[k]=groups[k]||[]).push(l)}
 for(const G of Object.values(groups)){const it=G[0].item_id,kits=db.prepare('SELECT k.* FROM kits k JOIN items i ON i.id=k.item_id WHERE k.item_id=? AND k.active=1 AND i.active=1 ORDER BY k.qty DESC').all(it);if(!kits.length)continue;
  let U=G.reduce((t,l)=>t+l.qty*(l.kit_id?(l.units||1):1),0);const want=[];for(const k of kits){const c=Math.floor(U/k.qty);if(c>0){want.push({k,c});U-=c*k.qty}}
  const cur=G.filter(l=>l.kit_id).map(l=>l.kit_id+':'+l.qty).sort().join(),nw=want.map(w=>w.k.id+':'+w.c).sort().join(),loose=G.filter(l=>!l.kit_id).reduce((t,l)=>t+l.qty,0);
  if(cur===nw&&loose===U&&G.filter(l=>!l.kit_id).length<=1)continue;
  const unit=G.find(l=>!l.kit_id)?.price??G[0].unit_price,done=G[0].done?1:0;G.forEach(l=>db.prepare('DELETE FROM order_lines WHERE id=?').run(l.id));
  for(const w of want)db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,units,kit_id,label,done) VALUES(?,?,?,?,?,?,?,?)').run(oid,it,w.c,w.k.price,w.k.qty,w.k.id,w.k.name,done);
  if(U>0)db.prepare('INSERT INTO order_lines(order_id,item_id,qty,price,done) VALUES(?,?,?,?,?)').run(oid,it,U,unit,done);ch=true}
 return ch}
const cleanClient=v=>String(v||'').replace(/\s+/g,' ').trim().slice(0,30);
// plusieurs clients à la même table : chacun a sa commande (« Client 1 », « Client 2 »… ou son prénom) et paie la sienne
function nameClient(id,table,given){if(!table||table==='À emporter'){if(given)db.prepare('UPDATE orders SET client=? WHERE id=?').run(given,id);return}
 const others=db.prepare(`SELECT id,client FROM orders o WHERE ${ACTIVE} AND o.table_name=? AND o.id<>? AND COALESCE(o.prepaid,0)=0 AND NOT ${IMPAYE()} ORDER BY o.id`).all(table,id);
 if(!others.length){if(given)db.prepare('UPDATE orders SET client=? WHERE id=?').run(given,id);return}
 others.forEach((o,i)=>{if(!o.client)db.prepare('UPDATE orders SET client=? WHERE id=?').run('Client '+(i+1),o.id)});
 const used=new Set(db.prepare(`SELECT client FROM orders o WHERE ${ACTIVE} AND o.table_name=? AND o.id<>? AND NOT ${IMPAYE()}`).all(table,id).map(x=>String(x.client||'').toLowerCase()));let n=others.length+1;while(used.has(('client '+n)))n++;
 db.prepare('UPDATE orders SET client=? WHERE id=?').run(given||'Client '+n,id)}
const addPays=(o,P,uid)=>P.forEach(p=>db.prepare('INSERT INTO payments(order_id,act_id,user_id,mode,amount) VALUES(?,?,?,?,?)').run(o.id,o.act_id,uid,p.mode,p.amount));
app.post('/api/orders',auth('caisse','principal','serveur'),H(q=>{if(q.user.role==='serveur'){q.body.later=true;delete q.body.prepaid;delete q.body.payments}const{table,lines,payments,override}=q.body,act=needAct(q);if(!lines?.length)throw new Error('Commande vide');
 const id=db.prepare("INSERT INTO orders(table_name,status,user_id,act_id) VALUES(?,'attente',?,?)").run(table||'À emporter',q.user.id,act).lastInsertRowid;setWaiter(id,q);insLines(id,q.user)(lines);kitify(id);addWater(id,act,table);nameClient(id,table||'À emporter',cleanClient(q.body.client));
 const o=full('o.id=?',id)[0],lack=lacking(act,[...need(o,true),...need(o,false)].filter(n=>!n.off)),food=o.lines.some(l=>l.category==='plat');
 if(lack.length){if(override&&canOv(q.user)){db.prepare('UPDATE orders SET override=1 WHERE id=?').run(id);o.override=1}else throw stockErr(lack)}
 if(!food&&q.body.later){consume(o,false,q.user.id);db.prepare("UPDATE orders SET status='ouvert' WHERE id=?").run(id)}  // mise de côté : le client paiera après
 else if(!food){const P=cleanPayments(total(o),payments);consume(o,false,q.user.id);pay(o,P,q.user.id)}
 else if(q.body.prepaid){const P=cleanPayments(total(o),payments);consume(o,false,q.user.id);addPays(o,P,q.user.id);db.prepare('UPDATE orders SET prepaid=1 WHERE id=?').run(id)}  // événement : payé avant d'être servi
 if(food&&PAPER()){consume(o,true,q.user.id);consume(o,false,q.user.id);db.prepare("UPDATE orders SET status='accepte',kitchen_at=datetime('now','localtime'),kalerts=0 WHERE id=?").run(id);if(q.body.prepaid)markReady(id);setImmediate(()=>kprintOrder(id))}   // cuisine sans écran : acceptée d'office, bon imprimé
 return{id,paper:food&&PAPER()}}));
// --- Petite eau offerte : 1 par commande de plats servie à table (pas à emporter), sortie du stock, 0 F ; jamais bloquante
const addWater=(id,act,table)=>{const it=+setting('water_item','0');if(setting('water_on','0')!=='1'||!it||!table||table==='À emporter')return;
 if(!db.prepare("SELECT 1 FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=? AND i.category='plat'").get(id))return;
 const r=db.prepare('SELECT ing_id FROM recipes WHERE item_id=?').get(it);if(!r||lacking(act,[{ing:r.ing_id,q:1}]).length)return;
 db.prepare("INSERT INTO order_lines(order_id,item_id,qty,price,label,side_kind) VALUES(?,?,1,0,'Eau offerte','offert')").run(id,it)};
// --- Cuisine sans écran : impression du bon sur l'imprimante réseau de la cuisine
if(!db.prepare("SELECT 1 FROM settings WHERE key='subcat_v1'").get()){for(const it of db.prepare("SELECT id,name FROM items WHERE category='boisson' AND subcat IS NULL").all()){const g=guessSub(it.name);if(g)db.prepare('UPDATE items SET subcat=? WHERE id=?').run(g,it.id)}setSetting('subcat_v1','1')}
const PAPER=()=>setting('kitchen_mode','papier')==='papier';
if(!db.prepare("SELECT 1 FROM settings WHERE key='paper_only_v1'").get()){setSetting('kitchen_mode','papier');setSetting('paper_only_v1','1')}
const markReady=id=>{const P=db.prepare('SELECT mode,SUM(amount) amount FROM payments WHERE order_id=? GROUP BY mode HAVING SUM(amount)>0').all(id);db.prepare("UPDATE orders SET status='paye',mode=?,paid_at=datetime('now','localtime') WHERE id=?").run(P.length>1?'mixte':P[0]?.mode||'cash',id)};
const kopt=()=>({cols:+setting('kprinter_cols','48')||48,brand:brand().name});
// Le bon sort en DEUX exemplaires : CUISINE sur l'imprimante de la cuisine, CAISSE sur l'imprimante de la caisse (celle du rapport de 23h59).
// Ce qui n'a pas d'imprimante réseau est imprimé par le navigateur de la caisse (voir brand().kprinter / brand().cprinter).
async function kprintOrder(id,reprint,after){const ip=setting('kprinter_ip',''),cc=cpCfg();if(!ip&&(reprint||!cc.ip))return{ok:false,error:"Pas d'imprimante de cuisine réseau configurée"};let o=full('o.id=?',id)[0];if(!o)return{ok:false,error:'Commande introuvable'};
 if(after){const keep=new Set(o.lines.filter(l=>l.id>after).map(l=>l.id));o={...o,lines:o.lines.filter(l=>keep.has(l.id))}}
 let r=ip?await KP.send(ip,+setting('kprinter_port','9100')||9100,KP.ticket(o,{...kopt(),reprint,ajout:!!after,copy:'CUISINE',cook:kCook()})):{ok:true};
 if(cc.ip&&!reprint){const r2=await KP.send(cc.ip,cc.port,KP.ticket(o,{cols:cc.cols,brand:brand().name,ajout:!!after,copy:'CAISSE'}));if(!r2.ok){console.log('Imprimante caisse (bon CAISSE) :',r2.error);if(!ip)r=r2}}
 try{db.prepare("UPDATE orders SET kprint=?,kprint_at=datetime('now','localtime') WHERE id=?").run(r.ok?'ok':'err:'+r.error,id);push()}catch(e){}if(!r.ok)console.log('Imprimante cuisine :',r.error);return r}
// nom de la cuisinière (imprimé avec la toque sur le bon CUISINE) : celle qui est connectée, sinon le compte cuisine
app.get('/api/kitchen/cook',auth('caisse','principal','serveur','cuisine','admin'),(q,s)=>s.json({name:kCook()}));
app.post('/api/orders/:id/kprint',auth('caisse','principal','serveur'),async(q,s)=>{try{get(q,+q.params.id);const r=await kprintOrder(+q.params.id,true);s.status(r.ok?200:502).json(r.ok?{ok:1}:{error:r.error})}catch(e){s.status(400).json({error:e.message})}});

app.post('/api/orders/:id/add',auth('caisse','principal','serveur'),H(q=>{const o=get(q,q.params.id);if(!['ouvert','accepte','pret'].includes(o.status)||o.prepaid)throw new Error("On ne peut ajouter qu'à une commande en cours, pas encore payée");if(!q.body.lines?.length)throw new Error('Rien à ajouter');
 const mx=db.prepare('SELECT COALESCE(MAX(id),0) m FROM order_lines WHERE order_id=?').get(o.id).m;insLines(o.id,q.user)(q.body.lines);
 const fresh=full('o.id=?',o.id)[0],n={...fresh,lines:fresh.lines.filter(l=>l.id>mx),override:q.body.override&&canOv(q.user)?1:0};
 const fd=n.lines.some(l=>l.category==='plat');if(fd&&!PAPER())throw new Error('Les plats ne peuvent pas être ajoutés à une commande mise de côté : faites une nouvelle commande');
 const lack=lacking(o.act_id,[...need(n,false),...need(n,true)].filter(x=>!x.off));if(lack.length&&!n.override)throw stockErr(lack);consume(n,false,q.user.id);if(fd)consume(n,true,q.user.id);if(n.override)db.prepare('UPDATE orders SET override=1 WHERE id=?').run(o.id);const kit=kitify(o.id);
 if(fd){const w="status='accepte' AND served_at IS NULL AND kitchen_at IS NOT NULL";db.prepare(`UPDATE orders SET kitchen_at=CASE WHEN ${w} THEN kitchen_at ELSE datetime('now','localtime') END,kalerts=CASE WHEN ${w} THEN kalerts ELSE 0 END,status='accepte',served_at=NULL WHERE id=?`).run(o.id);/* plats encore en préparation : le chrono continue */setImmediate(()=>kprintOrder(o.id,false,mx))}
 return{id:o.id,food:fd,after:mx,kit}}));
// --- Modifier une commande pas encore payée : changer le nombre de bouteilles, retirer une boisson (le client en veut une autre).
// Le stock des bouteilles retirées est remis ; les kits sont recalculés ; chaque modification est tracée.
const EDITABLE=['ouvert','accepte','pret','attente'];
app.post('/api/orders/:id/edit',auth('caisse','principal'),H(q=>{const o=get(q,q.params.id);if(!EDITABLE.includes(o.status)||o.prepaid)throw new Error("Seule une commande en cours, pas encore payée, peut être modifiée");
 const ch=Array.isArray(q.body.lines)?q.body.lines:[];if(!ch.length)throw new Error('Aucune modification');const log=[],gone=[];
 const why=String(q.body.reason||'').replace(/\s+/g,' ').trim().slice(0,120);
 const back=(l,n)=>{if(l.done&&n>0)for(const r of db.prepare('SELECT * FROM recipes WHERE item_id=?').all(l.item_id))move(o.act_id,r.ing_id,r6(r.qty*n*(l.units||1)),'vente',o.id,l.item_id,q.user.id,'Retour au stock : commande modifiée')};
 for(const c of ch){const l=o.lines.find(x=>x.id===+c.id);if(!l)throw new Error('Ligne introuvable : rechargez la caisse');
  if(l.side_of||l.side_kind==='offert')throw new Error('« '+l.name+' » se modifie avec son plat');
  const kids=o.lines.filter(x=>x.side_of===l.id),food=l.category==='plat'||l.category==='accomp';
  if(!food&&!['boisson','glace'].includes(l.category)||(!food&&kids.length))throw new Error('« '+l.name+" » ne peut pas être modifié ici");
  const per=l.kit_id?(l.units||1):1,before=l.qty*per,after=Math.round(+c.units);if(!(after>=0)||after>before)throw new Error('Quantité invalide pour « '+l.name+' » : pour en ajouter, utilisez ➕ Ajouter');if(after===before)continue;
  // plat : le client a changé d'avis → motif obligatoire, la cuisine est prévenue (bon « ANNULATION »)
  if(food){if(why.length<3)throw new Error("Indiquez le motif : le plat est peut-être déjà en préparation");
   if(kids.some(k=>(k.qty*after)%l.qty))throw new Error('« '+l.name+' » : avec ses accompagnements, retirez le plat en entier');
   for(const k of kids){const ka=k.qty*after/l.qty;back(k,k.qty-ka);if(ka)db.prepare('UPDATE order_lines SET qty=? WHERE id=?').run(ka,k.id);else db.prepare('DELETE FROM order_lines WHERE id=?').run(k.id)}
   back(l,before-after);if(after)db.prepare('UPDATE order_lines SET qty=? WHERE id=?').run(after,l.id);else db.prepare('DELETE FROM order_lines WHERE id=?').run(l.id);
   gone.push({qty:before-after,name:l.name,subs:kids.map(k=>k.name)});log.push('plat annulé : '+(before-after)+' × '+l.name+' (motif : '+why+')');continue}
  const base=db.prepare('SELECT name,price FROM items WHERE id=?').get(l.item_id);
  if(l.done)for(const r of db.prepare('SELECT * FROM recipes WHERE item_id=?').all(l.item_id))move(o.act_id,r.ing_id,r6(r.qty*(before-after)),'vente',o.id,l.item_id,q.user.id,'Retour au stock : commande modifiée');
  if(after===0)db.prepare('DELETE FROM order_lines WHERE id=?').run(l.id);
  else if(l.kit_id)db.prepare('UPDATE order_lines SET qty=?,price=?,units=NULL,kit_id=NULL,label=NULL WHERE id=?').run(after,base.price,l.id);   // kit entamé : bouteilles au prix normal, puis recalcul des kits
  else db.prepare('UPDATE order_lines SET qty=? WHERE id=?').run(after,l.id);
  log.push((after?before+' → '+after+' ':'retiré : '+before+' ')+'× '+(base?.name||l.name))}
 if(!log.length)throw new Error('Aucune modification');
 if(!db.prepare('SELECT 1 FROM order_lines WHERE order_id=?').get(o.id))throw new Error("La commande serait vide : utilisez plutôt « Annuler » (avec le motif)");
 kitify(o.id);db.prepare('INSERT INTO order_edits(order_id,user_id,detail) VALUES(?,?,?)').run(o.id,q.user.id,log.join(' ; '));db.prepare('UPDATE orders SET edited=COALESCE(edited,0)+1 WHERE id=?').run(o.id);
 if(gone.length&&!db.prepare("SELECT 1 FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=? AND i.category='plat'").get(o.id))db.prepare("UPDATE orders SET served_at=COALESCE(served_at,datetime('now','localtime')) WHERE id=?").run(o.id);   // plus aucun plat : plus d'alerte d'attente
 const n=full('o.id=?',o.id)[0];let note=null;if(gone.length&&PAPER()){note={kind:'annul',id:o.id,table:o.table_name,client:o.client,lines:gone,reason:why};setImmediate(()=>kNote(note))}
 return{id:o.id,total:total(n),log,note}}));
// --- Changer de table : le client s'est déplacé ; sa commande le suit (la cuisine est prévenue si des plats sont en cours)
app.post('/api/orders/:id/move',auth('caisse','principal','serveur'),H(q=>{const o=get(q,q.params.id);if(!EDITABLE.includes(o.status)||o.prepaid)throw new Error('Seule une commande en cours, pas encore payée, peut changer de table');
 const to=String(q.body.table||'').replace(/\s+/g,' ').trim().slice(0,40);if(!to)throw new Error('Choisissez la nouvelle table');if(to.toLowerCase()===String(o.table_name).toLowerCase())throw new Error('La commande est déjà à cette table');
 const from=o.table_name,auto=/^Client \d+$/.test(o.client||''),keep=auto?'':(o.client||'');db.prepare('UPDATE orders SET table_name=?,client=NULL WHERE id=?').run(to,o.id);nameClient(o.id,to,keep);
 // à l'ancienne table, s'il ne reste qu'un client nommé automatiquement, il redevient « la table »
 const left=db.prepare(`SELECT id,client FROM orders o WHERE ${ACTIVE} AND o.table_name=?`).all(from);if(left.length===1&&/^Client \d+$/.test(left[0].client||''))db.prepare('UPDATE orders SET client=NULL WHERE id=?').run(left[0].id);
 db.prepare('INSERT INTO order_edits(order_id,user_id,detail) VALUES(?,?,?)').run(o.id,q.user.id,'Changement de table : '+from+' → '+to);
 const n=full('o.id=?',o.id)[0],pl=n.lines.filter(l=>l.category==='plat'&&!l.side_of);let note=null;
 if(PAPER()&&pl.length&&o.status!=='ouvert'&&!o.served_at){note={kind:'move',id:o.id,from,table:to,client:n.client,lines:pl.map(l=>({qty:l.qty,name:l.name}))};setImmediate(()=>kNote(note))}
 return{id:o.id,table:to,client:n.client,note}}));
async function kNote(n){clients.forEach(c=>{try{c.write('data: '+JSON.stringify({t:'knote',...n})+'\n\n')}catch(e){}});const ip=setting('kprinter_ip','');if(!ip)return;const r=await KP.send(ip,+setting('kprinter_port','9100')||9100,KP.note(n,kopt()));if(!r.ok)console.log('Imprimante cuisine (note) :',r.error)}
// --- Diviser l'addition par articles : la personne paie seulement ce qu'elle a consommé (son propre reçu) ;
// ses articles passent sur une nouvelle commande payée, le reste de la commande reste ouvert pour les autres.
app.post('/api/orders/:id/split',auth('caisse','principal'),H(q=>{const o=get(q,q.params.id);if(!['ouvert','accepte','pret'].includes(o.status)||o.prepaid)throw new Error('Seule une commande en cours, pas encore payée, peut être divisée');
 const sel=(Array.isArray(q.body.lines)?q.body.lines:[]).map(x=>({id:+x.id,n:Math.round(+x.qty)})).filter(x=>x.n>0);if(!sel.length)throw new Error('Cochez au moins un article à payer');
 const plan=[];for(const x of sel){const l=o.lines.find(y=>y.id===x.id&&!y.side_of);if(!l)throw new Error('Article introuvable : rechargez la caisse');if(x.n>l.qty)throw new Error('Quantité trop grande pour « '+l.name+' »');
  const kids=o.lines.filter(c=>c.side_of===l.id);if(x.n<l.qty&&kids.some(c=>(c.qty*x.n)%l.qty))throw new Error('« '+l.name+' » : avec ses accompagnements, il faut le prendre en entier');plan.push({l,n:x.n,kids})}
 const keep=o.lines.filter(l=>!l.side_of).reduce((t,l)=>t+l.qty,0)-plan.reduce((t,p)=>t+p.n,0);if(keep<=0)throw new Error("Tout est sélectionné : utilisez simplement « Encaisser »");
 const nid=Number(db.prepare("INSERT INTO orders(table_name,status,user_id,act_id,client,override,waiter_name) VALUES(?,'ouvert',?,?,?,?,?)").run(o.table_name,q.user.id,o.act_id,cleanClient(q.body.client)||((o.client||'')+' · part').replace(/^ · /,'').slice(0,30),o.override?1:0,o.waiter_name||null).lastInsertRowid);
 for(const c of['waiter_uid','waiter_wid'])try{db.prepare(`UPDATE orders SET ${c}=(SELECT ${c} FROM orders WHERE id=?) WHERE id=?`).run(o.id,nid)}catch(e){}
 const mv=(l,n)=>{if(n>=l.qty){db.prepare('UPDATE order_lines SET order_id=? WHERE id=?').run(nid,l.id);return l.id}db.prepare('UPDATE order_lines SET qty=qty-? WHERE id=?').run(n,l.id);
  const c=db.prepare('SELECT * FROM order_lines WHERE id=?').get(l.id);delete c.id;c.order_id=nid;c.qty=n;const k=Object.keys(c);return Number(db.prepare(`INSERT INTO order_lines(${k.join()}) VALUES(${k.map(()=>'?').join()})`).run(...k.map(x=>c[x])).lastInsertRowid)};
 for(const p of plan){const nl=mv(p.l,p.n);for(const c of p.kids){const cid=mv(c,c.qty*p.n/p.l.qty);db.prepare('UPDATE order_lines SET side_of=? WHERE id=?').run(nl,cid)}}
 // les mouvements de stock déjà faits suivent les articles (pour une éventuelle annulation de la commande d'origine)
 const n=full('o.id=?',nid)[0];for(const l of n.lines.filter(l=>l.done))for(const r of db.prepare('SELECT * FROM recipes WHERE item_id=?').all(l.item_id)){const qq=r6(r.qty*l.qty*(l.units||1));db.prepare("INSERT INTO stock_moves(act_id,ing_id,qty,reason,order_id,item_id,user_id,note,cost) SELECT act_id,ing_id,?,reason,?,item_id,user_id,'Addition divisée',cost FROM stock_moves WHERE order_id=? AND item_id=? AND ing_id=? AND reason='vente' LIMIT 1").run(-qq,nid,o.id,l.item_id,r.ing_id);
  db.prepare("INSERT INTO stock_moves(act_id,ing_id,qty,reason,order_id,item_id,user_id,note,cost) SELECT act_id,ing_id,?,reason,order_id,item_id,user_id,'Addition divisée',cost FROM stock_moves WHERE order_id=? AND item_id=? AND ing_id=? AND reason='vente' LIMIT 1").run(qq,o.id,l.item_id,r.ing_id)}
 const P=cleanPayments(total(n),q.body.payments);consume(n,false,q.user.id);consume(n,true,q.user.id);pay(n,P,q.user.id);
 db.prepare('INSERT INTO order_edits(order_id,user_id,detail) VALUES(?,?,?)').run(o.id,q.user.id,'Addition divisée : '+n.lines.filter(l=>!l.side_of).map(l=>l.qty+' × '+l.name).join(', ')+' payé à part (commande #'+nid+', '+fmt(total(n))+')');
 const rest=full('o.id=?',o.id)[0];return{id:nid,total:total(n),rest:total(rest)}}));
// noms déjà saisis (les plus fréquents d'abord) avec leur dernier prix : la caissière n'a plus qu'à toucher
app.get('/api/free-dishes',auth(),(q,s)=>{const id=db.prepare("SELECT id FROM items WHERE ref='__PLAT_LIBRE__'").get()?.id;if(!id)return s.json([]);
 s.json(db.prepare("SELECT l.label name,COUNT(*) n,(SELECT l2.price FROM order_lines l2 WHERE l2.item_id=? AND l2.label=l.label ORDER BY l2.id DESC LIMIT 1) price FROM order_lines l WHERE l.item_id=? AND l.label IS NOT NULL GROUP BY lower(l.label) ORDER BY n DESC,name LIMIT 40").all(id,id))});
app.get('/api/orders/:id/edits',auth('caisse','principal','admin'),(q,s)=>{try{const o=get(q,+q.params.id);s.json(db.prepare('SELECT e.detail,e.created_at,u.name who FROM order_edits e LEFT JOIN users u ON u.id=e.user_id WHERE e.order_id=? ORDER BY e.id').all(o.id))}catch(e){s.status(400).json({error:e.message})}});
app.post('/api/orders/:id/client',auth('caisse','principal','serveur'),H(q=>{const o=get(q,q.params.id);if(!EDITABLE.includes(o.status))throw new Error('Commande déjà réglée');const c=cleanClient(q.body.client);if(!c)throw new Error('Indiquez le nom du client');db.prepare('UPDATE orders SET client=? WHERE id=?').run(c,o.id)}));
// le serveur a apporté les plats : fin des alertes de la cuisine
app.post('/api/orders/:id/served',auth('caisse','principal','serveur'),H(q=>{const o=get(q,q.params.id);if(!['accepte','pret'].includes(o.status))throw new Error('Commande déjà réglée ou annulée');
 db.prepare("UPDATE orders SET status=CASE WHEN status='accepte' THEN 'pret' ELSE status END,served_at=datetime('now','localtime') WHERE id=?").run(o.id)}));
// toutes les 10 min d'attente : « Awa ! La Table 3 attend son Alloco poulet depuis 10 minutes. » (ticket en cuisine + message à la caisse)
// alerte d'attente : on appelle la cuisinière par son nom, avec la table et le plat
// ex : « Awa ! La Table 3 attend son Alloco poulet depuis 10 minutes. »
const kCook=()=>db.prepare("SELECT u.name FROM sessions s JOIN users u ON u.id=s.user_id WHERE u.role='cuisine' ORDER BY s.expires_at DESC LIMIT 1").get()?.name||db.prepare("SELECT name FROM users WHERE role='cuisine' ORDER BY id LIMIT 1").get()?.name||'Cuisine';
const kDish=d=>{const L=d.map(x=>(x.qty>1?'ses '+x.qty+' ':'son ')+x.name);return L.length>1?L.slice(0,-1).join(', ')+' et '+L.at(-1):L[0]||'son repas'};
const kMsg=(cook,table,dishes,min)=>`${cook} ! La ${table} attend ${kDish(dishes)} depuis ${min} minutes.`;
const kWait=()=>{if(!PAPER())return;const L=db.prepare("SELECT id,table_name,kalerts,CAST((julianday('now','localtime')-julianday(kitchen_at))*1440 AS INT) mn FROM orders WHERE status='accepte' AND served_at IS NULL AND kitchen_at IS NOT NULL AND kitchen_at>=datetime('now','localtime','-6 hours')").all();
 for(const o of L){const k=Math.floor(o.mn/10);if(k<1||k<=o.kalerts)continue;db.prepare('UPDATE orders SET kalerts=? WHERE id=?').run(k,o.id);const dishes=db.prepare("SELECT SUM(l.qty) qty,COALESCE(l.label,i.name) name FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=? AND i.category='plat' AND l.side_of IS NULL GROUP BY lower(COALESCE(l.label,i.name)) ORDER BY MIN(l.id)").all(o.id),cook=kCook(),msg=kMsg(cook,o.table_name,dishes,k*10);
  const ip=setting('kprinter_ip','');if(ip)KP.send(ip,+setting('kprinter_port','9100')||9100,KP.alert({id:o.id,table:o.table_name,min:k*10,cook,dishes},kopt())).then(r=>{if(!r.ok)console.log('Alerte cuisine non imprimée :',r.error)});
  clients.forEach(c=>c.write('data: '+JSON.stringify({t:'kalert',id:o.id,table:o.table_name,min:k*10,msg,cook,dishes})+'\n\n'))}};
setInterval(()=>{try{kWait()}catch(e){console.log(e.message)}},+process.env.KWAIT_MS||30000);
const get=(q,id)=>{const o=full('o.id=?',id)[0];if(!o)throw new Error('Commande introuvable');if(!allowedIds(q.user).includes(o.act_id))throw new Error("Cette commande appartient à une activité qui ne vous est pas affectée");return o};
app.post('/api/orders/:id/decision',auth('cuisine'),H(q=>{const o=get(q,q.params.id);if(o.status!=='attente')throw new Error('Déjà traitée');
 if(q.body.ok){consume(o,true,q.user.id);db.prepare("UPDATE orders SET status='accepte' WHERE id=?").run(o.id)}else db.prepare("UPDATE orders SET status='refuse',reason=? WHERE id=?").run(q.body.reason||'Indisponible',o.id)}));
// commandes de plats payées à la caisse : la cuisine les voit en vert « PAYÉ » jusqu'à ce que la cuisinière appuie sur OK
app.get('/api/kitchen/paid',auth('cuisine','admin','principal'),(q,s)=>s.json(full(`o.status='paye' AND COALESCE(o.k_paid_ok,0)=0 AND o.paid_at>=datetime('now','localtime','-12 hours') AND EXISTS(SELECT 1 FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=o.id AND i.category='plat') AND o.act_id IN(${inl(actsOf(q))})`)));
app.post('/api/orders/:id/paid-ok',auth('cuisine'),H(q=>{const o=get(q,q.params.id);db.prepare("UPDATE orders SET k_paid_ok=1,served_at=COALESCE(served_at,datetime('now','localtime')) WHERE id=?").run(o.id)}));
app.post('/api/orders/:id/ready',auth('cuisine'),H(q=>{const o=get(q,q.params.id);if(o.status!=='accepte')return;
 if(o.prepaid){const P=db.prepare('SELECT mode,SUM(amount) amount FROM payments WHERE order_id=? GROUP BY mode HAVING SUM(amount)>0').all(o.id);db.prepare("UPDATE orders SET status='paye',mode=?,paid_at=datetime('now','localtime') WHERE id=?").run(P.length>1?'mixte':P[0]?.mode||'cash',o.id)}
 else db.prepare("UPDATE orders SET status='pret' WHERE id=?").run(o.id)}));
// --- Pourboires : le client laisse un pourboire à la serveuse de sa table (pas compté dans les ventes)
const tipsBy=(from,to,where,args)=>db.prepare(`SELECT waiter_name name,COUNT(*) n,SUM(amount) total,SUM(CASE WHEN mode='cash' THEN amount ELSE 0 END) cash,SUM(CASE WHEN mode='wave' THEN amount ELSE 0 END) wave,SUM(CASE WHEN mode='om' THEN amount ELSE 0 END) om FROM tips WHERE created_at BETWEEN ? AND ?${where} GROUP BY lower(waiter_name) ORDER BY total DESC`).all(from,to,...args);
function withTips(from,to,q,rows){const T=tipsBy(from+' 00:00:00',to+' 23:59:59',` AND act_id IN(${inl(actsOf(q))})`,[]);
 for(const t of T){const r=rows.find(x=>String(x.name).toLowerCase()===String(t.name).toLowerCase());if(r){r.tips=t.total;r.tips_n=t.n}else rows.push({name:t.name,n:0,ca:0,art:0,avg:0,tips:t.total,tips_n:t.n})}return rows}
app.post('/api/tips',auth('caisse','principal'),H(q=>{const o=get(q,q.body.order_id),a=Math.round(+q.body.amount||0),m=String(q.body.mode||'cash');
 if(!(a>0&&a<=1e6))throw new Error('Montant du pourboire invalide');if(!['cash','wave','om'].includes(m))throw new Error('Mode de paiement du pourboire invalide');
 const w=String(q.body.waiter_name||o.waiter_name||'').trim().slice(0,60);if(!w)throw new Error('Choisissez la serveuse qui reçoit le pourboire');
 return{id:db.prepare('INSERT INTO tips(order_id,waiter_name,amount,mode,user_id,act_id) VALUES(?,?,?,?,?,?)').run(o.id,w,a,m,q.user.id,o.act_id).lastInsertRowid,waiter:w}}));
app.post('/api/orders/:id/pay',auth('caisse','principal'),H(q=>{const o=get(q,q.params.id);if(!['accepte','pret','ouvert'].includes(o.status))throw new Error('Commande non acceptée par la cuisine');if(o.prepaid)throw new Error('Cette commande est déjà payée (événement)');
 const P=cleanPayments(total(o),q.body.payments);if(o.status!=='ouvert'){if(q.body.override&&canOv(q.user)){db.prepare('UPDATE orders SET override=1 WHERE id=?').run(o.id);o.override=1}
 consume(o,false,q.user.id)}pay(o,P,q.user.id)}));
app.post('/api/orders/:id/cancel',auth('caisse','principal'),H(q=>{const o=get(q,q.params.id);const why=String(q.body?.reason||'').trim();if(['ouvert','accepte','pret'].includes(o.status)&&why.length<3)throw new Error("Motif d'annulation obligatoire (au moins 3 caractères)");if(why)db.prepare('UPDATE orders SET cancel_reason=? WHERE id=?').run(why.slice(0,200),o.id);if(!['attente','refuse','ouvert'].includes(o.status)&&!(PAPER()&&['accepte','pret'].includes(o.status)))throw new Error('Plat déjà préparé : annulation impossible');
 // boissons déjà sorties du stock (mise de côté / événement) : on les remet ; paiement d'avance : remboursement enregistré
 db.prepare("SELECT ing_id,SUM(qty) q FROM stock_moves WHERE order_id=? AND reason='vente' GROUP BY ing_id").all(o.id).forEach(m=>db.prepare('UPDATE stock SET qty=ROUND(qty-?,6) WHERE ing_id=?').run(m.q,m.ing_id));db.prepare("DELETE FROM stock_moves WHERE order_id=? AND reason='vente'").run(o.id);
 if(o.prepaid)db.prepare('SELECT mode,SUM(amount) a FROM payments WHERE order_id=? GROUP BY mode').all(o.id).forEach(p=>{if(p.a>0)db.prepare('INSERT INTO payments(order_id,act_id,user_id,mode,amount) VALUES(?,?,?,?,?)').run(o.id,o.act_id,q.user.id,p.mode,-p.a)});
 db.prepare("UPDATE orders SET status='annule' WHERE id=?").run(o.id)}));
// ===== Ventes faites hors ligne (serveur injoignable) : envoyées par la caisse au retour de la connexion =====
for(const c of['offline INTEGER DEFAULT 0','offline_uid TEXT'])try{db.exec('ALTER TABLE orders ADD COLUMN '+c)}catch(e){}
db.exec('CREATE UNIQUE INDEX IF NOT EXISTS ux_ord_offline ON orders(offline_uid) WHERE offline_uid IS NOT NULL');
app.post('/api/offline/sync',auth('caisse','principal'),H(q=>{const b=q.body,uid=String(b.uid||'').slice(0,60);if(!/^[\w-]{8,60}$/.test(uid))throw new Error('Vente hors ligne invalide');
 const done=db.prepare('SELECT id FROM orders WHERE offline_uid=?').get(uid);if(done)return{id:done.id,already:1};   // déjà reçue : pas de doublon
 if(!Array.isArray(b.lines)||!b.lines.length)throw new Error('Vente hors ligne vide');
 const at=/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(b.at||'')?b.at:null;if(!at)throw new Error('Heure de vente invalide');
 const act=needAct(q),id=db.prepare("INSERT INTO orders(table_name,status,user_id,act_id,created_at,offline,offline_uid) VALUES(?,'attente',?,?,?,1,?)").run(String(b.table||'À emporter').slice(0,40),q.user.id,act,at,uid).lastInsertRowid;
 setWaiter(id,q);insLines(id,q.user)(b.lines);
 const o=full('o.id=?',id)[0],lack=lacking(act,[...need(o,true),...need(o,false)]);
 if(lack.length){db.prepare('UPDATE orders SET override=1 WHERE id=?').run(id);o.override=1}   // vendu malgré un stock insuffisant : signalé « hors stock »
 consume(o,false,q.user.id);consume(o,true,q.user.id);
 db.prepare("UPDATE stock_moves SET created_at=? WHERE order_id=?").run(at,id);
 const tot=total(o),m={};(b.payments||[]).forEach(p=>{const a=Math.round(+p.amount||0);if(a>0&&MODES.includes(p.mode))m[p.mode]=(m[p.mode]||0)+a});
 const P=Object.entries(m).map(([mode,amount])=>({mode,amount})),paid=P.reduce((a,p)=>a+p.amount,0);if(!P.length)throw new Error('Vente hors ligne sans paiement');
 pay(o,P,q.user.id);
 db.prepare("UPDATE orders SET paid_at=?,receipt_n=?,receipt_at=CASE WHEN ?>0 THEN ? END,reason=? WHERE id=?").run(at,b.printed?1:0,b.printed?1:0,at,paid!==tot?'Hors ligne : payé '+paid+' F pour un total de '+tot+' F (prix changé entre-temps)':null,id);
 db.prepare('UPDATE payments SET created_at=? WHERE order_id=?').run(at,id);
 return{id,override:o.override?1:0,diff:paid-tot}}));
// gestion des serveurs par le gérant
const wStats=id=>db.prepare("SELECT COUNT(*) n,MAX(paid_at) last FROM orders WHERE waiter_wid=? AND status='paye'").get(id);
app.get('/api/waiters/full',auth('admin'),(q,s)=>s.json({waiters:db.prepare('SELECT * FROM waiters ORDER BY active DESC,name').all().map(w=>({...w,...wStats(w.id)})),
 accounts:db.prepare("SELECT u.id,u.name,u.username,u.active,(SELECT COUNT(*) FROM orders o WHERE (o.waiter_uid=u.id OR o.user_id=u.id) AND o.status='paye') n FROM users u WHERE u.role='serveur' ORDER BY u.name").all()}));
const wClean=b=>{const name=String(b.name||'').trim().replace(/\s+/g,' ').slice(0,40);if(name.length<2)throw new Error('Indiquez le nom du serveur');const phone=String(b.phone||'').trim().slice(0,30)||null;return{name,phone}};
const wDup=(name,id)=>{if(db.prepare('SELECT 1 FROM waiters WHERE lower(name)=lower(?) AND id<>?').get(name,id||0)||db.prepare("SELECT 1 FROM users WHERE role='serveur' AND lower(name)=lower(?)").get(name))throw new Error('Un serveur porte déjà le nom « '+name+' »')};
app.post('/api/waiters',auth('admin'),H(q=>{const w=wClean(q.body);wDup(w.name);return{id:db.prepare('INSERT INTO waiters(name,phone) VALUES(?,?)').run(w.name,w.phone).lastInsertRowid}}));
app.put('/api/waiters/:id',auth('admin'),H(q=>{const id=+q.params.id,x=db.prepare('SELECT * FROM waiters WHERE id=?').get(id);if(!x)throw new Error('Serveur introuvable');
 if(q.body.active!==undefined&&q.body.name===undefined){db.prepare('UPDATE waiters SET active=? WHERE id=?').run(q.body.active?1:0,id);return}
 const w=wClean(q.body);wDup(w.name,id);db.prepare('UPDATE waiters SET name=?,phone=? WHERE id=?').run(w.name,w.phone,id);
 if(w.name!==x.name)db.prepare('UPDATE orders SET waiter_name=? WHERE waiter_wid=?').run(w.name,id)}));   // le nouveau nom suit son historique (classement)
app.delete('/api/waiters/:id',auth('admin'),H(q=>{const id=+q.params.id,x=db.prepare('SELECT * FROM waiters WHERE id=?').get(id);if(!x)throw new Error('Serveur introuvable');
 if(db.prepare("SELECT 1 FROM orders WHERE waiter_wid=? AND status IN('attente','accepte','pret','ouvert')").get(id))throw new Error('« '+x.name+' » a une commande en cours : encaissez-la ou annulez-la d\'abord');
 db.prepare('DELETE FROM waiters WHERE id=?').run(id);return{n:wStats(id).n}}));   // les ventes passées gardent son nom
// ===== Pointage du personnel (code, empreinte) : voir pointage.js =====
require('./pointage')({app,db,auth,H,brand,XLSX,crypto,bcrypt,ck,hashTok});
app.get('/pointage',(q,s)=>{s.set('Cache-Control','no-cache');s.sendFile(path.join(__dirname,'public','pointage.html'))});
// --- Historique des ventes et clôtures de caisse
app.get('/api/sales',auth('caisse','principal'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,mine=q.user.role!=='admin'?` AND o.user_id=${+q.user.id}`:'';
 s.json(db.prepare(`SELECT o.id,o.table_name,o.paid_at,o.act_id,a.name act_name,u.name cashier,o.override,o.receipt_n,o.dup_n,o.waiter_name,o.offline FROM orders o JOIN activities a ON a.id=o.act_id LEFT JOIN users u ON u.id=o.user_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${inl(actsOf(q))})${mine} ORDER BY o.id DESC LIMIT 300`).all(from,to)
  .map(o=>({...o,lines:db.prepare('SELECT l.id,l.item_id,l.qty,l.price,l.side_of,l.kit_id,i.category,COALESCE(l.label,i.name) name FROM order_lines l JOIN items i ON i.id=l.item_id WHERE order_id=?').all(o.id),pays:db.prepare('SELECT mode,amount FROM payments WHERE order_id=?').all(o.id)})))});
// --- Monnaie rendue par Wave : le client paie 1 500 F avec un billet de 10 000 F ; la caissière garde le billet et lui
// envoie les 8 500 F de monnaie par Wave (frais à la charge du restaurant). Le tiroir a donc 8 500 F d'espèces EN PLUS,
// et le compte Wave 8 500 F + frais EN MOINS : la clôture en tient compte pour que l'écart de caisse reste juste.
db.exec(`CREATE TABLE IF NOT EXISTS cash_swaps(id INTEGER PRIMARY KEY,user_id INTEGER,act_id INTEGER,order_id INTEGER,cash_in INTEGER,wave_out INTEGER,fee INTEGER DEFAULT 0,phone TEXT,created_at TEXT DEFAULT(datetime('now','localtime')))`);
for(const c of['no_block INTEGER'])try{db.exec('ALTER TABLE ingredients ADD COLUMN '+c)}catch(e){}   // NULL = automatique : un ingrédient de cuisine ne bloque jamais la vente, une boisson oui
try{db.exec('ALTER TABLE items ADD COLUMN sold_out TEXT')}catch(e){}
try{db.exec('ALTER TABLE items ADD COLUMN prep_min INTEGER')}catch(e){}   // temps de préparation d'un plat, en minutes (affiché en cuisine et sur le bon)   // date du jour où la cuisine a marqué le plat « épuisé »
for(const c of['swap_cash INTEGER DEFAULT 0','swap_wave INTEGER DEFAULT 0','swap_fee INTEGER DEFAULT 0','last_swap_id INTEGER DEFAULT 0','sales_cash INTEGER','sales_wave INTEGER','counted_wave INTEGER','counted_om INTEGER'])try{db.exec('ALTER TABLE closures ADD COLUMN '+c)}catch(e){}
const WAVE_FEE=()=>Math.max(0,Math.min(10,+setting('wave_fee_pct','1')||0));
app.post('/api/cash-swap',auth('caisse','principal'),H(q=>{const b=q.body,amt=Math.round(+b.amount),oid=+b.order_id||null;if(!(amt>0)||amt>1000000)throw new Error('Montant de monnaie invalide');
 let act=null;if(oid){const o=db.prepare('SELECT act_id FROM orders WHERE id=?').get(oid);if(!o)throw new Error('Commande introuvable');act=o.act_id}else act=actsOf(q)[0];
 const fee=b.fee===undefined||b.fee===null||b.fee===''?Math.ceil(amt*WAVE_FEE()/100):Math.max(0,Math.round(+b.fee)),phone=String(b.phone||'').replace(/[^\d+ ]/g,'').slice(0,20)||null;
 const id=Number(db.prepare('INSERT INTO cash_swaps(user_id,act_id,order_id,cash_in,wave_out,fee,phone) VALUES(?,?,?,?,?,?,?)').run(q.user.id,act,oid,amt,amt,fee,phone).lastInsertRowid);
 if(fee>0)try{db.prepare("INSERT INTO expenses(act_id,category,label,amount,date,user_id) VALUES(?,?,?,?,date('now','localtime'),?)").run(act,'Frais Wave','Frais Wave : monnaie '+amt+' F rendue par Wave'+(oid?' (commande #'+oid+')':''),fee,q.user.id)}catch(e){}
 return{id,amount:amt,fee}}));
app.get('/api/cash-swaps',auth('caisse','principal','admin'),(q,s)=>{const d=today();s.json(db.prepare(`SELECT w.*,u.name cashier FROM cash_swaps w LEFT JOIN users u ON u.id=w.user_id WHERE date(w.created_at) BETWEEN ? AND ? AND w.act_id IN(${inl(actsOf(q))}) ORDER BY w.id DESC`).all(q.query.from||d,q.query.to||d))});
const sumSwaps=(uid,act,last)=>db.prepare('SELECT COALESCE(MAX(id),?) last,COALESCE(SUM(cash_in),0) c,COALESCE(SUM(wave_out),0) w,COALESCE(SUM(fee),0) f FROM cash_swaps WHERE user_id=? AND act_id=? AND id>?').get(last,uid,act,last);
const sumPays=(uid,act)=>{const lastSw=db.prepare('SELECT COALESCE(MAX(last_swap_id),0) m FROM closures WHERE user_id=? AND act_id=?').get(uid,act).m,sw=sumSwaps(uid,act,lastSw);const r0=sumPays0(uid,act);
 // espèces attendues dans le tiroir = espèces des ventes + monnaie gardée ; Wave = ventes Wave − monnaie envoyée − frais
 return{...r0,sales_cash:r0.cash,sales_wave:r0.wave,cash:r0.cash+sw.c,wave:r0.wave-sw.w-sw.f,swap_cash:sw.c,swap_wave:sw.w,swap_fee:sw.f,last_swap_id:sw.last,n:r0.n||(sw.c?1:0)}};
const sumPays0=(uid,act)=>{const last=db.prepare('SELECT COALESCE(MAX(last_payment_id),0) m FROM closures WHERE user_id=? AND act_id=?').get(uid,act).m;
 const r=db.prepare(`SELECT COALESCE(MAX(id),0) lastp,COUNT(DISTINCT order_id) n,COALESCE(SUM(amount),0) total,COALESCE(SUM(CASE WHEN mode='wave' THEN amount END),0) wave,COALESCE(SUM(CASE WHEN mode='om' THEN amount END),0) om,COALESCE(SUM(CASE WHEN mode='cash' THEN amount END),0) cash FROM payments WHERE user_id=? AND act_id=? AND id>?`).get(uid,act,last);return{...r,other:r.total-r.wave-r.om-r.cash}};
app.get('/api/closures/preview',auth('caisse','principal'),(q,s)=>s.json(actsOf(q).map(a=>({act_id:a,act_name:actName(a),...sumPays(q.user.id,a)})).filter(r=>r.n>0)));
app.post('/api/closures',auth('caisse','principal'),H(q=>{let n=0;const ids=[];for(const a of actsOf(q)){const r=sumPays(q.user.id,a);if(!r.n)continue;const c=q.body.counted?.[a];
 if(c!==undefined&&c!==null&&c!==''&&(!Number.isFinite(+c)||+c<0))throw new Error('Montant compté invalide : il ne peut pas être négatif');
 const cw=q.body.counted_wave?.[a],co=q.body.counted_om?.[a],cv=x=>{if(x===undefined||x===null||x==='')return null;if(!Number.isFinite(+x)||+x<0)throw new Error('Montant Wave / Orange Money invalide : il ne peut pas être négatif');return Math.round(+x)};
 db.prepare('INSERT INTO closures(user_id,act_id,last_payment_id,n,total,wave,om,cash,other,counted_cash,note,swap_cash,swap_wave,swap_fee,last_swap_id,sales_cash,sales_wave,counted_wave,counted_om) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)').run(q.user.id,a,r.lastp,r.n,r.total,r.wave,r.om,r.cash,r.other,c===undefined||c===null||c===''?null:Math.round(+c),q.body.note||null,r.swap_cash,r.swap_wave,r.swap_fee,r.last_swap_id,r.sales_cash,r.sales_wave,cv(cw),cv(co)).lastInsertRowid;ids.push(Number(db.prepare('SELECT MAX(id) m FROM closures').get().m));n++}
 if(!n)throw new Error('Aucune vente à clôturer');return{closed:n,ids}}));

// --- Rapport de vente de la journée (par clôture) : JSON + PDF
const closureReport=(q)=>{const ids=String(q.query.ids||'').split(',').map(Number).filter(Boolean).slice(0,20);if(!ids.length)throw new Error('Clôture introuvable');
 const rows=db.prepare(`SELECT c.*,a.name act_name,u.name cashier FROM closures c JOIN activities a ON a.id=c.act_id LEFT JOIN users u ON u.id=c.user_id WHERE c.id IN(${ids.map(()=>'?').join(',')}) ORDER BY c.id`).all(...ids).filter(c=>q.user.role==='admin'||c.user_id===q.user.id);if(!rows.length)throw new Error('Clôture introuvable');
 const items={};for(const c of rows){const prev=db.prepare('SELECT COALESCE(MAX(last_payment_id),0) m FROM closures WHERE user_id=? AND act_id=? AND id<?').get(c.user_id,c.act_id,c.id).m;
  for(const l of db.prepare(`SELECT COALESCE(l.label,i.name) name,SUM(l.qty) qty,SUM(l.qty*l.price) amt FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id IN(SELECT DISTINCT order_id FROM payments WHERE user_id=? AND act_id=? AND id>? AND id<=?) GROUP BY COALESCE(l.label,i.name) ORDER BY 2 DESC`).all(c.user_id,c.act_id,prev,c.last_payment_id)){const k=items[l.name]||(items[l.name]={name:l.name,qty:0,amt:0});k.qty+=l.qty;k.amt+=l.amt}}
 const b=brand();return{brand:b.name,hasLogo:b.hasLogo,v:b.v,cashier:rows[0].cashier,date:rows[rows.length-1].created_at,closures:rows.map(c=>({id:c.id,act_name:c.act_name,n:c.n,total:c.total,wave:c.wave,om:c.om,cash:c.cash,other:c.other,counted_cash:c.counted_cash,swap_cash:c.swap_cash||0,swap_fee:c.swap_fee||0})),items:Object.values(items).sort((x,y)=>y.qty-x.qty)}};
const fF=n=>String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g,' ')+' F';
function pngForPdf(){const m=/^data:image\/png;base64,(.+)$/.exec(setting('logo'));if(!m)return null;try{const z=require('zlib'),B=Buffer.from(m[1],'base64');let p=8,w=0,h=0,bd=0,ct=0,il=0;const id=[];while(p<B.length){const len=B.readUInt32BE(p),t=B.toString('latin1',p+4,p+8),d=B.subarray(p+8,p+8+len);if(t==='IHDR'){w=d.readUInt32BE(0);h=d.readUInt32BE(4);bd=d[8];ct=d[9];il=d[12]}else if(t==='IDAT')id.push(d);p+=12+len}
 if(bd!==8||il||(ct!==2&&ct!==6))return null;const bp=ct===2?3:4,raw=z.inflateSync(Buffer.concat(id)),st=w*bp,out=Buffer.alloc(h*st);
 for(let y=0;y<h;y++){const ft=raw[y*(st+1)];for(let x=0;x<st;x++){const v=raw[y*(st+1)+1+x],a=x>=bp?out[y*st+x-bp]:0,b=y?out[(y-1)*st+x]:0,c=x>=bp&&y?out[(y-1)*st+x-bp]:0;let r;if(ft===0)r=v;else if(ft===1)r=v+a;else if(ft===2)r=v+b;else if(ft===3)r=v+((a+b)>>1);else{const pp=a+b-c,pa=Math.abs(pp-a),pb=Math.abs(pp-b),pc=Math.abs(pp-c);r=v+(pa<=pb&&pa<=pc?a:pb<=pc?b:c)}out[y*st+x]=r&255}}
 const rgb=Buffer.alloc(w*h*3),al=ct===6?Buffer.alloc(w*h):null;for(let i=0;i<w*h;i++){rgb[i*3]=out[i*bp];rgb[i*3+1]=out[i*bp+1];rgb[i*3+2]=out[i*bp+2];if(al)al[i]=out[i*bp+3]}
 return{w,h,rgb:z.deflateSync(rgb),al:al&&z.deflateSync(al)}}catch(e){return null}}
function makePdf(r){const z=require('zlib'),W=595,H=842,M=50,CW=6,LH=13,logo=r.hasLogo?pngForPdf():null,pages=[];let cur=null,y=0;
 const np=()=>{cur=[];pages.push(cur);y=H-M};np();
 const esc=t=>Buffer.from(String(t).replace(/[\u202f\u00a0]/g,' ').replace(/[^\x20-\xff]/g,'?'),'latin1').toString('latin1').replace(/([\\()])/g,'\\$1');
 const line=(t,o={})=>{const sz=o.size||10;if(y<M+sz)np();cur.push(`BT /${o.b?'F2':'F1'} ${sz} Tf ${o.x||M} ${y} Td (${esc(t)}) Tj ET`);y-=o.lh||LH};
 const sp=n=>{y-=n};const rule=()=>{if(y<M+8)np();cur.push(`0.5 w ${M} ${y+4} m ${W-M} ${y+4} l S`);y-=6};
 const pad=(a,b,w=82)=>{a=String(a);b=String(b);return a+' '.repeat(Math.max(1,w-a.length-b.length))+b};
 let hasLogo=false;if(logo){const lh=60,lw=Math.round(logo.w*lh/logo.h);cur.push(`q ${lw} 0 0 ${lh} ${M} ${y-lh+8} cm /Im1 Do Q`);y-=lh+4;hasLogo=true}
 line(r.brand,{b:1,size:16,lh:20});if(r.custom){for(const c of r.custom){if(c.rule)rule();else if(c.sp)sp(c.sp);else line(c.t,{b:c.b,size:c.size,lh:c.lh})}}else{line('RAPPORT DE VENTE DE LA JOURNEE'.replace('JOURNEE','JOURNÉE'),{b:1,size:12,lh:16});line('Caissier(ère) : '+r.cashier);line('Date : '+r.date.slice(8,10)+'/'+r.date.slice(5,7)+'/'+r.date.slice(0,4)+' '+r.date.slice(11,16));sp(6);rule();
 const T={n:0,total:0};for(const c of r.closures){T.n+=c.n;T.total+=c.total;line(c.act_name+' - '+c.n+' vente(s)',{b:1,size:11,lh:16});line(pad('Total',fF(c.total)),{b:1});line(pad('Wave',fF(c.wave)));line(pad('Orange Money',fF(c.om)));line(pad('Espèces',fF(c.cash)));if(c.other)line(pad('Autres',fF(c.other)));
  if(c.swap_cash){line(pad(' dont monnaie rendue par Wave',fF(c.swap_cash)));line(pad(' (Wave diminué de '+fF(c.swap_cash+(c.swap_fee||0))+', frais compris)',''))}
  if(c.counted_cash!==null&&c.counted_cash!==undefined){line(pad('Espèces comptées',fF(c.counted_cash)));line(pad('Écart',(c.counted_cash-c.cash>0?'+':'')+fF(c.counted_cash-c.cash)),{b:1})}sp(4);rule()}
 if(r.closures.length>1){line(pad('TOTAL GÉNÉRAL ('+T.n+' ventes)',fF(T.total)),{b:1,size:11,lh:16});rule()}
 sp(4);line('Articles vendus',{b:1,size:11,lh:16});for(const x of r.items)line(pad(x.qty+' x '+x.name.slice(0,50),fF(x.amt)));sp(30);if(y<M+40)np();line(pad('La caissière','Le responsable'),{});}
 const objs=[];const add=s=>{objs.push(s);return objs.length};add('<< /Type /Catalog /Pages 2 0 R >>');add('PLACEHOLDER');const f1=add('<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>'),f2=add('<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold /Encoding /WinAnsiEncoding >>');
 let im='';if(hasLogo){let sm='';if(logo.al){const si=add({d:logo.al,h:`<< /Type /XObject /Subtype /Image /Width ${logo.w} /Height ${logo.h} /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode`});sm=` /SMask ${si} 0 R`}
  const ii=add({d:logo.rgb,h:`<< /Type /XObject /Subtype /Image /Width ${logo.w} /Height ${logo.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode${sm}`});im=` /XObject << /Im1 ${ii} 0 R >>`}
 const kids=[];for(const p of pages){const cs=z.deflateSync(Buffer.from(p.join('\n'),'latin1')),ci=add({d:cs,h:'<< /Filter /FlateDecode'}),pi=add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${W} ${H}] /Contents ${ci} 0 R /Resources << /Font << /F1 ${f1} 0 R /F2 ${f2} 0 R >>${im} >> >>`);kids.push(pi+' 0 R')}
 objs[1]=`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;
 const parts=[Buffer.from('%PDF-1.4\n')],offs=[];let len=parts[0].length;objs.forEach((o,i)=>{offs.push(len);const b=typeof o==='string'?Buffer.from(`${i+1} 0 obj\n${o}\nendobj\n`,'latin1'):Buffer.concat([Buffer.from(`${i+1} 0 obj\n${o.h} /Length ${o.d.length} >>\nstream\n`,'latin1'),o.d,Buffer.from('\nendstream\nendobj\n')]);parts.push(b);len+=b.length});
 let x=`xref\n0 ${objs.length+1}\n0000000000 65535 f \n`+offs.map(o=>String(o).padStart(10,'0')+' 00000 n \n').join('')+`trailer\n<< /Size ${objs.length+1} /Root 1 0 R >>\nstartxref\n${len}\n%%EOF`;parts.push(Buffer.from(x,'latin1'));return Buffer.concat(parts)}
app.get('/api/closures/report',auth('caisse','principal'),(q,s)=>{try{s.json(closureReport(q))}catch(e){s.status(404).json({error:e.message})}});
app.get('/api/closures/report.pdf',auth('caisse','principal'),(q,s)=>{try{const r=closureReport(q);s.set({'Content-Type':'application/pdf','Content-Disposition':'attachment; filename="rapport-ventes.pdf"'});s.send(makePdf(r))}catch(e){s.status(404).json({error:e.message})}});
app.get('/api/closures',auth('caisse','principal'),(q,s)=>{const d=today(),mine=q.user.role!=='admin'?` AND c.user_id=${+q.user.id}`:'';
 s.json(db.prepare(`SELECT c.*,a.name act_name,u.name cashier FROM closures c JOIN activities a ON a.id=c.act_id LEFT JOIN users u ON u.id=c.user_id WHERE date(c.created_at) BETWEEN ? AND ? AND c.act_id IN(${inl(actsOf(q))})${mine} ORDER BY c.id DESC LIMIT 200`).all(q.query.from||d,q.query.to||d))});
// --- Arrivages & achats : bon de commande (BC) → validation (réception en stock) → paiement
const bcNo=id=>'BC-'+String(id).padStart(5,'0');
const impFull=r=>{const lines=db.prepare('SELECT l.*,g.name,g.unit FROM import_lines l JOIN ingredients g ON g.id=l.ing_id WHERE import_id=?').all(r.id),value=lines.reduce((a,l)=>a+l.qty*l.unit_cost,0),total=Math.round(value+(r.transport||0)+(r.customs||0)),
 pays=db.prepare('SELECT p.*,u.name by_name FROM import_pays p LEFT JOIN users u ON u.id=p.user_id WHERE import_id=? ORDER BY p.id').all(r.id),paid=r.settled?total:pays.reduce((a,p)=>a+p.amount,0);
 return{...r,bc:bcNo(r.id),lines,value,total,paid,rest:r.status==='valide'?Math.max(0,total-paid):0,pays,pay_status:r.status!=='valide'?'-':paid>=total?'paye':paid>0?'partiel':'impaye'}};
// « Droit de bouchon » : le client apporte sa propre boisson -> 1 000 F, sans stock ni cuisine (prix modifiable par le gérant dans Menu & recettes)
const mkBouchon=()=>{if(!db.prepare("SELECT 1 FROM items WHERE ref='SRV-BOUCHON' AND deleted=0").get())db.prepare("INSERT INTO items(name,category,price,ref,act_id) VALUES('Droit de bouchon','service',1000,'SRV-BOUCHON',4)").run();setSetting('bouchon_v1','1')};
if(!db.prepare("SELECT 1 FROM settings WHERE key='bouchon_v1'").get())mkBouchon();
if(!db.prepare("SELECT 1 FROM settings WHERE key='imports_common_v1'").get()){db.exec("UPDATE imports SET act_id=NULL;INSERT OR REPLACE INTO settings(key,value) VALUES('imports_common_v1','1')")}   // achats communs à toutes les activités
const impOf=(q,id)=>{const r=db.prepare('SELECT * FROM imports WHERE id=?').get(id);if(!r)throw new Error('Bon de commande introuvable');if(r.act_id&&!allowedIds(q.user).includes(r.act_id))throw new Error("Ce bon de commande n'appartient pas à vos activités");return r};
app.get('/api/imports',auth('principal'),(q,s)=>s.json(db.prepare(`SELECT i.*,a.name act_name,u.name by_name FROM imports i LEFT JOIN activities a ON a.id=i.act_id LEFT JOIN users u ON u.id=i.user_id WHERE (i.act_id IS NULL OR i.act_id IN(${inl(actsOf(q))})) ORDER BY i.id DESC LIMIT 200`).all().map(impFull)));
function receiveImp(r,uid){const lines=db.prepare('SELECT * FROM import_lines WHERE import_id=?').all(r.id),V=lines.reduce((a,l)=>a+l.qty*l.unit_cost,0),F=(r.transport||0)+(r.customs||0),k=V>0?1+F/V:1;
 for(const l of lines){const landed=l.unit_cost*k;db.prepare('UPDATE import_lines SET landed_cost=? WHERE id=?').run(landed,l.id);
  const g=db.prepare('SELECT cost FROM ingredients WHERE id=?').get(l.ing_id),tq=db.prepare('SELECT COALESCE(qty,0) t FROM stock WHERE ing_id=?').get(l.ing_id)?.t||0;
  const nc=tq>0?(tq*(g.cost||0)+l.qty*landed)/(tq+l.qty):landed;db.prepare('UPDATE ingredients SET cost=? WHERE id=?').run(Math.round(nc*100)/100,l.ing_id);
  move(r.act_id,l.ing_id,l.qty,'reception',null,null,uid,'Arrivage '+bcNo(r.id)+(r.supplier?' · '+r.supplier:''),landed)}
 db.prepare("UPDATE imports SET status='valide',validated_at=datetime('now','localtime') WHERE id=?").run(r.id)}
app.post('/api/imports',auth('principal'),H(q=>{needStock(q);const b=q.body,e=+b.act_id||actOf(q)||allowedIds(q.user).find(x=>x!==MIX());if(!e||!allowedIds(q.user).includes(e))throw new Error('Choisissez une activité');
 const lines=(b.lines||[]).map(l=>({ing_id:+l.ing_id,qty:+l.qty,unit_cost:+l.unit_cost})).filter(l=>l.qty>0&&l.unit_cost>=0);if(!lines.length)throw new Error('Ajoutez au moins un produit avec quantité et prix');
 lines.forEach(l=>{if(!db.prepare('SELECT 1 FROM ingredients WHERE id=?').get(l.ing_id))throw new Error('Produit introuvable')});
 const id=db.prepare("INSERT INTO imports(act_id,supplier,origin,ref,transport,customs,note,user_id,status,settled) VALUES(?,?,?,?,?,?,?,?,'bc',0)").run(null,b.supplier||'',b.origin||'local',b.ref||'',+b.transport||0,+b.customs||0,b.note||'',q.user.id).lastInsertRowid;
 lines.forEach(l=>db.prepare('INSERT INTO import_lines(import_id,ing_id,qty,unit_cost,landed_cost) VALUES(?,?,?,?,NULL)').run(id,l.ing_id,l.qty,l.unit_cost));
 if(b.validate)receiveImp(db.prepare('SELECT * FROM imports WHERE id=?').get(id),q.user.id);
 return{id,bc:bcNo(id)}}));
app.post('/api/imports/:id/validate',auth('principal'),H(q=>{needStock(q);const r=impOf(q,q.params.id);if(r.status!=='bc')throw new Error(r.status==='valide'?'Ce bon de commande est déjà validé':'Ce bon de commande est annulé');receiveImp(r,q.user.id)}));
app.post('/api/imports/:id/cancel',auth('principal'),H(q=>{needStock(q);const r=impOf(q,q.params.id);if(r.status!=='bc')throw new Error('Seul un bon de commande non validé peut être annulé');db.prepare("UPDATE imports SET status='annule' WHERE id=?").run(r.id)}));
app.post('/api/imports/:id/pay',auth('principal'),H(q=>{if(!(canStock(q.user)||canExpense(q.user))){const e=new Error("Vous n'avez pas le droit d'enregistrer un paiement. Demandez-le au gérant.");e.status=403;throw e}
 const r=impOf(q,q.params.id);if(r.status!=='valide')throw new Error('Validez le bon de commande avant de le payer');const f=impFull(r);if(r.settled||f.rest<=0)throw new Error('Ce bon de commande est déjà entièrement payé');
 const amount=Math.round(+q.body.amount);if(!(amount>0))throw new Error('Montant invalide');if(amount>f.rest)throw new Error('Le montant dépasse le reste à payer ('+fmt(f.rest)+')');
 if(!MODES.includes(q.body.mode))throw new Error('Choisissez le mode de paiement (Wave, OM ou Espèces)');const date=q.body.date||today();if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||isNaN(new Date(date)))throw new Error('Date invalide');
 db.prepare('INSERT INTO import_pays(import_id,amount,mode,date,note,user_id) VALUES(?,?,?,?,?,?)').run(r.id,amount,q.body.mode,date,String(q.body.note||'').slice(0,120),q.user.id)}));
// ----- Glacier : créer un parfum (bacs) ou un contenant (cornet / bol)
const glAct=(q,b)=>{const g=db.prepare("SELECT id FROM activities WHERE code='glacier'").get()?.id,act=+b.act_id||g;if(!act||!allowedIds(q.user).includes(act))throw new Error("Vous n'avez pas accès à l'activité Glacier");return act};
const glName=(n,kinds)=>{if(!n)throw new Error('Donnez un nom');if(db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0').get(n)||db.prepare('SELECT 1 FROM ingredients WHERE lower(name)=lower(?) AND deleted=0').get(kinds||n))throw new Error('« '+n+' » existe déjà')};
app.post('/api/glacier/flavor',auth('principal'),H(q=>{needStock(q);const b=q.body,name=String(b.name||'').trim().slice(0,40),sell=Math.round(+b.sell||0),buy=Math.round(+b.buy||0),per=Math.round(+b.per_bac);
 if(!(sell>0))throw new Error('Indiquez le prix de vente d\'une boule');if(buy<0)throw new Error('Prix d\'achat invalide');if(!(per>=1&&per<=500))throw new Error('Indiquez combien de boules contient un bac');glName(name,'Glace '+name);
 const act=glAct(q,b);let ref=String(b.ref||'').trim();if(!ref){let n=db.prepare('SELECT COUNT(*) c FROM ingredients').get().c+1;do{ref='GLA-'+String(n++).padStart(3,'0')}while(db.prepare('SELECT 1 FROM ingredients WHERE lower(ref)=lower(?)').get(ref)||db.prepare('SELECT 1 FROM items WHERE lower(ref)=lower(?)').get(ref))}
 return{id:mkFlavor(act,{name,ref,buy,sell,per_bac:per,qty:+b.qty||0,min:+b.min||0},q.user.id,false)}}));
app.post('/api/glacier/container',auth('principal'),H(q=>{needStock(q);const b=q.body,name=String(b.name||'').trim().slice(0,40),sell=Math.round(+b.sell||0),buy=Math.round(+b.buy||0);if(sell<0||buy<0)throw new Error('Prix invalide');glName(name);
 const act=glAct(q,b);let ref=String(b.ref||'').trim();if(!ref){let n=db.prepare('SELECT COUNT(*) c FROM ingredients').get().c+1;do{ref='CTN-'+String(n++).padStart(3,'0')}while(db.prepare('SELECT 1 FROM ingredients WHERE lower(ref)=lower(?)').get(ref)||db.prepare('SELECT 1 FROM items WHERE lower(ref)=lower(?)').get(ref))}
 const bis=b.role==='biscuit',id=mkContainer(act,{name,ref,buy,sell:bis?0:sell,qty:+b.qty||0,min:+b.min||0},q.user.id,false);if(bis)db.prepare("UPDATE items SET role='biscuit' WHERE id=?").run(id);
 const c=glConsRaw(),slot=bis?'biscuit':/^bol|pot/i.test(name)?'bol':/^cornet/i.test(name)?'cornet':null;if(slot&&!consItem(c[slot])){c[slot]=id;glConsSet(c)}return{id}}));
// changer le nombre de boules par bac (et le prix d'une boule) d'un parfum existant
app.post('/api/glacier/flavor/:id',auth('principal'),H(q=>{needStock(q);const g=db.prepare('SELECT * FROM ingredients WHERE id=? AND per_bac IS NOT NULL AND deleted=0').get(q.params.id);if(!g)throw new Error('Parfum introuvable');
 const per=q.body.per_bac===undefined?g.per_bac:Math.round(+q.body.per_bac);if(!(per>=1&&per<=500))throw new Error('Nombre de boules par bac invalide');
 {db.prepare('UPDATE ingredients SET per_bac=? WHERE id=?').run(per,g.id);db.prepare('UPDATE recipes SET qty=? WHERE ing_id=?').run(1/per,g.id);
  if(q.body.sell!==undefined){const p=Math.round(+q.body.sell);if(!(p>0))throw new Error('Prix invalide');db.prepare("UPDATE items SET price=? WHERE role='boule' AND id IN(SELECT item_id FROM recipes WHERE ing_id=?)").run(p,g.id)}}}));
// ----- Glacier : formules à prix fixe et consommables inclus (cornet, bol, biscuit)
const glList=()=>db.prepare("SELECT i.id item_id,i.name,i.price,i.active,f.* FROM glace_formulas f JOIN items i ON i.id=f.item_id WHERE i.deleted=0 ORDER BY f.sort,i.id").all();
app.get('/api/glacier/formulas',auth('principal'),(q,s)=>{try{glSetup();s.json({formulas:glList(),cons:glCons(),
 choices:db.prepare("SELECT i.id,i.name,i.role,st.qty FROM items i JOIN recipes r ON r.item_id=i.id LEFT JOIN stock st ON st.ing_id=r.ing_id WHERE i.deleted=0 AND i.role IN('contenant','biscuit') ORDER BY i.name").all()})}catch(e){s.status(400).json({error:e.message})}});
// formules « Emporter » et « Sur place » (500 / 1000 / 2000 F) en un clic, avec cornet, bol, verre et biscuit reliés au stock
// glaces v2 (règle du 15/11) : à emporter, 2 boules = cornet ou bol, sans biscuit ; sur place, biscuit seulement avec le verre
if(!db.prepare("SELECT 1 FROM settings WHERE key='glace_v2'").get()){try{db.prepare("UPDATE glace_formulas SET biscuit=0 WHERE item_id IN(SELECT id FROM items WHERE lower(name)=lower('Emporter · 2 boules'))").run();
 db.prepare("UPDATE glace_formulas SET biscuit_mode='sauf_cornet' WHERE container='cornet_verre' AND biscuit>0").run()}catch(e){}db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('glace_v2','1')").run()}
app.post('/api/glacier/preset',auth('admin'),H(q=>{const c=glConsRaw();let ch=0;for(const k in GL_SLOTS)if(!consItem(c[k])){c[k]=ensureCons(k);ch=1}if(ch)glConsSet(c);let n=0;
 const P=[['Emporter · 1 boule',500,1,'choix',0],['Emporter · 2 boules',1000,2,'choix',0],['Emporter · 4 boules',2000,4,'choix',1],['Sur place · 1 boule',500,1,'cornet_verre',0],['Sur place · 2 boules',1000,2,'cornet_verre',1],['Sur place · 4 boules',2000,4,'cornet_verre',1]];
 for(const[name,price,scoops,container,biscuit]of P){if(db.prepare("SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0").get(name))continue;mkFormula({name,price,scoops,max_flavors:scoops,container,biscuit,biscuit_mode:'sauf_cornet'});n++}
 if(q.body?.retire)for(const f of glList())if(!P.some(x=>x[0]===f.name))db.prepare('UPDATE items SET active=0 WHERE id=?').run(f.item_id);
 return{created:n}}));
app.post('/api/glacier/formulas',auth('admin'),H(q=>{const p=glClean(q.body),id=+q.body.item_id;
 if(!id)return{item_id:mkFormula(p)};
 const f=gfOf(id);if(!f)throw new Error('Formule introuvable');if(db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0 AND id<>?').get(p.name,id))throw new Error('« '+p.name+' » existe déjà');
 db.prepare('UPDATE items SET name=?,price=?,active=? WHERE id=?').run(p.name,p.price,p.active,id);
 db.prepare('UPDATE glace_formulas SET scoops=?,max_flavors=?,container=?,biscuit=?,biscuit_mode=? WHERE item_id=?').run(p.scoops,p.max_flavors,p.container,p.biscuit,p.biscuit_mode,id);return{item_id:id}}));
app.post('/api/glacier/cons',auth('admin'),H(q=>{const c=glConsRaw();for(const k in GL_SLOTS){if(q.body[k]===undefined)continue;const it=consItem(q.body[k]);if(!it)throw new Error('Choisissez un article de stock valide pour : '+GL_SLOTS[k]);c[k]=it.id}glConsSet(c)}));
// création rapide d'un produit depuis « Arrivages & achats »
app.post('/api/products/quick',auth('principal'),H(q=>{needStock(q);const b=q.body,name=String(b.name||'').trim(),cat=KINDS[b.category]?b.category:'';if(!name)throw new Error('Nom du produit obligatoire');if(!cat)throw new Error('Choisissez une catégorie');
 const buy=Math.round(+b.buy||0),sell=Math.round(+b.sell||0);if(buy<0||sell<0)throw new Error('Prix invalide');if(cat!=='ingredient'&&!(sell>0))throw new Error('Indiquez le prix de vente');
 const act=+b.act_id||allowedIds(q.user).find(x=>x!==MIX());if(!act||!db.prepare('SELECT 1 FROM activities WHERE id=?').get(act))throw new Error('Choisissez une activité');
 if(db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0').get(name)||db.prepare('SELECT 1 FROM ingredients WHERE lower(name)=lower(?) AND kind=? AND deleted=0').get(name,KINDS[cat]))throw new Error('Ce produit existe déjà');
 let ref=String(b.ref||'').trim();if(!ref){let n=db.prepare('SELECT COUNT(*) c FROM ingredients').get().c+1;do{ref='PRD-'+String(n++).padStart(3,'0')}while(db.prepare('SELECT 1 FROM ingredients WHERE lower(ref)=lower(?)').get(ref)||db.prepare('SELECT 1 FROM items WHERE lower(ref)=lower(?)').get(ref))}
 else if(db.prepare('SELECT 1 FROM ingredients WHERE lower(ref)=lower(?)').get(ref)||db.prepare('SELECT 1 FROM items WHERE lower(ref)=lower(?)').get(ref))throw new Error('Cette référence existe déjà');
 okImg(b.image);if(b.tirs&&!(Number.isInteger(+b.tirs)&&+b.tirs>=2&&+b.tirs<=200))throw new Error('Tirs par bouteille : nombre entier entre 2 et 200');const id=mkProd(act,{ref,name,category:cat,buy,sell,qty:Math.max(0,Math.round(+b.qty||0)),min:Math.round(+b.min||0),subcat:subOf(b.subcat),tirs:+b.tirs||0},q.user.id);if(b.image){const it=db.prepare('SELECT id FROM items WHERE ref=? ORDER BY id DESC').get(ref);if(it)setImg(it.id,b.image)}return{ing_id:id,name,ref}}));
// --- Import de produits par fichier Excel / CSV
const norm=s=>String(s??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[’‘`]/g,"'").toLowerCase().replace(/\s+/g,' ').trim();
const COLS=[['ref','Référence du produit',['reference du produit','reference','ref','code','code produit']],['name','Nom du produit',['nom du produit','nom','produit','designation']],['cat','Catégorie',['categorie','categorie du produit']],['buy',"Prix d'achat",["prix d'achat",'prix achat','prix d achat']],['sell','Prix de vente',['prix de vente','prix vente']],['qty','Quantité initiale en stock',['quantite initiale en stock','quantite initiale','quantite','stock initial']],['act','Activité concernée',['activite concernee','activite']],['sub','Sous-catégorie',['sous-catégorie','sous-categorie','sous categorie','souscategorie','famille','type de boisson','rayon'],1],['min',"Seuil d'alerte",["seuil d'alerte",'seuil','seuil alerte','alerte','stock minimum','stock mini'],1],['photo','Photo',['photo','photos','image','photo du produit','nom de la photo'],1],['tirs','Tirs par bouteille',['tirs par bouteille','tirs','nombre de tirs','tir','vente au tir','verres par bouteille'],1]];
const CATN={boisson:'boisson',boissons:'boisson',plat:'plat',plats:'plat',accompagnement:'accomp',accompagnements:'accomp',accomp:'accomp',garniture:'accomp',glace:'glace',glaces:'glace',ingredient:'ingredient',ingredients:'ingredient'};
const ACTN={bar:'bar',restaurant:'resto',maquis:'resto',resto:'resto','restaurant et maquis':'resto','restaurant & maquis':'resto','restaurant/maquis':'resto','restaurant maquis':'resto',glacier:'glacier'};
const num=v=>{if(typeof v==='number')return isFinite(v)?v:null;let t=String(v??'').replace(/[\s\u00a0]/g,'').replace(/fcfa|cfa|f$/gi,'').replace(',','.');if(t==='')return null;const n=Number(t);return isFinite(n)?n:null};
function parseCSV(t){const first=t.split(/\r?\n/).find(l=>l.trim())||'',d=[';',',','\t'].map(c=>[c,first.split(c).length]).sort((a,b)=>b[1]-a[1])[0][0],rows=[];let row=[],cur='',q=false;
 for(let i=0;i<t.length;i++){const c=t[i];if(q){if(c==='"'){if(t[i+1]==='"'){cur+='"';i++}else q=false}else cur+=c}else if(c==='"')q=true;else if(c===d){row.push(cur);cur=''}else if(c==='\n'||c==='\r'){if(c==='\r'&&t[i+1]==='\n')i++;row.push(cur);rows.push(row);row=[];cur=''}else cur+=c}
 if(cur!==''||row.length){row.push(cur);rows.push(row)}return rows}
function fileRows(name,b64){const buf=Buffer.from(String(b64||''),'base64');if(!buf.length)throw new Error('Fichier vide');
 if(/\.(csv|txt)$/i.test(name||''))return parseCSV(buf.toString('utf8').replace(/^\uFEFF/,''));
 try{const wb=XLSX.read(buf,{type:'buffer'}),ws=wb.Sheets[wb.SheetNames[0]],rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});rows.r0=ws['!ref']?XLSX.utils.decode_range(ws['!ref']).s.r:0;try{rows.images=xlsxImages(XLSX,buf)}catch(e){rows.images={}}return rows}catch(e){throw new Error('Fichier illisible : utilisez le modèle Excel (.xlsx) ou CSV')}}
function extract(rows){const hi=rows.findIndex(r=>r.some(c=>String(c).trim()!==''));if(hi<0)throw new Error('Aucun en-tête trouvé : utilisez le modèle fourni');
 const idx={},hdr=rows[hi].map(norm);COLS.forEach(([k,,al])=>{idx[k]=hdr.findIndex(h=>al.includes(h))});
 const miss=COLS.filter(([k,,,opt])=>!opt&&idx[k]<0).map(c=>c[1]);if(miss.length)throw new Error('Colonne(s) manquante(s) : '+miss.join(', ')+'. Utilisez le modèle fourni.');
 const out=[];rows.slice(hi+1).forEach((r,i)=>{const im=rows.images?.[(rows.r0||0)+hi+1+i];if(r.every(c=>String(c??'').trim()==='')&&!im)return;const o={line:(rows.r0||0)+hi+i+2};COLS.forEach(([k])=>o[k]=idx[k]<0?'':r[idx[k]]??'');
  const pn=String(o.photo??'').trim();o.photo_name=pn&&!pn.startsWith('#')?pn.replace(/^.*[\\/]/,''):'';o.photo=im?`data:${im.mime};base64,${im.data}`:'';out.push(o)});
 if(!out.length)throw new Error('Le fichier ne contient aucun produit');if(out.length>2000)throw new Error('Maximum 2000 produits par import');return out}
// nom comparable : sans majuscules, sans accents (É = é, Œ = oe) et sans espaces en double
const prodKey=s=>String(s??'').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/œ/g,'oe').replace(/æ/g,'ae').replace(/\s+/g,' ').trim();
function validateRows(raw){const acts=Object.fromEntries(db.prepare('SELECT id,code FROM activities WHERE active=1').all().map(a=>[a.code,a.id])),sr=new Set(),sn=new Set(),
 exRefs=new Set([...db.prepare('SELECT ref FROM ingredients WHERE ref IS NOT NULL').all(),...db.prepare('SELECT ref FROM items WHERE ref IS NOT NULL').all()].map(x=>String(x.ref).toLowerCase())),
 exItems=new Set(db.prepare('SELECT name FROM items WHERE deleted=0').all().map(x=>prodKey(x.name))),exSides=new Set(db.prepare('SELECT name FROM sides WHERE active=1').all().map(x=>prodKey(x.name))),exIng={};
 for(const g of db.prepare('SELECT name,kind FROM ingredients WHERE deleted=0').all())(exIng[g.kind]=exIng[g.kind]||new Set()).add(prodKey(g.name));
 return raw.map(r=>{let exRef=false,exName=false;const e=[],w=[],ref=String(r.ref??'').trim(),name=String(r.name??'').trim(),cat=CATN[norm(r.cat)],code=ACTN[norm(r.act)],act=acts[code],buy=num(r.buy),sell=num(r.sell),q=num(r.qty);
  if(!ref)e.push('Référence manquante');else if(ref.length>40)e.push('Référence trop longue (40 caractères max)');
  if(!name)e.push('Nom du produit manquant');
  if(!cat)e.push('Catégorie invalide (Boisson, Plat, Accompagnement, Glace ou Ingrédient)');
  if(!act)e.push('Activité invalide (Bar, Restaurant et Maquis ou Glacier)');
  if(buy===null||buy<0)e.push("Prix d'achat invalide (nombre ≥ 0)");
  if(cat!=='ingredient'&&(sell===null||sell<0))e.push('Prix de vente invalide (nombre ≥ 0)');
  const mn=String(r.min??'').trim()===''?null:num(r.min);if(mn!==null&&(mn<0||!Number.isInteger(mn)))e.push("Seuil d'alerte invalide : nombre entier d'unités ≥ 0");
  const tr=String(r.tirs??'').trim()===''?null:num(r.tirs);let tirs=null;if(tr!==null){if(cat!=='boisson')w.push('Tirs ignorés (seulement pour les boissons)');else if(!Number.isInteger(tr)||tr<2||tr>200)e.push('Tirs par bouteille invalide : nombre entier entre 2 et 200');else tirs=tr}
  const sub=String(r.sub??'').trim(),sc=sub?subOf(sub):null;if(sub&&cat!=='boisson')w.push('Sous-catégorie ignorée (seulement pour les boissons)');else if(sub&&!sc)w.push(`Sous-catégorie « ${sub} » inconnue : classée automatiquement`);
  if(r.photo&&(cat==='ingredient'||cat==='accomp'))w.push(cat==='accomp'?"Photo ignorée : l'accompagnement se choisit dans le plat":'Photo ignorée : un ingrédient ne se vend pas à la caisse');
  const blankQ=String(r.qty??'').trim()==='',made=cat==='plat'||cat==='accomp';   // plats et accompagnements : préparés à la commande, jamais de stock
  if(made&&!blankQ)w.push('Quantité ignorée : un '+(cat==='plat'?'plat':'accompagnement')+' est préparé à la commande, sans stock');
  if(made&&String(r.min??'').trim()!=='')w.push("Seuil d'alerte ignoré (pas de stock)");
  if(made){}
  else if(q===null||q<0||!Number.isInteger(q))e.push("Quantité initiale invalide : nombre entier d'unités attendu"+(cat==='plat'?' (laissez vide pour un plat préparé à la commande)':''));
  if(ref){const k=ref.toLowerCase();if(sr.has(k))e.push('Référence en double dans le fichier');sr.add(k);
   if(exRefs.has(k))exRef=true}
  if(name){const k=prodKey(name)+'|'+(cat==='ingredient'?'i':cat==='accomp'?'a':'p');if(sn.has(k))e.push('Nom en double dans le fichier');sn.add(k);
    const nk=prodKey(name);if(cat==='accomp'?exSides.has(nk):cat==='ingredient'?exIng.ingredient?.has(nk):(exItems.has(nk)||exIng[KINDS[cat]||'x']?.has(nk)))exName=true}
  // produit déjà présent (même nom) : on l'ignore sans le modifier ; une référence déjà prise par un AUTRE produit reste une vraie erreur
  const exists=exName&&!!name;if(exists){e.length=0;w.length=0}else if(exRef)e.push('Référence « '+ref+' » déjà utilisée par un autre produit : changez-la');
  if(!e.length&&!exists&&cat!=='ingredient'&&sell<buy)w.push("Prix de vente inférieur au prix d'achat");
  return{line:r.line,ref,name,category:cat||String(r.cat??''),buy,sell:cat==='ingredient'?0:sell,qty:made?null:q,made,activity:act?actName(act):String(r.act??''),act_id:act||null,min:made?null:(mn||0),subcat:cat==='boisson'?(sc||(tirs&&subOf('Tirs'))||guessSub(name)):null,tirs,photo:!!r.photo,photo_name:r.photo_name||'',errors:e,warnings:w,exists,ok:!e.length&&!exists}})}
app.post('/api/products/preview',auth('principal'),(q,s)=>{try{const raw=extract(fileRows(q.body.name,q.body.data)),rows=validateRows(raw);s.json({raw,rows,total:rows.length,valid:rows.filter(r=>r.ok).length,existing:rows.filter(r=>r.exists).length,errors:rows.filter(r=>!r.ok&&!r.exists).length})}catch(e){s.status(400).json({error:e.message})}});
app.post('/api/products/import',auth('principal'),H(q=>{needStock(q);if(!Array.isArray(q.body.rows)||!q.body.rows.length)throw new Error('Aucune ligne à importer');
 const res=validateRows(q.body.rows);let ph=0,phko=0;res.forEach((r,i)=>{if(!r.ok)return;let it=null;if(r.category==='accomp'){const iid=mkItem(r.act_id,r.name+' (accomp.)','accomp',r.sell,r.ref,[]);db.prepare('INSERT INTO sides(name,unit,price,free,ing_id,qty_per,item_id) VALUES(?,?,?,?,NULL,1,?)').run(r.name.slice(0,60),'portion',r.sell,r.sell?0:1,iid);return}
  if(r.made)it=mkItem(r.act_id,r.name,'plat',r.sell,r.ref,[]);else{mkProd(r.act_id,{ref:r.ref,name:r.name,category:r.category,buy:r.buy,sell:r.sell,qty:r.qty,min:r.min,subcat:r.subcat,tirs:r.tirs},q.user.id);it=db.prepare('SELECT id FROM items WHERE ref=? AND deleted=0 ORDER BY id DESC').get(r.ref)?.id}
  const im=q.body.rows[i]?.photo;if(im&&it&&r.category!=='ingredient'){try{setImg(it,im);ph++}catch(e){phko++}}});const ok=res.filter(r=>r.ok);return{imported:ok.length,existing:res.filter(r=>r.exists).length,skipped:res.filter(r=>!r.ok&&!r.exists).length,photos:ph,photos_ko:phko}}));
app.get('/api/products/template',auth('principal'),(q,s)=>{const hdr=COLS.map(c=>c[1]);
 if(q.query.format==='csv'){s.set({'Content-Type':'text/csv; charset=utf-8','Content-Disposition':'attachment; filename="modele-import-produits.csv"'});return s.send('\uFEFF'+hdr.join(';')+'\r\n')}
 const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet([hdr]);ws['!cols']=hdr.map(h=>({wch:h==='Photo'?20:h==="Seuil d'alerte"?15:26}));ws['!rows']=[{hpt:22},...Array.from({length:300},()=>({hpt:60}))];XLSX.utils.book_append_sheet(wb,ws,'Produits');
 const help=XLSX.utils.aoa_to_sheet([['Champ','Règle'],['Référence du produit','Obligatoire, unique (ex : BAR-001)'],['Nom du produit','Obligatoire, unique : le stock est commun à toutes les activités'],['Catégorie','Choisissez dans la liste : Boisson, Glace, Ingrédient = AVEC gestion de stock · Plat, Accompagnement = SANS stock (préparés à la commande)'],['Accompagnement','Attiéké, alloco, riz, frites… : sans stock. Prix de vente = prix du supplément (0 = offert). Il se choisit ensuite dans les plats (Paramètres › Plats composés)'],["Prix d'achat",'Nombre ≥ 0 (FCFA par unité)'],['Prix de vente','Nombre ≥ 0 (FCFA par unité) ; ignoré pour un Ingrédient'],['Quantité initiale en stock',"Nombre entier d'unités ≥ 0 (1 bouteille = 1 unité) pour Boisson, Glace et Ingrédient. Plat et Accompagnement : laisser VIDE (jamais de stock ; la recette en ingrédients peut être ajoutée ensuite dans Menu & recettes)"],['Activité concernée','Bar, Restaurant et Maquis ou Glacier (activité de rattachement ; le produit est vendable partout)'],,["Seuil d'alerte","Facultatif. Nombre d'unités à partir duquel la caisse affiche « bientôt épuisé » (ex : 12 bouteilles). Vide = alerte à 3 unités"],['Photo','Facultatif. Collez la photo DANS la case de la ligne du produit : clic droit sur la case > Coller, ou Insertion > Image > « Placer dans la cellule ». Elle sera affichée sur le bouton de la caisse'],['Photo (autre façon)',"Écrivez le nom du fichier photo (ex : garba.jpg), puis au moment de l'import choisissez aussi vos photos avec le bouton « 📷 Photos »"],[],['Exemple','BAR-001 | Bock 65cl | Boisson | 500 | 1000 | 48 | Bar | 12 | (photo)']]);help['!cols']=[{wch:28},{wch:80}];
 XLSX.utils.sheet_add_aoa(help,[['Tirs par bouteille',"Facultatif, boissons vendues AU VERRE (tir) : nombre de tirs dans une bouteille (ex : 20). Prix de vente = prix d'UN tir ; Quantité = nombre de BOUTEILLES ; chaque tir vendu retire 1/20 de bouteille du stock"]],{origin:-1}); XLSX.utils.book_append_sheet(wb,help,'Instructions');s.set({'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','Content-Disposition':'attachment; filename="modele-import-produits.xlsx"'});s.send(withLists(XLSX.write(wb,{type:'buffer',bookType:'xlsx'})))});
// listes déroulantes du modèle Excel (Catégorie, Activité) + aide sur la quantité ; en cas de souci, le fichier part sans elles
function withLists(buf){try{const c=XLSX.CFB.read(buf,{type:'buffer'}),i=c.FullPaths.findIndex(p=>p.endsWith('xl/worksheets/sheet1.xml')),f=c.FileIndex[i];
 const L=k=>String.fromCharCode(65+COLS.findIndex(x=>x[0]===k)),acts=db.prepare('SELECT name FROM activities WHERE active=1 AND code<>\'mixte\' ORDER BY id').all().map(a=>a.name.replace(/"/g,'')).join(',')||'Bar,Restaurant et Maquis,Glacier';
 const dv=`<dataValidations count="4"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Catégorie" error="Choisissez une catégorie de la liste" promptTitle="Catégorie" prompt="Plat et Accompagnement : sans stock. Boisson, Glace, Ingrédient : avec stock" sqref="${L('cat')}2:${L('cat')}2000"><formula1>"Boisson,Plat,Accompagnement,Glace,Ingrédient"</formula1></dataValidation><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="${L('act')}2:${L('act')}2000"><formula1>"${acts}"</formula1></dataValidation><dataValidation type="list" allowBlank="1" showInputMessage="1" promptTitle="Sous-catégorie" prompt="Pour les boissons seulement (facultatif)" sqref="${L('sub')}2:${L('sub')}2000"><formula1>"${SUBS().map(x=>x.replace(/"/g,'')).join(',')}"</formula1></dataValidation><dataValidation allowBlank="1" showInputMessage="1" promptTitle="Quantité" prompt="Laissez VIDE pour un Plat ou un Accompagnement (pas de stock)" sqref="${L('qty')}2:${L('qty')}2000"/></dataValidations>`;
 let x=Buffer.from(f.content).toString('utf8');if(x.includes('<dataValidations'))return buf;x=x.replace('</sheetData>','</sheetData>'+dv);f.content=Buffer.from(x,'utf8');f.size=f.content.length;
 return Buffer.from(XLSX.CFB.write(c,{type:'buffer',fileType:'zip'}))}catch(e){return buf}}
// --- Export des produits existants et mise à jour du stock / des prix par fichier
const CATL={boisson:'Boisson',plat:'Plat',glace:'Glace',ingredient:'Ingrédient'};
app.get('/api/products/export',auth('principal'),(q,s)=>{const hdr=COLS.map(c=>c[1]);
 const rows=db.prepare("SELECT g.id,g.ref,g.name,g.kind,g.cost,g.act_id,COALESCE(st.qty,0) qty,(SELECT price FROM items i WHERE i.deleted=0 AND i.category<>'accomp' AND ((g.ref IS NOT NULL AND i.ref=g.ref) OR lower(i.name)=lower(g.name)) LIMIT 1) sell FROM ingredients g LEFT JOIN stock st ON st.ing_id=g.id WHERE g.deleted=0 ORDER BY g.kind,g.name").all();
 const wb=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet([hdr,...rows.map(r=>[r.ref||'',r.name,CATL[r.kind]||r.kind,r.cost||0,r.kind==='ingredient'?'':(r.sell??''),r.qty,actName(r.act_id)||''])]);ws['!cols']=hdr.map(()=>({wch:28}));XLSX.utils.book_append_sheet(wb,ws,'Produits');
 const help=XLSX.utils.aoa_to_sheet([['Comment utiliser ce fichier'],['1. Modifiez la colonne « Quantité initiale en stock » (nouveau stock compté) et, si besoin, les prix.'],['2. Ne changez pas la Référence ni le Nom : ils servent à retrouver le produit.'],['3. Dans MonResto+ > Import produits, choisissez ce fichier puis « Mettre à jour le stock et les prix ».']]);help['!cols']=[{wch:100}];XLSX.utils.book_append_sheet(wb,help,'Instructions');
 s.set({'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','Content-Disposition':'attachment; filename="produits-'+today()+'.xlsx"'});s.send(XLSX.write(wb,{type:'buffer',bookType:'xlsx'}))});
function syncRows(raw){return raw.map(r=>{const ref=String(r.ref??'').trim(),name=String(r.name??'').trim(),cat=CATN[norm(r.cat)],qty=num(r.qty),buy=num(r.buy),sell=num(r.sell),e=[];
  let g=ref&&db.prepare('SELECT * FROM ingredients WHERE lower(ref)=? AND deleted=0').get(ref.toLowerCase());if(!g&&name&&cat)g=db.prepare('SELECT * FROM ingredients WHERE lower(name)=? AND kind=? AND deleted=0').get(name.toLowerCase(),cat);
  if(!g)return{line:r.line,ref,name,ok:false,state:'new',errors:['Produit introuvable : utilisez « Importer » pour les nouveaux produits']};
  if(qty===null||qty<0||!Number.isInteger(qty))e.push('Quantité invalide (entier ≥ 0)');if(buy!==null&&buy<0)e.push("Prix d'achat invalide");if(sell!==null&&sell<0)e.push('Prix de vente invalide');
  const cur=db.prepare('SELECT qty FROM stock WHERE ing_id=?').get(g.id)?.qty||0,it=g.kind==='ingredient'?null:db.prepare("SELECT id,price FROM items WHERE deleted=0 AND category<>'accomp' AND ((?<>'' AND ref=?) OR lower(name)=lower(?)) LIMIT 1").get(g.ref||'',g.ref||'',g.name);
  const d={stock:qty!==null&&qty!==cur,buy:buy!==null&&Math.round(buy)!==Math.round(g.cost||0),sell:!!it&&sell!==null&&Math.round(sell)!==it.price};
  return{line:r.line,ing_id:g.id,item_id:it?.id||null,ref:g.ref,name:g.name,old_qty:cur,qty,old_buy:g.cost||0,buy,old_sell:it?.price??null,sell,change:d,changed:d.stock||d.buy||d.sell,ok:!e.length,errors:e}})}
app.post('/api/products/sync-preview',auth('principal'),(q,s)=>{try{const rows=syncRows(extract(fileRows(q.body.name,q.body.data)));s.json({rows,total:rows.length,changed:rows.filter(r=>r.ok&&r.changed).length,errors:rows.filter(r=>!r.ok).length,same:rows.filter(r=>r.ok&&!r.changed).length})}catch(e){s.status(400).json({error:e.message})}});
app.post('/api/products/sync-apply',auth('principal'),H(q=>{needStock(q);const rows=syncRows(extract(fileRows(q.body.name,q.body.data))).filter(r=>r.ok&&r.changed);let n=0;
 for(const r of rows){const g=db.prepare('SELECT * FROM ingredients WHERE id=?').get(r.ing_id);
  if(r.change.stock)move(g.act_id,g.id,r3(r.qty-r.old_qty),'inventaire',null,null,q.user.id,'Mise à jour par fichier : '+r.qty+' unité(s)');
  if(r.change.buy)db.prepare('UPDATE ingredients SET cost=? WHERE id=?').run(Math.round(r.buy),g.id);
  if(r.change.sell&&r.item_id)db.prepare('UPDATE items SET price=? WHERE id=?').run(Math.round(r.sell),r.item_id);n++}
 return{updated:n}}));
// --- Administration
// les mots de passe sont créés et modifiés par le gérant : plus de changement forcé pour les autres comptes
db.exec("UPDATE users SET must_change=0 WHERE role<>'admin'");
const adm=(p,m,f)=>app[m](p,auth(),(q,s)=>q.user.role==='admin'?H(f)(q,s):s.status(403).json({error:'Réservé au gérant'}));
app.get('/api/users',auth(),(q,s)=>q.user.role==='admin'?s.json(db.prepare('SELECT id,username,name,role,active,can_override,can_stock,can_expense,can_hr,can_tables FROM users').all().map(u=>({...u,preset:presetOf(u.id)}))):s.status(403).json({error:'Accès refusé'}));
adm('/api/users','post',q=>{const{username,name,password,role}=q.body;if(!username||!password||!['admin','principal','caisse','cuisine','serveur'].includes(role))throw new Error('Champs invalides');if(pwErr(password))throw new Error(pwErr(password));
 if(['caisse','cuisine','serveur'].includes(role)&&!PRESETS[q.body.preset])throw new Error('Choisissez l\'affectation (activités) de ce compte');
 if(db.prepare('SELECT 1 FROM users WHERE lower(username)=lower(?)').get(username.trim()))throw new Error('Cet identifiant existe déjà');const id=db.prepare('INSERT INTO users(username,name,hash,role,can_override,can_stock,can_expense,can_hr,can_tables,must_change) VALUES(?,?,?,?,?,?,?,?,?,0)').run(username.trim(),name||username,bcrypt.hashSync(password,10),role,q.body.can_override?1:0,q.body.can_stock?1:0,q.body.can_expense?1:0,q.body.can_hr?1:0,q.body.can_tables?1:0).lastInsertRowid;if(['caisse','cuisine','serveur'].includes(role))setPreset(id,q.body.preset)});
adm('/api/users/:id','put',q=>{const b=q.body,id=q.params.id;if(b.password){if(pwErr(b.password))throw new Error(pwErr(b.password));db.prepare('UPDATE users SET hash=?,must_change=0 WHERE id=?').run(bcrypt.hashSync(String(b.password),10),id);db.prepare('DELETE FROM sessions WHERE user_id=?').run(id)}if(b.preset)setPreset(id,b.preset);if(b.can_override!==undefined)db.prepare('UPDATE users SET can_override=? WHERE id=?').run(b.can_override?1:0,id);if(b.can_stock!==undefined)db.prepare('UPDATE users SET can_stock=? WHERE id=?').run(b.can_stock?1:0,id);if(b.can_expense!==undefined)db.prepare('UPDATE users SET can_expense=? WHERE id=?').run(b.can_expense?1:0,id);if(b.can_hr!==undefined)db.prepare('UPDATE users SET can_hr=? WHERE id=?').run(b.can_hr?1:0,id);if(b.can_tables!==undefined)db.prepare('UPDATE users SET can_tables=? WHERE id=?').run(b.can_tables?1:0,id)});
adm('/api/users/:id/toggle','post',q=>{if(+q.params.id===q.user.id)throw new Error('Impossible sur votre compte');db.prepare('UPDATE users SET active=1-active WHERE id=?').run(q.params.id);db.prepare('DELETE FROM sessions WHERE user_id=?').run(q.params.id)});
adm('/api/ingredients','post',q=>{const b=q.body,act=+b.act_id;if(!db.prepare('SELECT 1 FROM activities WHERE id=?').get(act))throw new Error('Choisissez une activité');if(!b.name)throw new Error('Nom obligatoire');
 if(db.prepare('SELECT 1 FROM ingredients WHERE lower(name)=lower(?) AND kind=? AND deleted=0').get(b.name.trim(),b.kind||'ingredient'))throw new Error('Ce produit existe déjà');
 const id=mkIng(act,b.name.trim(),b.kind||'ingredient',+b.cost||0,0,+b.min_qty||0,b.ref||null);if(+b.qty>0)move(act,id,+b.qty,'reception',null,null,q.user.id,'Stock initial')});
adm('/api/ingredients/:id','put',q=>{const b=q.body,g=db.prepare('SELECT * FROM ingredients WHERE id=?').get(q.params.id);if(!g)throw new Error('Introuvable');
 db.prepare('UPDATE ingredients SET name=COALESCE(?,name),cost=COALESCE(?,cost) WHERE id=?').run(b.name??null,b.cost??null,g.id);if(b.min_qty!=null)db.prepare('UPDATE stock SET min_qty=? WHERE ing_id=?').run(+b.min_qty,g.id);if(b.no_block!==undefined)db.prepare('UPDATE ingredients SET no_block=? WHERE id=?').run(b.no_block===null?null:(b.no_block?1:0),g.id)});
const setPrep=(id,v)=>{const n=(v===''||v===null||v===undefined)?null:Math.round(+v);if(n!==null&&!(n>=0&&n<=600))throw new Error('Temps de préparation invalide (0 à 600 minutes)');db.prepare('UPDATE items SET prep_min=? WHERE id=?').run(n,id)};
const setRecipe=(id,act,r)=>{db.prepare('DELETE FROM recipes WHERE item_id=?').run(id);(r||[]).forEach(x=>{if(+x.qty>0){if(!db.prepare('SELECT 1 FROM ingredients WHERE id=?').get(+x.ing_id))throw new Error('Ingrédient introuvable');db.prepare('INSERT OR REPLACE INTO recipes VALUES(?,?,?)').run(id,+x.ing_id,+x.qty)}})};
app.get('/api/items/full',auth(),(q,s)=>{if(q.user.role!=='admin')return s.status(403).json({error:'Réservé au gérant'});
 s.json(db.prepare('SELECT i.*,a.name act_name FROM items i JOIN activities a ON a.id=i.act_id WHERE i.deleted=0 AND i.category<>\'accomp\' ORDER BY i.act_id,i.category,i.name').all().map(i=>({...noImg(i),recipe:db.prepare('SELECT r.ing_id,r.qty,g.name,g.unit,g.cost FROM recipes r JOIN ingredients g ON g.id=r.ing_id WHERE r.item_id=?').all(i.id)})))});
adm('/api/items','post',q=>{const b=q.body,act=+b.act_id;if(!db.prepare('SELECT 1 FROM activities WHERE id=?').get(act))throw new Error('Choisissez une activité');if(!b.name||!(+b.price>=0))throw new Error('Nom et prix obligatoires');
 if(db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0').get(b.name.trim()))throw new Error('Ce nom existe déjà');
 const id=mkItem(act,b.name.trim(),b.category||'plat',+b.price,b.ref||null,[]);setRecipe(id,act,b.recipe);setImg(id,b.image);if(b.prep_min!==undefined)setPrep(id,b.prep_min);if(b.sides!==undefined&&(b.category||'plat')==='plat')saveCfg(id,b.sides)});
adm('/api/items/:id','put',q=>{const b=q.body,it=db.prepare('SELECT * FROM items WHERE id=?').get(q.params.id);if(!it)throw new Error('Introuvable');
 db.prepare('UPDATE items SET name=COALESCE(?,name),category=COALESCE(?,category),price=COALESCE(?,price),active=COALESCE(?,active) WHERE id=?').run(b.name??null,b.category??null,b.price??null,b.active??null,it.id);if(b.subcat!==undefined)db.prepare('UPDATE items SET subcat=? WHERE id=?').run((b.category||it.category)==='boisson'?subOf(b.subcat):null,it.id);if(b.recipe!==undefined)setRecipe(it.id,it.act_id,b.recipe);if(b.prep_min!==undefined)setPrep(it.id,b.prep_min);if(b.image!==undefined)setImg(it.id,b.image);if(b.sides!==undefined&&(b.category||it.category)==='plat')saveCfg(it.id,b.sides)});

// --- Suppression de produits (conserve l'historique des ventes : un produit déjà vendu est « archivé »)
db.exec("UPDATE orders SET table_name='À emporter' WHERE table_name='Comptoir'");   // ancien libellé
const ACTIVE_ST="('attente','accepte','pret','refuse','ouvert')";
function delItem(id){const it=db.prepare('SELECT * FROM items WHERE id=? AND deleted=0').get(id);if(!it)throw new Error('Produit introuvable');
 if(db.prepare(`SELECT COUNT(*) c FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE l.item_id=? AND o.status IN ${ACTIVE_ST}`).get(id).c)throw new Error('« '+it.name+' » est dans une commande en cours : terminez ou annulez-la d\'abord');
 db.prepare('DELETE FROM item_sides WHERE item_id=?').run(id);
 if(!db.prepare('SELECT COUNT(*) c FROM order_lines WHERE item_id=?').get(id).c){db.prepare('DELETE FROM recipes WHERE item_id=?').run(id);db.prepare('DELETE FROM kits WHERE item_id=?').run(id);db.prepare('DELETE FROM items WHERE id=?').run(id);return'deleted'}
 db.prepare('UPDATE items SET deleted=1,active=0,ref=NULL WHERE id=?').run(id);db.prepare('UPDATE kits SET active=0 WHERE item_id=?').run(id);return'archived'}
adm('/api/items/:id','delete',q=>({result:delItem(+q.params.id)}));
adm('/api/ingredients/:id','delete',q=>delIng(+q.params.id));
function delIng(id){const g=db.prepare('SELECT * FROM ingredients WHERE id=? AND deleted=0').get(id);if(!g)throw new Error('Produit introuvable');
 {const sd=db.prepare('SELECT name FROM sides WHERE ing_id=? AND active=1').all(g.id);if(sd.length)throw new Error('« '+g.name+' » est lié à l\'accompagnement : '+sd.map(x=>x.name).join(', ')+'. Supprimez d\'abord cet accompagnement (Paramètres > Plats composés et accompagnements).')}
 const users=db.prepare('SELECT i.id,i.name,(SELECT COUNT(*) FROM recipes r2 WHERE r2.item_id=i.id) n FROM recipes r JOIN items i ON i.id=r.item_id WHERE r.ing_id=? AND i.deleted=0').all(g.id),solo=users.filter(u=>u.n===1),multi=users.filter(u=>u.n>1);
 if(multi.length)throw new Error('« '+g.name+' » entre dans la composition de : '+multi.map(u=>u.name).join(', ')+'. Retirez-le d\'abord de ces produits (Menu & recettes).');
 for(const u of solo)delItem(u.id);
 db.prepare('DELETE FROM recipes WHERE ing_id=? AND item_id IN(SELECT id FROM items WHERE deleted=1)').run(g.id);
 const hist=db.prepare('SELECT (SELECT COUNT(*) FROM stock_moves WHERE ing_id=? AND reason<>\'reception\') a,(SELECT COUNT(*) FROM import_lines WHERE ing_id=?) b,(SELECT COUNT(*) FROM recipes WHERE ing_id=?) c').get(g.id,g.id,g.id);
 db.prepare('DELETE FROM stock WHERE ing_id=?').run(g.id);
 if(!hist.a&&!hist.b&&!hist.c){db.prepare('DELETE FROM stock_moves WHERE ing_id=?').run(g.id);db.prepare('DELETE FROM ingredients WHERE id=?').run(g.id);return{result:'deleted',items:solo.length}}
 db.prepare('UPDATE ingredients SET deleted=1,ref=NULL WHERE id=?').run(g.id);return{result:'archived',items:solo.length}}
// suppression de plusieurs produits d'un coup : chacun est traité à part (un refus n'annule pas les autres)
function bulkDel(ids,fn,nameOf){if(!Array.isArray(ids)||!ids.length)throw new Error('Sélectionnez au moins un produit');if(ids.length>1000)throw new Error('1000 produits au maximum à la fois');
 const out={deleted:0,archived:0,items:0,errors:[]};
 for(const id of [...new Set(ids.map(Number).filter(Boolean))]){db.exec('SAVEPOINT bd');try{const r=fn(id),k=typeof r==='string'?r:r.result;out[k]++;out.items+=r.items||0;db.exec('RELEASE bd')}
  catch(e){db.exec('ROLLBACK TO bd');db.exec('RELEASE bd');out.errors.push({id,name:nameOf(id),error:e.message})}}
 return out}
adm('/api/items/bulk-delete','post',q=>bulkDel(q.body.ids,delItem,id=>db.prepare('SELECT name FROM items WHERE id=?').get(id)?.name||'#'+id));
adm('/api/ingredients/bulk-delete','post',q=>bulkDel(q.body.ids,delIng,id=>db.prepare('SELECT name FROM ingredients WHERE id=?').get(id)?.name||'#'+id));

// --- Configuration : accompagnements et plats composés (gérant)
const adminGet=(p,f)=>app.get(p,auth(),(q,s)=>{if(q.user.role!=='admin')return s.status(403).json({error:'Réservé au gérant'});try{s.json(f(q))}catch(e){s.status(400).json({error:e.message})}});
const sideRow=x=>{const st=x.ing_id?db.prepare('SELECT qty,min_qty FROM stock WHERE ing_id=?').get(x.ing_id):null,ig=x.ing_id?db.prepare('SELECT name FROM ingredients WHERE id=?').get(x.ing_id):null;return{...x,nostock:!x.ing_id,ing_name:ig?.name||'—',stock:st?.qty??0,min_qty:st?.min_qty??0,avail:sideAvail(x),used:db.prepare('SELECT COUNT(*) c FROM item_sides WHERE side_id=?').get(x.id).c}};
adminGet('/api/sides',()=>db.prepare('SELECT * FROM sides WHERE active=1 ORDER BY name').all().map(sideRow));
const homeAct=b=>{const a=+b.act_id;if(a&&db.prepare('SELECT 1 FROM activities WHERE id=?').get(a))return a;return db.prepare("SELECT id FROM activities WHERE code='resto' AND active=1").get()?.id||db.prepare('SELECT MIN(id) m FROM activities WHERE active=1').get().m};
const sideFields=b=>{const name=String(b.name||'').trim();if(!name)throw new Error("Nom de l'accompagnement obligatoire");const price=Math.round(+b.price||0);if(price<0)throw new Error('Prix invalide');const qp=+b.qty_per>0?+b.qty_per:1;
 return{name:name.slice(0,60),unit:String(b.unit||'portion').trim().slice(0,20)||'portion',price,free:b.free?1:0,qp}};
adm('/api/sides','post',q=>{const b=q.body,F=sideFields(b);if(db.prepare('SELECT 1 FROM sides WHERE active=1 AND lower(name)=lower(?)').get(F.name))throw new Error('Cet accompagnement existe déjà');
 const act=homeAct(b);let ing=b.nostock?null:+b.ing_id||0;
 if(b.nostock){}else if(ing){if(!db.prepare('SELECT 1 FROM ingredients WHERE id=? AND deleted=0').get(ing))throw new Error('Produit en stock introuvable')}
 else{const ex=db.prepare("SELECT id FROM ingredients WHERE lower(name)=lower(?) AND kind='ingredient' AND deleted=0").get(F.name);
  if(ex)ing=ex.id;else{ing=mkIng(act,F.name,'ingredient',+b.cost||0,0,+b.min_qty||0,null);if(+b.qty>0)move(act,ing,Math.round(+b.qty),'reception',null,null,q.user.id,'Stock initial (accompagnement)')}}
 const itemId=mkItem(act,F.name+' (accomp.)','accomp',F.price,null,ing?[{ing_id:ing,qty:F.qp}]:[]);
 db.prepare('INSERT INTO sides(name,unit,price,free,ing_id,qty_per,item_id) VALUES(?,?,?,?,?,?,?)').run(F.name,F.unit,F.price,F.free,ing,F.qp,itemId)});
adm('/api/sides/:id','put',q=>{const x=db.prepare('SELECT * FROM sides WHERE id=? AND active=1').get(q.params.id);if(!x)throw new Error('Accompagnement introuvable');const b=q.body,F=sideFields({...x,...b});
 if(db.prepare('SELECT 1 FROM sides WHERE active=1 AND id<>? AND lower(name)=lower(?)').get(x.id,F.name))throw new Error('Ce nom existe déjà');
 let ing=b.nostock?null:b.ing_id?+b.ing_id:x.ing_id;if(ing&&!db.prepare('SELECT 1 FROM ingredients WHERE id=? AND deleted=0').get(ing))throw new Error('Produit en stock introuvable');
 if(!ing&&!b.nostock&&b.ing_id===undefined&&x.ing_id===null)ing=null;
 db.prepare('UPDATE sides SET name=?,unit=?,price=?,free=?,ing_id=?,qty_per=? WHERE id=?').run(F.name,F.unit,F.price,F.free,ing,F.qp,x.id);
 db.prepare('UPDATE items SET name=?,price=? WHERE id=?').run(F.name+' (accomp.)',F.price,x.item_id);db.prepare('DELETE FROM recipes WHERE item_id=?').run(x.item_id);if(ing)db.prepare('INSERT INTO recipes VALUES(?,?,?)').run(x.item_id,ing,F.qp)});
adm('/api/sides/:id','delete',q=>{const x=db.prepare('SELECT * FROM sides WHERE id=? AND active=1').get(q.params.id);if(!x)throw new Error('Accompagnement introuvable');
 if(db.prepare(`SELECT COUNT(*) c FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE l.side_id=? AND o.status IN ${ACTIVE_ST}`).get(x.id).c)throw new Error('Cet accompagnement est dans une commande en cours : terminez ou annulez-la d\'abord');
 db.prepare('DELETE FROM item_sides WHERE side_id=?').run(x.id);
 if(db.prepare('SELECT COUNT(*) c FROM order_lines WHERE side_id=?').get(x.id).c){db.prepare('UPDATE sides SET active=0 WHERE id=?').run(x.id);return{result:'archived'}}
 db.prepare('DELETE FROM recipes WHERE item_id=?').run(x.item_id);db.prepare('DELETE FROM items WHERE id=?').run(x.item_id);db.prepare('DELETE FROM sides WHERE id=?').run(x.id);return{result:'deleted'}});
adminGet('/api/composed',()=>db.prepare("SELECT i.id,i.name,i.price,i.active,i.act_id FROM items i WHERE i.deleted=0 AND i.category='plat' ORDER BY i.name").all().map(i=>({...i,sides:sideCfg(i.id,true)})));
const saveCfg=(itemId,arr)=>{db.prepare('DELETE FROM item_sides WHERE item_id=?').run(itemId);const seen=new Set();
 (Array.isArray(arr)?arr:[]).forEach((c,i)=>{const sid=+c.side_id;if(!sid||seen.has(sid))return;if(!db.prepare('SELECT 1 FROM sides WHERE id=? AND active=1').get(sid))throw new Error('Accompagnement introuvable');seen.add(sid);
  const ch=c.choice?1:0,incl=ch?0:Math.max(0,Math.round(+c.incl_qty||0)),ep=c.extra_price===''||c.extra_price===null||c.extra_price===undefined?null:Math.max(0,Math.round(+c.extra_price)),mx=+c.max_qty>0?Math.round(+c.max_qty):null,ded=DEDUCT[c.deduct]?c.deduct:'selected';
  if(mx&&mx<incl)throw new Error('Le maximum doit être supérieur ou égal à la quantité incluse');
  db.prepare('INSERT INTO item_sides(item_id,side_id,incl_qty,extra_price,required,max_qty,deduct,active,sort,choice) VALUES(?,?,?,?,?,?,?,?,?,?)').run(itemId,sid,incl,ep,c.required?1:0,mx,ded,c.active===0||c.active===false?0:1,i,ch)})};
adm('/api/items/:id/sides','put',q=>{const it=db.prepare("SELECT * FROM items WHERE id=? AND deleted=0 AND category='plat'").get(q.params.id);if(!it)throw new Error('Plat introuvable');saveCfg(it.id,q.body.sides)});
app.post('/api/composed',auth(),H(q=>{if(q.user.role!=='admin'){const e=new Error('Réservé au gérant');e.status=403;throw e}const b=q.body,name=String(b.name||'').trim();if(!name||!(+b.price>=0))throw new Error('Nom et prix du plat obligatoires');
 if(db.prepare('SELECT 1 FROM items WHERE lower(name)=lower(?) AND deleted=0').get(name))throw new Error('Un produit porte déjà ce nom');
 const id=mkItem(homeAct(b),name,'plat',+b.price,null,[]);saveCfg(id,b.sides);return{id}}));
// --- Rapport : plats composés, accompagnements, suppléments
app.get('/api/report/compo',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,acts=actsOf(q),P=[from,to],base=`FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${inl(acts)})`;
 const plats=db.prepare(`SELECT i.name,SUM(l.qty) qty,SUM(l.qty*l.price) ca,EXISTS(SELECT 1 FROM item_sides x WHERE x.item_id=i.id) composed,SUM(COALESCE((SELECT SUM(c.qty*c.price) FROM order_lines c WHERE c.side_of=l.id),0)) supp ${base.replace('FROM order_lines l','FROM order_lines l JOIN items i ON i.id=l.item_id')} AND i.category='plat' AND l.side_of IS NULL GROUP BY i.id ORDER BY qty DESC LIMIT 30`).all(...P);
 const sides=db.prepare(`SELECT sd.name,sd.unit,COALESCE(SUM(CASE WHEN l.side_kind='incl' THEN l.qty END),0) incl,COALESCE(SUM(CASE WHEN l.side_kind='extra' THEN l.qty END),0) extra,COALESCE(SUM(CASE WHEN l.side_kind='extra' THEN l.qty*l.price END),0) rev ${base.replace('FROM order_lines l','FROM order_lines l JOIN sides sd ON sd.id=l.side_id')} AND l.side_of IS NOT NULL GROUP BY sd.id ORDER BY incl+extra DESC`).all(...P);
 const stock=db.prepare(`SELECT g.name,sd.name side,ROUND(-SUM(m.qty),3) qty FROM stock_moves m JOIN sides sd ON sd.item_id=m.item_id JOIN ingredients g ON g.id=m.ing_id WHERE m.reason='vente' AND date(m.created_at) BETWEEN ? AND ? AND m.act_id IN(${inl(acts)}) GROUP BY g.id,sd.id ORDER BY qty DESC`).all(...P);
 s.json({from,to,plats,sides,stock,tot:{supp_qty:sides.reduce((a,x)=>a+x.extra,0),supp_rev:sides.reduce((a,x)=>a+x.rev,0),incl_qty:sides.reduce((a,x)=>a+x.incl,0)}})});
// --- Gestion des tables (droit « gérer les tables » donné par le gérant)
const BUSY="('attente','accepte','pret','refuse','ouvert')";
const busyMap=()=>{const m={};db.prepare(`SELECT id,table_name FROM orders WHERE status IN ${BUSY}`).all().forEach(o=>{(m[String(o.table_name).toLowerCase()]??=[]).push(o.id)});return m};
app.get('/api/tables',auth(),(q,s)=>{const b=busyMap();s.json(db.prepare('SELECT * FROM dining_tables WHERE active=1').all().map(t=>({...t,busy:b[t.name.toLowerCase()]||[]})).sort((x,y)=>x.name.localeCompare(y.name,'fr',{numeric:true})))});
app.post('/api/tables',auth(),H(q=>{needTables(q);const b=q.body,ins=db.prepare('INSERT INTO dining_tables(name,seats,user_id) VALUES(?,?,?)'),seats=Math.max(0,Math.round(+b.seats||0));
 if(b.count){const n=Math.round(+b.count),pre=String(b.prefix||'Table').trim().slice(0,20)||'Table';if(!(n>=1&&n<=60))throw new Error('Nombre de tables : entre 1 et 60');let made=0,from=Math.max(1,Math.round(+b.from||1));
  for(let i=from;made<n&&i<from+200;i++){const nm=pre+' '+i;if(!db.prepare('SELECT 1 FROM dining_tables WHERE name=?').get(nm)){ins.run(nm,seats,q.user.id);made++}}return{created:made}}
 const name=String(b.name||'').trim().slice(0,30);if(!name)throw new Error('Donnez un nom à la table (ex : Table 5, Terrasse 2)');
 if(db.prepare('SELECT 1 FROM dining_tables WHERE name=?').get(name))throw new Error('Cette table existe déjà');return{id:ins.run(name,seats,q.user.id).lastInsertRowid}}));
app.put('/api/tables/:id',auth(),H(q=>{needTables(q);const t=db.prepare('SELECT * FROM dining_tables WHERE id=?').get(q.params.id);if(!t)throw new Error('Table introuvable');const name=q.body.name===undefined?t.name:String(q.body.name).trim().slice(0,30);if(!name)throw new Error('Nom obligatoire');
 if(db.prepare('SELECT 1 FROM dining_tables WHERE name=? AND id<>?').get(name,t.id))throw new Error('Ce nom est déjà utilisé');db.prepare('UPDATE dining_tables SET name=?,seats=? WHERE id=?').run(name,q.body.seats===undefined?t.seats:Math.max(0,Math.round(+q.body.seats||0)),t.id)}));
app.delete('/api/tables/:id',auth(),H(q=>{needTables(q);const t=db.prepare('SELECT * FROM dining_tables WHERE id=?').get(q.params.id);if(!t)throw new Error('Table introuvable');if((busyMap()[t.name.toLowerCase()]||[]).length)throw new Error('Cette table a une commande en cours : impossible de la supprimer pour le moment');db.prepare('DELETE FROM dining_tables WHERE id=?').run(t.id)}));
// --- Kits : un produit existant vendu par lot à prix forfaitaire (le stock est pris sur le produit mère)
const kitRows=()=>db.prepare(`SELECT k.*,i.name item_name,i.price unit_price,i.category,i.active item_active,${AVAIL} mavail FROM kits k JOIN items i ON i.id=k.item_id WHERE i.deleted=0 ORDER BY i.name,k.qty`).all().map(k=>({...k,normal:k.qty*k.unit_price,saving:k.qty*k.unit_price-k.price,avail:k.mavail===null?null:Math.floor(k.mavail/k.qty)}));
app.get('/api/kits/full',auth(),(q,s)=>q.user.role==='admin'?s.json(kitRows()):s.status(403).json({error:'Réservé au gérant'}));
adm('/api/kits','post',q=>{const b=q.body,it=db.prepare('SELECT * FROM items WHERE id=?').get(+b.item_id);if(!it)throw new Error('Choisissez le produit de base');if(it.category!=='boisson')throw new Error('Un kit se crée sur une boisson');
 const qty=Math.round(+b.qty),price=Math.round(+b.price);if(!(qty>=2))throw new Error('Un kit contient au moins 2 unités');if(!(price>0))throw new Error('Indiquez le prix forfaitaire du kit');
 if(db.prepare('SELECT 1 FROM kits WHERE item_id=? AND qty=?').get(it.id,qty))throw new Error('Un kit de '+qty+' « '+it.name+' » existe déjà');
 db.prepare('INSERT INTO kits(item_id,name,qty,price) VALUES(?,?,?,?)').run(it.id,String(b.name||'').trim().slice(0,60)||`Kit ${qty} ${it.name}`,qty,price)});
adm('/api/kits/:id','put',q=>{const k=db.prepare('SELECT * FROM kits WHERE id=?').get(q.params.id);if(!k)throw new Error('Kit introuvable');const b=q.body,price=b.price===undefined?k.price:Math.round(+b.price);if(!(price>0))throw new Error('Prix invalide');
 db.prepare('UPDATE kits SET active=?,price=?,name=? WHERE id=?').run(b.active===undefined?k.active:(b.active?1:0),price,b.name===undefined?k.name:String(b.name).trim().slice(0,60)||k.name,k.id)});
adm('/api/kits/:id','delete',q=>{db.prepare('DELETE FROM kits WHERE id=?').run(q.params.id)});
// --- Reçus (addition et paiement) et rapport de fin de journée de la cuisine
const rcData=o=>({id:o.id,cancel_reason:o.cancel_reason||null,waiter:o.waiter_name||null,table:o.table_name+(o.client?' · '+o.client:''),client:o.client||null,status:o.status,created_at:o.created_at,paid_at:o.paid_at,cashier:o.cashier,act_name:o.act_name,
 lines:o.lines.map(l=>({qty:l.qty,price:l.price,name:l.name,units:l.units||1,sub:l.side_of?1:0})),total:total(o),pays:db.prepare('SELECT mode,amount FROM payments WHERE order_id=?').all(o.id),brand:brand().name,hasLogo:brand().hasLogo,v:brand().v});
app.get('/api/orders/:id/receipt',auth(),(q,s)=>{try{s.json(rcData(get(q,q.params.id)))}catch(e){s.status(400).json({error:e.message})}});
// reçu de paiement : une seule impression ; ensuite, duplicata réservé au gérant
// impression AUTOMATIQUE du reçu original à la validation du paiement (1re impression = reçu, les suivantes = duplicata)
app.post('/api/orders/:id/receipt/first',auth(),H(q=>{const o=get(q,q.params.id);if(o.status!=='paye')throw new Error("Cette commande n'est pas encore payée");
 const done=(o.receipt_n||0)>0;if(!done)db.prepare("UPDATE orders SET receipt_n=1,receipt_at=COALESCE(receipt_at,datetime('now','localtime')) WHERE id=? AND COALESCE(receipt_n,0)=0").run(o.id);return{...rcData(o),already:done}}));
app.post('/api/orders/:id/receipt/print',auth(),H(q=>{const o=get(q,q.params.id);if(o.status!=='paye')throw new Error("Cette commande n'est pas encore payée");
 // le reçu n'est plus imprimé à la caisse : seul le DUPLICATA existe (demandé par certaines sociétés pour leur comptabilité), réservé au gérant ; chaque impression est comptée
if(q.user.role!=='admin'){const e=new Error('Seul le gérant peut imprimer un duplicata.');e.status=403;throw e}
 db.prepare("UPDATE orders SET dup_n=COALESCE(dup_n,0)+1,receipt_at=COALESCE(receipt_at,datetime('now','localtime')) WHERE id=?").run(o.id);return{...rcData(o),duplicate:(o.receipt_n||0)+(o.dup_n||0)+1}}));
app.get('/api/kitchen/report',auth('cuisine','principal'),(q,s)=>{const d=/^\d{4}-\d{2}-\d{2}$/.test(q.query.date||'')?q.query.date:today(),acts=actsOf(q),PL="EXISTS(SELECT 1 FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=o.id AND i.category='plat')";
 const orders=db.prepare(`SELECT o.id,o.table_name,o.status,o.reason,o.created_at,a.name act_name,u.name cashier FROM orders o JOIN activities a ON a.id=o.act_id LEFT JOIN users u ON u.id=o.user_id WHERE date(o.created_at)=? AND o.act_id IN(${inl(acts)}) AND ${PL} ORDER BY o.id`).all(d)
  .map(o=>({...o,dishes:db.prepare("SELECT l.qty,COALESCE(l.label,i.name) name FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id=? AND i.category='plat'").all(o.id)})),
 n=st=>orders.filter(o=>st.includes(o.status)).length;
 s.json({date:d,kitchen:q.user.name,brand:brand().name,orders,sum:{received:orders.length,accepted:n(['accepte','pret','paye']),ready:n(['pret','paye']),refused:n(['refuse']),cancelled:n(['annule']),pending:n(['attente'])},
  dishes:db.prepare(`SELECT i.name,SUM(l.qty) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE i.category='plat' AND o.status IN('accepte','pret','paye') AND date(o.created_at)=? AND o.act_id IN(${inl(acts)}) GROUP BY i.id ORDER BY qty DESC`).all(d),
  ingredients:db.prepare(`SELECT g.name,g.unit,ROUND(-SUM(m.qty),3) qty FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id JOIN items i ON i.id=m.item_id AND i.category IN('plat','accomp') WHERE m.reason='vente' AND date(m.created_at)=? AND m.act_id IN(${inl(acts)}) GROUP BY g.id ORDER BY g.name`).all(d)})});
// --- Sauvegardes (quotidiennes + à la demande)
const BK_DIR=process.env.BACKUP_DIR||path.join(DATA_DIR,'backups'),BK_KEEP=process.env.BACKUP_KEEP===undefined?14:+process.env.BACKUP_KEEP,BK_HOUR=process.env.BACKUP_HOUR===undefined?3:+process.env.BACKUP_HOUR,AUTO=/^resto-\d{4}-\d{2}-\d{2}-\d{2}-\d{2}\.db$/;
const stamp=()=>new Date().toISOString().slice(0,16).replace(/[T:]/g,'-');
function backup(prefix='resto-'){fs.mkdirSync(BK_DIR,{recursive:true});const f=path.join(BK_DIR,prefix+stamp()+'.db');if(fs.existsSync(f))return f;db.exec('PRAGMA wal_checkpoint(PASSIVE)');db.exec(`VACUUM INTO '${f.replace(/'/g,"''")}'`);return f}
function prune(){if(!(BK_KEEP>0))return;const l=fs.readdirSync(BK_DIR).filter(n=>AUTO.test(n)).sort();l.slice(0,Math.max(0,l.length-BK_KEEP)).forEach(n=>{try{fs.unlinkSync(path.join(BK_DIR,n))}catch(e){}})}
function autoBackup(){if(BK_KEEP===0)return;try{fs.mkdirSync(BK_DIR,{recursive:true});const today=new Date().toISOString().slice(0,10),all=fs.readdirSync(BK_DIR).filter(n=>AUTO.test(n));
 if(!all.some(n=>n.startsWith('resto-'+today))&&(new Date().getUTCHours()>=BK_HOUR||!all.length)){backup();prune();console.log('Sauvegarde automatique effectuée')}}catch(e){console.log('Sauvegarde automatique impossible : '+e.message)}}
const adminOnly=[auth(),(q,s,n)=>q.user.role==='admin'?n():s.status(403).json({error:'Réservé au gérant'})];
app.get('/api/backups',...adminOnly,(q,s)=>{let files=[];try{files=fs.readdirSync(BK_DIR).filter(n=>/^resto-.*\.db$/.test(n)).map(n=>{const st=fs.statSync(path.join(BK_DIR,n));return{name:n,size:st.size,mtime:st.mtime.toISOString().slice(0,16).replace('T',' ')}}).sort((a,b)=>b.name.localeCompare(a.name))}catch(e){}s.json({files,keep:BK_KEEP,hour:BK_HOUR})});
app.get('/api/backups/:name',...adminOnly,(q,s)=>{const n=q.params.name;if(!/^resto-[\w.-]+\.db$/.test(n))return s.status(400).end();const f=path.join(BK_DIR,n);if(!fs.existsSync(f))return s.status(404).end();s.download(f,n)});
app.post('/api/backup/restore',...adminOnly,express.raw({type:'application/octet-stream',limit:'300mb'}),(q,s)=>{const tmp=DBFILE+'.upload';
 try{const buf=q.body;if(!Buffer.isBuffer(buf)||buf.length<1024)throw new Error('Fichier vide ou invalide');
  if(buf.subarray(0,16).toString('latin1')!=='SQLite format 3\u0000')throw new Error("Ce fichier n'est pas une sauvegarde MonResto+ (.db)");
  fs.writeFileSync(tmp,buf);const t=new DatabaseSync(tmp);let ok=false,info={};
  try{const T=new Set(t.prepare("SELECT name FROM sqlite_master WHERE type='table'").all().map(x=>x.name));ok=['users','orders','items','ingredients','stock'].every(x=>T.has(x));
   if(ok){if(!t.prepare("SELECT 1 FROM users WHERE role='admin' AND active=1").get())throw new Error('Cette sauvegarde ne contient aucun compte gérant actif');
    info={orders:t.prepare('SELECT COUNT(*) c FROM orders').get().c,items:t.prepare('SELECT COUNT(*) c FROM items').get().c,last:t.prepare('SELECT MAX(created_at) m FROM orders').get().m}}}finally{t.close()}
  if(!ok)throw new Error("Ce fichier n'est pas une sauvegarde MonResto+ (tables manquantes)");
  backup('resto-avant-restauration-');fs.renameSync(tmp,DBFILE+'.restore');
  s.json({ok:1,...info,restart:true});setTimeout(()=>{console.log('Redémarrage pour appliquer la sauvegarde...');process.exit(42)},800)}
 catch(e){try{fs.unlinkSync(tmp)}catch(x){}s.status(400).json({error:e.message})}});
// repartir de zéro : efface produits, ventes, stock, comptes… (sauvegarde faite avant) ; garde le compte du gérant, le nom, le logo et le thème
app.post('/api/reset',...adminOnly,(q,s,n)=>{if(q.body.confirm!=='EFFACER')return s.status(400).json({error:'Tapez EFFACER pour confirmer'});try{q.keep=backup('resto-avant-remise-a-zero-')}catch(e){return s.status(500).json({error:'Sauvegarde impossible : '+e.message})}n()},H(q=>{const keep=q.keep;
 const KEEP=new Set(['users','settings','activities','user_acts','expense_cats','sessions','sqlite_sequence']);
 for(const t of db.prepare("SELECT name FROM sqlite_master WHERE type='table'").all().map(x=>x.name))if(!KEEP.has(t))db.exec(`DELETE FROM "${t}"`);
 db.prepare('DELETE FROM users WHERE id<>?').run(q.user.id);db.prepare('DELETE FROM user_acts WHERE user_id<>?').run(q.user.id);db.prepare('DELETE FROM sessions WHERE user_id<>?').run(q.user.id);
 db.exec("DELETE FROM settings WHERE key IN('gl_cons')");for(const k of['gl_formulas_v1','gl_nocreate','waiters_v1','imports_common_v1'])setSetting(k,'1');mkBouchon();
 try{db.exec("DELETE FROM sqlite_sequence WHERE name NOT IN('users','activities')")}catch(e){}
 return{backup:path.basename(keep)}}));
app.get('/api/backup/download',...adminOnly,(q,s)=>{try{const f=backup('resto-manuel-');s.download(f,path.basename(f),()=>fs.unlink(f,()=>{}))}catch(e){s.status(500).json({error:'Sauvegarde impossible : '+e.message})}});
// --- Charges (loyer, salaires, électricité...)
const MG='Moyens généraux',EXP_CATS=['Loyer','Salaires','Électricité / Eau','Transport','Entretien / Réparations','Communication','Moyens généraux','Taxes et impôts','Autres'];
EXP_CATS.forEach(c=>db.prepare('INSERT OR IGNORE INTO expense_cats(name,locked) VALUES(?,?)').run(c,c==='Salaires'?1:0));
const expCats=()=>db.prepare('SELECT name,locked FROM expense_cats ORDER BY locked,rowid').all();
app.get('/api/expenses',auth('principal','caisse'),(q,s)=>{if(q.user.role==='caisse'&&!canExpense(q.user))return s.status(403).json({error:'Accès refusé'});const d=today(),from=q.query.from||d,to=q.query.to||d,gen=actOf(q)===null;
 const CQ=q.user.role==='caisse'; // la caissière ne voit pas la paie (catégorie verrouillée Salaires)
 if(q.user.role!=='admin')return s.json({restricted:true,cat:MG,cats:[],catsFull:[],rows:db.prepare(`SELECT e.*,a.name act_name,u.name by_name FROM expenses e LEFT JOIN activities a ON a.id=e.act_id LEFT JOIN users u ON u.id=e.user_id WHERE e.category=? AND (e.status='a_payer' OR e.date BETWEEN ? AND ? OR e.paid_date BETWEEN ? AND ?) AND (e.act_id IN(${inl(allowedIds(q.user))}) OR e.act_id IS NULL) ORDER BY e.status='a_payer' DESC,e.date DESC,e.id DESC LIMIT 500`).all(MG,from,to,from,to)});
 s.json({cats:expCats().filter(c=>!(CQ&&c.locked)).map(c=>c.name),catsFull:expCats().filter(c=>!(CQ&&c.locked)),rows:db.prepare(`SELECT e.*,a.name act_name,u.name by_name FROM expenses e LEFT JOIN activities a ON a.id=e.act_id LEFT JOIN users u ON u.id=e.user_id WHERE e.date BETWEEN ? AND ? AND (e.act_id IN(${inl(actsOf(q))})${gen?' OR e.act_id IS NULL':''})${CQ?" AND e.category<>'Salaires'":''} ORDER BY e.date DESC,e.id DESC LIMIT 500`).all(from,to)})});
app.post('/api/expenses',auth('principal','caisse'),H(q=>{needExpense(q);if(q.user.role!=='admin'){if(q.body.category&&q.body.category!==MG){const e=new Error('Vous pouvez créer seulement des charges « '+MG+' »');e.status=403;throw e}q.body.category=MG}const b=q.body,amount=Math.round(+b.amount);
 if(!(amount>0))throw new Error('Montant invalide');if(!db.prepare('SELECT 1 FROM expense_cats WHERE name=?').get(String(b.category||'')))throw new Error('Choisissez une catégorie');
 if(!/^\d{4}-\d{2}-\d{2}$/.test(b.date||'')||isNaN(new Date(b.date)))throw new Error('Date invalide');
 const act=b.act_id?+b.act_id:null;if(act&&!allowedIds(q.user).includes(act))throw new Error('Activité non autorisée');
 const paid=b.status!=='a_payer',mode=MODES.includes(b.pay_mode)?b.pay_mode:'cash';
 db.prepare('INSERT INTO expenses(act_id,category,label,amount,date,user_id,status,paid_date,pay_mode) VALUES(?,?,?,?,?,?,?,?,?)').run(act,db.prepare('SELECT name FROM expense_cats WHERE name=?').get(b.category).name,String(b.label||'').trim().slice(0,120),amount,b.date,q.user.id,paid?'paye':'a_payer',paid?b.date:null,paid?mode:null)}));
app.post('/api/expenses/:id/pay',auth('principal','caisse'),H(q=>{needExpense(q);const e=db.prepare('SELECT * FROM expenses WHERE id=?').get(q.params.id);if(!e)throw new Error('Charge introuvable');if(e.act_id&&!allowedIds(q.user).includes(e.act_id))throw new Error('Activité non autorisée');if(e.status==='paye')throw new Error('Cette charge est déjà payée');if(q.user.role!=='admin'&&e.category!==MG){const x=new Error('Vous pouvez payer seulement les charges « '+MG+' »');x.status=403;throw x}
 if(!MODES.includes(q.body.mode))throw new Error('Choisissez le mode de paiement (Wave, OM ou Espèces)');const d=q.body.date||today();if(!/^\d{4}-\d{2}-\d{2}$/.test(d)||isNaN(new Date(d)))throw new Error('Date invalide');
 db.prepare("UPDATE expenses SET status='paye',paid_date=?,pay_mode=? WHERE id=?").run(d,q.body.mode,e.id)}));
app.post('/api/expense-cats',auth('principal'),H(q=>{needExpense(q);needAdmin(q);const n=String(q.body.name||'').trim().slice(0,40);if(!n)throw new Error('Donnez un nom à la catégorie');if(db.prepare('SELECT 1 FROM expense_cats WHERE name=?').get(n))throw new Error('Cette catégorie existe déjà');db.prepare('INSERT INTO expense_cats(name) VALUES(?)').run(n)}));
app.delete('/api/expense-cats/:name',auth('principal'),H(q=>{needExpense(q);needAdmin(q);const c=db.prepare('SELECT * FROM expense_cats WHERE name=?').get(q.params.name);if(!c)throw new Error('Catégorie introuvable');if(c.name===MG)throw new Error('« '+MG+' » sert aux paiements de la caissière : impossible de la supprimer');if(c.locked)throw new Error('Cette catégorie est utilisée par la paie : impossible de la supprimer');
 const n=db.prepare('SELECT COUNT(*) n FROM expenses WHERE category=?').get(c.name).n;if(n)throw new Error('Cette catégorie est utilisée par '+n+' charge(s) : supprimez-les ou changez leur catégorie d\'abord');db.prepare('DELETE FROM expense_cats WHERE name=?').run(c.name)}));
app.delete('/api/expenses/:id',auth('principal'),H(q=>{needExpense(q);needAdmin(q);const ex=db.prepare('SELECT act_id FROM expenses WHERE id=?').get(q.params.id);if(!ex)throw new Error('Charge introuvable');if(ex.act_id&&!allowedIds(q.user).includes(ex.act_id))throw new Error('Activité non autorisée');if(db.prepare('SELECT 1 FROM payslips WHERE expense_id=?').get(q.params.id))throw new Error('Cette charge vient de la paie du mois : annulez la validation de la paie (menu Employés) pour la supprimer');db.prepare('DELETE FROM expenses WHERE id=?').run(q.params.id)}));
// --- Employés : fiches, avances / primes / retenues, paie, présences, planning
const HR_ON=()=>setting('hr_module','0')==='1';
const hrOnly=[auth(),(q,s,n)=>!HR_ON()?s.status(403).json({error:'Le module Employés est désactivé (Paramètres › Personnalisation).'}):canHr(q.user)?n():s.status(403).json({error:"Vous n'avez pas le droit de gérer les employés. Demandez-le au gérant (Gestion > Utilisateurs)."})];
const needAdmin=q=>{if(q.user.role!=='admin'){const e=new Error('Action réservée au gérant');e.status=403;throw e}};
const scopeSql=(q,col)=>`(${col} IN(${inl(actsOf(q))})${actOf(q)===null?` OR ${col} IS NULL`:''})`;
const monthOk=m=>/^\d{4}-(0[1-9]|1[0-2])$/.test(String(m||'')),dateOk=d=>/^\d{4}-\d{2}-\d{2}$/.test(String(d||''))&&!isNaN(new Date(d+'T12:00:00Z'));
const addDays=(d,n)=>{const x=new Date(d+'T12:00:00Z');x.setUTCDate(x.getUTCDate()+n);return x.toISOString().slice(0,10)};
const empOf=(q,id)=>{const e=db.prepare('SELECT * FROM employees WHERE id=?').get(id);if(!e)throw new Error('Employé introuvable');if(e.act_id?!allowedIds(q.user).includes(e.act_id):!ROLEALL(q.user.role))throw new Error("Cet employé n'appartient pas à vos activités");return e};
const EMPSEL='SELECT e.*,a.name act_name,u.name account_name,u.username account_username FROM employees e LEFT JOIN activities a ON a.id=e.act_id LEFT JOIN users u ON u.id=e.user_id';
function empData(q,b,id=0){const name=String(b.name||'').trim();if(!name)throw new Error('Le nom est obligatoire');const salary=Math.round(+b.salary||0);if(salary<0)throw new Error('Salaire invalide');
 const act=b.act_id?+b.act_id:null;if(act?!allowedIds(q.user).includes(act):!ROLEALL(q.user.role))throw new Error('Choisissez une activité');
 const uid=b.user_id?+b.user_id:null;if(uid){if(!db.prepare('SELECT 1 FROM users WHERE id=?').get(uid))throw new Error('Compte introuvable');if(db.prepare('SELECT 1 FROM employees WHERE user_id=? AND id<>?').get(uid,id))throw new Error('Ce compte est déjà lié à un autre employé')}
 return{name,job:String(b.job||'').trim().slice(0,60),phone:String(b.phone||'').trim().slice(0,30),act,salary,uid}}
app.get('/api/employees',...hrOnly,(q,s)=>s.json(db.prepare(`${EMPSEL} WHERE ${scopeSql(q,'e.act_id')} ORDER BY COALESCE(e.act_id,99),e.name`).all()));
app.get('/api/hr/accounts',...hrOnly,(q,s)=>s.json(db.prepare('SELECT id,name,username,role FROM users WHERE active=1 ORDER BY name').all()));
app.post('/api/employees',...hrOnly,H(q=>{const d=empData(q,q.body);return{id:db.prepare('INSERT INTO employees(name,phone,job,act_id,salary,user_id) VALUES(?,?,?,?,?,?)').run(d.name,d.phone,d.job,d.act,d.salary,d.uid).lastInsertRowid}}));
app.put('/api/employees/:id',...hrOnly,H(q=>{const e=empOf(q,q.params.id),d=empData(q,q.body,e.id);db.prepare('UPDATE employees SET name=?,phone=?,job=?,act_id=?,salary=?,user_id=? WHERE id=?').run(d.name,d.phone,d.job,d.act,d.salary,d.uid,e.id)}));
app.delete('/api/employees/:id',...hrOnly,H(q=>{needAdmin(q);const e=empOf(q,q.params.id);db.prepare('UPDATE payslips SET employee_id=NULL WHERE employee_id=?').run(e.id);
 ['emp_adjust','attendance','shifts'].forEach(t=>db.prepare(`DELETE FROM ${t} WHERE employee_id=?`).run(e.id));db.prepare('DELETE FROM employees WHERE id=?').run(e.id)}));
// avances, primes, retenues
const lockedMonth=(eid,month)=>!!db.prepare('SELECT 1 FROM payslips WHERE employee_id=? AND month=?').get(eid,month);
app.get('/api/hr/adjustments',...hrOnly,(q,s)=>{const month=q.query.month||today().slice(0,7);if(!monthOk(month))return s.status(400).json({error:'Mois invalide'});
 s.json(db.prepare(`SELECT j.*,e.name employee_name FROM emp_adjust j JOIN employees e ON e.id=j.employee_id WHERE substr(j.date,1,7)=? AND ${scopeSql(q,'e.act_id')} ORDER BY j.date DESC,j.id DESC`).all(month).map(j=>({...j,locked:lockedMonth(j.employee_id,month)})))});
app.post('/api/hr/adjustments',...hrOnly,H(q=>{const b=q.body,e=empOf(q,b.employee_id),amount=Math.round(+b.amount);if(!['avance','prime','retenue'].includes(b.kind))throw new Error('Type invalide (avance, prime ou retenue)');
 if(!(amount>0))throw new Error('Montant invalide');if(!dateOk(b.date))throw new Error('Date invalide');if(lockedMonth(e.id,b.date.slice(0,7)))throw new Error('La paie de ce mois est déjà validée : annulez-la pour modifier');
 db.prepare('INSERT INTO emp_adjust(employee_id,kind,amount,date,label,user_id) VALUES(?,?,?,?,?,?)').run(e.id,b.kind,amount,b.date,String(b.label||'').trim().slice(0,120),q.user.id)}));
app.delete('/api/hr/adjustments/:id',...hrOnly,H(q=>{const j=db.prepare('SELECT * FROM emp_adjust WHERE id=?').get(q.params.id);if(!j)throw new Error('Introuvable');empOf(q,j.employee_id);
 if(lockedMonth(j.employee_id,j.date.slice(0,7)))throw new Error('La paie de ce mois est déjà validée : annulez-la pour modifier');db.prepare('DELETE FROM emp_adjust WHERE id=?').run(j.id)}));
// paie du mois : charge salaire = salaire + primes - retenues ; net à payer = charge - avances déjà versées
function payrollRows(q,month){return db.prepare(`${EMPSEL} WHERE ${scopeSql(q,'e.act_id')} ORDER BY COALESCE(e.act_id,99),e.name`).all().map(e=>{const slip=db.prepare('SELECT * FROM payslips WHERE employee_id=? AND month=?').get(e.id,month);
  const adj=k=>db.prepare("SELECT COALESCE(SUM(amount),0) v FROM emp_adjust WHERE employee_id=? AND kind=? AND substr(date,1,7)=?").get(e.id,k,month).v,att=st=>db.prepare("SELECT COUNT(*) n FROM attendance WHERE employee_id=? AND status=? AND substr(date,1,7)=?").get(e.id,st,month).n;
  const v=slip?{salary:slip.salary,bonuses:slip.bonuses,advances:slip.advances,deductions:slip.deductions}:{salary:e.salary,bonuses:adj('prime'),advances:adj('avance'),deductions:adj('retenue')},cost=v.salary+v.bonuses-v.deductions;
  return{id:e.id,name:slip?.employee_name||e.name,job:e.job,act_id:e.act_id,act_name:e.act_name||'Générale',...v,cost,net:cost-v.advances,absences:att('absent'),lates:att('retard'),validated:!!slip,paid_date:slip?.paid_date||null}})}
app.get('/api/hr/payroll',...hrOnly,(q,s)=>{const month=q.query.month||today().slice(0,7);if(!monthOk(month))return s.status(400).json({error:'Mois invalide'});
 const rows=payrollRows(q,month),orph=db.prepare(`SELECT * FROM payslips WHERE employee_id IS NULL AND month=? AND ${scopeSql(q,'act_id')}`).all(month).map(p=>({id:null,name:p.employee_name,job:p.job,act_id:p.act_id,act_name:actName(p.act_id)||'Générale',salary:p.salary,bonuses:p.bonuses,advances:p.advances,deductions:p.deductions,cost:p.cost,net:p.net,absences:0,lates:0,validated:true,paid_date:p.paid_date})),all=[...rows,...orph],sum=k=>all.reduce((a,r)=>a+r[k],0);
 s.json({month,rows:all,totals:{salary:sum('salary'),bonuses:sum('bonuses'),deductions:sum('deductions'),advances:sum('advances'),cost:sum('cost'),net:sum('net')},pending:rows.filter(r=>!r.validated).length,done:all.filter(r=>r.validated).length})});
app.post('/api/hr/payroll/validate',...hrOnly,H(q=>{needAdmin(q);const month=q.body.month,date=q.body.date||today();if(!monthOk(month))throw new Error('Mois invalide');if(!dateOk(date))throw new Error('Date de paiement invalide');
 const rows=payrollRows(q,month).filter(r=>!r.validated);if(!rows.length)throw new Error('Aucune paie à valider pour ce mois');
 const groups={};rows.forEach(r=>{const k=r.act_id??'g';(groups[k]??={act:r.act_id,cost:0,slips:[]});groups[k].cost+=r.cost;groups[k].slips.push(r)});let total=0;
 for(const g of Object.values(groups)){const ex=g.cost>0?db.prepare('INSERT INTO expenses(act_id,category,label,amount,date,user_id) VALUES(?,?,?,?,?,?)').run(g.act,'Salaires',`Paie ${month} (${g.slips.length} employé${g.slips.length>1?'s':''})`,g.cost,date,q.user.id).lastInsertRowid:null;
  g.slips.forEach(r=>db.prepare('INSERT INTO payslips(employee_id,employee_name,job,act_id,month,salary,bonuses,advances,deductions,cost,net,paid_date,expense_id,user_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)').run(r.id,r.name,r.job,r.act_id,month,r.salary,r.bonuses,r.advances,r.deductions,r.cost,r.net,date,ex,q.user.id));total+=g.cost}
 return{validated:rows.length,total}}));
app.post('/api/hr/payroll/cancel',...hrOnly,H(q=>{needAdmin(q);const month=q.body.month;if(!monthOk(month))throw new Error('Mois invalide');
 const slips=db.prepare(`SELECT * FROM payslips WHERE month=? AND ${scopeSql(q,'act_id')}`).all(month);if(!slips.length)throw new Error('Aucune paie validée pour ce mois');
 new Set(slips.map(x=>x.expense_id).filter(Boolean)).forEach(id=>db.prepare('DELETE FROM expenses WHERE id=?').run(id));slips.forEach(x=>db.prepare('DELETE FROM payslips WHERE id=?').run(x.id));return{cancelled:slips.length}}));
// présences
app.get('/api/hr/attendance',...hrOnly,(q,s)=>{const d=q.query.date||today();if(!dateOk(d))return s.status(400).json({error:'Date invalide'});
 const rows=db.prepare(`SELECT e.id employee_id,e.name,e.job,a.name act_name,t.status,t.note FROM employees e LEFT JOIN activities a ON a.id=e.act_id LEFT JOIN attendance t ON t.employee_id=e.id AND t.date=? WHERE ${scopeSql(q,'e.act_id')} ORDER BY COALESCE(e.act_id,99),e.name`).all(d);
 const summary=db.prepare(`SELECT e.id employee_id,e.name,COALESCE(SUM(t.status='present'),0) present,COALESCE(SUM(t.status='retard'),0) retard,COALESCE(SUM(t.status='absent'),0) absent FROM employees e LEFT JOIN attendance t ON t.employee_id=e.id AND substr(t.date,1,7)=? WHERE ${scopeSql(q,'e.act_id')} GROUP BY e.id ORDER BY COALESCE(e.act_id,99),e.name`).all(d.slice(0,7));
 s.json({date:d,rows,summary})});
app.post('/api/hr/attendance',...hrOnly,H(q=>{const{employee_id,date,status,note}=q.body,e=empOf(q,employee_id);if(!dateOk(date))throw new Error('Date invalide');
 if(!status){db.prepare('DELETE FROM attendance WHERE employee_id=? AND date=?').run(e.id,date);return}if(!['present','retard','absent'].includes(status))throw new Error('Statut invalide');
 db.prepare('INSERT INTO attendance(employee_id,date,status,note,user_id) VALUES(?,?,?,?,?) ON CONFLICT(employee_id,date) DO UPDATE SET status=excluded.status,note=excluded.note,user_id=excluded.user_id').run(e.id,date,status,String(note||'').trim().slice(0,120),q.user.id)}));
app.post('/api/hr/attendance/fill',...hrOnly,H(q=>{const d=q.body.date;if(!dateOk(d))throw new Error('Date invalide');let n=0;
 db.prepare(`SELECT e.id FROM employees e WHERE ${scopeSql(q,'e.act_id')} AND NOT EXISTS(SELECT 1 FROM attendance t WHERE t.employee_id=e.id AND t.date=?)`).all(d).forEach(r=>{db.prepare("INSERT INTO attendance(employee_id,date,status,user_id) VALUES(?,?,'present',?)").run(r.id,d,q.user.id);n++});return{marked:n}}));
// planning
const HHMM=/^([01]\d|2[0-3]):[0-5]\d$/;
app.get('/api/hr/shifts',...hrOnly,(q,s)=>{const{from,to}=q.query;if(!dateOk(from)||!dateOk(to))return s.status(400).json({error:'Dates invalides'});
 s.json({employees:db.prepare(`${EMPSEL} WHERE ${scopeSql(q,'e.act_id')} ORDER BY COALESCE(e.act_id,99),e.name`).all().map(e=>({id:e.id,name:e.name,job:e.job,act_name:e.act_name||'Générale'})),
  shifts:db.prepare(`SELECT s.employee_id,s.date,s.label,s.h_start,s.h_end FROM shifts s JOIN employees e ON e.id=s.employee_id WHERE s.date BETWEEN ? AND ? AND ${scopeSql(q,'e.act_id')}`).all(from,to)})});
app.post('/api/hr/shifts',...hrOnly,H(q=>{const{employee_id,date,label,start,end}=q.body,e=empOf(q,employee_id);if(!dateOk(date))throw new Error('Date invalide');
 if(!label){db.prepare('DELETE FROM shifts WHERE employee_id=? AND date=?').run(e.id,date);return}
 const rest=label==='Repos';if(!rest&&(!HHMM.test(start||'')||!HHMM.test(end||'')))throw new Error('Horaires invalides (format HH:MM)');
 db.prepare('INSERT INTO shifts(employee_id,date,label,h_start,h_end,user_id) VALUES(?,?,?,?,?,?) ON CONFLICT(employee_id,date) DO UPDATE SET label=excluded.label,h_start=excluded.h_start,h_end=excluded.h_end,user_id=excluded.user_id').run(e.id,date,String(label).slice(0,30),rest?null:start,rest?null:end,q.user.id)}));
app.post('/api/hr/shifts/copy',...hrOnly,H(q=>{const{from,to}=q.body;if(!dateOk(from)||!dateOk(to))throw new Error('Dates invalides');const diff=Math.round((new Date(to+'T12:00:00Z')-new Date(from+'T12:00:00Z'))/864e5);let n=0;
 db.prepare(`SELECT s.* FROM shifts s JOIN employees e ON e.id=s.employee_id WHERE s.date BETWEEN ? AND ? AND ${scopeSql(q,'e.act_id')}`).all(from,addDays(from,6)).forEach(r=>{
  db.prepare('INSERT INTO shifts(employee_id,date,label,h_start,h_end,user_id) VALUES(?,?,?,?,?,?) ON CONFLICT(employee_id,date) DO UPDATE SET label=excluded.label,h_start=excluded.h_start,h_end=excluded.h_end,user_id=excluded.user_id').run(r.employee_id,addDays(r.date,diff),r.label,r.h_start,r.h_end,q.user.id);n++});return{copied:n}}));
// --- Personnalisation (gérant)
app.post('/api/settings',...adminOnly,H(q=>{const b=q.body;if(b.role_design!==undefined)setSetting('role_design',b.role_design?'1':'0');if(b.hr_module!==undefined)setSetting('hr_module',b.hr_module?'1':'0');if(b.app_name!==undefined){const n=String(b.app_name).trim();if(!n||n.length>40)throw new Error('Le nom doit contenir entre 1 et 40 caractères');setSetting('app_name',n)}
 if(b.theme!==undefined){if(!THEMES[b.theme])throw new Error('Thème inconnu');setSetting('theme',b.theme)}}));
app.post('/api/setup/done',...adminOnly,H(q=>{db.prepare("DELETE FROM settings WHERE key='setup_pending'").run()}));
app.post('/api/settings/logo',...adminOnly,H(q=>{const b=q.body;for(const k of['logo','icon192','icon512']){const m=/^data:image\/(png|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/.exec(b[k]||'');if(!m)throw new Error('Image invalide (PNG, JPG ou WebP)');if(Buffer.from(m[2],'base64').length>800*1024)throw new Error('Image trop lourde (800 Ko maximum)')}
 setSetting('logo',b.logo);setSetting('logo192',b.icon192);setSetting('logo512',b.icon512);setSetting('logo_v',Date.now())}));
// QR code marchand Wave imprimé sur l'addition (image fournie par l'application Wave Business)
app.post('/api/settings/wave',...adminOnly,H(q=>{const b=q.body;if(b.qr!==undefined){const m=/^data:image\/(png|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/.exec(b.qr||'');if(!m)throw new Error('Image invalide (PNG, JPG ou WebP)');if(Buffer.from(m[2],'base64').length>1600*1024)throw new Error('Image trop lourde');setSetting('wave_qr',b.qr);setSetting('wave_v',Date.now())}
 if(b.label!==undefined)setSetting('wave_label',String(b.label||'').trim().slice(0,80))}));
app.post('/api/settings/kitchen',...adminOnly,H(q=>{const b=q.body;if(b.mode!==undefined)setSetting('kitchen_mode',b.mode==='papier'?'papier':'ecran');if(b.caisse!==undefined)setSetting('kprint_caisse',b.caisse?'1':'0');if(b.screen!==undefined)setSetting('kscreen',b.screen?'1':'0');
 if(b.ip!==undefined){const ip=String(b.ip||'').trim();if(ip&&!/^(\d{1,3}\.){3}\d{1,3}$|^[a-z0-9.-]+$/i.test(ip))throw new Error('Adresse IP invalide (ex : 192.168.1.120)');setSetting('kprinter_ip',ip)}
 if(b.port!==undefined){const p=+b.port||9100;if(p<1||p>65535)throw new Error('Port invalide');setSetting('kprinter_port',String(p))}if(b.cols!==undefined)setSetting('kprinter_cols',+b.cols===32?'32':'48')}));
app.get('/api/settings/kitchen',...adminOnly,(q,s)=>s.json({mode:setting('kitchen_mode','papier'),caisse:setting('kprint_caisse','1')==='1',screen:setting('kscreen','0')==='1',ip:setting('kprinter_ip',''),port:+setting('kprinter_port','9100'),cols:+setting('kprinter_cols','48')}));
app.post('/api/kprint/test',...adminOnly,async(q,s)=>{const ip=String(q.body?.ip||setting('kprinter_ip','')).trim();if(!ip)return s.status(400).json({error:"Indiquez l'adresse IP de l'imprimante"});
 const r=await KP.send(ip,+(q.body?.port||setting('kprinter_port','9100'))||9100,KP.testTicket({...kopt(),cook:kCook(),cols:+(q.body?.cols||setting('kprinter_cols','48'))||48}));s.status(r.ok?200:502).json(r.ok?{ok:1}:{error:r.error})});
app.get('/api/settings/water',...adminOnly,(q,s)=>{const it=+setting('water_item','0'),r=it?db.prepare('SELECT ing_id FROM recipes WHERE item_id=?').get(it):null;s.json({on:setting('water_on','0')==='1',ing_id:r?.ing_id||null})});
app.post('/api/settings/water',...adminOnly,H(q=>{const b=q.body,on=!!b.on;let ing=+b.ing_id||0;
 if(on){const g=db.prepare('SELECT id,act_id FROM ingredients WHERE id=? AND deleted=0').get(ing);if(!g)throw new Error("Choisissez la bouteille d'eau en stock");
  let it=+setting('water_item','0');if(!it||!db.prepare('SELECT 1 FROM items WHERE id=?').get(it)){it=mkItem(g.act_id||2,'Eau offerte','accomp',0,null,[{ing_id:ing,qty:1}]);setSetting('water_item',String(it))}
  else{db.prepare('DELETE FROM recipes WHERE item_id=?').run(it);db.prepare('INSERT INTO recipes VALUES(?,?,?)').run(it,ing,1)}}
 setSetting('water_on',on?'1':'0')}));
app.post('/api/settings/subcats',...adminOnly,H(q=>{const L=[...new Set((Array.isArray(q.body.list)?q.body.list:[]).map(x=>String(x).trim().slice(0,40)).filter(Boolean))];if(!L.length)throw new Error('Gardez au moins une sous-catégorie');setSetting('drink_subcats',L.join('|'))}));
app.delete('/api/settings/wave',...adminOnly,H(q=>{db.prepare("DELETE FROM settings WHERE key='wave_qr'").run();setSetting('wave_v',Date.now())}));
app.delete('/api/settings/logo',...adminOnly,H(q=>{for(const k of['logo','logo192','logo512'])db.prepare('DELETE FROM settings WHERE key=?').run(k);setSetting('logo_v',Date.now())}));
// --- Tableau de bord
const W=(a,ids)=>` AND ${a}.act_id IN(${inl(ids)})`;
const finance=(ids,PP,gen)=>{const ca=db.prepare(`SELECT COALESCE(SUM(l.qty*l.price),0) v,COUNT(DISTINCT o.id) n FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',ids)}`).get(...PP);
 const cogs=db.prepare(`SELECT COALESCE(-SUM(m.qty*m.cost),0) v FROM stock_moves m WHERE m.reason='vente' AND date(m.created_at) BETWEEN ? AND ?${W('m',ids)}`).get(...PP).v;
 const im=db.prepare(`SELECT COALESCE(SUM(l.qty*l.unit_cost),0) goods,COALESCE(SUM(l.qty*l.landed_cost),0) landed,COUNT(DISTINCT i.id) n FROM import_lines l JOIN imports i ON i.id=l.import_id WHERE i.status='valide' AND date(COALESCE(i.validated_at,i.created_at)) BETWEEN ? AND ? AND (i.act_id IN(${inl(ids)})${gen?' OR i.act_id IS NULL':''})`).get(...PP);
 const charges=db.prepare(`SELECT COALESCE(SUM(e.amount),0) v FROM expenses e WHERE e.date BETWEEN ? AND ? AND (e.act_id IN(${inl(ids)})${gen?' OR e.act_id IS NULL':''})`).get(...PP).v;
 return{ca:ca.v,orders:ca.n,cogs,goods:im.goods,landed:im.landed,imports:im.n,charges,profit:ca.v-im.landed-charges}};
// ===== Tableau de bord : « À surveiller », performance, glacier, personnel =====
app.get('/api/dashboard/watch',auth('admin'),(q,s)=>{try{const d=today(),from=/^\d{4}-\d{2}-\d{2}$/.test(q.query.from||'')?q.query.from:d,to=/^\d{4}-\d{2}-\d{2}$/.test(q.query.to||'')?q.query.to:d,acts=actsOf(q),GEN=actOf(q)===null,P=[from,to],IN=inl(acts);
 const one=(sql,...a)=>db.prepare(sql).get(...a)||{},all=(sql,...a)=>db.prepare(sql).all(...a);
 const ordTot="(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id)";
 // argent en attente
 const credit=one(`SELECT COUNT(*) n,COALESCE(SUM(${ordTot}),0) v FROM orders o WHERE o.status='ouvert' AND NOT ${IMPAYE()} AND o.act_id IN(${IN})`),impaye=one(`SELECT COUNT(*) n,COALESCE(SUM(${ordTot}),0) v,COALESCE(SUM(COALESCE(o.credit,0)),0) cr FROM orders o WHERE ${PENDING} AND ${IMPAYE()} AND o.act_id IN(${IN})`);
 const creditList=all(`SELECT o.id,o.table_name,o.created_at,${ordTot} v FROM orders o WHERE o.status='ouvert' AND NOT ${IMPAYE()} AND o.act_id IN(${IN}) ORDER BY o.created_at LIMIT 8`);
 const dueExp=one(`SELECT COUNT(*) n,COALESCE(SUM(amount),0) v FROM expenses e WHERE e.status='a_payer' AND (e.act_id IN(${IN})${GEN?' OR e.act_id IS NULL':''})`);
 const sup=one(`SELECT COUNT(*) n,COALESCE(SUM(t.tot-t.paid),0) v FROM (SELECT i.id,ROUND((SELECT COALESCE(SUM(l.qty*l.unit_cost),0) FROM import_lines l WHERE l.import_id=i.id)+COALESCE(i.transport,0)+COALESCE(i.customs,0)) tot,CASE WHEN i.settled THEN 1e15 ELSE (SELECT COALESCE(SUM(amount),0) FROM import_pays p WHERE p.import_id=i.id) END paid FROM imports i WHERE COALESCE(i.status,'valide')='valide' AND (i.act_id IS NULL OR i.act_id IN(${IN}))) t WHERE t.tot-t.paid>0.5`);
 // contrôle
 const cl=all(`SELECT u.name,COUNT(*) n,SUM(COALESCE(c.counted_cash,c.cash)-c.cash) ecart,SUM(CASE WHEN COALESCE(c.counted_cash,c.cash)<c.cash THEN 1 ELSE 0 END) manques FROM closures c LEFT JOIN users u ON u.id=c.user_id WHERE date(c.created_at) BETWEEN ? AND ? AND c.act_id IN(${IN}) GROUP BY c.user_id ORDER BY ecart`,...P);
 const mv=r=>one(`SELECT COUNT(*) n,COALESCE(SUM(m.qty*m.cost),0) v FROM stock_moves m WHERE m.reason=? AND date(m.created_at) BETWEEN ? AND ?`,r,...P);
 const loss=mv('perte'),lossTop=all(`SELECT g.name,ROUND(-SUM(m.qty),2) q,-SUM(m.qty*m.cost) v FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id WHERE m.reason='perte' AND date(m.created_at) BETWEEN ? AND ? GROUP BY g.id ORDER BY v DESC LIMIT 5`,...P);
 const inv=one(`SELECT COALESCE(SUM(CASE WHEN m.qty<0 THEN -m.qty*m.cost END),0) miss,COALESCE(SUM(CASE WHEN m.qty>0 THEN m.qty*m.cost END),0) extra FROM stock_moves m WHERE m.reason='inventaire' AND date(m.created_at) BETWEEN ? AND ?`,...P);
 const over=one(`SELECT COUNT(*) n,COALESCE(SUM(${ordTot}),0) v FROM orders o WHERE o.override=1 AND o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${IN})`,...P);
 const canc=one(`SELECT SUM(CASE WHEN o.status='annule' THEN 1 ELSE 0 END) annule,SUM(CASE WHEN o.status='refuse' THEN 1 ELSE 0 END) refuse,COALESCE(SUM(${ordTot}),0) v FROM orders o WHERE o.status IN('annule','refuse') AND date(o.created_at) BETWEEN ? AND ? AND o.act_id IN(${IN})`,...P);
 const dup=one(`SELECT COUNT(*) n,COALESCE(SUM(MAX(receipt_n-1,0)+COALESCE(dup_n,0)),0) copies FROM orders o WHERE (o.receipt_n>1 OR o.dup_n>0) AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${IN})`,...P);
 const offl=one(`SELECT COUNT(*) n,COALESCE(SUM(${ordTot}),0) v FROM orders o WHERE o.offline=1 AND o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${IN})`,...P);
 // performance
 const nd=Math.round((new Date(to)-new Date(from))/864e5)+1,pf=new Date(new Date(from)-nd*864e5).toISOString().slice(0,10),pt=new Date(new Date(from)-864e5).toISOString().slice(0,10);
 const bask=(a,b)=>one(`SELECT COUNT(*) n,COALESCE(SUM(${ordTot}),0) v FROM orders o WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${IN})`,a,b);
 const b1=bask(from,to),b0=bask(pf,pt);
 const waiters=all(`SELECT w.name,COUNT(*) n,SUM(w.ca) ca FROM (SELECT COALESCE(o.waiter_name,CASE WHEN u.role='serveur' THEN u.name END) name,${ordTot} ca FROM orders o LEFT JOIN users u ON u.id=o.user_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${IN})) w WHERE w.name IS NOT NULL GROUP BY w.name ORDER BY ca DESC LIMIT 8`,...P);
 const cashiers=all(`SELECT u.name,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca FROM payments p JOIN users u ON u.id=p.user_id WHERE date(p.created_at) BETWEEN ? AND ? AND p.act_id IN(${IN}) GROUP BY u.id ORDER BY ca DESC LIMIT 8`,...P);
 const kits=all(`SELECT k.name,SUM(l.qty) n,SUM(l.qty*l.price) ca,SUM(l.qty*(l.units*i.price-l.price)) remise FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN kits k ON k.id=l.kit_id JOIN items i ON i.id=l.item_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ? AND o.act_id IN(${IN}) GROUP BY k.id ORDER BY n DESC`,...P);
 // glacier : autonomie au rythme des 14 derniers jours
 const d14=new Date(new Date(d)-13*864e5).toISOString().slice(0,10);
 const glac=all(`SELECT g.id,g.name,g.per_bac,s.qty,s.min_qty,(SELECT COALESCE(-SUM(m.qty),0) FROM stock_moves m WHERE m.ing_id=g.id AND m.reason='vente' AND date(m.created_at)>=?) used FROM ingredients g JOIN stock s ON s.ing_id=g.id WHERE g.deleted=0 AND (g.per_bac IS NOT NULL OR g.id IN(SELECT r.ing_id FROM recipes r JOIN items i ON i.id=r.item_id WHERE i.role IN('contenant','biscuit') AND i.deleted=0)) ORDER BY g.per_bac IS NULL,g.name`,d14)
  .map(x=>{const perDay=x.used/14;return{name:x.name,bac:!!x.per_bac,qty:x.qty,min:x.min_qty,perDay:Math.round(perDay*100)/100,days:perDay>0?Math.floor(x.qty/perDay):null}});
 // personnel
 const month=d.slice(0,7),slip=one('SELECT COUNT(*) n,COALESCE(SUM(cost),0) v FROM payslips WHERE month=?',month),emp=one('SELECT COUNT(*) n,COALESCE(SUM(salary),0) v FROM employees');
 const att=all('SELECT status,COUNT(*) n FROM attendance WHERE date=? GROUP BY status',d),attN=k=>att.find(x=>x.status===k)?.n||0;
 s.json({from,to,impaye,credit:{...credit,list:creditList},dueExp,sup,closures:cl,cashGap:cl.reduce((a,x)=>a+(x.ecart||0),0),loss:{n:loss.n,v:-loss.v,top:lossTop},inv,over,canc:{annule:canc.annule||0,refuse:canc.refuse||0,v:canc.v,list:db.prepare(`SELECT o.id,o.table_name,o.status,o.cancel_reason,o.created_at,u.name cashier,${ordTot} v FROM orders o LEFT JOIN users u ON u.id=o.user_id WHERE o.status IN('annule','refuse') AND date(o.created_at) BETWEEN ? AND ? AND o.act_id IN(${IN}) ORDER BY o.id DESC LIMIT 50`).all(...P)},dup,offl,
  basket:{n:b1.n,avg:b1.n?Math.round(b1.v/b1.n):0,prevAvg:b0.n?Math.round(b0.v/b0.n):0},waiters,cashiers,kits,glac,
  staff:setting('hr_module','0')!=='1'?null:{month,validated:slip.n>0,mass:slip.n?slip.v:emp.v,employees:emp.n,present:attN('present'),late:attN('retard'),absent:attN('absent'),marked:att.reduce((a,x)=>a+x.n,0)}})}catch(e){s.status(400).json({error:e.message})}});
app.get('/api/dashboard',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,P=[from,to],acts=actsOf(q);
 const GEN=actOf(q)===null,K=(ids,PP=P,gen=false)=>finance(ids,PP,gen);
 const dd=x=>new Date(x+'T00:00:00'),MS=864e5,nd=Math.round((dd(to)-dd(from))/MS)+1,iso=x=>x.toLocaleDateString('sv'),prev=K(acts,[iso(new Date(dd(from)-nd*MS)),iso(new Date(dd(from)-MS))],GEN);
 const t=K(acts,P,GEN),list=db.prepare(`SELECT id,code,name FROM activities WHERE id IN(${inl(acts)}) ORDER BY id`).all().map(x=>({...x,...K([x.id])})).filter(x=>x.code!=='mixte'||x.ca>0);
 const da=db.prepare(`SELECT date(o.paid_at) d,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY d`).all(...P);
 const dc=db.prepare(`SELECT date(m.created_at) d,-SUM(m.qty*m.cost) c FROM stock_moves m WHERE m.reason='vente' AND date(m.created_at) BETWEEN ? AND ?${W('m',acts)} GROUP BY d`).all(...P);
 const dim=db.prepare(`SELECT date(COALESCE(i.validated_at,i.created_at)) d,SUM(l.qty*l.landed_cost) a FROM import_lines l JOIN imports i ON i.id=l.import_id WHERE i.status='valide' AND date(COALESCE(i.validated_at,i.created_at)) BETWEEN ? AND ? AND (i.act_id IN(${inl(acts)})${GEN?' OR i.act_id IS NULL':''}) GROUP BY d`).all(...P);
 const dch=db.prepare(`SELECT e.date d,SUM(e.amount) c FROM expenses e WHERE e.date BETWEEN ? AND ? AND (e.act_id IN(${inl(acts)})${GEN?' OR e.act_id IS NULL':''}) GROUP BY e.date`).all(...P);
 const days=[...new Set([...da.map(x=>x.d),...dc.map(x=>x.d),...dim.map(x=>x.d),...dch.map(x=>x.d)])].sort().slice(-31),series=days.map(x=>({d:x,ca:da.find(y=>y.d===x)?.ca||0,cogs:dc.find(y=>y.d===x)?.c||0,achats:dim.find(y=>y.d===x)?.a||0,charges:dch.find(y=>y.d===x)?.c||0}));
 const hrs=from===to?db.prepare(`SELECT strftime('%H',o.paid_at) h,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.status='paye' AND date(o.paid_at)=?${W('o',acts)} GROUP BY h`).all(from):[],hcs=from===to?db.prepare(`SELECT strftime('%H',m.created_at) h,-SUM(m.qty*m.cost) c FROM stock_moves m WHERE m.reason='vente' AND date(m.created_at)=?${W('m',acts)} GROUP BY h`).all(from):[];
 const hours=from===to?[...Array(24)].map((_,i)=>{const h=String(i).padStart(2,'0');return{h,ca:hrs.find(x=>x.h===h)?.ca||0,cogs:hcs.find(x=>x.h===h)?.c||0}}):[];
 const genCharges=GEN?db.prepare('SELECT COALESCE(SUM(amount),0) v FROM expenses WHERE act_id IS NULL AND date BETWEEN ? AND ?').get(...P).v:0;
 const genAchats=GEN?db.prepare("SELECT COALESCE(SUM(l.qty*l.landed_cost),0) v FROM import_lines l JOIN imports i ON i.id=l.import_id WHERE i.status='valide' AND i.act_id IS NULL AND date(COALESCE(i.validated_at,i.created_at)) BETWEEN ? AND ?").get(...P).v:0;
 const sales=db.prepare(`SELECT i.id,CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END name,i.category,SUM(l.qty*COALESCE(l.units,1)) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY i.id,CASE WHEN i.ref='__PLAT_LIBRE__' THEN lower(COALESCE(l.label,'')) ELSE '' END`).all(...P);
 const cm=Object.fromEntries(db.prepare(`SELECT m.item_id id,-SUM(m.qty*m.cost) c FROM stock_moves m WHERE m.reason='vente' AND date(m.created_at) BETWEEN ? AND ?${W('m',acts)} GROUP BY m.item_id`).all(...P).map(r=>[r.id,r.c]));
 const items=sales.map(x=>({...x,cost:cm[x.id]||0,margin:x.ca-(cm[x.id]||0)})).sort((a,b)=>b.margin-a.margin);
 const sv=db.prepare(`SELECT COALESCE(SUM(s.qty*g.cost),0) v,COUNT(*) n,COALESCE(SUM(CASE WHEN s.qty<=s.min_qty THEN 1 ELSE 0 END),0) low FROM stock s JOIN ingredients g ON g.id=s.ing_id`).get();
 const modes=db.prepare(`SELECT p.mode,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca FROM payments p WHERE date(p.created_at) BETWEEN ? AND ?${W('p',acts)} GROUP BY p.mode`).all(...P);
 const catSales=cat=>{const pl=db.prepare(`SELECT CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END name,SUM(l.qty) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE i.category=? AND o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY i.id,CASE WHEN i.ref='__PLAT_LIBRE__' THEN lower(COALESCE(l.label,'')) ELSE '' END ORDER BY qty DESC`).all(cat,...P),pld=db.prepare(`SELECT date(o.paid_at) d,SUM(l.qty) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE i.category=? AND o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY d ORDER BY d DESC`).all(cat,...P);return{total:pl.reduce((a,x)=>a+x.qty,0),ca:pl.reduce((a,x)=>a+x.ca,0),byItem:pl,byDay:pld}},plats=catSales('plat'),gl=db.prepare(`SELECT COALESCE(i.role,'boule') role,i.name,SUM(l.qty) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE i.category='glace' AND o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY i.id ORDER BY qty DESC`).all(...P),gd=db.prepare(`SELECT date(o.paid_at) d,SUM(CASE WHEN COALESCE(i.role,'boule')='boule' THEN l.qty ELSE 0 END) boules,SUM(CASE WHEN i.role='contenant' THEN l.qty ELSE 0 END) servies,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE i.category='glace' AND o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY d ORDER BY d DESC`).all(...P),
 glaces={boules:gl.filter(x=>x.role==='boule').reduce((a,x)=>a+x.qty,0),servies:gl.filter(x=>x.role==='contenant').reduce((a,x)=>a+x.qty,0),biscuits:gl.filter(x=>x.role==='biscuit').reduce((a,x)=>a+x.qty,0),formulas:gl.filter(x=>x.role==='formule'),ca:gl.reduce((a,x)=>a+x.ca,0),flavors:gl.filter(x=>x.role==='boule'),containers:gl.filter(x=>x.role==='contenant'||x.role==='biscuit'),byDay:gd};
 // chiffre d'affaires par famille : plats (avec accompagnements payants), boissons (avec les kits), glaces, autres
 const fam={plats:0,boissons:0,glaces:0,autres:0},famN={plats:0,boissons:0,glaces:0,autres:0};
 for(const x of sales){const k=x.category==='plat'||x.category==='accomp'?'plats':x.category==='boisson'?'boissons':x.category==='glace'?'glaces':'autres';fam[k]+=x.ca;famN[k]+=x.qty}
 const imp=db.prepare(`SELECT COUNT(*) n,COALESCE(SUM((SELECT SUM(l.qty*l.price) FROM order_lines l WHERE l.order_id=o.id)),0) total,COALESCE(SUM(COALESCE(o.credit,0)),0) credits,MIN(o.created_at) oldest FROM orders o WHERE ${PENDING} AND ${IMPAYE()} AND o.act_id IN(${inl(actsOf(q))})`).get();
 s.json({from,to,...t,prev,genCharges,genAchats,hours,plats,glaces,fam,famN,stockValue:sv.v,imp,low:sv.low,stockN:sv.n,acts:list,series,items,modes})});
// --- Rapports
app.get('/api/report',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,P=[from,to],acts=actsOf(q),A=sql=>db.prepare(sql).all(...P),GEN=actOf(q)===null;
 const RJ=o=>{if(q.user.role==='principal'){o.moves=[];o.totalIng=[]}return s.json(o)};RJ({from,to,fin:finance(acts,P,GEN),
  chCat:A(`SELECT e.category,COUNT(*) n,SUM(e.amount) amount FROM expenses e WHERE e.date BETWEEN ? AND ? AND (e.act_id IN(${inl(acts)})${GEN?' OR e.act_id IS NULL':''}) GROUP BY e.category ORDER BY amount DESC`),
  
  sales:A(`SELECT CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END name,i.category,a.name act_name,SUM(l.qty*COALESCE(l.units,1)) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id JOIN activities a ON a.id=o.act_id WHERE o.status='paye' AND date(o.paid_at) BETWEEN ? AND ?${W('o',acts)} GROUP BY i.id,CASE WHEN i.ref='__PLAT_LIBRE__' THEN lower(COALESCE(l.label,'')) ELSE '' END ORDER BY o.act_id,i.category,qty DESC`),
  perDish:A(`SELECT i.name dish,g.name ing,g.unit,ROUND(-SUM(m.qty),3) qty FROM stock_moves m JOIN items i ON i.id=m.item_id JOIN ingredients g ON g.id=m.ing_id WHERE m.reason='vente' AND date(m.created_at) BETWEEN ? AND ?${W('m',acts)} GROUP BY m.item_id,m.ing_id ORDER BY i.name,g.name`),
  totalIng:A(`SELECT g.name,a.name act_name,g.unit,g.kind,ROUND(-SUM(m.qty),3) qty FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id JOIN activities a ON a.id=m.act_id WHERE m.reason='vente' AND date(m.created_at) BETWEEN ? AND ?${W('m',acts)} GROUP BY g.id ORDER BY m.act_id,g.kind,g.name`),
  moves:A(`SELECT g.name,a.name act_name,g.unit,m.reason,ROUND(SUM(m.qty),3) qty FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id JOIN activities a ON a.id=m.act_id WHERE m.reason IN('reception','perte','inventaire') AND date(m.created_at) BETWEEN ? AND ?${W('m',acts)} GROUP BY g.id,m.reason ORDER BY m.act_id,m.reason,g.name`),
  modes:A(`SELECT p.mode,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca FROM payments p WHERE date(p.created_at) BETWEEN ? AND ?${W('p',acts)} GROUP BY p.mode`),
  byAct:A(`SELECT a.name,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca,SUM(CASE WHEN p.mode='wave' THEN p.amount ELSE 0 END) wave,SUM(CASE WHEN p.mode='om' THEN p.amount ELSE 0 END) om,SUM(CASE WHEN p.mode='cash' THEN p.amount ELSE 0 END) cash FROM payments p JOIN activities a ON a.id=p.act_id WHERE date(p.created_at) BETWEEN ? AND ?${W('p',acts)} GROUP BY a.id ORDER BY a.id`),
  cashiers:A(`SELECT u.name,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca,SUM(CASE WHEN p.mode='wave' THEN p.amount ELSE 0 END) wave,SUM(CASE WHEN p.mode='om' THEN p.amount ELSE 0 END) om,SUM(CASE WHEN p.mode='cash' THEN p.amount ELSE 0 END) cash FROM payments p JOIN users u ON u.id=p.user_id WHERE date(p.created_at) BETWEEN ? AND ?${W('p',acts)} GROUP BY u.id`),
  closures:A(`SELECT c.*,a.name act_name,u.name cashier FROM closures c JOIN activities a ON a.id=c.act_id LEFT JOIN users u ON u.id=c.user_id WHERE date(c.created_at) BETWEEN ? AND ?${W('c',acts)} ORDER BY c.id DESC`),
  refused:db.prepare(`SELECT COUNT(*) n FROM orders o WHERE status IN('refuse','annule') AND date(created_at) BETWEEN ? AND ?${W('o',acts)}`).get(...P).n,
  stock:stockRows(acts)})});
// --- Rapport du gérant (nouvelle présentation) : ventes par famille, moyens de paiement, créances, total, anomalies
app.get('/api/report/gerant',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,P=winRange(from,to,q.query.win),acts=actsOf(q),A=(sql,p=P)=>db.prepare(sql).all(...p);
 const ot='(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id)',pd='(SELECT COALESCE(SUM(x.amount),0) FROM payments x WHERE x.order_id=o.id)',NM="CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END";
 const sales=A(`SELECT ${NM} name,i.category,i.role,MAX(i.subcat) subcat,MAX(i.tirs) tirs,SUM(l.qty*COALESCE(l.units,1)) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE o.status='paye' AND o.paid_at BETWEEN ? AND ?${W('o',acts)} GROUP BY lower(${NM}),i.category,i.role ORDER BY i.category,ca DESC,qty DESC`);
 // contenu des formules glace (« emporter », « empoter »…) : boules par parfum, cornet / bol, biscuit
 const formulas=A(`SELECT pi.name formula,ci.name item,ci.role,ci.price iprice,SUM(c.qty*COALESCE(c.units,1)) qty FROM order_lines c JOIN order_lines p ON p.id=c.side_of JOIN items pi ON pi.id=p.item_id JOIN items ci ON ci.id=c.item_id JOIN orders o ON o.id=c.order_id WHERE o.status='paye' AND o.paid_at BETWEEN ? AND ? AND pi.category='glace' AND pi.role='formule'${W('o',acts)} GROUP BY pi.id,ci.id ORDER BY pi.name,CASE ci.role WHEN 'boule' THEN 0 WHEN 'contenant' THEN 1 ELSE 2 END,qty DESC`);
 const modes=A(`SELECT p.mode,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca FROM payments p WHERE p.created_at BETWEEN ? AND ?${W('p',acts)} GROUP BY p.mode`);
 const open=A(`SELECT o.id,o.client,o.table_name,o.credit_at at,${ot}-${pd} v FROM orders o WHERE o.credit=1 AND ${PENDING}${W('o',acts)} ORDER BY o.credit_at`,[]);
 const given=A(`SELECT o.id,o.client,${ot} v FROM orders o WHERE o.credit=1 AND o.credit_at BETWEEN ? AND ?${W('o',acts)}`);
 const repaid=A(`SELECT o.id,o.client,SUM(p.amount) v FROM payments p JOIN orders o ON o.id=p.order_id WHERE o.credit=1 AND p.created_at BETWEEN ? AND ?${W('p',acts)} GROUP BY o.id`);
 const T=a=>a.reduce((x,y)=>x+(y.v||0),0);
 const cancelled=A(`SELECT o.id,o.table_name,o.status,o.cancel_reason reason,o.created_at at,${ot} v FROM orders o WHERE o.status IN('refuse','annule') AND o.created_at BETWEEN ? AND ?${W('o',acts)} ORDER BY o.id`);
 const edited=A(`SELECT e.order_id id,o.table_name,e.detail,e.created_at at,u.name who FROM order_edits e JOIN orders o ON o.id=e.order_id LEFT JOIN users u ON u.id=e.user_id WHERE e.created_at BETWEEN ? AND ?${W('o',acts)} ORDER BY e.id`);
 const override=A(`SELECT o.id,o.table_name,o.paid_at at,${ot} v FROM orders o WHERE o.override=1 AND o.status='paye' AND o.paid_at BETWEEN ? AND ?${W('o',acts)}`);
 const gaps=A(`SELECT c.created_at at,u.name cashier,c.cash expected,c.counted_cash counted,c.wave ewave,c.counted_wave cwave,c.om eom,c.counted_om com FROM closures c LEFT JOIN users u ON u.id=c.user_id WHERE ((c.counted_cash IS NOT NULL AND c.counted_cash<>c.cash) OR (c.counted_wave IS NOT NULL AND c.counted_wave<>c.wave) OR (c.counted_om IS NOT NULL AND c.counted_om<>c.om)) AND c.created_at BETWEEN ? AND ?${W('c',acts)} ORDER BY c.id`);
 const mismatch=A(`SELECT o.id,o.table_name,${ot} due,${pd} paid FROM orders o WHERE o.status='paye' AND o.paid_at BETWEEN ? AND ?${W('o',acts)} AND ABS(${ot}-${pd})>0.5 ORDER BY o.id`);
 const libre=db.prepare(`SELECT COUNT(*) n,COALESCE(SUM(l.qty*l.price),0) v FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE i.ref='__PLAT_LIBRE__' AND o.status='paye' AND o.paid_at BETWEEN ? AND ?${W('o',acts)}`).get(...P);
 const dups=A(`SELECT a.id ida,b.id idb,a.table_name,a.created_at at,${ot.replace(/o\.id/g,'a.id')} v FROM orders a JOIN orders b ON b.id>a.id AND a.table_name=b.table_name AND a.act_id=b.act_id AND ABS(strftime('%s',b.created_at)-strftime('%s',a.created_at))<=180 AND a.status='paye' AND b.status='paye' AND ${ot.replace(/o\.id/g,'a.id')}=${ot.replace(/o\.id/g,'b.id')} AND ${ot.replace(/o\.id/g,'a.id')}>0 WHERE a.paid_at BETWEEN ? AND ?${W('a',acts)} ORDER BY a.id`);
 const stk=stockAfter(db.prepare(`SELECT o.id FROM orders o WHERE o.status='paye' AND o.paid_at BETWEEN ? AND ?${W('o',acts)}`).all(...P).map(r=>r.id),P[1]);
 s.json({from,to,win:q.query.win||'jour',start:P[0],end:P[1],sales,formulas,modes,stockAfter:stk,credits:{open,openTotal:T(open),given,givenTotal:T(given),repaid,repaidTotal:T(repaid)},anomalies:{cancelled,edited,override,gaps,mismatch,libre,dups}})});
// --- Rentabilité : marge par article vendu (coût = recette × prix d'achat actuel des ingrédients ; accompagnements et contenu des formules inclus)
app.get('/api/report/margins',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,P=winRange(from,to,q.query.win),acts=actsOf(q);
 const RC=x=>`(SELECT COALESCE(SUM(r.qty*g.cost),0) FROM recipes r JOIN ingredients g ON g.id=r.ing_id WHERE r.item_id=${x})`,
  NM="CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END",
  LC=`(l.qty*COALESCE(l.units,1)*${RC('l.item_id')}+COALESCE((SELECT SUM(c.qty*COALESCE(c.units,1)*${RC('c.item_id')}) FROM order_lines c WHERE c.side_of=l.id),0))`;
 const rows=db.prepare(`SELECT ${NM} name,i.category,SUM(l.qty*COALESCE(l.units,1)) qty,SUM(l.qty*l.price) ca,SUM(${LC}) cost,SUM(CASE WHEN ${LC}>0 THEN 0 ELSE l.qty*COALESCE(l.units,1) END) nocost FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE l.side_of IS NULL AND i.category IN('plat','boisson','glace') AND o.status='paye' AND o.paid_at BETWEEN ? AND ?${W('o',acts)} GROUP BY lower(${NM}),i.category`).all(...P)
  .map(x=>({...x,ca:x.ca||0,cost:Math.round(x.cost||0),margin:Math.round((x.ca||0)-(x.cost||0)),pct:x.cost>0&&x.ca>0?Math.round(((x.ca-x.cost)/x.ca)*1000)/10:null,known:!x.nocost}));
 const by={};for(const x of rows){const c=by[x.category]=by[x.category]||{ca:0,cost:0,margin:0,nocost:0};c.ca+=x.ca;c.cost+=x.cost;c.margin+=x.margin;c.nocost+=x.nocost?1:0}
 s.json({from,to,start:P[0],end:P[1],items:rows.sort((a,b)=>b.margin-a.margin),by})});
// --- Écarts d'inventaire : ce qui manque (ou sur-stock) à chaque comptage, par produit
app.get('/api/report/inventory-gaps',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,P=winRange(from,to,q.query.win),acts=actsOf(q);
 s.json({from,to,items:db.prepare(`SELECT g.id,g.name,g.kind,g.cost,COUNT(*) n,ROUND(SUM(m.qty),3) gap,ROUND(SUM(CASE WHEN m.qty<0 THEN m.qty ELSE 0 END),3) missing,ROUND(SUM(CASE WHEN m.qty>0 THEN m.qty ELSE 0 END),3) surplus FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id WHERE m.reason='inventaire' AND m.qty<>0 AND m.created_at BETWEEN ? AND ?${W('m',acts)} GROUP BY g.id ORDER BY SUM(CASE WHEN m.qty<0 THEN m.qty*(CASE WHEN g.cost>0 THEN g.cost ELSE 1 END) ELSE 0 END)`).all(...P)})});
// --- Liste de courses : produits sous le seuil d'alerte ou qui s'épuisent (consommation des 14 derniers jours), avec la quantité à acheter
app.get('/api/shopping',auth(),(q,s)=>{if(q.user.role!=='admin'&&!q.user.can_stock)return s.status(403).json({error:'Réservé au gérant ou aux personnes autorisées sur le stock'});
 const use=Object.fromEntries(db.prepare("SELECT ing_id,-SUM(qty) u FROM stock_moves WHERE reason='vente' AND created_at>=datetime('now','localtime','-14 days') GROUP BY ing_id").all().map(x=>[x.ing_id,x.u]));
 const rows=db.prepare("SELECT g.id,g.name,g.kind,g.cost,g.unit,s.qty,s.min_qty FROM ingredients g JOIN stock s ON s.ing_id=g.id WHERE g.deleted=0 ORDER BY g.kind,g.name").all().map(g=>{const pd=Math.max(0,(use[g.id]||0)/14),target=Math.max(g.min_qty*2,pd*3),low=g.min_qty>0&&g.qty<=g.min_qty,short=pd>0&&g.qty<=pd;
  return{...g,per_day:Math.round(pd*100)/100,reason:low?'sous le seuil d\'alerte':short?'moins d\'un jour de stock':null,buy:Math.max(1,Math.ceil(target-g.qty-1e-9))}}).filter(x=>x.reason).map(x=>({...x,total:Math.round(x.buy*(x.cost||0))}));
 s.json({items:rows,total:rows.reduce((a,x)=>a+x.total,0),days:14})});
// --- Temps de préparation : délai entre l'envoi en cuisine et le moment où la commande est marquée servie
app.get('/api/report/prep-times',auth('admin'),(q,s)=>{const d=today(),from=q.query.from||d,to=q.query.to||d,P=winRange(from,to,q.query.win),acts=actsOf(q),target=Math.max(1,+setting('prep_target_min','20')||20);
 const rows=db.prepare(`SELECT o.id,o.table_name,o.served_at,(julianday(o.served_at)-julianday(COALESCE(o.kitchen_at,o.created_at)))*1440 mins,GROUP_CONCAT(DISTINCT i.name) plats FROM orders o JOIN order_lines l ON l.order_id=o.id JOIN items i ON i.id=l.item_id AND i.category='plat' WHERE o.served_at IS NOT NULL AND o.status IN('paye','pret','accepte','ouvert') AND o.served_at BETWEEN ? AND ?${W('o',acts)} GROUP BY o.id HAVING mins>=0`).all(...P).map(x=>({...x,mins:Math.round(x.mins*10)/10}));
 const v=rows.map(x=>x.mins).sort((a,b)=>a-b),pc=p=>v.length?v[Math.min(v.length-1,Math.floor(p*v.length))]:null,avg=v.length?Math.round(v.reduce((a,b)=>a+b,0)/v.length*10)/10:null;
 const bd={};for(const r of rows)for(const n of String(r.plats||'').split(',')){if(!n)continue;const o=bd[n]=bd[n]||{name:n,n:0,t:0};o.n++;o.t+=r.mins}
 s.json({from,to,target,n:rows.length,avg,median:pc(0.5),p90:pc(0.9),over:rows.filter(x=>x.mins>target).length,slow:[...rows].sort((a,b)=>b.mins-a.mins).slice(0,10),byDish:Object.values(bd).map(o=>({name:o.name,n:o.n,avg:Math.round(o.t/o.n*10)/10})).sort((a,b)=>b.avg-a.avg).slice(0,10)})});
const HOST=process.env.HOST||'0.0.0.0';
const start=(port,left=15)=>{const srv=app.listen(port,HOST,()=>{const url='http://localhost:'+port;console.log('MonResto+ -> '+url+(PROD?' (production)':''));try{if(!PROD)require('fs').writeFileSync(require('path').join(__dirname,'port-actuel.txt'),String(srv.address().port))}catch(e){}
 try{const ips=Object.values(require('os').networkInterfaces()).flat().filter(i=>i&&i.family==='IPv4'&&!i.internal).map(i=>i.address);if(ips.length)console.log('Autres ordinateurs / telephones du meme reseau : '+ips.map(i=>'http://'+i+':'+(srv.address().port)).join('   ou   '))}catch(e){}
 if(process.platform==='win32'&&!process.env.NO_OPEN&&!PROD)require('child_process').exec('start '+url)});
 srv.on('error',e=>{if(e.code==='EADDRINUSE'&&left>0&&!PROD){console.log('Port '+port+' occupe, essai du port '+(port+1));start(port+1,left-1)}else throw e});
 const down=()=>{srv.close();try{db.exec('PRAGMA wal_checkpoint(TRUNCATE)')}catch(e){}process.exit(0)};process.on('SIGTERM',down);process.on('SIGINT',down)};
start(+process.env.PORT||5300);
setTimeout(autoBackup,3000).unref();setInterval(autoBackup,36e5).unref();
// commandes regroupées par moyen de paiement (une commande payée en Wave + espèces apparaît dans les deux, avec sa part)
// Journée de vente : « jour » = 00h–23h59 ; « nuit » = 08h → 02h du lendemain ; « soir » = 08h → 23h
const winRange=(from,to,win)=>{const nx=d=>{const x=new Date(d+'T12:00:00');x.setDate(x.getDate()+1);const p=n=>String(n).padStart(2,'0');return x.getFullYear()+'-'+p(x.getMonth()+1)+'-'+p(x.getDate())};
 if(win==='nuit')return[from+' 08:00:00',nx(to)+' 02:00:00'];if(win==='soir')return[from+' 08:00:00',to+' 23:00:00'];return[from+' 00:00:00',to+' 23:59:59']};
const byMode=(from,to,acts,win)=>db.prepare(`SELECT p.mode,p.order_id id,MIN(p.created_at) at,o.table_name,o.client,u.name cashier,SUM(p.amount) amount FROM payments p JOIN orders o ON o.id=p.order_id LEFT JOIN users u ON u.id=p.user_id WHERE p.created_at BETWEEN ? AND ?${acts?` AND p.act_id IN(${inl(acts)})`:''} GROUP BY p.mode,p.order_id ORDER BY p.mode,at`).all(...winRange(from,to,win));
app.get('/api/report/by-mode',auth('admin'),(q,s)=>{const d=today(),ok=x=>/^\d{4}-\d{2}-\d{2}$/.test(x||'');s.json(byMode(ok(q.query.from)?q.query.from:d,ok(q.query.to)?q.query.to:d,actsOf(q),q.query.win))});
const MODE_LAB={wave:'WAVE',om:'ORANGE MONEY',cash:'ESPÈCES'};
// --- Rapport de la caissière sur une période libre (jour + heure) : ses encaissements, par moyen de paiement, articles, commandes
// calcul du rapport d'une caissière (uid) ou de toutes (null) sur une période, pour les activités acts (« 1,2 ») : utilisé par la route et par l'impression automatique
// --- Stock restant APRÈS les ventes : pour les commandes données (ids), quantité vendue / consommée et ce qui reste en stock à la fin de la période (end)
// restant = stock actuel - mouvements enregistrés après la fin de la période ; la sortie du stock est tracée à chaque vente
function stockAfter(ids,end){ids=[...new Set(ids)].filter(Number.isFinite);if(!ids.length)return{products:[],ingredients:[]};const IN=ids.join(',');
 const cur={},aft={};db.prepare('SELECT ing_id,SUM(qty) q FROM stock GROUP BY ing_id').all().forEach(r=>cur[r.ing_id]=r.q||0);
 db.prepare('SELECT ing_id,SUM(qty) q FROM stock_moves WHERE created_at>? GROUP BY ing_id').all(end).forEach(r=>aft[r.ing_id]=r.q||0);
 const left=id=>Math.round(((cur[id]||0)-(aft[id]||0))*1000)/1000;
 const ingredients=db.prepare(`SELECT g.id,g.name,g.unit,g.kind,ROUND(-SUM(m.qty),3) used FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id WHERE m.reason='vente' AND m.order_id IN(${IN}) GROUP BY g.id ORDER BY g.kind,g.name`).all().map(x=>({name:x.name,unit:x.unit,kind:x.kind,used:x.used,left:left(x.id)}));
 const rec=db.prepare("SELECT r.ing_id,r.qty,COALESCE(g.no_block,CASE g.kind WHEN 'ingredient' THEN 1 ELSE 0 END) nb FROM recipes r JOIN ingredients g ON g.id=r.ing_id WHERE r.item_id=?");
 const products=db.prepare(`SELECT i.id,i.name,i.category,SUM(l.qty*COALESCE(l.units,1)) sold FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id IN(${IN}) AND COALESCE(i.ref,'')<>'__PLAT_LIBRE__' GROUP BY i.id ORDER BY i.category,i.name`).all().map(x=>{
  let m=null;for(const r of rec.all(x.id)){if(r.nb||!(r.qty>0))continue;const v=Math.floor(left(r.ing_id)/r.qty+1e-6);m=m===null?v:Math.min(m,v)}return{name:x.name,category:x.category,sold:x.sold,left:m}}).filter(x=>x.left!==null);
 return{products,ingredients}}
const cashierData=(from,to,uid,acts)=>{const U=uid?' AND p.user_id='+uid:'';
 const pays=db.prepare(`SELECT p.mode,p.order_id id,MIN(p.created_at) at,SUM(p.amount) amount,o.table_name,o.client,COALESCE(o.credit,0) credit,o.credit_at,u.name cashier FROM payments p JOIN orders o ON o.id=p.order_id LEFT JOIN users u ON u.id=p.user_id WHERE p.created_at BETWEEN ? AND ?${U} AND p.act_id IN(${acts}) GROUP BY p.mode,p.order_id ORDER BY at`).all(from,to);
 const ids=[...new Set(pays.map(x=>x.id))];
 const items=ids.length?db.prepare(`SELECT CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END name,i.category,MAX(i.subcat) subcat,MAX(i.tirs) tirs,SUM(l.qty*COALESCE(l.units,1)) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN items i ON i.id=l.item_id WHERE l.order_id IN(${ids.join(',')}) GROUP BY lower(CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END),i.category ORDER BY i.category,ca DESC`).all():[];
 const sw=db.prepare(`SELECT COALESCE(SUM(cash_in),0) c,COALESCE(SUM(fee),0) f FROM cash_swaps WHERE created_at BETWEEN ? AND ?${uid?' AND user_id='+uid:''} AND act_id IN(${acts})`).get(from,to);
 const who=uid?db.prepare('SELECT name FROM users WHERE id=?').get(uid)?.name:'Toutes les caissières';
 const CB=uid?' AND o.credit_by='+uid:'',ot='(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id)',pd='(SELECT COALESCE(SUM(x.amount),0) FROM payments x WHERE x.order_id=o.id)';
      const given=db.prepare(`SELECT o.id,o.client,o.table_name,o.credit_at at,o.status,${ot} v FROM orders o WHERE o.credit=1 AND o.credit_at BETWEEN ? AND ?${CB} AND o.act_id IN(${acts}) ORDER BY o.credit_at`).all(from,to);
      const open=db.prepare(`SELECT o.id,o.client,o.table_name,o.credit_at at,${ot}-${pd} v FROM orders o WHERE o.credit=1 AND ${PENDING}${CB} AND o.act_id IN(${acts}) ORDER BY o.credit_at`).all();
      const repaid=pays.filter(x=>x.credit);
      const tips=tipsBy(from,to,(uid?' AND user_id='+uid:'')+` AND act_id IN(${acts})`,[]);
      const edits=db.prepare(`SELECT e.order_id id,e.detail,e.created_at at,u.name who FROM order_edits e LEFT JOIN users u ON u.id=e.user_id JOIN orders o ON o.id=e.order_id WHERE e.created_at BETWEEN ? AND ?${uid?' AND e.user_id='+uid:''} AND o.act_id IN(${acts}) ORDER BY e.id`).all(from,to);
       const stkActs=db.prepare(`SELECT g.name,g.unit,m.reason,m.qty,m.note,m.created_at at,u.name who FROM stock_moves m JOIN ingredients g ON g.id=m.ing_id LEFT JOIN users u ON u.id=m.user_id WHERE m.reason IN('perte','inventaire') AND m.created_at BETWEEN ? AND ?${uid?' AND m.user_id='+uid:''} AND m.act_id IN(${acts}) ORDER BY m.id`).all(from,to);
       return {brand:brand().name,cashier:who,from,to,pays,items,stockAfter:stockAfter(ids,to),edits,stkActs,swap:sw,tips,credits:{given,givenTotal:given.reduce((a,x)=>a+x.v,0),repaid,repaidTotal:repaid.reduce((a,x)=>a+x.amount,0),open,openTotal:open.reduce((a,x)=>a+x.v,0)},n:ids.length,total:pays.reduce((a,x)=>a+x.amount,0)};};
app.get('/api/report/cashier',auth('caisse','principal','admin'),(q,s)=>{const ok=x=>/^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}$/.test(x||'');if(!ok(q.query.from)||!ok(q.query.to))return s.status(400).json({error:'Choisissez le début et la fin (jour et heure)'});
 const from=q.query.from.replace('T',' ')+':00',to=q.query.to.replace('T',' ')+':59';if(to<from)return s.status(400).json({error:'La fin doit être après le début'});
 // la caissière ne voit que ses encaissements ; le gérant peut choisir une caissière (uid) ou toutes
 let uid=q.user.role==='admin'?(+q.query.uid||null):q.user.id;
 if(q.user.role!=='admin'&&q.query.uid&&+q.query.uid!==q.user.id){const co=db.prepare("SELECT id FROM users WHERE id=? AND active=1 AND role IN('caisse','principal')").get(+q.query.uid);if(!co)return s.status(403).json({error:'Collègue introuvable'});uid=co.id}   // une caissière peut imprimer le rapport d'une collègue
 s.json(cashierData(from,to,uid,inl(actsOf(q))))});
app.get('/api/cashiers',auth('caisse','principal','admin'),(q,s)=>s.json(db.prepare("SELECT id,name FROM users WHERE active=1 AND role IN('caisse','principal') ORDER BY name").all()));
// --- Rapport automatique de 23h59 : chaque soir, le rapport du gérant de la journée (00h00 → 23h59) est enregistré en PDF
const RAP_DIR=path.join(DATA_DIR,'rapports');
function dayReportPdf(day){const one=(sql,...a)=>db.prepare(sql).get(...a),all=(sql,...a)=>db.prepare(sql).all(...a),b=brand();
 const modes=all("SELECT mode,COALESCE(SUM(amount),0) ca FROM payments WHERE date(created_at)=? GROUP BY mode",day),M=k=>(modes.find(x=>x.mode===k)||{ca:0}).ca,tot=modes.reduce((a,x)=>a+x.ca,0);
 const nv=one("SELECT COUNT(DISTINCT order_id) n FROM payments WHERE date(created_at)=?",day).n;
 const sales=all("SELECT CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END name,i.category,MAX(i.subcat) subcat,MAX(i.tirs) tirs,SUM(l.qty*COALESCE(l.units,1)) qty,SUM(l.qty*l.price) ca FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE o.status='paye' AND date(o.paid_at)=? GROUP BY lower(CASE WHEN i.ref='__PLAT_LIBRE__' THEN COALESCE(l.label,i.name) ELSE i.name END),i.category ORDER BY ca DESC",day);
 const FAM=[['plats','PLATS',r=>r.category==='plat'||r.category==='accomp'],['boissons','BOISSONS',r=>r.category==='boisson'&&!isTirRow(r)&&!isVinRow(r)],['tirs','TIRS',r=>r.category==='boisson'&&isTirRow(r)],['vins','VINS',r=>r.category==='boisson'&&!isTirRow(r)&&isVinRow(r)],['glaces','GLACES',r=>r.category==='glace'],['autres','AUTRES (services...)',r=>!['plat','accomp','boisson','glace'].includes(r.category)]];
 const waiters=all("SELECT w.name,COUNT(*) n,SUM(w.ca) ca FROM (SELECT COALESCE(o.waiter_name,CASE WHEN u.role='serveur' THEN u.name END) name,(SELECT COALESCE(SUM(l.qty*l.price),0) FROM order_lines l WHERE l.order_id=o.id) ca FROM orders o LEFT JOIN users u ON u.id=o.user_id WHERE o.status='paye' AND date(o.paid_at)=?) w WHERE w.name IS NOT NULL GROUP BY w.name ORDER BY ca DESC",day);
 const cashiers=all("SELECT u.name,COUNT(DISTINCT p.order_id) n,SUM(p.amount) ca FROM payments p JOIN users u ON u.id=p.user_id WHERE date(p.created_at)=? GROUP BY u.id ORDER BY ca DESC",day);
 const cl=all("SELECT c.cash,c.counted_cash,u.name FROM closures c LEFT JOIN users u ON u.id=c.user_id WHERE date(c.created_at)=? AND c.counted_cash IS NOT NULL",day);
 const pad=(a,b,w=82)=>{a=String(a);b=String(b);return a+' '.repeat(Math.max(1,w-a.length-b.length))+b},C=[],L=(t,o={})=>C.push({t,...o}),R=()=>C.push({rule:1}),S=n=>C.push({sp:n});
 L('RAPPORT DU GÉRANT - JOURNÉE DU '+day.split('-').reverse().join('/'),{b:1,size:12,lh:16});L('Période : le '+day.split('-').reverse().join('/')+' de 00h00 à 23h59 (minuit) · établi à 23h59');L('Une commande payée en plusieurs fois (ex. Wave + espèces) figure dans chaque moyen, pour sa part.',{size:8.5,lh:11});S(6);R();
 const famT=FAM.map(([k,lab,t])=>{const v=sales.filter(x=>t(x)).sort((a,b)=>b.qty-a.qty);return{lab,v,qty:v.reduce((a,x)=>a+x.qty,0),ca:v.reduce((a,x)=>a+x.ca,0)}}),np=famT[0].qty;let n=0;const H=t=>L((++n)+'. '+t,{b:1,size:11,lh:16});
 H('CE QUI A ÉTÉ VENDU');for(const x of famT){if(!x.v.length)continue;L(x.lab,{b:1});for(const i of x.v)L(pad('  '+i.qty+' x '+String(i.name).slice(0,52),fF(i.ca)));L(pad('  Total '+x.lab.toLowerCase()+' ('+x.qty+')',fF(x.ca)),{b:1});S(3)}if(!sales.length)L('Aucune vente.');R();
 {const sa=stockAfter(all("SELECT id FROM orders WHERE status='paye' AND date(paid_at)=?",day).map(r=>r.id),day+' 23:59:59'),U=x=>x.unit&&x.unit!=='unité'?' '+x.unit:'';
  H('STOCK RESTANT APRÈS LES VENTES');if(!sa.products.length&&!sa.ingredients.length)L('Aucune sortie de stock.');
  if(sa.products.length){L('PRODUITS (vendu → reste)',{b:1});for(const x of sa.products)L(pad('  '+String(x.name).slice(0,46),x.sold+' vendu(s) → reste '+x.left))}
  if(sa.ingredients.length){S(3);L('INGRÉDIENTS / MATIÈRES (consommé → reste)',{b:1});for(const x of sa.ingredients)L(pad('  '+String(x.name).slice(0,40),x.used+U(x)+' → reste '+x.left+U(x)))}S(4);R()}
 if(waiters.length){H('SERVEUSES');for(const w of waiters)L(pad(w.name+' ('+w.n+' cde)',fF(w.ca)));S(4);R()}
 if(cashiers.length){H('CAISSIÈRES');for(const c of cashiers)L(pad(c.name+' ('+c.n+' encaissement'+(c.n>1?'s':'')+')',fF(c.ca)));S(4);R()}
 const bm=byMode(day,day,null),mk=[...new Set(['wave','om','cash',...bm.map(x=>x.mode)])].filter(k=>bm.some(x=>x.mode===k));
 if(bm.length){H('DÉTAIL POUR VÉRIFIER (commandes par paiement)');for(const k of mk){const v=bm.filter(x=>x.mode===k);L((MODE_LAB[k]||String(k).toUpperCase())+' - '+v.length+' commande'+(v.length>1?'s':''),{b:1});for(const x of v)L(pad('  '+String(x.at).slice(11,16)+'  N° '+x.id+'  '+String(x.table_name||'')+(x.client?' ('+x.client+')':'')+(x.cashier?' - '+x.cashier:''),fF(x.amount)).slice(0,90),{size:8.5,lh:11});L(pad('  Total '+(MODE_LAB[k]||k).toLowerCase(),fF(v.reduce((a,x)=>a+x.amount,0))),{b:1});S(3)}R()}
 H('TOTAUX');L(pad('Ventes',String(nv)));L(pad('Plats vendus',String(np)));S(3);L(pad('Wave',fF(M('wave'))));L(pad('Orange Money',fF(M('om'))));L(pad('Espèces',fF(M('cash'))));
 const oth=tot-M('wave')-M('om')-M('cash');if(oth)L(pad('Autres',fF(oth)));if(cl.length){const ec=cl.reduce((a,c)=>a+c.counted_cash-c.cash,0);L(pad('Écart de caisse ('+cl.length+' clôture'+(cl.length>1?'s':'')+')',(ec>0?'+':'')+fF(ec)),{b:1})}
 R();L(pad('TOTAL DES VENTES',fF(tot)),{b:1,size:13,lh:18});R();S(30);L(pad('Le gérant :','Signature :'));
 return makePdf({brand:b.name,hasLogo:b.hasLogo,custom:C})}
const rapFile=d=>path.join(RAP_DIR,'rapport-du-jour-'+d+'.pdf');
function daySummary(day){const m=db.prepare("SELECT mode,COALESCE(SUM(amount),0) ca FROM payments WHERE date(created_at)=? GROUP BY mode").all(day),M=k=>(m.find(x=>x.mode===k)||{ca:0}).ca,tot=m.reduce((a,x)=>a+x.ca,0);
 const nv=db.prepare("SELECT COUNT(DISTINCT order_id) n FROM payments WHERE date(created_at)=?").get(day).n,np=db.prepare("SELECT COALESCE(SUM(l.qty),0) n FROM order_lines l JOIN orders o ON o.id=l.order_id JOIN items i ON i.id=l.item_id WHERE o.status='paye' AND date(o.paid_at)=? AND i.category='plat'").get(day).n;
 return{tot,wave:M('wave'),om:M('om'),cash:M('cash'),nv,np}}
// --- Envoi automatique du rapport par e-mail (Gmail : adresse + « mot de passe d'application »)
const {sendMail}=require('./mailer');
const mailCfg=()=>({on:setting('mail_on')==='1',user:setting('mail_user'),pass:setting('mail_pass'),to:setting('mail_to').split(/[,;\s]+/).filter(Boolean),host:setting('mail_host','smtp.gmail.com'),port:+setting('mail_port','465')||465,starttls:setting('mail_starttls','1')!=='0',since:setting('mail_since')});
const fr=d=>d.split('-').reverse().join('/');
async function mailDay(d){const c=mailCfg();if(!c.user||!c.pass||!c.to.length)throw new Error("Réglages e-mail incomplets (adresse d'envoi, mot de passe d'application, destinataires)");
 if(!fs.existsSync(rapFile(d)))saveDayReport(d,true);const x=daySummary(d),b=brand(),F=fF;
 const text=`Bonjour,\n\nVoici le rapport de la journée du ${fr(d)} (00h00 à 23h59) de ${b.name}.\n\n  Ventes : ${x.nv}\n  Plats vendus : ${x.np}\n\n  Wave : ${F(x.wave)}\n  Orange Money : ${F(x.om)}\n  Espèces : ${F(x.cash)}\n  ---------------------------\n  TOTAL DES VENTES : ${F(x.tot)}\n\nLe détail complet est dans le PDF joint.\n\nEnvoi automatique de MonResto+.`;
 await sendMail({host:c.host,port:c.port,starttls:c.starttls,user:c.user,pass:c.pass,fromName:b.name,to:c.to,subject:`Rapport du ${fr(d)} · ${b.name} · Total ${F(x.tot)}`,text,attachments:[{name:'rapport-du-jour-'+d+'.pdf',data:fs.readFileSync(rapFile(d))}]});
 setSetting('mail_sent_'+d,new Date().toLocaleString('sv'));setSetting('mail_last',JSON.stringify({ok:1,day:d,at:new Date().toLocaleString('sv')}))}
let MAIL_BUSY=false,MAIL_NEXT=0;
async function mailTick(){const c=mailCfg();if(!c.on||MAIL_BUSY||Date.now()<MAIL_NEXT)return;const now=new Date(),hm=now.toTimeString().slice(0,5);
 const days=[];for(let i=3;i>=0;i--){const d=new Date(now.getTime()-i*864e5).toLocaleDateString('sv');if(i===0&&hm<'23:59')continue;if(c.since&&d<c.since)continue;if(setting('mail_sent_'+d))continue;if(!fs.existsSync(rapFile(d)))continue;days.push(d)}
 if(!days.length)return;MAIL_BUSY=true;try{for(const d of days){await mailDay(d);console.log('Rapport du '+d+' envoyé par e-mail')}}catch(e){MAIL_NEXT=Date.now()+15*60e3;setSetting('mail_last',JSON.stringify({ok:0,day:days[0],at:new Date().toLocaleString('sv'),error:e.message}));console.log('Envoi e-mail : '+e.message)}finally{MAIL_BUSY=false}}
function saveDayReport(d,force){try{fs.mkdirSync(RAP_DIR,{recursive:true});if(!force&&fs.existsSync(rapFile(d)))return;fs.writeFileSync(rapFile(d),dayReportPdf(d));console.log('Rapport automatique enregistré : '+rapFile(d))}catch(e){console.log('Rapport automatique : '+e.message)}}
// un rapport fait avant 23h59 (essai, consultation) est refait : la journée n'était pas finie
const rapStale=d=>{try{const m=fs.statSync(rapFile(d)).mtime;return m.toLocaleDateString('sv')===d&&m.toTimeString().slice(0,5)<'23:59'}catch(e){return true}};
function rapTick(){const now=new Date(),d=now.toLocaleDateString('sv'),hm=now.toTimeString().slice(0,5);if(hm>='23:59'&&rapStale(d))saveDayReport(d,true);
 const y=new Date(now.getTime()-864e5).toLocaleDateString('sv');if(rapStale(y)&&db.prepare("SELECT 1 FROM payments WHERE date(created_at)=? LIMIT 1").get(y))saveDayReport(y,true)}   // rattrapage si l'ordinateur était éteint à 23h59
setTimeout(rapTick,5000).unref();setInterval(()=>{rapTick();mailTick().catch(()=>{});cpTick()},20000).unref();
// --- Impression automatique, à 23h59, du rapport de vente de chaque caissière (de 08h00 à 23h59) sur l'imprimante de la CAISSE (distincte de celle de la cuisine)
const cpCfg=()=>({on:setting('cprinter_on','0')==='1',ip:setting('cprinter_ip',''),port:+setting('cprinter_port','9100')||9100,cols:+setting('cprinter_cols','48')===32?32:48,since:setting('cprinter_since','')});
let CP_BUSY=false,CP_NEXT=0;
// imprime les rapports du jour d (une caissière = un ticket) ; force = « imprimer maintenant » (jusqu'à l'heure upto, sans marquer comme imprimé)
async function cprintDay(d,c,force,upto){const from=d+' 08:00:00',to=d+' '+(upto||'23:59')+':59',acts=inl(db.prepare('SELECT id FROM activities WHERE active=1').all().map(x=>x.id));
 const us=db.prepare('SELECT DISTINCT user_id uid FROM payments WHERE user_id IS NOT NULL AND created_at BETWEEN ? AND ? AND act_id IN('+acts+')').all(from,to);let n=0,err='';
 for(const{uid}of us){const key='cprint_'+d+'_'+uid;if(!force&&setting(key))continue;const r=cashierData(from,to,uid,acts);if(!r.pays.length)continue;
  const x=await KP.send(c.ip,c.port,KP.report(r,{cols:c.cols,brand:brand().name}));if(x.ok){n++;if(!force)setSetting(key,'1')}else{err=x.error;break}}
 return{n,err}}
function cpTick(){const c=cpCfg();if(!c.on||!c.ip||CP_BUSY||Date.now()<CP_NEXT)return;
 const now=new Date(),dayOf=k=>new Date(now.getTime()-k*864e5).toLocaleDateString('sv'),hm=now.toTimeString().slice(0,5),days=[];
 for(const k of[2,1])if(c.since&&dayOf(k)>=c.since)days.push(dayOf(k));   // rattrapage si l'ordinateur ou l'imprimante était éteint(e) à 23h59
 if(hm>='23:59')days.push(dayOf(0));if(!days.length)return;CP_BUSY=true;
 (async()=>{for(const d of days){const r=await cprintDay(d,c),at=new Date().toLocaleString('sv');
  if(r.err){console.log('Imprimante caisse : '+r.err);CP_NEXT=Date.now()+10*60e3;setSetting('cprinter_last',JSON.stringify({ok:0,day:d,at,error:r.err}));return}
  if(r.n){console.log('Rapports de caisse imprimés ('+r.n+') pour le '+d);setSetting('cprinter_last',JSON.stringify({ok:1,day:d,at,n:r.n}))}}})().catch(e=>console.log('Imprimante caisse : '+e.message)).finally(()=>{CP_BUSY=false})}
app.get('/api/settings/cprinter',...adminOnly,(q,s)=>{const c=cpCfg();let last=null;try{last=JSON.parse(setting('cprinter_last')||'null')}catch(e){}s.json({on:c.on,ip:c.ip,port:c.port,cols:c.cols,last})});
app.post('/api/settings/cprinter',...adminOnly,H(q=>{const b=q.body||{};
 if(b.ip!==undefined){const ip=String(b.ip||'').trim();if(ip&&!/^(\d{1,3}\.){3}\d{1,3}$|^[a-z0-9.-]+$/i.test(ip))throw new Error('Adresse IP invalide (ex : 192.168.1.121)');setSetting('cprinter_ip',ip)}
 if(b.port!==undefined){const p=+b.port||9100;if(p<1||p>65535)throw new Error('Port invalide');setSetting('cprinter_port',String(p))}
 if(b.cols!==undefined)setSetting('cprinter_cols',+b.cols===32?'32':'48');
 if(b.on!==undefined){if(b.on&&!setting('cprinter_ip',''))throw new Error("Indiquez l'adresse IP de l'imprimante de la caisse");setSetting('cprinter_on',b.on?'1':'0');if(b.on){if(!setting('cprinter_since'))setSetting('cprinter_since',today())}else setSetting('cprinter_since','')}}));
app.post('/api/cprint/test',...adminOnly,async(q,s)=>{const c=cpCfg(),ip=String(q.body?.ip||c.ip).trim();if(!ip)return s.status(400).json({error:"Indiquez l'adresse IP de l'imprimante de la caisse"});
 const r=await KP.send(ip,+(q.body?.port||c.port)||9100,KP.testReport({cols:+(q.body?.cols||c.cols)===32?32:48,brand:brand().name}));s.status(r.ok?200:502).json(r.ok?{ok:1}:{error:r.error})});
app.post('/api/cprint/now',...adminOnly,async(q,s)=>{const c=cpCfg();if(!c.ip)return s.status(400).json({error:"Indiquez l'adresse IP de l'imprimante de la caisse"});
 try{const r=await cprintDay(today(),c,true,new Date().toTimeString().slice(0,5));if(r.err)return s.status(502).json({error:r.err});s.json({ok:1,n:r.n})}catch(e){s.status(400).json({error:e.message})}});
app.get('/api/settings/mail',auth('admin'),(q,s)=>{const c=mailCfg();let last=null;try{last=JSON.parse(setting('mail_last')||'null')}catch(e){}s.json({on:c.on,user:c.user,hasPass:!!c.pass,to:c.to.join(', '),last})});
app.post('/api/settings/mail',auth('admin'),H(q=>{const b=q.body||{},em=/^[^@\s]+@[^@\s]+\.[^@\s]+$/;const user=String(b.user||'').trim(),to=String(b.to||'').split(/[,;\s]+/).filter(Boolean);
 if(b.on&&!em.test(user))throw new Error("Adresse Gmail d'envoi invalide");for(const t of to)if(!em.test(t))throw new Error('Adresse invalide : '+t);if(b.on&&!to.length)throw new Error('Ajoutez au moins une adresse qui reçoit le rapport');
 setSetting('mail_user',user);setSetting('mail_to',to.join(','));if(b.pass)setSetting('mail_pass',String(b.pass).replace(/\s+/g,''));if(b.on&&!mailCfg().pass)throw new Error("Saisissez le mot de passe d'application Gmail");
 if(b.host!==undefined){setSetting('mail_host',String(b.host||'smtp.gmail.com').trim());setSetting('mail_port',String(+b.port||465));setSetting('mail_starttls',b.starttls===false?'0':'1')}   // réglages avancés (autre fournisseur que Gmail)
 const was=setting('mail_on')==='1';setSetting('mail_on',b.on?'1':'0');if(b.on&&!was)setSetting('mail_since',today());return{ok:1}}));
app.post('/api/settings/mail/test',auth('admin'),async(q,s)=>{try{const d=today();saveDayReport(d,true);await mailDay(d);db.prepare("DELETE FROM settings WHERE key=?").run('mail_sent_'+d);s.json({ok:1})}catch(e){s.status(400).json({error:e.message})}});
app.get('/api/rapports-auto',auth('admin'),(q,s)=>{let f=[];try{f=fs.readdirSync(RAP_DIR).filter(n=>/^rapport-du-jour-\d{4}-\d{2}-\d{2}\.pdf$/.test(n)).sort().reverse().slice(0,90)}catch(e){}s.json(f.map(n=>({name:n,date:n.slice(16,26)})))});
app.get('/api/rapports-auto/:d',auth('admin'),(q,s)=>{const d=String(q.params.d);if(!/^\d{4}-\d{2}-\d{2}$/.test(d))return s.status(400).json({error:'Date invalide'});const f=rapFile(d);
 if(!fs.existsSync(f)){if(d>today())return s.status(404).json({error:'Pas encore de rapport'});saveDayReport(d,true)}s.set({'Content-Type':'application/pdf','Content-Disposition':'inline; filename="rapport-du-jour-'+d+'.pdf"'});s.send(fs.readFileSync(f))});
setInterval(()=>{db.prepare("DELETE FROM sessions WHERE expires_at<=datetime('now')").run();for(const[k,f]of fails)if(Date.now()-f.t>WINDOW)fails.delete(k)},36e5).unref();
