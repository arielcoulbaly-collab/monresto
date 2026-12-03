// 2e lot de plats : pondeuse 8000 / 2500, soupe de patte de bœuf, soupe de cabri (attiéké ou riz déduit du stock) + temps de préparation.
// (même fonctionnement que charger-plats.js ; ancienne description :) Crée les plats du restaurant (plats africains + grillades) avec leurs ingrédients et leur accompagnement (ration incluse).
// - Ne s'exécute qu'UNE fois par base (repère « plats_resto_v2 ») : si vous supprimez un plat ensuite, il ne revient pas. Option --force pour relancer.
// - Ne crée jamais de doublon : ingrédients, accompagnements et plats déjà existants (même nom) sont laissés tels quels.
// - Sauvegarde de la base avant de modifier quoi que ce soit ; tout ou rien (annulé en cas d'erreur).
const {DatabaseSync}=require('node:sqlite'),path=require('path'),fs=require('fs');
const DATA_DIR=process.env.DATA_DIR||__dirname,DBFILE=process.env.DB_PATH||path.join(DATA_DIR,'resto.db'),FORCE=process.argv.includes('--force');
if(!fs.existsSync(DBFILE)){console.log('Plats du restaurant : base introuvable, rien à faire.');process.exit(0)}
try{new DatabaseSync(DBFILE).exec('ALTER TABLE items ADD COLUMN prep_min INTEGER')}catch(e){}
const D=JSON.parse(fs.readFileSync(path.join(__dirname,'plats-resto-v2.json'),'utf8')),db=new DatabaseSync(DBFILE),lc=s=>String(s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/\s+/g,' ').trim()   /* insensible aux accents, majuscules et espaces */;
const flag=db.prepare("SELECT value FROM settings WHERE key='plats_resto_v2'").get();
if(flag&&!FORCE){console.log('Plats (lot 2) : déjà chargés.');process.exit(0)}
const act=db.prepare('SELECT id FROM activities WHERE code=?').get(D.activite)?.id;if(!act){console.log('Activité « restaurant » introuvable : rien fait.');process.exit(0)}
try{db.exec('PRAGMA wal_checkpoint(TRUNCATE)')}catch(e){}
const bd=process.env.BACKUP_DIR||path.join(DATA_DIR,'backups');fs.mkdirSync(bd,{recursive:true});
const bk=path.join(bd,'resto-avant-plats-v2-'+new Date().toISOString().slice(0,16).replace(/[T:]/g,'-')+'.db');fs.copyFileSync(DBFILE,bk);console.log('Sauvegarde : '+bk);
const ingId=n=>{const A=db.prepare('SELECT id,name,kind FROM ingredients WHERE deleted=0').all();return(A.find(x=>x.kind==='ingredient'&&lc(x.name)===lc(n))||A.find(x=>lc(x.name)===lc(n)))?.id};
const near=n=>{const k=lc(n).slice(0,4),L=db.prepare('SELECT name FROM ingredients WHERE deleted=0').all().map(x=>x.name).filter(x=>lc(x).includes(k));return L.length?' (noms proches dans votre stock : '+L.join(' | ')+')':''};
let nIng=0,nSide=0,nPlat=0,nDone=0;const skipped=[];
db.exec('BEGIN');
try{
 for(const n of D.nouveaux_ingredients){if(ingId(n))continue;const id=db.prepare("INSERT INTO ingredients(name,unit,kind,cost,act_id) VALUES(?,'unité','ingredient',0,?)").run(n,act).lastInsertRowid;db.prepare('INSERT INTO stock(act_id,ing_id,qty,min_qty) VALUES(0,?,0,0)').run(id);nIng++}
 const side={};
 for(const a of D.accompagnements){
  let s=db.prepare('SELECT * FROM sides WHERE active=1').all().find(x=>lc(x.name)===lc(a.nom));
  if(!s){const ing=ingId(a.ingredient);if(!ing)throw new Error('Ingrédient introuvable : '+a.ingredient+near(a.ingredient));
   const item=db.prepare("INSERT INTO items(name,category,price,act_id) VALUES(?,'accomp',?,?)").run(a.nom+' (accomp.)',a.prix,act).lastInsertRowid;db.prepare('INSERT OR REPLACE INTO recipes VALUES(?,?,1)').run(item,ing);
   const id=db.prepare("INSERT INTO sides(name,unit,price,free,ing_id,qty_per,item_id) VALUES(?,'portion',?,0,?,1,?)").run(a.nom,a.prix,ing,item).lastInsertRowid;s=db.prepare('SELECT * FROM sides WHERE id=?').get(id);nSide++}
  side[a.nom]=s.id}
 for(const p of D.plats){
  // un plat déjà présent (créé à la main ou par l'import Excel) garde son nom et son prix : on lui ajoute seulement la recette et l'accompagnement qui lui manquent
  const ex=db.prepare("SELECT id,name FROM items WHERE deleted=0 AND category='plat'").all().find(x=>lc(x.name)===lc(p.nom));
  if(ex&&db.prepare('SELECT 1 FROM items WHERE deleted=0 AND id=?').get(ex.id)&&(db.prepare('SELECT 1 FROM recipes WHERE item_id=?').get(ex.id)||db.prepare('SELECT 1 FROM item_sides WHERE item_id=?').get(ex.id))){skipped.push(p.nom);continue}
  const id=ex?ex.id:db.prepare("INSERT INTO items(name,category,price,act_id) VALUES(?,'plat',?,?)").run(p.nom,p.prix,act).lastInsertRowid;
  if(p.prep!=null&&!db.prepare('SELECT prep_min FROM items WHERE id=?').get(id).prep_min)db.prepare('UPDATE items SET prep_min=? WHERE id=?').run(p.prep,id);
  for(const [n,q] of p.recette){const g=ingId(n);if(!g)throw new Error('Ingrédient introuvable : '+n+near(n));db.prepare('INSERT OR REPLACE INTO recipes VALUES(?,?,?)').run(id,g,q)}
  if(p.accomp)db.prepare("INSERT OR REPLACE INTO item_sides(item_id,side_id,incl_qty,extra_price,required,max_qty,deduct,active,sort) VALUES(?,?,1,NULL,0,NULL,?,1,0)").run(id,side[p.accomp],p.deduct||'selected');
  if(ex)nDone++;else nPlat++}
 db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('plats_resto_v2','1')").run();
 db.exec('COMMIT');
}catch(e){db.exec('ROLLBACK');console.log('ERREUR, rien n\'a été modifié : '+e.message);process.exit(0)}
console.log('Plats (lot 2) : '+nPlat+' plat(s) créé(s), '+nDone+' complété(s) (recette + accompagnement), '+nIng+' ingrédient(s) et '+nSide+' accompagnement(s) créés.');
if(skipped.length)console.log('Déjà configurés (non modifiés) : '+skipped.join(', '));
console.log('Quantités par portion et temps de préparation = valeurs de départ : ajustez-les dans Paramètres › Menu & recettes. Pensez à entrer le stock (Cabri, Patte de bœuf, Pondeuse).');
