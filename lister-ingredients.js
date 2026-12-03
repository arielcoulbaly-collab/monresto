// Affiche les produits du stock et les accompagnements (nom, type) : utile pour vérifier les noms (Attiéké, Placali, Riz...).
const {DatabaseSync}=require('node:sqlite'),path=require('path'),fs=require('fs');
const DATA_DIR=process.env.DATA_DIR||__dirname,DBFILE=process.env.DB_PATH||path.join(DATA_DIR,'resto.db');
if(!fs.existsSync(DBFILE)){console.log('Base introuvable : '+DBFILE);process.exit(0)}
const db=new DatabaseSync(DBFILE);
console.log('=== PRODUITS DU STOCK (type | nom | unité) ===');
for(const g of db.prepare('SELECT name,kind,unit FROM ingredients WHERE deleted=0 ORDER BY kind,name').all())console.log(g.kind+' | '+g.name+' | '+g.unit);
console.log('\n=== ACCOMPAGNEMENTS (nom | produit déduit) ===');
for(const s of db.prepare('SELECT s.name,g.name ing FROM sides s LEFT JOIN ingredients g ON g.id=s.ing_id WHERE s.active=1 ORDER BY s.name').all())console.log(s.name+' | '+(s.ing||'(aucun)'));
