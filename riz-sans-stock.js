// Le riz n'est plus déduit du stock : seuls les ingrédients et les boules d'attiéké / placali sont contrôlés.
// Passe tous les plats déjà créés avec l'accompagnement RIZ sur « Ne rien déduire ». Une seule fois par base (repère « riz_sans_stock_v1 »), option --force pour relancer.
// Sauvegarde de la base avant modification.
const {DatabaseSync}=require('node:sqlite'),path=require('path'),fs=require('fs');
const DATA_DIR=process.env.DATA_DIR||__dirname,DBFILE=process.env.DB_PATH||path.join(DATA_DIR,'resto.db'),FORCE=process.argv.includes('--force');
if(!fs.existsSync(DBFILE)){console.log('Riz sans stock : base introuvable, rien à faire.');process.exit(0)}
const db=new DatabaseSync(DBFILE);
try{
 if(db.prepare("SELECT value FROM settings WHERE key='riz_sans_stock_v1'").get()&&!FORCE){console.log('Riz sans stock : déjà appliqué.');process.exit(0)}
 const ids=db.prepare("SELECT id FROM sides WHERE lower(name)='riz'").all().map(x=>x.id);
 if(!ids.length){console.log("Riz sans stock : aucun accompagnement « RIZ » trouvé, rien à faire.");process.exit(0)}
 try{db.exec('PRAGMA wal_checkpoint(TRUNCATE)')}catch(e){}
 const bd=process.env.BACKUP_DIR||path.join(DATA_DIR,'backups');fs.mkdirSync(bd,{recursive:true});
 const bk=path.join(bd,'resto-avant-riz-'+new Date().toISOString().slice(0,16).replace(/[T:]/g,'-')+'.db');fs.copyFileSync(DBFILE,bk);console.log('Sauvegarde : '+bk);
 const q=ids.map(()=>'?').join(',');
 const r=db.prepare(`UPDATE item_sides SET deduct='none' WHERE side_id IN(${q}) AND deduct<>'none'`).run(...ids);
 db.prepare("INSERT OR REPLACE INTO settings(key,value) VALUES('riz_sans_stock_v1','1')").run();
 console.log('Riz sans stock : '+r.changes+' plat(s) modifié(s) (le riz ne baisse plus le stock).');
}catch(e){console.log('ERREUR, rien n\'a été modifié : '+e.message)}
