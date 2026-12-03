// Supprime UNIQUEMENT les plats (catégorie « plat ») de la base, comme le bouton « Supprimer » de l'application :
// - plat jamais vendu : supprimé ; plat déjà vendu : archivé (l'historique et les rapports de ventes restent justes) ;
// - plat présent dans une commande en cours : laissé tel quel ;
// - boissons, glaces, ingrédients, quantités en stock, ventes, caisse, utilisateurs : jamais touchés.
// Une sauvegarde de la base est faite avant. Utilisation : node supprimer-plats.js   (--oui pour ne pas demander confirmation)
const {DatabaseSync}=require('node:sqlite'),path=require('path'),fs=require('fs'),readline=require('readline');
const DATA_DIR=process.env.DATA_DIR||__dirname,DBFILE=process.env.DB_PATH||path.join(DATA_DIR,'resto.db');
if(!fs.existsSync(DBFILE)){console.log('Base introuvable : '+DBFILE);process.exit(1)}
const db=new DatabaseSync(DBFILE),ACT="('attente','accepte','pret','refuse','ouvert')";
const plats=db.prepare("SELECT id,name FROM items WHERE category='plat' AND deleted=0 ORDER BY name").all();
if(!plats.length){console.log('Aucun plat à supprimer.');process.exit(0)}
const run=()=>{
 try{db.exec('PRAGMA wal_checkpoint(TRUNCATE)')}catch(e){}
 const bd=process.env.BACKUP_DIR||path.join(DATA_DIR,'backups');fs.mkdirSync(bd,{recursive:true});
 const bk=path.join(bd,'resto-avant-suppression-plats-'+new Date().toISOString().slice(0,16).replace(/[T:]/g,'-')+'.db');
 fs.copyFileSync(DBFILE,bk);console.log('Sauvegarde : '+bk);
 let del=0,arch=0;const blocked=[];
 db.exec('BEGIN');
 try{for(const p of plats){
  if(db.prepare(`SELECT COUNT(*) c FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE l.item_id=? AND o.status IN ${ACT}`).get(p.id).c){blocked.push(p.name);continue}
  db.prepare('DELETE FROM item_sides WHERE item_id=?').run(p.id);
  if(!db.prepare('SELECT COUNT(*) c FROM order_lines WHERE item_id=?').get(p.id).c){db.prepare('DELETE FROM recipes WHERE item_id=?').run(p.id);db.prepare('DELETE FROM kits WHERE item_id=?').run(p.id);db.prepare('DELETE FROM items WHERE id=?').run(p.id);del++}
  else{db.prepare('UPDATE items SET deleted=1,active=0,ref=NULL WHERE id=?').run(p.id);db.prepare('UPDATE kits SET active=0 WHERE item_id=?').run(p.id);arch++}
 }db.exec('COMMIT')}catch(e){db.exec('ROLLBACK');console.log('ERREUR, rien n\'a été modifié : '+e.message);process.exit(1)}
 console.log(del+' plat(s) supprimé(s), '+arch+' archivé(s) (ventes passées conservées).');
 if(blocked.length)console.log('Non supprimés (commande en cours, terminez-la puis relancez) : '+blocked.join(', '));
};
if(process.argv.includes('--oui'))run();
else{console.log(plats.length+' plat(s) vont être supprimés. Les boissons, ingrédients, stocks et ventes ne sont pas touchés.');
 const rl=readline.createInterface({input:process.stdin,output:process.stdout});
 rl.question('Tapez OUI pour confirmer : ',a=>{rl.close();if(a.trim().toUpperCase()==='OUI')run();else console.log('Annulé, rien n\'a été modifié.')})}
