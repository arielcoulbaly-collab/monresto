// MonResto+ : réinitialisation d'un mot de passe oublié (à lancer sur la machine qui héberge l'application)
// Usage :  node reset-password.js                      (mode guidé)
//          node reset-password.js IDENTIFIANT MOT_DE_PASSE
const {DatabaseSync}=require('node:sqlite'),bcrypt=require('bcryptjs'),path=require('path'),fs=require('fs'),readline=require('readline');
const DBFILE=process.env.DB_PATH||path.join(process.env.DATA_DIR||__dirname,'resto.db');
const ROLES={admin:'Gérant',principal:'Caissière principale',caisse:'Caissier(ère)',cuisine:'Cuisine'};
const stop=m=>{console.log('\n✖ '+m+'\n');process.exit(1)};
if(!fs.existsSync(DBFILE))stop('Base de données introuvable : '+DBFILE+'\n  Lancez ce script dans le dossier de l\'application (là où se trouve resto.db).');
const db=new DatabaseSync(DBFILE);db.exec('PRAGMA busy_timeout=5000');
const rl=readline.createInterface({input:process.stdin}),it=rl[Symbol.asyncIterator](),ask=async q=>{process.stdout.write(q);const r=await it.next();return r.done?'':String(r.value).trim()};
(async()=>{
 let[,,u,pw]=process.argv;
 if(!u){console.log('\nComptes existants :');db.prepare('SELECT username,name,role,active FROM users ORDER BY id').all().forEach(x=>console.log('  - '+x.username.padEnd(16)+' '+(ROLES[x.role]||x.role)+' · '+x.name+(x.active?'':'  [désactivé]')));u=await ask('\nIdentifiant du compte à réinitialiser : ')}
 const user=u&&db.prepare('SELECT * FROM users WHERE lower(username)=lower(?)').get(u);
 if(!user)stop('Aucun compte avec l\'identifiant « '+(u||'')+' ».');
 if(!pw)pw=await ask('Nouveau mot de passe temporaire pour « '+user.username+' » (6 caractères minimum) : ');
 if(String(pw).length<6)stop('Le mot de passe doit contenir au moins 6 caractères.');
 db.prepare('UPDATE users SET hash=?,must_change=1'+(user.role==='admin'?',active=1':'')+' WHERE id=?').run(bcrypt.hashSync(String(pw),10),user.id);
 db.prepare('DELETE FROM sessions WHERE user_id=?').run(user.id);
 console.log('\n✔ Mot de passe de « '+user.username+' » ('+(ROLES[user.role]||user.role)+') réinitialisé.');
 console.log('  Connectez-vous avec le mot de passe temporaire : il vous sera demandé d\'en choisir un nouveau.');
 if(!user.active&&user.role!=='admin')console.log('  ⚠ Ce compte est désactivé : le gérant doit le réactiver (Paramètres > Utilisateurs).');
 console.log('  Si l\'application affiche « Trop de tentatives », attendez 15 minutes ou redémarrez-la.\n');rl.close();
})();
