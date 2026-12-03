// Envoi d'e-mails sans dépendance (SMTP + SSL/TLS, ex. Gmail smtp.gmail.com:465 avec un « mot de passe d'application »)
'use strict';
const net=require('net'),tls=require('tls'),crypto=require('crypto');
const b64=s=>Buffer.from(s,'utf8').toString('base64'),wrap=s=>s.replace(/.{1,76}/g,'$&\r\n'),hdr=s=>/^[\x20-\x7e]*$/.test(s)?s:'=?UTF-8?B?'+b64(s)+'?=';
function buildMime({from,to,subject,text,attachments=[]}){const bd='=_mr_'+crypto.randomBytes(8).toString('hex'),L=[];
 L.push('From: '+from,'To: '+to.join(', '),'Subject: '+hdr(subject),'Date: '+new Date().toUTCString().replace('GMT','+0000'),'Message-ID: <'+crypto.randomBytes(10).toString('hex')+'@monresto>','MIME-Version: 1.0','Content-Type: multipart/mixed; boundary="'+bd+'"','','--'+bd,'Content-Type: text/plain; charset=UTF-8','Content-Transfer-Encoding: base64','',wrap(b64(text)));
 for(const a of attachments)L.push('--'+bd,'Content-Type: '+(a.type||'application/pdf')+'; name="'+a.name+'"','Content-Transfer-Encoding: base64','Content-Disposition: attachment; filename="'+a.name+'"','',wrap(Buffer.from(a.data).toString('base64')));
 L.push('--'+bd+'--','');return L.join('\r\n')}
function sendMail(o){return new Promise((resolve,reject)=>{const host=o.host||'smtp.gmail.com',port=+o.port||465,secure=o.secure??port===465;let sock,buf='',waiters=[],done=false;
 const fail=e=>{if(done)return;done=true;try{sock&&sock.destroy()}catch(_){}reject(e)};
 const timer=setTimeout(()=>fail(new Error("Pas de réponse du serveur e-mail (internet coupé ?)")),30000);
 const pending=[];
 const onData=d=>{buf+=d.toString('utf8');for(;;){const lines=[];let rest=buf,full=null;
  for(;;){const i=rest.indexOf('\n');if(i<0)break;const line=rest.slice(0,i).replace(/\r$/,'');rest=rest.slice(i+1);const x=line.match(/^(\d{3})([ -]?)(.*)$/);if(!x)continue;lines.push(x[3]);if(x[2]!=='-'){full={code:+x[1],text:lines.join(' ')};break}}
  if(!full)return;buf=rest;const w=waiters.shift();if(w)w(full);else pending.push(full)}};
 const read=()=>pending.length?Promise.resolve(pending.shift()):new Promise(r=>waiters.push(r));
 const cmd=async(c,ok)=>{if(c!==null)sock.write(c+'\r\n');const r=await read();if(!ok.includes(r.code)){const e=new Error(r.text);e.code=r.code;throw e}return r};
 const attach=s=>{sock=s;s.on('data',onData);s.on('error',e=>fail(new Error(e.code==='ENOTFOUND'||e.code==='EAI_AGAIN'?"Impossible de joindre le serveur e-mail : vérifiez la connexion internet":e.message)));};
 const run=async()=>{await cmd(null,[220]);await cmd('EHLO monresto',[250]);
  if(!secure&&o.starttls!==false){await cmd('STARTTLS',[220]);const plain=sock;plain.removeAllListeners('data');await new Promise((r,j)=>{const t=tls.connect({socket:plain,servername:host},r);t.on('error',j);attach(t)});await cmd('EHLO monresto',[250])}
  await cmd('AUTH LOGIN',[334]);await cmd(b64(o.user),[334]);try{await cmd(b64(o.pass),[235])}catch(e){throw new Error("Adresse ou mot de passe d'application refusé par "+host+" ("+e.message.slice(0,80)+")")}
  await cmd('MAIL FROM:<'+o.user+'>',[250]);for(const t of o.to)await cmd('RCPT TO:<'+t+'>',[250,251]);await cmd('DATA',[354]);
  const msg=buildMime({from:(o.fromName?hdr(o.fromName)+' ':'')+'<'+o.user+'>',to:o.to,subject:o.subject,text:o.text,attachments:o.attachments}).replace(/\r\n\./g,'\r\n..');
  await cmd(msg+'\r\n.',[250]);try{sock.write('QUIT\r\n')}catch(_){}done=true;clearTimeout(timer);try{sock.end()}catch(_){}resolve(true)};
 try{if(secure)attach(tls.connect({host,port,servername:host}));else attach(net.connect({host,port}))}catch(e){return fail(e)}
 run().catch(e=>{clearTimeout(timer);fail(e)})})}
module.exports={sendMail,buildMime};
