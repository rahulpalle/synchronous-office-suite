import {createCipheriv,createDecipheriv,randomBytes} from 'node:crypto';

export function encryptGrant(key,scope,value){
  const iv=randomBytes(12),cipher=createCipheriv('aes-256-gcm',key,iv);
  cipher.setAAD(Buffer.from(scope));
  const encrypted=Buffer.concat([cipher.update(JSON.stringify(value),'utf8'),cipher.final()]);
  return Buffer.concat([iv,cipher.getAuthTag(),encrypted]);
}
export function decryptGrant(key,scope,buffer){
  const cipher=createDecipheriv('aes-256-gcm',key,buffer.subarray(0,12));
  cipher.setAAD(Buffer.from(scope));cipher.setAuthTag(buffer.subarray(12,28));
  return JSON.parse(Buffer.concat([cipher.update(buffer.subarray(28)),cipher.final()]).toString());
}
// The encryption key is provisioned separately from workspace backups.
export function providerGrants(db,hex) {
  if(!hex)return;
  if(!/^[0-9a-f]{64}$/i.test(hex))throw Error('SYNCHRONOUS_PROVIDER_KEY must contain 32 hex-encoded bytes.');
  const key=Buffer.from(hex,'hex');
  db.exec('CREATE TABLE IF NOT EXISTS grants(account TEXT REFERENCES accounts(id),provider TEXT,encrypted BLOB NOT NULL,PRIMARY KEY(account,provider))');
  function get(account,provider){
    const row=db.prepare('SELECT encrypted FROM grants WHERE account=? AND provider=?').get(account,provider);
    if(!row)return;
    return decryptGrant(key,account+'/'+provider,Buffer.from(row.encrypted));
  }
  function set(account,provider,value){
    db.prepare('INSERT INTO grants VALUES(?,?,?) ON CONFLICT(account,provider) DO UPDATE SET encrypted=excluded.encrypted').run(account,provider,encryptGrant(key,account+'/'+provider,value));
  }
  function remove(account,provider){db.prepare('DELETE FROM grants WHERE account=? AND provider=?').run(account,provider);}
  return {get,set,remove};
}
