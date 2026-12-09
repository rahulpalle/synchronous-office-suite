import {DatabaseSync} from 'node:sqlite';
import {mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {randomBytes,randomUUID,createHash,scrypt as derive,timingSafeEqual} from 'node:crypto';
import {promisify} from 'node:util';

const scrypt=promisify(derive);
export const token=()=>randomBytes(32).toString('base64url');
export const hash=value=>createHash('sha256').update(value).digest('hex');
export function requireValue(condition,status,message) {
  if (!condition) throw Object.assign(new Error(message),{status});
}
export function openBetaDatabase(directory) {
  mkdirSync(directory,{recursive:true,mode:0o700});
  const db=new DatabaseSync(join(directory,'workspace.sqlite'));
  db.exec(`PRAGMA journal_mode=WAL; PRAGMA foreign_keys=ON; PRAGMA busy_timeout=5000;
    CREATE TABLE IF NOT EXISTS invites(key TEXT PRIMARY KEY,expires INTEGER NOT NULL,email TEXT);
    CREATE TABLE IF NOT EXISTS shared_file_versions(key TEXT PRIMARY KEY, revision INTEGER NOT NULL, value TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS accounts(id TEXT PRIMARY KEY,email TEXT UNIQUE NOT NULL,salt TEXT NOT NULL,password BLOB NOT NULL);
    CREATE TABLE IF NOT EXISTS recoveries(key TEXT PRIMARY KEY,account TEXT UNIQUE REFERENCES accounts(id),expires INTEGER NOT NULL);
    CREATE TABLE IF NOT EXISTS sessions(key TEXT PRIMARY KEY,account TEXT REFERENCES accounts(id),expires INTEGER NOT NULL);
    CREATE TABLE IF NOT EXISTS direct_messages(
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sender TEXT NOT NULL REFERENCES accounts(id), recipient TEXT NOT NULL REFERENCES accounts(id),
      request TEXT NOT NULL, message TEXT NOT NULL, sent INTEGER NOT NULL,
      UNIQUE(sender,request)
    );
    CREATE INDEX IF NOT EXISTS dm_outbox ON direct_messages(sender,recipient,id);
    CREATE INDEX IF NOT EXISTS dm_inbox ON direct_messages(recipient,sender,id);
    CREATE TABLE IF NOT EXISTS state(account TEXT REFERENCES accounts(id),key TEXT,value TEXT NOT NULL,PRIMARY KEY(account,key));
    CREATE TABLE IF NOT EXISTS state_versions(account TEXT PRIMARY KEY REFERENCES accounts(id),revision INTEGER NOT NULL);
    CREATE TABLE IF NOT EXISTS blobs(account TEXT REFERENCES accounts(id),key TEXT,data BLOB NOT NULL,PRIMARY KEY(account,key));
    CREATE TABLE IF NOT EXISTS assistant_usage(
      account TEXT NOT NULL REFERENCES accounts(id), day TEXT NOT NULL, model TEXT NOT NULL,
      requests INTEGER NOT NULL, measured INTEGER NOT NULL, input INTEGER NOT NULL, output INTEGER NOT NULL,
      cached INTEGER NOT NULL, reasoning INTEGER NOT NULL, PRIMARY KEY(account,day,model)
    );
    CREATE TABLE IF NOT EXISTS sms_settings(
      account TEXT PRIMARY KEY REFERENCES accounts(id), phone TEXT NOT NULL, enabled INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS sms_verifications(
      account TEXT PRIMARY KEY REFERENCES accounts(id), phone TEXT NOT NULL,
      sid TEXT NOT NULL, expires INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS documents(id TEXT PRIMARY KEY,owner TEXT REFERENCES accounts(id),local TEXT,ext TEXT,room TEXT,UNIQUE(owner,local));
    CREATE TABLE IF NOT EXISTS editors(doc TEXT REFERENCES documents(id),account TEXT REFERENCES accounts(id),PRIMARY KEY(doc,account));
    CREATE TABLE IF NOT EXISTS office_saves(room TEXT,receipt TEXT,at INTEGER NOT NULL,PRIMARY KEY(room,receipt));
    CREATE INDEX IF NOT EXISTS office_saves_age ON office_saves(at);
    CREATE TABLE IF NOT EXISTS office_tokens(key TEXT PRIMARY KEY,doc TEXT REFERENCES documents(id),account TEXT REFERENCES accounts(id),expires INTEGER NOT NULL);
  `);
  for(const action of ['INSERT','UPDATE','DELETE']){
    const account=action==='DELETE'?'OLD.account':'NEW.account';
    db.exec(`CREATE TRIGGER IF NOT EXISTS version_state_${action} AFTER ${action} ON state BEGIN
      INSERT INTO state_versions VALUES(${account},1) ON CONFLICT(account) DO UPDATE SET revision=revision+1;
    END`);
  }
  if (!db.prepare('PRAGMA table_info(invites)').all().some(column=>column.name==='email')) db.exec('ALTER TABLE invites ADD COLUMN email TEXT');
  if (!db.prepare('PRAGMA table_info(direct_messages)').all().some(column=>column.name==='reply_to')) {
    db.exec('ALTER TABLE direct_messages ADD COLUMN reply_to INTEGER REFERENCES direct_messages(id)');
  }
  if(!db.prepare('PRAGMA table_info(documents)').all().some(column=>column.name==='room'))db.exec('ALTER TABLE documents ADD COLUMN room TEXT');
  db.exec('UPDATE documents SET room=id WHERE room IS NULL; CREATE UNIQUE INDEX IF NOT EXISTS document_rooms ON documents(room)');
  return db;
}
export function transaction(db,change) {
  db.exec('BEGIN IMMEDIATE');
  try {const result=change();db.exec('COMMIT');return result;} catch(e){db.exec('ROLLBACK');throw e;}
}
const validEmail=email=>typeof email==='string' && /^[^\s@]{1,128}@[^\s@.]+(?:\.[^\s@.]+)+$/.test(email) && email.length<=254;
export function issueInvite(db,email) {
  requireValue(validEmail(email),400,'Supply the intended recipient’s email address.');
  email=email.toLowerCase();
  requireValue(!db.prepare('SELECT 1 FROM accounts WHERE email=?').get(email),409,'This account already exists.');
  const key=token();
  db.prepare('DELETE FROM invites WHERE expires<=?').run(Date.now());
  db.prepare('INSERT INTO invites(key,expires,email) VALUES(?,?,?)').run(hash(key),Date.now()+48*3600000,email);
  return key;
}
export function issueRecovery(db,email) {
  requireValue(validEmail(email),400,'Supply the account email.');
  const user=db.prepare('SELECT id FROM accounts WHERE email=?').get(email.toLowerCase());
  requireValue(user,404,'No account with this email.');
  const value=token();
  db.prepare('INSERT INTO recoveries VALUES(?,?,?) ON CONFLICT(account) DO UPDATE SET key=excluded.key,expires=excluded.expires').run(hash(value),user.id,Date.now()+1800000);
  return value;
}
export async function authenticate(db,{email,password,invite,recover}) {
  requireValue(validEmail(email) && typeof password==='string' && password.length<=256,400,'Enter a valid email address and password.');
  email=email.trim().toLowerCase();
  if(recover) {
    const user=db.prepare('SELECT a.id FROM accounts a JOIN recoveries r ON a.id=r.account WHERE r.key=? AND a.email=? AND r.expires>?').get(hash(String(recover)),email,Date.now());
    requireValue(user,403,'This password reset link is invalid or expired.');
    requireValue(password.length>=12,400,'Choose a password with at least 12 characters.');
    const salt=token(),derived=await scrypt(password,salt,64);
    transaction(db,()=>{
      requireValue(db.prepare('DELETE FROM recoveries WHERE key=? AND expires>?').run(hash(recover),Date.now()).changes===1,403,'This password reset link has expired.');
      db.prepare('UPDATE accounts SET salt=?,password=? WHERE id=?').run(salt,derived,user.id);
      db.prepare('DELETE FROM sessions WHERE account=?').run(user.id);
      db.prepare('DELETE FROM office_tokens WHERE account=?').run(user.id);
    });
    return user.id;
  }
  if(invite) {
    requireValue(typeof invite==='string' && invite.length===43 && db.prepare('SELECT 1 FROM invites WHERE key=? AND email=? AND expires>?').get(hash(invite),email,Date.now()),403,'Use an unexpired invitation issued for this email address.');
    requireValue(password.length>=12,400,'Choose a password with at least 12 characters.');
    const id=randomUUID(),salt=token(),derived=await scrypt(password,salt,64);
    transaction(db,()=>{
      requireValue(db.prepare('DELETE FROM invites WHERE key=? AND email=? AND expires>?').run(hash(invite),email,Date.now()).changes===1,403,'Use an unexpired invitation issued for this email address.');
      requireValue(!db.prepare('SELECT 1 FROM accounts WHERE email=?').get(email),409,'An account already uses that email. Sign in.');
      db.prepare('INSERT INTO accounts VALUES(?,?,?,?)').run(id,email,salt,derived);
    });
    return id;
  }
  const user=db.prepare('SELECT * FROM accounts WHERE email=?').get(email);
  const derived=await scrypt(password,user?.salt || 'synchronous-beta-unregistered',64);
  requireValue(user && timingSafeEqual(user.password,derived) && db.prepare('SELECT 1 FROM accounts WHERE id=? AND salt=?').get(user.id,user.salt),401,'Email or password is incorrect.');
  return user.id;
}
export async function changeAccountPassword(db,account,session,current,next) {
  requireValue(typeof current==='string' && current.length<=256 && typeof next==='string' && next.length>=12 && next.length<=256,400,'Use your current password and a new password of 12 to 256 characters.');
  requireValue(current!==next,400,'Choose a different new password.');
  const user=db.prepare('SELECT salt,password FROM accounts WHERE id=?').get(account);
  requireValue(user && timingSafeEqual(user.password,await scrypt(current,user.salt,64)),403,'Your current password is incorrect.');
  const salt=token(),password=await scrypt(next,salt,64);
  transaction(db,()=>{
    requireValue(db.prepare('SELECT 1 FROM sessions WHERE key=? AND account=? AND expires>?').get(session,account,Date.now()),401,'Sign in again to change your password.');
    requireValue(db.prepare('UPDATE accounts SET salt=?,password=? WHERE id=? AND salt=?').run(salt,password,account,user.salt).changes===1,409,'The password changed during this request. Try again.');
    db.prepare('DELETE FROM sessions WHERE account=? AND key<>?').run(account,session);
    db.prepare('DELETE FROM office_tokens WHERE account=?').run(account);
    db.prepare('DELETE FROM recoveries WHERE account=?').run(account);
  });
}
export function readState(db,id,key) {
  return db.prepare('SELECT value FROM state WHERE account=? AND key=?').get(id,key)?.value ?? null;
}
export function writeState(db,id,key,value) {
  if(value===null) db.prepare('DELETE FROM state WHERE account=? AND key=?').run(id,key);
  else db.prepare('INSERT INTO state VALUES(?,?,?) ON CONFLICT(account,key) DO UPDATE SET value=excluded.value').run(id,key,value);
}
export const fileKey='synchronous.files';
export const accountStorageQuota=10_000_000_000;
export function filesOf(db,id) {return JSON.parse(readState(db,id,fileKey) || '[]');}
export function accountFileStorage(db,id) {
  const {used}=db.prepare(`SELECT
    (SELECT COALESCE(SUM(length(data)),0) FROM blobs WHERE account=?) +
    (SELECT COALESCE(SUM(length(CAST(value AS BLOB))),0) FROM state
       WHERE account=? AND key IN ('synchronous.files','synchronous.records')) AS used`).get(id,id);
  return {used,quota:accountStorageQuota};
}
export function checkAccountFileQuota(db,id,additional=0) {
  const {used,quota}=accountFileStorage(db,id);
  requireValue(used+additional<=quota,413,'Your workspace has reached its 10 GB storage limit.');
}
export function accountFileSizes(db,id) {
  return db.prepare('SELECT key,length(data) AS bytes FROM blobs WHERE account=?').all(id);
}
export function recordAssistantUsage(db,account,{day,model,measured,input,output,cached,reasoning}) {
  db.prepare(`INSERT INTO assistant_usage VALUES(?,?,?,1,?,?,?,?,?)
    ON CONFLICT(account,day,model) DO UPDATE SET requests=requests+1,
    measured=measured+excluded.measured,input=input+excluded.input,output=output+excluded.output,
    cached=cached+excluded.cached,reasoning=reasoning+excluded.reasoning`)
    .run(account,day,model,measured,input,output,cached,reasoning);
}
export function assistantUsageSince(db,account,since) {
  return db.prepare('SELECT day,model,requests,measured,input,output,cached,reasoning FROM assistant_usage WHERE account=? AND day>=? ORDER BY day DESC,model').all(account,since);
}
export function putBlob(db,id,key,data) {
  const old=db.prepare('SELECT data FROM blobs WHERE account=? AND key=?').get(id,key);
  if(old){requireValue(Buffer.from(old.data).equals(data),409,'This version already contains different bytes.');return;}
  checkAccountFileQuota(db,id,data.length);
  db.prepare('INSERT INTO blobs VALUES(?,?,?)').run(id,key,data);
}
export async function body(req,limit) {
  const chunks=[];let bytes=0;
  for await(const chunk of req){bytes+=chunk.length;requireValue(bytes<=limit,413,'Upload is too large.');chunks.push(chunk);}
  return Buffer.concat(chunks);
}
export function send(res,status,value,headers={}) {
  res.writeHead(status,{'Content-Type':'application/json','Cache-Control':'no-store','X-Content-Type-Options':'nosniff',...headers});res.end(JSON.stringify(value));
}
