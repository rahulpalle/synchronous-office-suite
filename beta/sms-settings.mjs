import {body,requireValue,send,transaction} from './database.mjs';

export function createSmsSettings(db,env,fetcher,countAttempt) {
  const accountSid=env.SYNCHRONOUS_TWILIO_ACCOUNT || '';
  const service=env.SYNCHRONOUS_TWILIO_VERIFY || '';
  const sender=env.SYNCHRONOUS_TWILIO_MESSAGING || '';
  const phonePattern=/^\+[1-9]\d{7,14}$/;
  const configured=/^AC[\da-f]{32}$/i.test(accountSid) && /^VA[\da-f]{32}$/i.test(service) &&
    /^MG[\da-f]{32}$/i.test(sender) && Boolean(env.SYNCHRONOUS_TWILIO_TOKEN);
  const status=account=>{
    const row=db.prepare('SELECT phone,enabled FROM sms_settings WHERE account=?').get(account);
    return {configured,number:row ? '•••• '+row.phone.slice(-4) : null,enabled:Boolean(row?.enabled)};
  };
  async function post(url,fields) {
    try {
      return await fetcher(url,{method:'POST',redirect:'error',signal:AbortSignal.timeout(8000),headers:{
        Authorization:'Basic '+Buffer.from(accountSid+':'+env.SYNCHRONOUS_TWILIO_TOKEN).toString('base64'),
        'Content-Type':'application/x-www-form-urlencoded'
      },body:new URLSearchParams(fields)});
    } catch {throw Object.assign(Error('Could not reach the SMS provider.'),{status:502});}
  }
  const verifyURL='https://verify.twilio.com/v2/Services/'+service+'/';
  return {
    async handle(req,res,path,account){
      const method=req.method;
      if(path==='/beta/sms' && method==='GET')return send(res,200,status(account));
      if(path==='/beta/sms' && method==='DELETE'){
        transaction(db,()=>{
          db.prepare('DELETE FROM sms_settings WHERE account=?').run(account);
          db.prepare('DELETE FROM sms_verifications WHERE account=?').run(account);
        });
        return send(res,200,status(account));
      }
      requireValue(configured,503,'SMS delivery has not been configured for this workspace.');
      const data=JSON.parse(await body(req,2048));
      if(path==='/beta/sms/start' && method==='POST'){
        requireValue(data?.consent===true && typeof data.phone==='string' && phonePattern.test(data.phone),400,'Enter a phone number with country code and confirm SMS consent.');
        countAttempt('sms-start-global',30);
        countAttempt('sms-start:'+account,3);
        const result=await post(verifyURL+'Verifications',{To:data.phone,Channel:'sms'});
        const verification=result.ok ? await result.json() : null;
        requireValue(verification?.status==='pending' && /^VE[\da-f]{32}$/i.test(verification.sid),502,'Could not send the verification code.');
        db.prepare(`INSERT INTO sms_verifications VALUES(?,?,?,?) ON CONFLICT(account) DO UPDATE
          SET phone=excluded.phone,sid=excluded.sid,expires=excluded.expires`)
          .run(account,data.phone,verification.sid,Date.now()+600000);
        return send(res,200,{ok:true});
      }
      if(path==='/beta/sms/verify' && method==='POST'){
        countAttempt('sms-check:'+account,8);
        const pending=db.prepare('SELECT phone,sid FROM sms_verifications WHERE account=? AND expires>?').get(account,Date.now());
        requireValue(pending && typeof data?.code==='string' && /^\d{4,10}$/.test(data.code),400,'Request a code and enter it before it expires.');
        const result=await post(verifyURL+'VerificationCheck',{VerificationSid:pending.sid,Code:data.code});
        requireValue(result.ok && (await result.json()).status==='approved',400,'That code did not verify. Request a new code if it expired.');
        transaction(db,()=>{
          requireValue(db.prepare('DELETE FROM sms_verifications WHERE account=? AND sid=?').run(account,pending.sid).changes===1,409,'Verification changed. Request a new code.');
          db.prepare('INSERT INTO sms_settings VALUES(?,?,0) ON CONFLICT(account) DO UPDATE SET phone=excluded.phone,enabled=0')
            .run(account,pending.phone);
        });
        return send(res,200,status(account));
      }
      if(path==='/beta/sms' && method==='PATCH'){
        requireValue(typeof data?.enabled==='boolean',400,'Choose whether to receive security notifications.');
        requireValue(db.prepare('UPDATE sms_settings SET enabled=? WHERE account=?').run(Number(data.enabled),account).changes===1,400,'Verify your phone number first.');
        return send(res,200,status(account));
      }
      return send(res,404,{error:'SMS setting not found.'});
    },
    async notifyPasswordChange(account){
      if(!configured)return;
      const row=db.prepare('SELECT phone FROM sms_settings WHERE account=? AND enabled=1').get(account);
      if(!row)return;
      // A delivery failure must not change the outcome of a completed password change.
      try{await post('https://api.twilio.com/2010-04-01/Accounts/'+accountSid+'/Messages.json',{
        To:row.phone,MessagingServiceSid:sender,Body:'Synchronous: Your workspace password was changed. If this was unexpected, contact your workspace administrator.'
      });}catch{}
    }
  };
}
