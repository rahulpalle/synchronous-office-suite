import {isAbsolute} from 'node:path';
import {createHash} from 'node:crypto';

const identifier=/^[A-Za-z_][A-Za-z0-9_]{0,79}$/;
const sourceId=/^[a-z0-9][a-z0-9-]{0,63}$/;
const rowLimit=10000,columnLimit=128,byteLimit=2*1024*1024;

// Server operators register read-only views. A browser selects a source ID,
// with no client control over filenames, table names or SQL.
export function createReportSources(setting=''){
  const definitions=setting?JSON.parse(setting):[];
  if(!Array.isArray(definitions) || definitions.length>50)throw Error('Configure up to 50 report database sources.');
  const sources=new Map();
  for(const source of definitions){
    if(!source || typeof source.id!=='string' || !sourceId.test(source.id) || sources.has(source.id) ||
      typeof source.name!=='string' || !source.name.trim() || source.name.length>120 ||
      typeof source.database!=='string' || !isAbsolute(source.database) ||
      typeof source.view!=='string' || !identifier.test(source.view) ||
      !Array.isArray(source.columns) || !source.columns.length || source.columns.length>columnLimit ||
      !source.columns.every(column=>typeof column==='string' && identifier.test(column)) ||
      new Set(source.columns.map(column=>column.toLowerCase())).size!==source.columns.length ||
      (source.accountColumn!==undefined && (typeof source.accountColumn!=='string' || !identifier.test(source.accountColumn) ||
        source.columns.some(column=>column.toLowerCase()===source.accountColumn.toLowerCase()) || !source.accounts?.length)) ||
      (source.accounts!==undefined && (!Array.isArray(source.accounts) ||
        !source.accounts.every(account=>typeof account==='string' && account.length>0 && account.length<100)))){
      throw Error('Invalid read-only report database source configuration.');
    }
    sources.set(source.id,source);
  }
  const allowed=(source,account)=>account?source.accounts?.includes(account):!source.accountColumn && !source.accounts?.length;
  const connection=(id,account)=>{
    const source=sources.get(id);
    return source && allowed(source,account)?{...source,accountScope:source.accountColumn?account:null}:null;
  };
  const key=source=>createHash('sha256').update(JSON.stringify(source)).digest('hex');
  const cacheId=source=>source.accountScope?source.id+':'+source.accountScope:source.id;
  async function read(source){
    let database;
    try{
      const {DatabaseSync}=await import('node:sqlite');
      database=new DatabaseSync(source.database,{readOnly:true,enableDoubleQuotedStringLiterals:false});
      database.exec('PRAGMA trusted_schema=OFF');
      if(!database.prepare("SELECT name FROM sqlite_schema WHERE type='view' AND name=?").get(source.view)){
        return {status:503,data:{error:'The configured database view is unavailable.'}};
      }
      const columns=source.columns;
      const list=columns.map(column=>'substr(CAST("'+column+'" AS TEXT),1,8192) AS "'+column+'"').join(',');
      const condition=source.accountColumn?' WHERE "'+source.accountColumn+'" COLLATE BINARY = ?':'';
      const statement=database.prepare('SELECT '+list+' FROM "'+source.view+'"'+condition+' LIMIT '+(rowLimit+1));
      const rows=[];
      let bytes=Buffer.byteLength(JSON.stringify([columns,[]]));
      const rowsFromView=source.accountColumn?statement.iterate(source.accountScope):statement.iterate();
      for(const record of rowsFromView){
        const row=columns.map(column=>record[column] ?? '');
        bytes+=Buffer.byteLength(JSON.stringify(row))+1;
        if(rows.length===rowLimit || bytes>byteLimit){
          return {status:413,data:{error:'This view exceeds the report limit. Filter or aggregate the source view.'}};
        }
        rows.push(row);
      }
      return {status:200,data:{columns,rows}};
    }catch{
      return {status:503,data:{error:'The database view could not be read. Check the connection configuration.'}};
    }finally{database?.close();}
  }
  async function handle(req,pathname,reply,scheduled){
    if(req.method!=='GET')return reply(405,{error:'This connection is read only.'});
    if(pathname==='/api/report-sources'){
      return reply(200,{sources:[...sources.values()].filter(source=>allowed(source,req.workspaceAccount))
        .map(({id,name})=>({id,name})),backgroundRefresh:Boolean(scheduled)});
    }
    const source=connection(pathname.slice('/api/report-sources/'.length),req.workspaceAccount);
    if(!source)return reply(404,{error:'This data connection is unavailable.'});
    const useCache=new URL(req.url,'http://localhost').searchParams.get('scheduled')==='1';
    const cached=useCache && scheduled?.(source);
    if(cached)return reply(200,cached);
    const current=await read(source);
    return reply(current.status,current.status===200?{...current.data,fetchedAt:Date.now()}:current.data);
  }
  return {connection,read,handle,key,cacheId,hasSources:sources.size>0};
}
