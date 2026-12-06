const scheduledIntervals=new Set([30,60,300,900]);

export function createReportRefresh(db,sources) {
  db.exec(`CREATE TABLE IF NOT EXISTS report_source_cache(
    source TEXT PRIMARY KEY, configuration TEXT NOT NULL, refreshed INTEGER NOT NULL,
    attempted INTEGER NOT NULL, error TEXT, data TEXT NOT NULL
  )`);
  const entries=db.prepare("SELECT account,value FROM state WHERE key='synchronous.files' AND instr(value,'databaseId')>0");
  const get=db.prepare('SELECT * FROM report_source_cache WHERE source=? AND configuration=?');
  const write=db.prepare(`INSERT INTO report_source_cache VALUES(?,?,?,?,?,?) ON CONFLICT(source) DO UPDATE SET
    configuration=excluded.configuration,refreshed=excluded.refreshed,attempted=excluded.attempted,error=excluded.error,data=excluded.data`);
  let running=false;
  function cached(source) {
    const row=get.get(sources.cacheId(source),sources.key(source));
    if(!row?.refreshed)return null;
    return {...JSON.parse(row.data),fetchedAt:row.refreshed,refreshError:row.error};
  }
  async function run(now=Date.now()) {
    if(running)return;
    running=true;
    try{
      const wanted=new Map();
      for(const {account,value} of entries.iterate()){
        let reports;
        try{reports=JSON.parse(value);}catch{continue;}
        if(!Array.isArray(reports))continue;
        for(const report of reports){
          const dataset=report?.content;
          if(report?.type!=='Chart' || report.trash || !scheduledIntervals.has(dataset?.refreshSeconds))continue;
          const source=sources.connection(dataset.source?.databaseId,account);
          if(!source)continue;
          const id=sources.cacheId(source),duration=dataset.refreshSeconds*1000,current=wanted.get(id);
          if(!current || duration<current.duration)wanted.set(id,{source,duration});
        }
      }
      for(const [id,{source,duration}] of wanted){
        const key=sources.key(source),previous=get.get(id,key);
        if(previous && now-previous.attempted<duration)continue;
        const result=await sources.read(source);
        if(result.status===200)write.run(id,key,now,now,null,JSON.stringify(result.data));
        else write.run(id,key,previous?.refreshed || 0,now,result.data.error,previous?.data || '{}');
      }
    }finally{running=false;}
  }
  return {cached,run};
}
