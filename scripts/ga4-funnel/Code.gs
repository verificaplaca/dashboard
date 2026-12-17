function ativarSequencia(){
  if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='processarFila')) ScriptApp.newTrigger('processarFila').timeBased().everyMinutes(1).create();
  processarFila();
}
function enviar_(payload){
  const result=UrlFetchApp.fetch('https://ftmgmfdqdqxboiktxcoj.supabase.co/functions/v1/ga4-funnel',{method:'post',headers:{'x-funnel-key':key_()},contentType:'application/json',payload:JSON.stringify(payload),followRedirects:false,muteHttpExceptions:true});
  if(result.getResponseCode()===204) return;
  if(result.getResponseCode()!==200) throw Error('Fila HTTP '+result.getResponseCode());
  return JSON.parse(result.getContentText());
}
function processarFila(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(200))return;
  try{
    for(const {start_date,end_date} of enviar_({action:'next'})){
      try{
        const table=jornada_(start_date,end_date);
        if(!table?.rows?.length || table.metadata?.samplingMetadatas?.length || table.metricHeaders[0].name!=='activeUsers')throw Error('Relatório indisponível ou amostrado');
        const counts=Array(6).fill(0);
        for(const row of table.rows){
          const match=row.dimensionValues[0].value.match(/^([1-6]). s([0-5])$/);
          if(!match || +match[1]!==+match[2]+1)throw Error('Etapa inválida');
          counts[+match[2]]=Number(row.metricValues[0].value);
        }
        enviar_({action:'sequence',start_date,end_date,counts});
        console.log(start_date+' a '+end_date+' concluído');
      }catch(err){console.error(start_date+' a '+end_date+' '+err.message);}
    }
  }finally{lock.releaseLock();}
}
function jornada_(startDate,endDate) {
  const event=eventName=>({funnelEventFilter:{eventName}});
  const partial={funnelEventFilter:{eventName:'page_view',funnelParameterFilterExpression:{funnelParameterFilter:{eventParameterName:'page_location',stringFilter:{matchType:'PARTIAL_REGEXP',value:'/consulta-parcial([/?#]|$)'}}}}};
  const purchase=value=>({funnelEventFilter:{eventName:'purchase',funnelParameterFilterExpression:{funnelParameterFilter:{eventParameterName:'transaction_id',stringFilter:{matchType:'FULL_REGEXP',value}}}}});
  const steps=[event('session_start'),event('plate_search'),partial,event('begin_checkout'),{andGroup:{expressions:[event('purchase'),{notExpression:purchase('addon_.*')}]}},purchase('addon_.*')].map((filterExpression,i)=>({name:'s'+i,filterExpression}));
  const response=UrlFetchApp.fetch('https://analyticsdata.googleapis.com/v1alpha/'+property+':runFunnelReport',{method:'post',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},payload:JSON.stringify({dateRanges:[{startDate,endDate}],funnel:{isOpenFunnel:false,steps}}),contentType:'application/json',muteHttpExceptions:true});
  const report=JSON.parse(response.getContentText());
  if(report.error) throw Error(report.error.message.slice(0,300));
  return report.funnelTable;
}
function instalar() {
  atualizar_('2026-01-01');
  if (!ScriptApp.getProjectTriggers().some(trigger => trigger.getHandlerFunction() === 'sincronizar')) {
    ScriptApp.newTrigger('sincronizar').timeBased().everyHours(1).create();
  }
}

function sincronizar() {
  atualizar_('7daysAgo');
}

function atualizar_(start) {
  const query = (metric, filter) => new Map(report_(['date'], metric, start, 'today', filter));
  const sessions = query('sessions');
  const searches = query('eventCount', {filter:{fieldName:'eventName', stringFilter:{matchType:'EXACT', value:'plate_search'}}});
  const partials = query('screenPageViews', {filter:{fieldName:'pagePath', stringFilter:{matchType:'FULL_REGEXP', value:'^/consulta-parcial/?$'}}});
  if (!sessions.size || !searches.size || !partials.size) throw Error('Confira os eventos coletados antes de sincronizar');
  const rows = [...sessions].map(([d, count]) => ({
    date:d.slice(0,4)+'-'+d.slice(4,6)+'-'+d.slice(6), sessions:count,
    searches:searches.get(d) ?? null, partials:partials.get(d) ?? null
  }));
  const response = UrlFetchApp.fetch('https://ftmgmfdqdqxboiktxcoj.supabase.co/functions/v1/ga4-funnel', {
    method:'post', headers:{'x-funnel-key':key_()}, contentType:'application/json',
    payload:JSON.stringify(rows), followRedirects:false, muteHttpExceptions:true
  });
  if (response.getResponseCode() !== 204) throw Error('Falha na sincronização HTTP '+response.getResponseCode());
  console.log('Dias atualizados: '+rows.length);
}

const property = 'properties/515606732';
function report_(dimensions,metric,startDate,endDate,dimensionFilter) {
  const req = {dateRanges:[{startDate,endDate}],dimensions:dimensions.map(name=>({name})),metrics:[{name:metric}],limit:5000};
  if (dimensionFilter) req.dimensionFilter=dimensionFilter;
  const res=AnalyticsData.Properties.runReport(req,property);
  if (res.rowCount>5000 || res.metadata?.samplingMetadatas?.length || res.metadata?.dataLossFromOtherRow) throw Error('Relatório parcial');
  return (res.rows||[]).map(row=>[...row.dimensionValues.map(d=>d.value),Number(row.metricValues[0].value)]);
}
function key_(){
  const props=PropertiesService.getScriptProperties();
  if(!props.getProperty('writer')) props.setProperty('writer',Utilities.getUuid()+Utilities.getUuid());
  return props.getProperty('writer');
}
