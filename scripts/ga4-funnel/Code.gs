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
