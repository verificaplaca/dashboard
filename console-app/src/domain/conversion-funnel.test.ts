import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { conversionFunnel, funnelStages, rate, validPayments, withFunnelFields } from './conversion-funnel';

const day = { dateStr: '2026-12-16', conv: 618, pedidosUpsell: 165, funnelCheckouts: 712 };
const campaigns = [[19111,3420,202.10],[20578,3523,179.47],[8978,1628,100.99],[10342,1677,109.97]]
  .map(([impressions, clicks, conversions]) => ({dateStr: day.dateStr, impressions, clicks, conversions}));

test('soma as campanhas da seleção sem arredondar créditos nem duplicar vendas', () => {
  const result = conversionFunnel([day], [...campaigns, {...campaigns[0], dateStr:'2026-12-15'}]);
  assert.equal(result.impressions,59009);
  assert.equal(result.clicks,10248);
  assert.equal(result.conversions?.toFixed(2),'592.53');
  assert.equal(result.orders,618);
  assert.equal(rate(result.orders,result.checkouts)?.toFixed(2),'86.80');
  assert.equal(rate(result.upsells,result.orders)?.toFixed(2),'26.70');
});

test('ausência, zero e cobertura parcial não geram taxas artificiais', () => {
  const result = conversionFunnel([day, {...day, dateStr:'2026-12-15', funnelCheckouts:undefined}], []);
  assert.equal(result.checkouts,null);
  assert.equal(result.clicks,null);
  assert.equal(rate(result.orders,result.checkouts),null);
  assert.equal(rate(0,10),0);
  assert.equal(rate(10,0),null);
  assert.equal(rate(null,10),null);
  assert.equal(conversionFunnel([day],[...campaigns,{...campaigns[0],clicks:null}]).clicks,null);
  assert.ok(Object.values(conversionFunnel([],campaigns)).every(v=>v===null));
});

test('a projeção nativa inclui cliques e distingue dias sem checkout em ambos os caminhos', () => {
  const source = JSON.parse(readFileSync(new URL('../../public/overview/model.json',import.meta.url),'utf8')).calculationScript;
  const extended = withFunnelFields(source);
  assert.match(extended,/conversions,clicks,impressions/);
  assert.match(extended,/clicks: r.clicks/);
  assert.equal(extended.match(/funnelCheckouts: chkMap/g)?.length,2);
});

test('agrega sessões, buscas e parciais somente nas datas selecionadas, sem preencher lacunas', () => {
  const date = day.dateStr;
  const row = {date, sessions:100, searches:70, partials:60, synced_at:'2026-12-17T12:00:00Z'};
  const analytics = new Map([[date,row],['2026-12-15',{...row,date:'2026-12-15',searches:null}]]);
  const result = conversionFunnel([day],campaigns,analytics);
  assert.equal(result.visits,100);
  assert.equal(result.searches,70);
  assert.equal(result.partials,60);
  const multi = conversionFunnel([{...day,dateStr:'2026-12-15'},day],campaigns,analytics);
  assert.equal(multi.visits,200);
  assert.equal(multi.searches,null);
  assert.equal(multi.partials,120);
  assert.equal(multi.orders,1236);
  assert.equal(conversionFunnel([{...day,dateStr:'2026-12-10'}],[],analytics).visits,null);
});

import { userSteps } from './conversion-funnel';
test('taxa acumulada usa visitantes e a passagem usa somente o degrau anterior',()=>{
  const steps=userSteps([144331,116611,112307,7182,6000,1619]);
  assert.equal(steps[0].cumulative,100);
  assert.equal(steps[0].previous,null);
  assert.equal(steps[2].previous?.toFixed(2),'96.31');
  assert.equal(steps[2].cumulative?.toFixed(2),'77.81');
  assert.equal(steps[4].cumulative?.toFixed(2),'4.16');
  assert.equal(steps[5].previous?.toFixed(2),'26.98');
  assert.equal(userSteps([6,5,4,0,0,0])[4].previous,null);
  assert.equal(userSteps([6,5,4,0,0,0])[4].cumulative,0);
  for(const bad of [null,[2,3,1,1,0,0],[1,0]]) assert.ok(userSteps(bad).every(step=>step.value===null));
});

test('oito etapas explicadas, sem taxas em impressões e sem confundir sessões com visitantes', () => {
  const data = {...conversionFunnel([day], campaigns), visits:120};
  const stages = funnelStages(data,[100,80,75,15,10,2]);
  assert.deepEqual(stages.map(s=>s.label), ['Impressões Google Ads','Cliques Google Ads','Visitou o site',
    'Pesquisou placa','Viu consulta base','Iniciou checkout','Comprou','Fez Upsell']);
  assert.ok(stages.every(s => s.help.length > 0));
  assert.equal(stages[0].previous,undefined);
  assert.equal(stages[0].cumulative,undefined);
  assert.equal(stages[1].previous,rate(data.clicks,data.impressions));
  assert.equal(stages[2].value,100);
  assert.equal(stages[2].sessions,120);
  assert.equal(stages[3].previous,80);
  assert.equal(stages[6].cumulative,10);
  assert.equal(stages[7].previous,20);
  assert.equal(funnelStages(data,null)[2].value,null);
  assert.equal(funnelStages(data,null)[2].sessions,120);
  assert.equal(funnelStages({...data,visits:null},[100,80,75,15,10,2])[2].value,100);
  assert.equal(funnelStages(data,null)[3].previous,null);
});

test('transações fecham com o indicador sem somar compradores do GA4 ou duplicar adicionais',()=>{
  const data=conversionFunnel([{...day,conv:8469,pedidosUpsell:2093},
    {...day,dateStr:'2026-12-17',conv:244,pedidosUpsell:68}],[]);
  assert.equal(data.orders,8713);
  assert.equal(data.upsells,2161);
  assert.equal(data.primaryOrders,6552);
  assert.equal(data.orders,data.primaryOrders! + data.upsells!);
  const payments={main:6552,addons:2161,main_buyers:6416,addon_buyers:1820,missing:0};
  const stages=funnelStages(data,[145235,117434,113118,7237,6043,1630],payments);
  assert.equal(stages[6].value,6416);
  assert.equal(stages[7].value,1820);
  assert.equal(stages[6].transactions! + stages[7].transactions!,data.orders);
  assert.equal(stages[6].previous,rate(6043,7237));
  assert.equal(funnelStages(data,null,payments)[7].value,1820);
  assert.equal(funnelStages(data,[100,80,75,15,10,2])[6].value,null);
  assert.equal(funnelStages(data,null)[7].transactions,2161);
  assert.equal(stages[7].previous,rate(1630,6043));
  assert.equal(funnelStages(data,null)[6].value,null);
  assert.equal(conversionFunnel([{...day,conv:0,pedidosUpsell:0}],[]).primaryOrders,0);
  assert.equal(conversionFunnel([{...day,conv:0},day],[]).primaryOrders,null);
  assert.equal(conversionFunnel([],[]).primaryOrders,null);
});

test('valida contagens do Pagar.me sem exigir compra principal no período do adicional',()=>{
  const onlyExtra={main:0,addons:2,main_buyers:0,addon_buyers:1,missing:0};
  assert.ok(validPayments(onlyExtra));
  assert.ok(!validPayments({...onlyExtra,addon_buyers:3}));
  assert.ok(!validPayments({...onlyExtra,missing:2}));
  assert.ok(!validPayments(null));
});
