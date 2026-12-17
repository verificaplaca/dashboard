import { useId, type CSSProperties } from 'react';
import { useFunnelSequence } from './use-funnel-sequence';
import { rate, userSteps, type FunnelValues } from '../../domain/conversion-funnel';

const number = (value: number | null) => value == null ? '—' : value.toLocaleString('pt-BR', { maximumFractionDigits: 2 });
const percent = (value: number | null) => value == null ? '—' : `${number(value)}%`;

function segment(start: number, end: number, layer: number) {
  const a = start * 88 * layer, b = end * 88 * layer;
  return `M0 ${100-a} C55 ${100-a},45 ${100-b},100 ${100-b} L100 ${100+b} C45 ${100+b},55 ${100+a},0 ${100+a} Z`;
}

export function FunnelChart({ data }: { data: FunnelValues }) {
  const id = useId().replace(/:/g, '');
  const sequence = useFunnelSequence(data.start,data.end);
  const users = userSteps(sequence.counts);
  const ctr = rate(data.clicks,data.impressions);
  const colors = ['#65c4cb','#59c9ad','#8ccf89','#a4d956','#a4afe7','#b1a0df'];
  const stages = [
    {label:'Impressões', value:data.impressions, color:'#6595e4', previous:null, cumulative:null},
    {label:'Cliques', value:data.clicks, color:'#65b4da', previous:ctr, cumulative:null},
    ...users.map((step,i)=>({...step,color:colors[i]})),
  ];
  if (!data.start || !data.end) return <p>Sem dados de conversão no período selecionado.</p>;
  const max = Math.max(1, ...stages.map(stage => stage.value ?? 0));
  // Square-root scaling keeps the smallest steps visible across multiple orders of magnitude.
  const size = (value: number) => Math.sqrt(value / max);
  return <div className="flow-funnel">
    <div className="flow-funnel-key"><span>Etapa</span><span>Volume</span><span>Anterior</span><span>Acumulada</span></div>
    <ol className="flow-funnel-stages" aria-label="Etapas do funil de conversão">
      {stages.map(({label,value,color,previous,cumulative},index) => {
        const next = stages[index+1];
        return <li className="flow-funnel-stage" key={label} tabIndex={0}
          style={{ '--stage-delay': `${index * 55}ms`, '--stage-color': color } as CSSProperties}>
          <span className="flow-funnel-label">{label}</span>
          <strong className="flow-funnel-value">{number(value)}</strong>
          {value != null && <svg viewBox="0 0 100 200" preserveAspectRatio="none" aria-hidden="true">
            <defs><linearGradient id={`${id}-${index}`} x1="0" x2="1" y1="0" y2="0">
              <stop offset="0%" stopColor={color}/><stop offset="100%" stopColor={next?.color ?? color}/>
            </linearGradient></defs>
            {[1, .88, .76].map((scale, ring) =>
              <path key={ring} d={segment(size(value), size(next?.value ?? value), scale)}
                fill={ring === 2 ? `url(#${id}-${index})` : color} opacity={.18 + ring * .325}
                style={{ '--ring-scale': 1 + ring * .06 } as CSSProperties}/>
            )}
          </svg>}
          <span className="flow-funnel-percent" aria-label={index===1?'CTR': 'Da etapa anterior'}><small>{index===1?'CTR':'Da anterior'}</small><b>{percent(previous)}</b></span>
          <span className="flow-funnel-total" aria-label="Dos visitantes"><small>Acumulada</small><b>{percent(cumulative)}</b></span>
        </li>;
      })}
    </ol>
    {sequence.pending && <p className="flow-funnel-caption" role="status">Calculando o percurso no GA4. Um novo período pode levar até alguns minutos. O resultado aparece automaticamente.</p>}
    {!sequence.pending && !sequence.counts && <p className="flow-funnel-caption" role="status">Percurso indisponível neste período. <button type="button" onClick={sequence.retry}>Tentar novamente</button></p>}
    <p className="flow-funnel-caption">O CTR compara cliques e impressões do Google Ads. A sequência do GA4 começa nos visitantes de todos os canais e pode incluir mais de uma sessão. Quem pula uma etapa sai dessa sequência.</p>
    {sequence.synced_at && <p className="flow-funnel-caption">GA4 atualizado em {new Date(sequence.synced_at).toLocaleString('pt-BR',{timeZone:'America/Sao_Paulo',dateStyle:'short',timeStyle:'short'})} · Horário de Brasília</p>}
    <details className="flow-funnel-detail">
      <summary>Conferir volumes brutos e fontes</summary>
      <div className="flow-funnel-rates">
        <div><span>Sessões</span><strong>{number(data.visits)}</strong></div>
        <div><span>Eventos de busca</span><strong>{number(data.searches)}</strong></div>
        <div><span>Visualizações da parcial</span><strong>{number(data.partials)}</strong></div>
        <div><span>Checkouts do site</span><strong>{number(data.checkouts)}</strong></div>
        <div><span>Pedidos pagos</span><strong>{number(data.orders)}</strong></div>
        <div><span>Pedidos com adicional</span><strong>{number(data.upsells)}</strong></div>
        <div><span>Conversões atribuídas pelo Ads</span><strong>{number(data.conversions)}</strong></div>
      </div>
      <p className="flow-funnel-caption">As buscas e visualizações podem se repetir. A parcial indica a abertura da página. A compra e o adicional são eventos de compra distintos no GA4. Os pedidos do sistema incluem todos os caminhos, inclusive vendas sem sequência completa no GA4.</p>
    </details>
  </div>;
}
