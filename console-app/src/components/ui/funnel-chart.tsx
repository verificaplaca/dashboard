import { useId, type CSSProperties } from 'react';
import { rate, type FunnelValues } from '../../domain/conversion-funnel';

const number = (value: number | null) => value == null ? '—' : value.toLocaleString('pt-BR', { maximumFractionDigits: 2 });
const percent = (value: number | null) => value == null ? '—' : `${number(value)}%`;

function segment(start: number, end: number, layer: number) {
  const a = start * 88 * layer, b = end * 88 * layer;
  return `M0 ${100-a} C55 ${100-a},45 ${100-b},100 ${100-b} L100 ${100+b} C45 ${100+b},55 ${100+a},0 ${100+a} Z`;
}

export function FunnelChart({ data }: { data: FunnelValues }) {
  const id = useId().replace(/:/g, '');
  const stages = [
    {label:'Impressões', value:data.impressions, color:'#6595e4'},
    {label:'Cliques', value:data.clicks, color:'#65b4da'},
    {label:'Visitas', value:data.visits, color:'#65c4cb'},
    {label:'Buscas de placa', value:data.searches, color:'#59c9ad'},
    {label:'Consultas parciais', value:data.partials, color:'#8ccf89'},
    {label:'Checkouts', value:data.checkouts, color:'#a4d956'},
    {label:'Pedidos pagos', value:data.orders, color:'#a4afe7'},
    {label:'Com adicional', value:data.upsells, color:'#b1a0df'},
  ];
  if (stages.every(stage => stage.value == null)) return <p>Sem dados de conversão no período selecionado.</p>;
  const max = Math.max(1, ...stages.map(stage => stage.value ?? 0));
  // Square-root scaling keeps the smallest steps visible across multiple orders of magnitude.
  const size = (value: number) => Math.sqrt(value / max);
  return <div className="flow-funnel">
    <ol className="flow-funnel-stages" aria-label="Etapas do funil de conversão">
      {stages.map(({label,value,color},index) => {
        const next = stages[index+1];
        const previous = stages[index-1];
        const ratio = rate(value, previous?.value ?? null);
        const pct = index === 0 ? 'Início' : index === 2 ? 'Todos os canais'
          : index === 4 && ratio != null ? `${number(ratio / 100)} por busca` : percent(ratio);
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
          <span className="flow-funnel-percent">{pct}</span>
        </li>;
      })}
    </ol>
    <div className="flow-funnel-rates">
      <div><span>Visitas → pedidos pagos</span><strong>{percent(rate(data.orders,data.visits))}</strong></div>
      <div><span>Checkouts → pedidos pagos</span><strong>{percent(rate(data.orders,data.checkouts))}</strong></div>
      <div><span>Conversões atribuídas pelo Ads</span><strong>{number(data.conversions)}</strong></div>
    </div>
    <p className="flow-funnel-caption">Impressões e cliques vêm do Google Ads. A partir das visitas, os totais incluem todos os canais. Visitas são sessões do GA4. Buscas e visualizações da consulta parcial podem se repetir. As taxas comparam volumes do período e não acompanham pessoas individualmente.</p>
    {data.visits == null && <p className="flow-funnel-caption" role="status">GA4 sem cobertura completa no período. As etapas disponíveis continuam visíveis.</p>}
    {stages.some(s=>s.value == null) && <p className="flow-funnel-caption">O traço indica dados ausentes ou incompletos, ou uma taxa sem base de cálculo.</p>}
    {data.syncedAt && <p className="flow-funnel-caption">GA4 sincronizado em {new Date(data.syncedAt).toLocaleString('pt-BR',{timeZone:'America/Sao_Paulo',dateStyle:'short',timeStyle:'short'})} · Horário de Brasília</p>}
  </div>;
}
