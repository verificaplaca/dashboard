import { useFunnelPayments } from './use-funnel-payments';
import { useEffect, useId, useRef, useState, type CSSProperties } from 'react';
import { useFunnelSequence } from './use-funnel-sequence';
import { funnelStages, type FunnelValues } from '../../domain/conversion-funnel';

const number = (value: number | null) => value == null ? '—' : value.toLocaleString('pt-BR', { maximumFractionDigits: 2 });
const percent = (value: number | null) => value == null ? '—' : `${number(value)}%`;

function segment(start: number, end: number, layer: number) {
  const a = start * 88 * layer, b = end * 88 * layer;
  return `M0 ${100-a} C55 ${100-a},45 ${100-b},100 ${100-b} L100 ${100+b} C45 ${100+b},55 ${100+a},0 ${100+a} Z`;
}

export function FunnelChart({ data }: { data: FunnelValues }) {
  const id = useId().replace(/:/g, '');
  const sequence = useFunnelSequence(data.start,data.end,data.syncedAt);
  const [open, setOpen] = useState<number | null>(null);
  const list = useRef<HTMLOListElement>(null);
  useEffect(() => {
    if (open === null) return;
    function dismiss(event: Event) {
      const path = event.composedPath();
      if (list.current && path.includes(list.current) &&
          path.some(el => el instanceof Element && el.matches('.flow-funnel-label,.flow-funnel-help'))) return;
      setOpen(null);
    }
    document.addEventListener('pointerdown', dismiss, true);
    document.addEventListener('focusin', dismiss, true);
    return () => {
      document.removeEventListener('pointerdown', dismiss, true);
      document.removeEventListener('focusin', dismiss, true);
    };
  }, [open]);
  const {payments,failed,retry} = useFunnelPayments(data);
  const stages = funnelStages(data, sequence.counts, payments);
  const mismatch = payments && (payments.main !== data.primaryOrders || payments.addons !== data.upsells);
  if (!data.start || !data.end) return <p>Sem dados de conversão no período selecionado.</p>;
  const max = Math.max(1, ...stages.map(stage => stage.value ?? 0));
  // Square-root scaling keeps the smallest steps visible across multiple orders of magnitude.
  const size = (value: number) => Math.sqrt(value / max);
  return <div className="flow-funnel">
    <div className="flow-funnel-key"><span>Etapa</span><span>Volume</span><span>Anterior</span><span>Acumulada</span></div>
    <ol ref={list} className="flow-funnel-stages" aria-label="Etapas do funil de conversão">
      {stages.map(({label,value,color,previous,cumulative,sessions,transactions,help},index) => {
        const next = stages[index+1];
        return <li className="flow-funnel-stage" key={label} data-open={open === index}
          style={{ '--stage-delay': `${index * 55}ms`, '--stage-color': color } as CSSProperties}>
          <button type="button" className="flow-funnel-label" aria-expanded={open === index}
            aria-controls={`${id}-help-${index}`}
            onClick={() => setOpen(current => current === index ? null : index)}
            onKeyDown={event => { if (event.key === 'Escape') setOpen(null); }}>
            <span>{label}</span><span className="flow-funnel-icon" aria-hidden="true">{open === index ? '−' : '?'}</span>
          </button>
          <strong className="flow-funnel-value">{number(value)}
            {transactions !== undefined ? <>
              <small>{value === 1 ? 'cliente único' : 'clientes únicos'}</small>
              <small className="flow-funnel-volume">{number(transactions)} {transactions === 1 ? 'transação' : 'transações'}</small>
            </> : index >= 3 && <small>pessoas</small>}
            {sessions !== undefined && <>
              <small>{value === 1 ? 'visitante único' : 'visitantes únicos'}</small>
              <small className="flow-funnel-volume">{number(sessions)} {sessions === 1 ? 'sessão' : 'sessões'}</small>
            </>}
          </strong>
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
          {previous !== undefined && <span className="flow-funnel-percent" aria-label={index===1?'CTR': 'Da etapa anterior'}><small>{index===1?'CTR':index >= 6 ? 'Anterior · GA4' : 'Da anterior'}</small><b>{percent(previous)}</b></span>}
          {cumulative !== undefined && <span className="flow-funnel-total" aria-label="Dos visitantes"><small>{index >= 6 ? 'Acumulada · GA4' : 'Acumulada'}</small><b>{percent(cumulative)}</b></span>}
          <p id={`${id}-help-${index}`} className="flow-funnel-help" hidden={open !== index}>{help}</p>
        </li>;
      })}
    </ol>
    <p className="flow-funnel-caption">Um cliente pode aparecer nas duas etapas. Somam-se apenas as transações.
      {' '}As taxas do site seguem os mesmos visitantes no GA4, inclusive em Comprou e Fez Upsell.</p>
    {failed && <p className="flow-funnel-caption" role="status">Clientes do Pagar.me indisponíveis. <button type="button" onClick={retry}>Tentar novamente</button></p>}
    {!failed && !payments && <p className="flow-funnel-caption" role="status">Contando clientes do Pagar.me…</p>}
    {payments && payments.missing > 0 && <p className="flow-funnel-caption" role="status">Pagamentos sem ID de cliente entram apenas nas transações ({number(payments.missing)}).</p>}
    {mismatch && <p className="flow-funnel-caption" role="status">Os totais do Pagar.me e do painel diferem para este período. O funil mostra a contagem direta do Pagar.me.</p>}
    {sequence.pending && <p className="flow-funnel-caption" role="status">Calculando o percurso no GA4. Um novo período pode levar até alguns minutos. O resultado aparece automaticamente.</p>}
    {!sequence.pending && !sequence.counts && <p className="flow-funnel-caption" role="status">Percurso indisponível neste período. <button type="button" onClick={sequence.retry}>Tentar novamente</button></p>}
    <p className="flow-funnel-caption">O CTR compara cliques e impressões do Google Ads. A taxa acumulada parte dos visitantes de todos os canais.</p>
    {sequence.synced_at && <p className="flow-funnel-caption">Percurso do GA4 atualizado em {new Date(sequence.synced_at).toLocaleString('pt-BR',{timeZone:'America/Sao_Paulo',dateStyle:'short',timeStyle:'short'})} · Brasília. Os dados de hoje são parciais.</p>}
    <details className="flow-funnel-detail">
      <summary>Conferir volumes brutos e fontes</summary>
      <div className="flow-funnel-rates">
        <div><span>Sessões</span><strong>{number(data.visits)}</strong></div>
        <div><span>Eventos de busca</span><strong>{number(data.searches)}</strong></div>
        <div><span>Visualizações da parcial</span><strong>{number(data.partials)}</strong></div>
        <div><span>Checkouts do site</span><strong>{number(data.checkouts)}</strong></div>
        <div><span>Comprou no percurso do GA4</span><strong>{number(sequence.counts?.[4] ?? null)}</strong></div>
        <div><span>Fez upsell no percurso do GA4</span><strong>{number(sequence.counts?.[5] ?? null)}</strong></div>
        <div><span>Conversões atribuídas pelo Ads</span><strong>{number(data.conversions)}</strong></div>
      </div>
      <p className="flow-funnel-caption">As buscas e visualizações podem se repetir. A parcial indica a abertura da página. O GA4 pode reconhecer etapas em sessões diferentes. Os pagamentos vêm da mesma fonte e do mesmo período do indicador Transações.</p>
    </details>
  </div>;
}
