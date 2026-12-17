import { useEffect, useState } from 'react';
import { getAuthClient } from '../../api';
import type { Sequence } from '../../domain/conversion-funnel';

// The parent keys this component by the exact period. Never sum distinct users across dates.
export function useFunnelSequence(start: string | null, end: string | null, dailySync: string | null) {
  const [sequence, setSequence] = useState<Sequence>({counts:null,synced_at:null,pending:true});
  const [retry, setRetry] = useState(0);
  useEffect(() => {
    if (!start || !end) return;
    const controller = new AbortController();
    let timer: number;
    async function read(attempt: number) {
      try {
        const client = await getAuthClient();
        const { data, error } = await client.rpc('console_ga4_sequence', {p_start:start, p_end:end})
          .abortSignal(AbortSignal.any([controller.signal, AbortSignal.timeout(12000)]));
        if (controller.signal.aborted) return;
        if (error || !data) throw error;
        const pending = data.pending && attempt < 24;
        setSequence({...data, pending});
        if (pending) timer = window.setTimeout(() => read(attempt+1), 6500);
      } catch {
        if (!controller.signal.aborted) setSequence(prev => ({...prev,pending:false}));
      }
    }
    void read(0);
    return () => { controller.abort(); window.clearTimeout(timer); };
  }, [start,end,dailySync,retry]);
  return { ...sequence, retry: () => { setSequence(prev=>({...prev,pending:true})); setRetry(n => n+1); } };
}
