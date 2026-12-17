import { useEffect, useState } from 'react';
import { getAuthClient } from '../../api';
import { validPayments, type FunnelValues, type Payments } from '../../domain/conversion-funnel';

export function useFunnelPayments({start,end,orders,upsells}: FunnelValues) {
  const [payments,setPayments] = useState<Payments | null>(null);
  const [failed,setFailed] = useState(false);
  const [retry,setRetry] = useState(0);
  useEffect(() => {
    if (!start || !end) return;
    const controller = new AbortController();
    setPayments(null);
    setFailed(false);
    async function read() {
      try {
        const client = await getAuthClient();
        const {data,error} = await client.rpc('console_funnel_payments',{p_start:start,p_end:end})
          .abortSignal(AbortSignal.any([controller.signal,AbortSignal.timeout(15000)]));
        if (error || !validPayments(data)) throw new Error('Pagamentos indisponíveis');
        if (!controller.signal.aborted) setPayments(data);
      } catch {
        if (!controller.signal.aborted) setFailed(true);
      }
    }
    void read();
    return () => controller.abort();
  },[start,end,orders,upsells,retry]);
  return {payments,failed,retry: () => setRetry(n => n+1)};
}
