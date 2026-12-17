# Funil GA4 do Verifica Placa

O projeto privado **Verifica Placa · Funil GA4** no Apps Script executa `sincronizar` de hora em hora. O código no Drive e o manifesto são mantidos aqui para recuperação. Publicar a aplicação na Vercel não altera o script.

A propriedade 515606732 envia apenas a data e os totais de sessões, eventos `plate_search` e visualizações de `/consulta-parcial`. O script reprocessa hoje e os sete dias anteriores. A rotina `instalar` carrega desde 01/01/2026 e cria o acionador caso esteja ausente. Dias sem linha de uma métrica ficam sem valor. O painel omite o total dessa métrica em seleções com cobertura incompleta.

A função `ga4-funnel` recebe um POST sem JWT da sessão do painel. A autenticação usa uma chave exclusiva de escrita gerada em Script Properties. O Supabase guarda somente seu SHA-256 em base64url no segredo GA4_FUNNEL_WRITER_SHA256. Para rotacionar, gere outro valor na propriedade writer e registre apenas o novo resumo no Supabase. Nunca registre a chave em logs ou no frontend. A migração 029 limita a leitura aos usuários ativos do console.

Para conferir a atualização, compare o horário no funil com a última execução do Apps Script. Para interromper a ingestão, desative o acionador e remova o segredo no Supabase. Isso preserva o histórico.
