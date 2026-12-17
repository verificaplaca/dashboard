# Auditoria da conversão do Verifica Placa

A propriedade 515606732 foi consultada de 1 a 16 de dezembro de 2026, sem incluir o dia em andamento. Os totais abaixo são uma fotografia da leitura realizada em 17 de dezembro.

| Evento ou página | Ocorrências | Sessões | Usuários totais |
|---|---:|---:|---:|
| Busca de placa | 131.370 | 121.754 | 117.346 |
| Visualização da parcial | 156.786 | 123.076 | 116.594 |

Houve 33.710 visualizações além da primeira por sessão na parcial e 9.616 buscas além da primeira nas sessões com busca. A diferença de 25.416 ocorrências corresponde a 24.094 repetições líquidas mais 1.322 de diferença entre os totais de sessões. Isso não permite classificar todas as repetições como erros. O relatório por landingPage indica que 6.078 sessões começaram na parcial. Esse grupo pode incluir sessões com buscas.

O contêiner GTM-WLTGTSBL, versão 34, limitava a tag GA4 plate_search (115) a uma vez por carregamento. Em um teste local, as requisições de coleta foram interceptadas antes do envio. Duas buscas separadas por uma volta ao início via history.pushState produziram uma chamada de busca e duas visualizações da parcial. A primeira abertura produziu uma chamada de cada tipo. Em src/components/Hero.tsx do site a busca precede a resposta e pode ir direto ao checkout. Em src/pages/ConsultaParcial.tsx uma entrada direta pode abrir a página antes da busca. A página vista não comprova retorno válido da consulta. Não alteramos a coleta em produção.

| Percurso fechado do GA4 | Usuários ativos | Etapa anterior | Acumulada |
|---|---:|---:|---:|
| Início de sessão | 144.331 | — | 100% |
| Busca | 116.611 | 80,79% | 80,79% |
| Parcial | 112.307 | 96,31% | 77,81% |
| Checkout | 7.182 | 6,39% | 4,98% |
| Compra principal | 6.000 | 83,54% | 4,16% |
| Compra adicional posterior | 1.619 | 26,98% | 1,12% |

A comparação usa o [relatório de funil do GA4](https://developers.google.com/analytics/devguides/reporting/data/v1/funnels). O percurso pode atravessar sessões. As contagens financeiras continuam independentes. A taxa de 4,16% cobre quem percorreu todas as etapas até a compra. O caminho direto ao checkout fica fora dela. Para a próxima revisão da coleta, testar a tag de busca uma vez por evento e um evento de resultado parcial válido com identificador opaco da tentativa. Evitar enviar a placa ao Analytics.

## Conferência com Transações

Leitura de 01/12 a 17/12/2026, dia 17 em andamento. A última venda desta fotografia foi paga às 12h57 de Brasília. O painel contava 8.713 pedidos pagos com 8.713 IDs distintos. Cada pedido tinha um item. A mesma regra de upsell do painel (presença de addon_key no item) separou 6.552 pagamentos principais e 2.161 pagamentos adicionais. O valor de Transações já inclui os dois grupos.

| População | Compra principal | Adicional |
|---|---:|---:|
| Transações pagas | 6.552 | 2.161 |
| Clientes distintos do provedor de pagamento | 6.416 | 1.820 |
| Clientes do provedor com mais de um pagamento dessa categoria | 123 | 269 |
| Usuários na sequência fechada do GA4 às 12h44 | 6.043 | 1.630 |

Dos 6.433 identificadores de cliente distintos, 1.803 fizeram uma compra principal seguida de adicional na janela. Outros 17 só tiveram pagamento adicional nessa janela. Não é possível deduzir o motivo individual a partir dos totais. Os identificadores do provedor e do GA4 não são equivalentes. A diferença entre os dois sistemas não mede, por si só, perda de rastreamento.

Nos 16 dias encerrados, 6.376 compras principais e 2.093 adicionais fecharam em 8.469 transações. O painel preserva a data local do pagamento e o mesmo critério de status do indicador Transações. Com dados de itens, cada pedido com adicional entra uma única vez no grupo de adicionais, mesmo com mais de um item. A divisão é ocultada se a quantidade de adicionais exceder as transações de algum dia.
