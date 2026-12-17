# Finanças com Pluggy e Google Sheets

Controle financeiro pessoal em Google Sheets. Um Google Apps Script busca as transações do banco pela API da [Pluggy](https://pluggy.ai) (Open Finance), classifica cada uma e atualiza a planilha, sem servidor próprio.

```
Banco → Meu Pluggy (Open Finance) → Apps Script → Google Sheets → AppSheet (opcional)
```

## Recursos

- Cria sozinho as abas Transacoes, Categorias, Regras, Contas e Log
- Sincroniza conta e cartão sem duplicar lançamentos
- Classifica por regras editáveis na própria planilha
- Preserva as categorias e observações alteradas à mão
- Mostra o gasto do mês e o que resta do orçamento de cada categoria
- Sincronização automática a cada 6 horas

## Como usar

1. Conecte seu banco no [Meu Pluggy](https://meu.pluggy.ai) e crie uma aplicação no [painel da Pluggy](https://dashboard.pluggy.ai). Anote o Client ID, o Client Secret e o Item ID da conexão.
2. Em uma planilha nova, abra **Extensões > Apps Script**, cole o conteúdo de `Financas.gs` e salve.
3. Recarregue a planilha e use o menu **💰 Finanças**, nesta ordem: criar estrutura, configurar credenciais, testar conexão, sincronizar e ativar a sincronização automática.

Se as compras do cartão aparecerem com valor positivo, mude `INVERTER_SINAL_CARTAO` para `true` no início do script e sincronize de novo.

## Segurança

As credenciais ficam nas Propriedades do Script, nunca no código nem na planilha. Quem pode editar a planilha também pode abrir o script, então não a compartilhe com permissão de edição.

## Status

Projeto pessoal, ainda sem teste automatizado. As regras padrão foram pensadas para o Nubank, mas podem ser adaptadas a outros bancos.
