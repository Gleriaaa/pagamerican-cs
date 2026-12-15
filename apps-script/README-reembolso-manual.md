# Reembolso manual: planilha interna

Script: `reembolso-manual.gs`. Ele é separado dos scripts de reenvio e não mexe neles.

Enquanto a processadora estiver com problema, os agentes **não fazem o refund no backoffice**. O fluxo fica assim:

1. O agente atende o cliente como sempre e confirma que o reembolso será feito.
2. No CS Tools, aba **Reembolso manual**, ele preenche:
   - order number;
   - valor do refund: em US$ (`235.20`) ou em percentual do pedido (`30%`); a planilha grava em colunas separadas;
   - e-mail do cliente;
   - processador;
   - data solicitada;
   - observações, se precisar.
3. O pedido entra na planilha **Reembolsos manuais — PagAmerican (interno)** com o Status **Pendente** e a data **Prazo até**: o fim da janela de **14 a 20 dias corridos** a partir da data solicitada (`PRAZO_MIN_DIAS` / `PRAZO_MAX_DIAS` no script e `RM_PRAZO_MIN` / `RM_PRAZO_MAX` no `index.html`). A coluna **Prazo** guarda a janela com as datas, por exemplo "14 a 20 dias corridos (de 29/12/2026 a 04/01/2027)". Depois do envio, o site mostra ao agente as duas datas e um botão **Copiar para o ticket**. O **dono da planilha** recebe um e-mail na hora.
4. O Gabriel ou o Victor faz o refund e muda o Status para **Feito**, ou para **Recusado** com o motivo em Observações. As colunas **Feito por** e **Feito em** se preenchem sozinhas.

## Pedido repetido

Se a order já tiver um pedido na planilha, o site **não grava** e mostra os pedidos anteriores: data, valor, status e agente.

- O agente confere. Se for outro reembolso (por exemplo, outra compra do mesmo pedido), ele clica em **Enviar mesmo assim**.
- A linha nova entra com **⚠** na coluna Solicitações anteriores, e o e-mail também mostra o aviso.

## Consultar reembolso

No cartão **Consultar reembolso**, qualquer agente digita a order e vê, para cada pedido: a situação (**Reembolso feito**, **Dentro do prazo: vence em …** ou **Prazo expirado em …**), o valor, a data solicitada, o prazo, quando foi feito e quantas vezes o cliente cobrou. O e-mail do cliente nunca aparece.

## Cliente cobrou: prazo expirou

Quando o cliente voltar dizendo que o prazo do reembolso já passou, o agente usa o cartão **Cliente cobrou: prazo expirou**, na mesma aba. Ele informa a order e, se quiser, o ticket e uma observação.

- **Se o pedido está Pendente e o prazo já passou:**
  - as colunas **Cliente cobrou** (quantas vezes) e **Última cobrança** (quando, agente e ticket) ficam vermelhas;
  - o dono e os editores da planilha recebem o e-mail **"URGENTE: cliente cobrando reembolso – Order …"**.
- **Se o pedido está Pendente, mas ainda dentro do prazo:** ninguém é avisado. O site mostra a data do prazo para o agente informar ao cliente e oferece **Avisar mesmo assim**, para quando o cliente recebeu um prazo menor ou o caso é urgente.
- **Se o pedido já está Feito ou Recusado:** ninguém é avisado. O site mostra ao agente a data e o status, para ele responder ao cliente.
- **Se a order não tem pedido:** ninguém é avisado. O site pede para o agente registrar o pedido primeiro.

No lembrete diário, os pedidos que o cliente já cobrou aparecem primeiro e marcados, mesmo que tenham entrado no mesmo dia.

Quem já tinha ligado a planilha antes dessas funções precisa fazer duas coisas:
1. Colar o script novo e rodar **configurar** de novo. Ele acrescenta no fim as colunas que faltam (Prazo, Prazo até, Cliente cobrou, Última cobrança), sem mexer nas linhas que já existem.
2. Publicar a nova versão em **Implantar → Gerenciar implantações → lápis → Versão: Nova versão → Implantar**. A URL continua a mesma.

## Avisos por e-mail

Os e-mails nunca trazem o e-mail do cliente: ele fica só na planilha.

| Aviso | Quem recebe |
| --- | --- |
| Pedido novo: "Reembolso manual para fazer – Order … (US$ …)" | Só o dono da planilha (+ `AVISO_COPIA`) |
| Lembrete diário dos pendentes | Só o dono da planilha (+ `AVISO_COPIA`) |
| "URGENTE: cliente cobrando reembolso" | O dono e todos os editores da planilha |

Para alguém receber só o alerta de prazo expirado, compartilhe a planilha com essa pessoa como Editor.

- **Lembrete, todo dia às 9h (horário de Brasília):** um lembrete com os pedidos **Pendentes há 1 dia ou mais**, com o total em dólar. Se não houver pendentes, não chega nada. Para mudar a hora ou o prazo, ajuste `LEMBRETE_HORA` e `LEMBRETE_DIAS_MIN` e rode `configurar` de novo.

## Como ligar (uma vez)

1. Em <https://script.google.com>, crie um **Novo projeto**, apague o conteúdo e cole o `reembolso-manual.gs`. Salve.
2. Escolha a função **configurar** na lista ao lado de "Depurar" e clique em **Executar**. Autorize os acessos que o Google pedir.
   - Ela cria a planilha, coloca a lista Pendente / Feito / Recusado no Status e instala o preenchimento automático e o lembrete diário.
   - O link da planilha aparece no **Registro de execução**.
3. Abra a planilha e compartilhe com o Victor como **Editor**, por e-mail e nunca por link. **Não compartilhe com os agentes:** a planilha tem o e-mail dos clientes.
4. Rode **testarAviso**. Chega um e-mail de teste para você, e o registro mostra quem recebe os avisos.
5. Clique em **Implantar → Nova implantação → App da Web**:
   - Executar como: **eu**.
   - Quem pode acessar: **Qualquer pessoa**.
6. Copie a URL que termina em `/exec` e cole em `RM_API_URL` no `index.html`. Depois suba o `index.html` no site.

A chave (`CHAVE` no script, `RM_API_KEY` no site) já vem igual nos dois arquivos. Não troque só de um lado.

Ao alterar o script depois, use **Implantar → Gerenciar implantações → lápis → Nova versão**. Assim a URL continua a mesma.

## Teste

1. Envie um pedido de teste pelo site, com a order `TESTE-1`.
2. Confira a linha na planilha e o e-mail.
3. Envie de novo com a mesma order e veja o aviso de pedido repetido.
4. Mude o Status para Feito e veja **Feito por** e **Feito em** se preencherem.
5. Apague as linhas de teste.

## Desligar

Quando a processadora voltar ao normal, rode **desligar**. Ela tira o lembrete e o preenchimento automático, e a planilha não é apagada. Para o site parar de aceitar pedidos, apague a URL de `RM_API_URL` no `index.html`. A aba passa a mostrar "Planilha ainda não conectada".
