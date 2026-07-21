# Status das Atualizações da Extensão VTME

Este arquivo documenta as recentes melhorias e correções feitas nos seletores XPath e preenchimento de campos nas máscaras do VTME.

---

## 1. Nome da Mãe (Extração Inteligente)
- **XPath Principal (Linha 2):** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/span`
- **XPath Alternativo (Linha 5):** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[5]/div/div[2]/div/span`
- **XPath CPF (Linha 4):** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[4]/div/div[2]/div/span`
- **XPath Contêiner 9:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[9]/orb-card-v3/div/orb-card-row-v3/div/div[2]/div/span`
- **Comportamento:** O script identifica o tipo de cliente (CPF ou CNPJ):
  - Para clientes **CPF**, o script prioriza a extração pela **Linha 5** (Card 5 Row 5), seguida pela Linha 4 e fallbacks.
  - Para clientes **CNPJ / Geral**, o script prioriza a extração pela **Linha 5** (Card 5 Row 5), seguida pela Linha 2 e Linha 9, e cai como fallback na Linha 4.
  Além disso, o script higieniza os valores removendo rótulos redundantes como `Nome da Mãe:`, `Mãe:` ou `Mae:` (ex: transformando `Mãe: CLEONICE...` em `CLEONICE...`), aplicando a higienização no campo `nome_mae` e nos campos correspondentes do representante.
  - **Mensagem de Falha:** Caso a variável `Nome da Mãe:` não seja encontrada em nenhuma das fontes (ou falhe na validação de formato para ignorar observações e números), a máscara será preenchida com a mensagem `"Nome da mãe não consta no VTME"`.
  O valor extraído preenche automaticamente o campo em **todas** as máscaras aplicáveis (excluindo a máscara `*PARCELAMENTO SMB*`, da qual o campo foi removido a pedido do usuário).



---

## 2. Valor do Plano (Extração e Formatação)
- **XPath Utilizado:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[2]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/span`
- **Comportamento:** Captura o texto do elemento e, através de expressão regular, extrai **apenas** o valor numérico com o prefixo (ex: `R$ 109,99`).
- **Máscaras Integradas:**
  - `GERAL` (campo `VALOR DO PLANO`)
  - `SUPORTE TÉCNICO` (campo `Valor do Plano`)
  - `DESCONTO PARA O MÓVEL` (campo `VALOR PLANO ATUAL`)
- **Fallback:** Rastreia rótulos como `VALOR`, `VALOR DO PLANO`, `MENSALIDADE` ou `VALOR PLANO` na tela caso o XPath falhe.

---

## 3. Consultor e Supervisor
- **XPath Consultor:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span`
- **XPath Supervisor:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/span`
- **Filtro de Nome de Usuário:** Se o valor extraído (após limpeza de marcadores como `·` e `•`) for igual a `wmbsilva` (sem diferenciar maiúsculas/minúsculas), ele será automaticamente descartado (ignorado e definido como vazio).
- **Máscaras Integradas:**
  - **Consultor(a):** Portabilidade Móvel, Portabilidade Fixo, Check (BKO).
  - **Supervisor(a):** Cancelamento Operação, Churn, Check (BKO).
- **Fallback:** Rótulos na tela para `CONSULTOR`, `VENDEDOR`, `SUPERVISOR`, `LIDER`, etc. continuam ativos, caindo no fallback global se vazios ou filtrados.


---

## 4. Representante Legal (Clientes CNPJ)
- **Máscaras Integradas:** `*PARCELAMENTO FIBRA*` e `*PARCELAMENTO SMB*`
- **XPaths Utilizados (Card 6 e 8):**
  - **Nome:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[1]/div/div[2]/div/div/strong`
  - **CPF:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[2]/div/div[2]/div/orb-copy-value-v3/span/span[1]`
  - **Data de Nascimento:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[4]/div/div[2]/div/span`
  - **E-mail:**
    - Opção 1: `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[7]/div/div[2]/div/orb-copy-value-v3/span/span[1]`
    - Opção 2 (Card 8): `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/orb-copy-value-v3/span/span[1]`
  - **Nome da Mãe:** `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[8]/div/div[2]/div/span`

---

## 5. Higienização e Extração de Data de Nascimento (Geral, Fibra CNPJ & SMB)
- **Comportamento:** O script remove rótulos redundantes como `Nascimento:` ou `Data de Nascimento:` das datas capturadas. Ele extrai apenas o padrão numérico `dd/mm/aaaa` (ex: transformando `Nascimento: 08/02/1970` em `08/02/1970`), aplicando a higienização na data do titular (`data_nascimento`), na do representante legal (`cnpj_nasc_rep`) e na do responsável exclusivo para SMB (`smb_nasc_rep`).
- **Roteamento Dinâmico no Fluxo CNPJ:** Para qualquer cliente CNPJ, o campo `Data de Nascimento:` em todas as máscaras prioriza automaticamente a data de nascimento do representante legal (`cnpj_nasc_rep` extraída do Card 6 Row 4 do `pedido-tim-fibra-modal`), garantindo que a data do responsável/representante seja exibida corretamente.
- **Extração Exclusiva para SMB:** Na máscara `*PARCELAMENTO SMB*`, a data de nascimento do responsável é extraída a partir dos XPaths do `pedido-modal` (Card 1 Row 5 e Card 3 Row 4), priorizando-os para evitar dados divergentes do VTME.



---

## 6. Contato 1 e Contato 2
- **Máscaras Integradas:** Todas as máscaras do VTME.
- **XPaths Utilizados:**
  - **Card 8 Spans:**
    - Contato 1: `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[1]`
    - Contato 2: `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[2]`
  - **Card 7 Spans:**
    - Contato 1: `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[1]`
    - Contato 2: `/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[2]`
- **Comportamento & Validação:**
  - **Validação de Telefone:** O script agora valida cada string extraída como contato para certificar-se de que é de fato um telefone (exige mínimo de 8 dígitos e barra termos de endereço como `RUA`, `BECO`, `AVENIDA`, `Nº`, etc.). Isso impede que dados de endereço sejam erroneamente salvos como contatos.
  - **Roteamento Dinâmico (CPF vs CNPJ):**
    - Para a máscara `*PARCELAMENTO SMB*` ou para **qualquer cliente CNPJ**, os contatos do **Card 8** são priorizados (visto que no fluxo CNPJ, as informações de endereço deslocam os telefones para o Card 8).
    - Para clientes **CPF** (nas demais máscaras), os contatos do **Card 7** são priorizados.


---

## 7. Formato da Máscara *PARCELAMENTO SMB*
- **Layout Formatado:**
  ```text
  *PARCELAMENTO SMB*
  Telefone: [Contato 1 / Contato 2]
  Vencimento Fatura(s): [Vencimento Planilha]
  CNPJ: [CNPJ]
  Cliente: [Nome do Cliente]
  Nome Fantasia: [Nome Fantasia] (Extraído do Card 4: `/html/body/.../cliente-card-v3/orb-card-v3/div/div/div/orb-card-row-v3[1]/div/div[2]/div/span`)
  Endereço: [Endereço]

  *Responsável*
  Nome: [Nome do Representante]
  CPF: [CPF do Representante]
  Email: [Email do Representante]
  Data de Nascimento: [Data de Nascimento do Representante]
  ```

---

## 8. Validação e Condicionamento de CPF e CNPJ (Preenchimento Condicional)
- **Filtro de CNPJ de Parceiro:** Caso o CNPJ capturado pelo rastreador de texto coincida com o CNPJ do vendedor/parceiro (`22.249.845/0001-58`), ele é limpo automaticamente para evitar que a máscara o exiba para clientes CPF.
- **Comportamento para Clientes CPF:**
  - O campo `CNPJ:` da máscara ficará totalmente vazio (não preenchido).
  - O campo `CPF:` será preenchido com o CPF do cliente.
- **Comportamento para Clientes CNPJ:**
  - O campo `CNPJ:` será preenchido com o CNPJ da empresa.
  - O campo `CPF:` (representante/responsável legal) será preenchido com o CPF do representante.
  - Ambas as informações serão geradas simultaneamente na máscara formatada.
- **Adaptação nas Máscaras:** Todas as máscaras do sistema (Geral, Faturas, Operação, Check BKO, Reagendamento, etc.) foram adaptadas para conter as linhas `CPF` e `CNPJ` separadamente para garantir o preenchimento condicional de ambos.
- **Mensagem Global de Ausência de Dados:** Para qualquer campo em qualquer máscara (exceto o protocolo), caso a variável correspondente esteja vazia ou ausente no VTME, o campo será preenchido automaticamente com a mensagem `"[nome do campo] não consta no VTME"` (ex: `Nome da mãe não consta no VTME`, `Data de nascimento não consta no VTME`, `CPF não consta no VTME`, etc.), fornecendo feedback explícito sobre dados em falta.
- **Protocolo Vazio:** O campo `Protocolo:` em todas as máscaras aplicáveis (`Geral` e `Suporte Técnico`) agora é gerado intencionalmente vazio, permitindo que o usuário digite o número do protocolo manualmente de forma rápida.

---

## 9. Ajustes de Extração (Endereço Completo, Contatos e Valor do Plano)
- **Extração de Endereço Completo:** Aprimorado o seletor para capturar o conteúdo transposto (usando classes `.ng-scope` e diretiva `ng-transclude`) além de `.ng-binding`, garantindo o preenchimento correto de endereços compostos no VTME (ex: `R S ROQUE, 1630, HORTO FLORESTAL, CASA, 31035265, Belo Horizonte/MG, 0`).
- **Contatos (Contato 1 e Contato 2):** Implementada a função `getValueAfterElement` para navegar corretamente pelos nós de texto irmãos das tags `<strong>` de Contatos (que por padrão vinham separados por um ponto `·` e não envelopados por elementos `span` ou classes `.ng-binding`), garantindo a captura precisa de ambos os contatos.
- **Valor do Plano:** Adicionado fallback pós-processamento que extrai automaticamente o valor monetário do plano (ex: `119,99`) a partir do nome completo do plano (ex: `Tim Fibra 600MB GloboPlay Débito 119,99`), caso a extração direta do valor do plano falhe ou não esteja disponível na tela.
- **Nome da Mãe em Contratos CNPJ**: Caso o contrato seja de cliente CNPJ, o campo `Nome da Mãe:` agora é extraído a partir dos dados do Representante Legal (Card 6) buscando por elementos contendo `"Mãe: [Nome]"` ou `"Nome da Mãe: [Nome]"`. Caso não seja encontrado em nenhuma das fontes do Card 6, o campo será preenchido com a mensagem `"Não consta no VTME"`.
- **Proteção Contra Deslocamento de Layout (CNPJ)**:
  - **Validação de Mãe**: A lista de termos desconsiderados (`blacklist` no `isValidMotherName`) foi estendida para barrar palavras como `CONSULTOR`, `SUPERVISOR`, `VENDEDOR`, `ABERTURA`, `CONTRATO`, etc., bem como outros graus de parentesco e termos redundantes (`PAI`, `PADRASTO`, `MADRASTA`, `IRMAO`, `IRMÃO`, `IRMA`, `IRMÃ`, `FILHO`, `FILHA`, `AVO`, `AVÓ`, `AVÔ`). Além disso, em clientes CNPJ, o nome da mãe do cliente passa a ser permanentemente sincronizado/sobrescrito com o nome da mãe do Representante Legal, bloqueando dados de consultores, pais ou fallbacks incorretos.
  - **Validação de E-mail**: Implementamos o utilitário `isValidEmail` para certificar que os e-mails capturados possuem formato adequado (com `@` e `.`) e não contenham palavras-chave erradas resultantes de deslocamento de linha, impedindo a exibição de strings como `"Abertura: 11/12/2025"` no campo de E-mail.
  - **Filtro de Falsos-Positivos de CNPJ**: O validador de contratos corporativos (`eCNPJ`) foi ajustado para consultar diretamente o elemento de documento do cliente na ficha cadastral, ignorando o CNPJ estático do parceiro/vendedor (`22.249.845/0001-58`) ou números com 14 dígitos (como OS e seriais). Isso previne falsos-positivos em páginas de clientes CPF, assegurando que o nome da mãe da Pessoa Física (ex: `ROSIANE APARECIDA VIEIRA CARDOSO DOS PRAZERES`) seja mantido íntegro.
  - **Mapeamento do Rótulo "Nome da Mãe"**: Adicionamos o mapeamento explícito dos rótulos `"NOME DA MÃE"` e `"NOME DA MAE"` na varredura global de labels (anteriormente o script só testava `"MAE"`, `"MÃE"` ou `"MAÃE"`), viabilizando a extração da mãe do cliente em contratos CPF (ex: `LUZIA LUCAS DA SILVA`).







