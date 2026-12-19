# Planilha do Google — passo a passo (5 minutos, uma vez só)

O app continua funcionando sem isso. Com a planilha, **cada romaneio salvo**
vai automaticamente para o Google Sheets: aba **Romaneios** (um por linha),
aba **Itens** (material por material) e aba **Caixa** (compra sai dinheiro,
venda entra, com saldo). Se cair a internet, o app guarda numa fila e
reenvia sozinho quando voltar — sem duplicar.

## 1. Criar a planilha
1. Abra [sheets.google.com](https://sheets.google.com) logado na sua conta Google.
2. Clique em **Planilha em branco** e dê o nome **Ferro-Velho — Romaneios e Caixa**.

## 2. Colar o script
1. Na planilha: menu **Extensões → Apps Script**.
2. Apague o código que estiver lá (`function myFunction() {...}`).
3. Abra o arquivo **Codigo.gs** desta pasta, copie **tudo** e cole no editor.
4. Clique no ícone de **salvar** (disquete).
5. No topo do editor, escolha a função **setup** e clique em **Executar**.
   - O Google vai pedir autorização: **Revisar permissões → sua conta →
     Avançado → Acessar (nome do projeto) → Permitir**. É o seu próprio script.
   - Volte na planilha: as abas **Romaneios**, **Itens** e **Caixa** foram criadas.

## 3. Publicar como Web App
1. No editor do Apps Script: **Implantar → Nova implantação**.
2. Na engrenagem, escolha **App da Web**.
3. Preencha:
   - **Executar como:** Eu (seu e-mail)
   - **Quem pode acessar:** **Qualquer pessoa** ← importante, senão o app não consegue enviar
4. **Implantar**, autorize de novo se pedir, e **copie a URL** que termina em **`/exec`**.

## 4. Colar a URL no app
1. Abra o sistema do ferro-velho → botão **Impressora** (pede o PIN).
2. Na caixa verde **Planilha do Google**, cole a URL `/exec`.
3. Clique **Testar conexão** → deve aparecer "Conexão OK!".
4. **Salvar Configurações**. Pronto: o topo do app mostra
   **"Planilha sincronizada"** e cada romaneio novo cai na planilha.

## Painel (dashboard)
A função **setup** já cria a aba **Painel** como primeira aba: compras,
vendas, resultado, romaneios e kg de **hoje e do mês**, saldo atual do
caixa, Pix x Dinheiro no mês, tabela e gráfico dos **últimos 7 dias**,
**kg e valor por material** (mês e total), **top 5 materiais** e gráficos
de barras/pizza. Tudo é fórmula sobre Romaneios/Itens/Caixa — **atualiza
sozinho** a cada romaneio, não precisa rodar nada de novo.

Se a planilha já estava funcionando e você só quer o painel: cole o
**Codigo.gs** novo no editor, salve e execute a função **setupPainel**
uma vez. Depois, pra o envio continuar valendo, **Implantar → Gerenciar
implantações → editar (lápis) → Versão: Nova versão → Implantar**
(a URL `/exec` continua a mesma, não precisa mexer no app).

Material novo cadastrado no app não entra sozinho na tabela "Por
material": acrescente uma linha na aba Painel com o nome igual ao do app
e copie as fórmulas da linha de cima.

## Token (opcional, recomendado)
Sem token, qualquer pessoa que descobrir a URL pode enviar dados falsos.
Para proteger:
1. Apps Script → **Configurações do projeto** (engrenagem) →
   **Propriedades do script** → **Adicionar propriedade**:
   nome `SYNC_TOKEN`, valor uma senha inventada por você.
2. Cole a **mesma senha** no campo "Token de sincronização" do app e salve.
3. Depois de mudar o script, **Implantar → Gerenciar implantações → editar
   (lápis) → Versão: Nova versão → Implantar** (a URL continua a mesma).

## Dúvidas rápidas
- **Mudei o código, preciso nova URL?** Não, se usar "Nova versão" na mesma implantação.
- **Romaneio antigo vai pra planilha?** Só os salvos depois de configurar.
  O histórico antigo continua no aparelho (dá pra exportar CSV no Histórico).
- **Apareceu "X na fila"?** Sem internet ou URL errada. Ele reenvia a cada
  minuto e quando a internet volta; toque no botão da nuvem no topo pra forçar.
