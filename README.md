# Sistema Adega (Apps Script + Google Sheets)

## Visao Geral
Sistema simples para PDV, caixa, cadastros, relatorios, logs e backup usando Google Apps Script com Google Sheets.

## Setup Rapido
1. Crie uma planilha no Google Sheets com as abas e cabecalhos (use os CSVs em `templates/`).
2. No Apps Script, crie os arquivos `Code.gs`, `Index.html`, `styles.html`, `app.html` e cole o conteudo.
3. Em `Code.gs`, ajuste `DB_SPREADSHEET_ID` para o ID da planilha.
4. Implante como Web App:
   - Executar como: Voce
   - Quem tem acesso: Qualquer pessoa com Conta Google

## Primeiro Acesso
1. Abra o link do Web App.
2. Aparecera “Vincule seu e-mail uma vez”.
3. Informe seu Gmail cadastrado em `usuarios` com `ativo = SIM` e `perfil = ADMIN`.

## Trocar Planilha / Reinstalar
1. Crie a nova planilha e abas com os mesmos cabecalhos.
2. Copie os dados da planilha antiga (ou use os CSVs de backup).
3. No Apps Script, altere `DB_SPREADSHEET_ID` para o novo ID.
4. Reimplante o Web App.

## Backup
- Manual: botao “Backup agora” (Admin).
- Automatico: “Ativar backup diario” (Admin). Gera copia as 02:00.

## Logs
Tudo importante gera log na aba `logs`. O painel “Logs (Admin)” lista e exporta CSV.

## Estrutura
- `Code.gs`: backend e regras.
- `Index.html`: layout.
- `styles.html`: CSS.
- `app.html`: JS do frontend.
- `templates/`: cabecalhos das abas.
