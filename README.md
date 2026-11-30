# Controle de Inventário SAP — MI04

Aplicação desktop para apoiar a contagem física de inventário na transação **MI04** do SAP. A interface permite carregar os itens da tela do SAP, organizar as quantidades contadas e preencher os campos correspondentes no SAP GUI.

## Recursos

- Leitura dos materiais e das quantidades exibidos na MI04, percorrendo as páginas e evitando duplicações pelo número do item SAP.
- Edição de quantidades diretamente na tabela.
- Colagem de uma coluna de quantidades usando `Ctrl+V`.
- Importação e exportação de planilhas Excel (`.xlsx`).
- Preenchimento dos campos na MI04, com acompanhamento de progresso, pausa, cancelamento e retomada.
- Tratamento de contagem zero por meio do indicador correspondente no SAP.

> **Importante:** o sistema apenas preenche os campos na tela. Ele **não grava nem contabiliza** o documento. Confira os valores na MI04 e faça a gravação manualmente no SAP quando estiver tudo correto.

## Requisitos

- Windows.
- Python 3 instalado.
- SAP GUI aberto e com o **SAP GUI Scripting** habilitado (no cliente e, quando aplicável, no servidor).
- Para integração com o SAP: pacote `pywin32`.
- Para importar e exportar Excel: pacote `openpyxl`.

Instale as dependências com:

```powershell
py -m pip install pywin32 openpyxl
```

O SAP e o Excel são integrações opcionais para abrir a interface, mas suas respectivas funções dependem dos pacotes indicados.

## Como iniciar

Para iniciar com duplo clique, execute `iniciar_sistema.bat` na pasta do projeto.

Como alternativa, abra o PowerShell na pasta do projeto e execute:

```powershell
py app_inventario_sap.py
```

## Fluxo de uso

1. Abra o SAP GUI, conecte-se ao sistema e deixe a transação **MI04** na tela da grade de contagem.
2. Execute o aplicativo e clique em **Testar / Conectar SAP** para verificar a conexão.
3. Na aba **Planilha de Contagem (Dados)**, clique em **PUXAR MATERIAIS DA MI04** e confirme a leitura.
4. Informe as quantidades:
   - dê duplo clique na célula da coluna **Qtd Contada** e digite o valor; ou
   - copie uma coluna de quantidades e cole com `Ctrl+V`.
5. Se necessário, importe ou exporte uma planilha Excel.
6. Revise os itens e quantidades e abra a aba **Execução & Progresso**.
7. Clique em **INICIAR PREENCHIMENTO NA MI04**. Mantenha a janela do SAP na MI04 durante o processo.
8. Acompanhe o progresso. Use **PAUSAR**, **RETOMAR** ou **CANCELAR** conforme necessário.
9. Ao final, confira todos os valores no SAP e faça a gravação manual.

O preenchimento é associado ao **número do item SAP**, não apenas à posição visual da linha. Se o processo parar, os itens marcados como preenchidos podem ser verificados e a execução pode continuar com os itens restantes.

## Planilhas Excel

- **Importação:** selecione um arquivo `.xlsx` (também são aceitos arquivos Excel compatíveis oferecidos pelo seletor). A primeira coluna é usada como código do material e a segunda como descrição. A aplicação procura um valor numérico não negativo na linha para usar como quantidade.
- **Exportação:** gera um arquivo `.xlsx` com as colunas de item, material, descrição, quantidade contada, indicação de contagem zero e status.
- **Colagem:** cole uma quantidade por linha. Quando houver várias colunas no conteúdo copiado, é considerada a primeira coluna. A colagem começa no item selecionado ou, sem seleção, no início da lista.

## Solução de problemas

### O aplicativo não conecta ao SAP

- Confirme que o SAP GUI está aberto e conectado.
- Abra a MI04 e deixe a grade de contagem visível.
- Verifique se o SAP GUI Scripting está habilitado e se a política da organização permite automação por scripting.
- Confirme que `pywin32` foi instalado no mesmo Python usado para iniciar o aplicativo.

### A importação ou exportação do Excel não funciona

Instale `openpyxl` no mesmo ambiente Python:

```powershell
py -m pip install openpyxl
```

### O preenchimento para ou mostra um erro

Leia a mensagem na janela e no log da aba **Execução & Progresso**. Verifique a tela do SAP, resolva eventuais mensagens abertas e retome o processo. Sempre confira os dados antes de gravar o documento.

## Arquivo principal

- `app_inventario_sap.py` — interface, leitura da MI04, manipulação da planilha e automação do SAP GUI.
