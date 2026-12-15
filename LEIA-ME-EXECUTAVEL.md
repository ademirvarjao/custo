# Custo ECF — aplicativo com interface gráfica

## Como abrir no Windows (sem PowerShell)

1. Baixe **custo-ecf-windows-x64.zip** desta versão e use **Extrair tudo**.
2. Dê **duplo clique em `custo-ecf.exe`**. Uma janela será aberta e permanecerá na tela.
3. Na aba **Criar planilha**, informe empresa, CNPJ, ano, estabelecimentos e regime. Escolha onde salvar e clique em **Gerar planilha Excel**.
4. Para testar sem dados reais, marque **Preencher dados fictícios de EXEMPLO** antes de gerar.
5. Na aba **Trabalhar com uma planilha**, selecione o arquivo e use os botões **Abrir planilha**, **Validar**, **Recalcular e salvar**, **Sincronizar regime** ou **Limpar entradas**.

**Não precisa instalar Python, digitar comandos nem abrir PowerShell.** O aplicativo já inclui Python, Tk e openpyxl. O arquivo `custo-ecf-cli.exe` é uma ferramenta opcional de console para automações; para uso normal, abra **custo-ecf.exe**.

Pode colocar o executável **dentro da pasta do projeto ou em uma pasta separada**. Ele não depende dos arquivos `.py` próximos nem do diretório atual. A pasta padrão para as planilhas fica em `Documentos\Custo ECF` (ou na pasta pessoal se Documentos não existir). Você também pode escolher outra pasta com permissão de gravação. Não é necessário executar como administrador. Não abra diretamente de dentro do ZIP.

## Uso e proteção dos arquivos

- **Gerar:** cria uma planilha em branco ou com EXEMPLO. Se o arquivo já existir, pede confirmação e faz backup antes de substituir.
- **Abrir planilha:** abre o arquivo no aplicativo padrão de planilhas do Windows.
- **Validar:** recalcula uma cópia temporária e mostra o relatório na janela; não modifica o original.
- **Recalcular e salvar:** grava os resultados calculados na planilha original, depois de criar um backup.
- **Sincronizar regime:** após mudar Regime em Parametros da planilha, ajusta a visibilidade das abas, preservando as entradas. Cria backup.
- **Limpar entradas:** pede confirmação e cria backup antes de apagar apenas as faixas de entrada; preserva parâmetros e cadastros.

Feche o arquivo no Excel antes das operações que alteram a planilha. Backups ficam ao lado do arquivo, com nome `.backup-data-hora.xlsx`. Erros e resultados são exibidos na janela; o programa não deve desaparecer por erro de preenchimento ou arquivo indisponível. O registro técnico fica em `%LOCALAPPDATA%\CustoECF\logs\aplicativo.log`.

Durante um trabalho, os botões ficam desabilitados e o indicador de andamento permanece ativo. Aguarde terminar para fechar o aplicativo.

## Microsoft Excel como aplicativo principal

**Gerar, limpar e sincronizar não exigem Excel ou LibreOffice instalados.** Para **validar** ou **recalcular**, é necessário um aplicativo de cálculo:

- Padrão **Automático (Excel prioritário)**: usa Microsoft Excel desktop 2016+ instalado e ativado no Windows; se não estiver registrado, tenta LibreOffice.
- **Microsoft Excel**: exige o Excel desktop. Excel Online não fornece a automação necessária.
- **LibreOffice**: alternativa explícita, mesmo que o Excel esteja instalado.

O programa automatiza o aplicativo escolhido sem pedir digitação de comandos. Nenhuma licença do Excel ou instalação do LibreOffice está incluída. Falhas de ativação/permissão são mostradas na janela; a execução não troca silenciosamente de aplicativo após falha do Excel. Os arquivos XLSX podem ser abertos normalmente no Excel para preenchimento e recálculo.

## Linux

Use o pacote `custo-ecf-linux-x64.zip` em Linux x86-64 com glibc 2.35+ e sessão gráfica. Execute `custo-ecf` sem argumentos para abrir a interface. Dependendo do extrator, pode ser necessário marcar o arquivo como executável. Não é necessário instalar Python. LibreOffice é o motor de recálculo alternativo no Linux.

## Testes e segurança

O workflow compila os programas nos sistemas de destino. Antes de publicar, testa:

- abertura **sem argumentos**, janela visível e permanência aberta;
- executável na **raiz do projeto** e em uma **pasta isolada**;
- geração por botão, caminho com espaços/acentos, validação e recálculo real com LibreOffice;
- sincronização, limpeza, backups e erros de entrada sem encerrar a janela;
- comandos da CLI opcional.

**Excel licenciado não está disponível nos runners públicos:** sua automação tem testes de contrato/mocks e teste nativo opt-in em máquina licenciada. Testes com LibreOffice não certificam Excel.

Os executáveis não têm assinatura digital de editor. Confira origem e SHA-256; o Windows pode mostrar aviso do SmartScreen. Não desative o antivírus. A aprovação de testes não certifica conformidade fiscal: consulte as premissas no README e na aba Instrucoes e peça revisão ao contador.
