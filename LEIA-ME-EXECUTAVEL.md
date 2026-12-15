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

## Preencher todos os dados no aplicativo — versão 0.4.0

Não é preciso digitar nas células pelo Excel. Após gerar, o aplicativo abre automaticamente a aba **Preencher dados**. Para arquivo já existente, clique em **Carregar planilha** nessa aba.

1. Escolha o **Grupo de dados**: `Parametros`, entradas DRE/estoque de cada estabelecimento, `Lancamentos_LALUR`, `Transferencias`, `Rateio_Matriz`, `Recolhimento` ou os outros controles da Parte B.
2. A grade apresenta **todas as entradas desbloqueadas do modelo**, inclusive feriados, CNPJs/UF, percentuais, créditos, inventário físico, retenções, pagamentos e Selic. Cabeçalhos e totais são somente leitura. Linhas verdes contêm entradas; linhas amarelas têm alterações da sessão ainda não salvas.
3. Clique na célula, preencha o campo abaixo e clique em **Aplicar valor** ou pressione Enter. Campos com opções mostram uma lista suspensa. É possível filtrar rótulos para encontrar uma linha.
4. Informe valores como `1.234,56`, datas como `31/01/2026` e percentuais como `60%`. O aplicativo também aceita `0,60` como 60%; para frações de percentual, use explicitamente `%` (por exemplo `0,60%`). Não digite fórmulas.
5. Para voltar ao percentual de custo cadastrado para o estabelecimento, selecione o percentual mensal e use **Usar padrão de custo**.
6. Para preencher vários meses/linhas de uma vez, copie uma tabela de valores separados por tabulações e use **Colar tabela**, a partir da primeira célula de entrada. A colagem é rejeitada por inteiro se houver valor inválido ou destino protegido; não altera parcialmente a grade.
7. Clique em **Salvar preenchimento**. Os dados de todos os grupos são gravados juntos, com backup, preservando cálculos, gráficos e proteções. A mudança de regime e a opção CBS/IBS sincronizam a visibilidade das abas automaticamente ao salvar.
8. Em **Conferir e operar**, use **Recalcular e salvar** e **Validar** para conferir os resultados. Microsoft Excel é prioritário no Windows; preencher e salvar não exigem aplicativo de planilha instalado.

Se o arquivo for modificado por outro programa enquanto o editor está aberto, o aplicativo **não sobrescreve** essa alteração: informa o conflito para recarregar. Não edite a mesma planilha simultaneamente no Excel e no aplicativo. O fechamento e a troca de arquivo avisam sobre dados não salvos.

### Apresentação renovada

Novas planilhas têm títulos e identificação da empresa, cores por tipo de aba, cabeçalhos consistentes, totais destacados, gráficos com paleta coordenada, semáforo de conferências, formatos corretos para percentuais/contagens/ano e impressão configurada, sem linhas de grade na tela. O verde de entrada continua sendo `#C6E0B4`.

Para aplicar esse visual a uma planilha anterior, carregue-a no editor e clique em **Atualizar apresentação**. O aplicativo pede confirmação, cria backup e preserva dados e fórmulas. Esta opção também salva preenchimentos pendentes.

Os limites continuam os do modelo: até 10 estabelecimentos definidos na criação, 200 registros por tabela de transferências/LALUR e as linhas reservadas de feriados/outros controles. Não há inserção de estabelecimentos novos em um arquivo já criado: gere o modelo com a lista completa no início. Renomear um estabelecimento no cadastro não renomeia os sufixos técnicos das abas; confira as origens/destinos das transferências já registradas se mudar um nome.

## Versão 0.5 — milhares, moeda e preparação da reforma

- Números no editor: `1.234.567,89`. Percentuais e datas continuam próprios;
  selecionar/sair sem alterar preserva o valor original, sem arredondamento destrutivo.
- Escolha BRL, USD, EUR ou GBP ao gerar ou em **Moeda e câmbio** no editor.
  Informe quantos reais equivalem a uma unidade. Sem cotação online.
  Os campos monetários do editor são equivalentes nessa moeda; **inclusive saldos e
  limites monetários em Parâmetros**. Datas, ano, percentuais e câmbio não são convertidos.
  Valores gravados, escrituração, limites e cálculo fiscal continuam em BRL.
  A aba `Relatorio_Moeda` é uma DRE equivalente separada; não renomeia reais como dólares.
  Trocar o câmbio não altera valores-base já armazenados. Salve para persistir a escolha.
- Janela com grade expansível, formulários roláveis, barras de botões que quebram linha
  e relatório recolhível. Use rolagem horizontal para todos os meses da grade.
- Novos modelos incluem `Entradas_Reforma_*` e `Reforma_Consumo_*`: bases/alíquotas
  efetivas informadas, débito opcional, créditos, estornos, saldo credor, pagamentos e IS.
  Vazio no débito calcula base × alíquota; zero explícito prevalece. Créditos dependem
  de elegibilidade e documentação; não há direito automático ou alíquota universal.
- Padrão **Informativo**: não muda DRE/estoque/impostos. Para integrar deduções da
  receita e créditos de estoque, selecione **Integrar valores informados** e confirme
  revisão do contador em Parâmetros. Entradas originais precisam estar brutas desses
  valores: não repita crédito/dedução já registrado. Conferir rateio e competência.
- **Preparar reforma** em arquivo antigo acrescenta apenas controle informativo;
  preserva fórmulas antigas e não habilita integração. Gere modelo novo para integrá-la.
- Referência: teste em 2026; CBS/PIS-Cofins e IS a partir de 2027, exceções de IPI;
  transição ICMS/ISS 2029–2032, modelo integral em 2033. O cronograma não aplica
  reduções automaticamente nem apaga créditos legados. Não substitui documentos fiscais,
  apuração assistida, split payment, obrigações acessórias ou revisão tributária.
  Fonte: Receita Federal, “Entenda a Reforma Tributária do Consumo”, consulta 15/12/2026:
  https://www.gov.br/receitafederal/pt-br/acesso-a-informacao/acoes-e-programas/programas-e-atividades/reforma-tributaria-do-consumo/entenda
