# Custo mensal e apoio à ECF — Python 3.11+

Gera `.xlsx` sem macro, em português, com entradas por estabelecimento, custo por margem, estoque, DRE consolidada e apuração centralizada de IRPJ/CSLL. **Ferramenta de apoio gerencial: não substitui escrituração, inventário, revisão fiscal nem gera o arquivo digital da ECF.**

## Aplicativo Windows por duplo clique — versão 0.4.0

Baixe o ZIP da versão mais recente em **Releases**, extraia e abra **`custo-ecf.exe` com duplo clique**. Agora há interface gráfica: não é necessário PowerShell nem digitar código. A versão anterior era apenas CLI e encerrava sem argumentos; esse comportamento foi corrigido no lançador do aplicativo.

A janela permite gerar planilhas, escolher arquivos, abrir no Excel, validar, recalcular, sincronizar regime e limpar entradas. Erros aparecem em diálogo e no relatório, com log técnico. Operações que modificam planilhas existentes criam backup automático; limpeza e substituição exigem confirmação. O recálculo roda em segundo plano, sem travar a janela.

O executável inclui Python, Tk e dependências, não depende de arquivos do projeto nem da pasta atual e pode ficar na própria pasta do programa. Por padrão, grava planilhas na pasta pessoal/Documentos, não ao lado do EXE. Existe também **`custo-ecf-cli.exe`**, opcional, para automações; os comandos abaixo são destinados a essa CLI ou a `python -m custo_ecf`, não são necessários para uso gráfico.

Para executar a interface a partir do código: instale o projeto e use `custo-ecf-gui` (o Python local precisa de Tk). Veja [LEIA-ME-EXECUTAVEL.md](LEIA-ME-EXECUTAVEL.md).

### Preenchimento completo pelo executável

Na aba **Preencher dados**, a grade oferece todas as células de entrada desbloqueadas do arquivo, organizadas por grupo/estabelecimento. Não é preciso alimentar a planilha no Excel. Inclui parâmetros e cadastros, dados mensais, créditos e inventários, lançamentos fiscais, transferências, rateio, retenções/pagamentos, feriados, Selic e controles livres da Parte B.

Clique em uma célula, informe o valor e use **Aplicar valor**/Enter; depois **Salvar preenchimento**. Há listas suspensas, validação de tipos/intervalos, colagem tabulada atômica, percentuais padrão, backups e detecção de alterações externas. Cálculos e rótulos não podem ser sobrescritos. Mudanças de regime são sincronizadas ao salvar. Fechamento/troca de arquivo avisa sobre dados não salvos. Os limites de linhas e estabelecimentos do modelo permanecem os documentados abaixo.

**Atualizar apresentação** aplica o novo visual a arquivos anteriores sem zerar entradas, mediante confirmação e backup. As novas planilhas já saem com identidade visual profissional, títulos/empresa, abas por cor, totais destacados, semáforos, gráficos coordenados e formatos semânticos (ano/contagens sem `R$`). As coordenadas e fórmulas do modelo são preservadas.

`preenchimento.py` implementa a edição sem dependência de Tk/Excel; `editor.py` fornece a grade na interface. Testes verificam cobertura de todas as entradas, tipos, proteção, preservação de fórmulas, colagem sem alterações parciais, inventário em branco versus zero, conflitos e backups. O autoteste do binário preenche dados por controles reais e confere-os com o motor Python após recálculo com LibreOffice.

## Microsoft Excel como aplicativo principal

A planilha `.xlsx` usa fórmulas compatíveis com **Microsoft Excel 2016+ desktop**, inclusive Microsoft 365, sem macros. O arquivo é gravado com cálculo automático, recálculo completo ao abrir e cálculo ao salvar. Não exige fórmulas traduzidas: o Excel apresenta as funções conforme o idioma instalado.

No **Windows**, o modo padrão `--motor auto` prioriza o **Excel desktop instalado e ativado**, via automação COM em uma instância própria. Quando o Excel não está registrado, usa LibreOffice se disponível. Falhas de abertura/ativação do Excel são informadas sem troca silenciosa de aplicativo. Excel Online, visualizadores e Excel para macOS não oferecem essa integração COM; os arquivos continuam podendo ser abertos neles, mas a automação principal exige Windows desktop.

```powershell
custo-ecf-cli.exe criar --ano 2026 --empresa "Minha empresa" --cnpj "00.000.000/0000-00" --saida custo.xlsx --recalcular --motor excel
custo-ecf-cli.exe validar custo.xlsx --motor excel
custo-ecf-cli.exe recalcular custo.xlsx --motor excel
```

- `criar --recalcular`: gera e salva também os resultados calculados, usando o motor escolhido.
- `validar`: recalcula uma **cópia temporária**, compara com o motor Python e não modifica o original.
- `recalcular`: atualiza os resultados em cache do **arquivo original**, substituindo-o apenas depois do sucesso. Feche a planilha no Excel antes desse comando e mantenha uma cópia de segurança.
- `--motor libreoffice`: força a alternativa, mesmo com Excel instalado.
- `criar` sem `--recalcular`, `limpar` e `sincronizar` não precisam de aplicativos de planilha instalados. Limpar/sincronizar invalidam caches; recalcule depois.

A integração usa Windows PowerShell, já incluído no Windows, sem pywin32 nem alteração da política de execução. Macros, eventos e atualização de links são desativados na cópia temporária. A instância criada é encerrada ao terminar; o programa não se anexa às planilhas abertas do usuário. Não é indicada automação do Excel em servidor sem sessão de usuário.

**Cobertura de testes:** seleção automática, prioridade, erros e contrato da automação Excel são testados com mocks; testes nativos Excel são opt-in em máquina Windows com licença (`$env:CUSTO_ECF_TESTAR_EXCEL="1"; python -m pytest tests/test_recalculo.py -v`). Os runners públicos do GitHub não têm Excel licenciado: a aprovação de CI com LibreOffice não certifica execução no Microsoft Excel.

## Instalação e comandos

```sh
python -m venv .venv
# Linux/macOS
. .venv/bin/activate
# Windows: .venv\Scripts\activate
pip install -r requirements.txt -e .

python -m custo_ecf criar --ano 2026 --empresa "Nome" \
  --cnpj 00.000.000/0000-00 --estabelecimentos matriz --saida branco.xlsx
python -m custo_ecf criar --ano 2026 --empresa "EXEMPLO FICTÍCIO" \
  --cnpj 00.000.000/0000-00 --estabelecimentos matriz,filial1,filial2 \
  --saida exemplo.xlsx --exemplo
python -m custo_ecf limpar exemplo.xlsx
python -m custo_ecf validar branco.xlsx
```

Também há o executável `custo-ecf` após instalação. Para gerar no regime anual, acrescente `--regime "Anual com estimativa mensal"`.

**Faça uma cópia antes de limpar.** `limpar` sobrescreve somente faixas nomeadas `Entrada_*`: números voltam a zero, tabelas livres e inventários físicos voltam a vazio. Não altera parâmetros, cadastros, estoques iniciais, feriados, fórmulas de cálculo, estilos ou gráficos. Percentuais mensais nas entradas são zerados, inclusive os que inicialmente referenciavam o padrão cadastrado.

## Como preencher mês a mês

1. No aplicativo, abra **Preencher dados**, escolha o grupo **Parametros** e revise empresa, ano, CNPJs/UF, período de atividade, estoques iniciais por CNPJ, percentuais padrão, prejuízo fiscal e base negativa separados, retenções iniciais, alíquotas, feriados e regime. Os CNPJs das filiais ficam vazios para preenchimento; não são inventados.
2. No editor, escolha o grupo `Entradas_DRE_*` de cada estabelecimento e digite receitas, cancelamentos, impostos, percentuais e demais custos. Use `60%`, não `60`. Informe despesas e receitas financeiras separadamente. Retenções e pagamentos efetivos ficam nas linhas 32–36. Não digite totais nas abas de cálculo.
3. No editor, preencha `Entradas_Estoque_*` por CNPJ e por segmento. Créditos tributários reduzem o estoque neste modelo: confirme o tratamento contábil aplicável. Ajuste de inventário admite sinal. **Inventário físico vazio não é inventário zero.**
4. Havendo filiais, registre cada transferência **uma única vez**, a custo contábil e sem margem, em `Transferencias`; não a repita como receita/compra nas entradas. O modelo registra e elimina receita/custo internos e conserva a movimentação de estoque. ICMS destacado é informativo: conferir créditos efetivos separadamente.
5. `Rateio_Matriz` redistribui somente despesas administrativas **já lançadas** na matriz. Receita/custo para rateio usam valores gerenciais do estabelecimento, antes das eliminações. A soma do resultado não muda.
6. Registre adições/exclusões na Parte A, com data, tributo e tipo. Confira conciliação, verificações e DRE consolidada antes da apuração. O piso de custo, divergências e retenções excedentes exigem revisão; o saldo de retenção excedente não é perdido.
7. No anual, informe estimativas **efetivamente pagas**, não apenas calculadas. Suspensão usa pagamentos anteriores e retenções acumuladas; ajuste anual usa pagamentos do ano e Selic informada.
8. Clique em **Salvar preenchimento** e confira os resultados em **Conferir e operar**. Recalcule e salve preferencialmente no Microsoft Excel, ou use LibreOffice como alternativa. Execute `validar` para comparar com o motor Python.

## Troca de regime sem macro

Altere `Regime` em Parametros, salve e rode:

```sh
python -m custo_ecf sincronizar arquivo.xlsx
```

Isso sincroniza a visibilidade das abas de apuração, recolhimento, opção de cotas e campos informativos CBS/IBS. **Entradas não são apagadas.** Sem macro, o Excel não pode ocultar abas automaticamente ao editar uma célula. Alternativamente, reexiba a aba mensal manualmente: todas as fórmulas de tributos são condicionadas ao regime. No anual, a apuração trimestral fica zerada; no trimestral, a estimativa e ajuste anual ficam zerados. A DRE consolidada é a fonte única dos tributos centrais.

## Validação e testes

No Windows, instale e ative **Microsoft Excel desktop 2016+** para o motor principal. Como alternativa, instale **LibreOffice Calc**, detectado no PATH ou nas instalações padrão.

```sh
python -m pytest -v
python -m custo_ecf validar entregas/custo_ecf_2026_branco.xlsx
python -m custo_ecf validar entregas/custo_ecf_2026_exemplo.xlsx
```

`validar` cria cópia temporária, usa Excel desktop em instância própria (prioritário no Windows) ou perfil isolado do LibreOffice headless, lê caches recalculados, procura erros de fórmula em **todas** as abas e compara custo, saldo de estoque, transferências, resultado consolidado, tributos trimestrais, estimativas, suspensão, ajuste anual e Parte B com `motor.py`. Tolerância monetária: R$ 0,01. Imprime a lista de Verificacoes. Não modifica o original. Código de saída: **0** aprovado, **1** divergências/pendências, **2** falha de execução ou aplicativo de recálculo indisponível. A verificação não prova conformidade fiscal nem compara todas as células acessórias de gráficos/estilos.

A geração via openpyxl **não calcula fórmulas nem grava caches calculados**. Os arquivos entregues precisam ser abertos/recalculados em um aplicativo compatível antes de leitores `data_only` mostrarem resultados. Neste ambiente o LibreOffice não estava instalado; testes de integração foram explicitamente pulados, não aprovados. Consulte `entregas/resultado_testes.txt`. O workflow `.github/workflows/testes.yml` instala LibreOffice no Ubuntu. As execuções anteriores passaram no GitHub com LibreOffice; isso não comprova execução no Excel desktop.

## Organização

- `preenchimento.py`, `editor.py`: edição de todas as entradas pelo aplicativo, validações, colagem, backups e concorrência.
- `interface.py`, `teste_interface.py`: interface gráfica e autoteste do binário por widgets reais.
- `config.py`: dataclasses dos parâmetros e estabelecimentos.
- `layout.py`: coordenadas centrais de meses, segmentos, custo, estoque, DRE e apuração.
- `abas/`: módulo por aba e funções comuns de fórmulas e nomes definidos.
- `motor.py`: funções puras, sem dependência de Excel.
- `formatos.py`: estilos, proteção sem senha e validações com mensagem em português.
- `projeto.py`: montagem, ordem de abas e centralização de constantes numéricas em Parametros.
- `cli.py`, `recalculo.py`, `validacao.py`: comandos, integração prioritária com Excel desktop, alternativa LibreOffice e comparação independente.
- `tests/`: testes unitários, estruturais e integração condicional com LibreOffice.

## Limites e premissas a revisar

- Até **10 estabelecimentos** e **200 lançamentos** por tabela. Nomes normalizados para sufixos de até 12 caracteres; colisões são rejeitadas. Não renomeie abas nem expanda tabelas sem revisar faixas nomeadas.
- Custo por margem é estimativa; a aceitação fiscal precisa de confirmação. Serviços usam estoque de consumo. Demais custos não baixam estoque.
- Incentivo padrão compõe receita bruta. Rateio informado é por pesos normalizados; denominador zero gera zero e pendência se houver valor não rateado. Incentivo fora da receita bruta é mostrado em outras receitas.
- Compensação limitada ao saldo disponível e a 30% do lucro positivo. IRPJ e CSLL mantêm controles próprios. Incentivo dedutível é limitado ao percentual parametrizado do IRPJ normal; confirmar benefício efetivamente aplicável.
- Meses do adicional contam meses-calendário abrangidos pela atividade. Entradas fora do período de atividade não são automaticamente excluídas: não as lance. Confirmar regra de início/encerramento em mês incompleto.
- Presunções padrão não são universais: 8%/12% para produtos e mercadorias e 32%/32% para serviços. Confirmar atividade, base da receita, suspensão/redução e adicional na estimativa.
- Confirmar DARF, limites de parcelamento e juros. Selic das cotas deve ser a taxa total aplicável informada, incluindo acréscimos legais. Não há consulta automática a feriados ou Selic. Códigos de estimativa também exigem confirmação.
- Transferências são a custo e sem lucro interno; outros tratamentos exigem adaptação. Inventário, PIS, Cofins, ICMS e IPI são controles gerenciais por CNPJ, não escrituração fiscal completa nem conciliação de declarações.
- CBS/IBS: campos opcionais **informativos**, desligados por padrão, sem cálculo automático de tributos/creditamento. Confirmar transição em 2026.
- A proteção sem senha evita edição acidental; não é medida de segurança. O arquivo é editável e deve ser revisado pelo contador antes de qualquer recolhimento.

## Executáveis para Windows e Linux

Os executáveis são publicados nos **Releases** do GitHub pelo workflow `Publicar executáveis`, somente depois de compilar e testar os binários nos dois sistemas, incluindo recálculo com LibreOffice. Não precisam de Python instalado. Veja [LEIA-ME-EXECUTAVEL.md](LEIA-ME-EXECUTAVEL.md) para download, comandos e dependência externa do comando `validar`.

Compilação local (no sistema operacional de destino):

```sh
pip install -r requirements.txt -e . pyinstaller==6.19.0
python -m PyInstaller --noconfirm --clean --onefile --windowed --name custo-ecf --collect-submodules custo_ecf executavel.py
python -m PyInstaller --noconfirm --clean --onefile --name custo-ecf-cli --collect-submodules custo_ecf executavel_cli.py
python scripts/testar_interface.py dist/custo-ecf.exe --com-libreoffice
python scripts/testar_executavel.py dist/custo-ecf-cli.exe --com-libreoffice
# Linux: omita --windowed e a extensão .exe; teste de GUI exige display/Xvfb.
```
