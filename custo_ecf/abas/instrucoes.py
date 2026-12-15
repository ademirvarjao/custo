from .comum import nova
PREMISSAS=[
'Aceitação fiscal do custo por margem: estimativa gerencial, não substitui inventário e comprovação do custo realizado. Confirmar com o contador.',
'Confirmar natureza do incentivo (custeio ou investimento), tributação, integração à receita bruta e dedutibilidade. Padrão: receita bruta, rateio proporcional à receita de cada segmento.',
'Confirmar adicional em período inferior a três meses. Meses contam os meses-calendário abrangidos pelo início/encerramento, inclusive mês incompleto.',
'Confirmar códigos DARF, cotas, juros e vencimentos. Feriados precisam incluir os aplicáveis ao domicílio fiscal. Selic das cotas é taxa total informada pelo usuário, inclusive acréscimos legais.',
'Confirmar presunções por atividade (produtos/mercadorias: 8% IRPJ e 12% CSLL; serviços: 32% para ambos), base da receita e receitas integrais.',
'Confirmar regras de suspensão/redução, compensação e adicional na estimativa. Informar pagamentos efetivos; a estimativa calculada não prova recolhimento.',
'Confirmar tratamento fiscal das transferências. Premissa: transferência a custo contábil, sem margem interna; não digitar de novo como venda/compra nas entradas. A tabela única gera saída e entrada e registros internos eliminados na consolidação.',
'ICMS destacado nas transferências é informativo. Créditos/débitos fiscais efetivos devem ser conferidos e lançados no CNPJ competente; não há apropriação automática.',
'CBS e IBS em 2026: campos opcionais informativos, desligados por padrão; sem impacto automático na receita, custo ou crédito. Confirmar tratamento e transição com o contador.',
'IRPJ e CSLL centralizados na pessoa jurídica. DRE gerencial das filiais não distribui tributos centrais; consultar DRE_Consolidado para lucro líquido fiscal.',
'Rateio central redistribui despesas já incluídas na matriz, sem criar nova despesa. Critérios com denominador zero resultam em rateio zero; total informado deve ser conciliado.',
'Inventário físico em branco não significa zero. Diferença = calculado menos físico; somada ao custo realizado na conciliação. Nenhum ajuste automático de estoque é feito.',
'Prejuízo fiscal e base negativa são separados. Compensação mínima entre saldo e limite sobre lucro positivo. Incentivo dedutível limitado ao IRPJ normal, sem adicional; confirmar limite aplicável.',
'Sem macros, a alteração de regime não oculta/reexibe abas automaticamente. Use sincronizar arquivo.xlsx após mudar Regime ou reexiba a aba mensal no Excel; entradas são preservadas. Fórmulas são condicionadas ao Regime.',
'Apuração anual: Parte B movimenta no encerramento. Ajuste anual usa pagamentos efetivos e Selic informada. Receita fora do período de atividade deve ser removida das entradas.',
'Tabelas reservam 200 linhas. Não inserir linhas além da capacidade sem ampliar as faixas nomeadas e validações. Cada arquivo contém um ano-base; não troque o ano com dados já preenchidos.'
]
def gerar(wb,cfg,ctx):
    ws=nova(wb,'Instrucoes','CUSTO E APOIO À ECF — '+('EXEMPLO FICTÍCIO' if ctx['exemplo'] else 'PLANILHA EM BRANCO'),'livre')
    ws['A3']='Resumo das verificações';ws['B3']='=Resumo_Verificacoes'
    textos=['Finalidade: apoio gerencial ao custo mensal e à apuração IRPJ/CSLL; revisão de profissional contábil obrigatória.',
'1. No executável, use Preencher dados > Parametros para empresa, CNPJs, UF, datas, estoques iniciais, percentuais e saldos fiscais. Não é necessário digitar no Excel.',
'2. No editor do aplicativo, preencha Entradas_DRE e Entradas_Estoque de cada estabelecimento; use Aplicar valor e Salvar preenchimento. Valores: 1.234,56; percentual: 60%; datas: dd/mm/aaaa.',
'3. Registre transferências apenas em Transferencias e ajustes fiscais em Lancamentos_LALUR. Entradas não são fatos fiscais automaticamente dedutíveis.',
'4. Salve o preenchimento no aplicativo. Em Conferir e operar, recalcule e valide. Concilie inventário físico, revise Verificacoes, DRE_Consolidado e apuração do regime escolhido. Informe retenções, incentivos e pagamentos efetivos nas linhas 32–38 de Entradas_DRE.',
'5. Recalcule no Excel ou LibreOffice. O openpyxl grava fórmulas, não calcula resultados. validar prioriza Microsoft Excel desktop no Windows; LibreOffice é alternativa. Use --motor excel para exigir o Excel.',
'Legenda: verde #C6E0B4 = entrada desbloqueada; branco = cálculo protegido; azul-escuro = título; vermelho = negativo.',
'Limpar: apaga somente faixas nomeadas Entrada_*. Parâmetros e cadastros não são apagados. Inventários opcionais voltam a ficar em branco.',
'Premissas e itens a confirmar com o contador:']+PREMISSAS
    for r,t in enumerate(textos,6):ws.cell(r,1,t);ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=10);ws.row_dimensions[r].height=48
