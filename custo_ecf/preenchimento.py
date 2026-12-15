"""Editor de TODAS as entradas desbloqueadas, independente de Excel/Tk.

Preserva fórmulas de cálculo e os limites das tabelas do modelo. Alterações
ficam em memória até salvar, com backup, detecção de concorrência e troca atômica.
"""
from __future__ import annotations
from datetime import date, datetime
import csv
import hashlib
import io
import math
import os
from pathlib import Path
import re
import tempfile
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from .layout import ENT_DRE
from .moedas import configuracao,formatar_numero,monetaria,para_brl


def numero_brasileiro(texto):
    s = str(texto).strip().replace('\xa0',' ').strip()
    s = re.sub(r'^(?:BRL|USD|EUR|GBP|R\$|US\$|\$|€|£)\s*','',s,flags=re.IGNORECASE).replace(' ','')
    if s.startswith('(') and s.endswith(')'):
        s = '-'+s[1:-1]
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    elif re.fullmatch(r'-?\d{1,3}(\.\d{3})+', s):
        s = s.replace('.', '')
    try:
        valor = float(s)
    except ValueError as exc:
        raise ValueError('Informe um número, por exemplo 1.234,56.') from exc
    if not math.isfinite(valor):
        raise ValueError('O número precisa ser finito.')
    return valor


def assinatura(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


class Preenchimento:
    def __init__(self, arquivo):
        self.arquivo = Path(arquivo).expanduser().resolve()
        if not self.arquivo.is_file() or self.arquivo.suffix.lower() != '.xlsx':
            raise ValueError('Selecione uma planilha .xlsx existente.')
        self.assinatura = assinatura(self.arquivo)
        self.wb = load_workbook(self.arquivo)
        if 'Parametros' not in self.wb or 'Regime' not in self.wb.defined_names:
            self.wb.close()
            raise ValueError('Este arquivo não é uma planilha do Custo ECF.')
        self._indexar()

    def _indexar(self):
        self.nomes_celulas = {}
        for nome, dn in self.wb.defined_names.items():
            if dn.type == 'RANGE':
                try:
                    for sheet, faixa in dn.destinations:
                        if ':' not in faixa:
                            self.nomes_celulas[(sheet, faixa.replace('$', ''))] = nome
                except (ValueError, KeyError):
                    pass
        self.entradas = {}
        self.validacoes = {}
        if not hasattr(self,'alteracoes'):self.alteracoes=set()
        if not hasattr(self,'visual_alterado'):self.visual_alterado=False
        for ws in self.wb:
            cells = {c.coordinate for row in ws for c in row if not isinstance(c, MergedCell) and not c.protection.locked}
            if cells:
                self.entradas[ws.title] = cells
                por_celula = {}
                for dv in ws.data_validations.dataValidation:
                    for intervalo in dv.sqref.ranges:
                        for row in ws.iter_rows(min_row=intervalo.min_row, max_row=intervalo.max_row, min_col=intervalo.min_col, max_col=intervalo.max_col):
                            for c in row:
                                if c.coordinate in cells:
                                    por_celula.setdefault(c.coordinate, []).append(dv)
                self.validacoes[ws.title] = por_celula

    @property
    def pendente(self):
        return bool(self.alteracoes or self.visual_alterado)

    def celula(self, aba, endereco):
        endereco = endereco.upper().replace('$', '')
        if endereco not in self.entradas.get(aba, set()):
            raise ValueError('Esta célula é de cálculo ou não é uma entrada editável.')
        return self.wb[aba][endereco]

    def opcoes(self, aba, endereco):
        for dv in self.validacoes.get(aba, {}).get(endereco, []):
            if dv.type != 'list':
                continue
            formula = str(dv.formula1 or '').removeprefix('=')
            if formula.startswith('"') and formula.endswith('"'):
                return next(csv.reader([formula[1:-1]]))
            if formula in self.wb.defined_names:
                valores = []
                for sheet, faixa in self.wb.defined_names[formula].destinations:
                    for row in self.wb[sheet][faixa]:
                        for c in row:
                            if c.value is not None:
                                valores.append(str(c.value))
                return valores
        return []

    def tipo(self, aba, endereco):
        c = self.celula(aba, endereco)
        if self.opcoes(aba, endereco):
            return 'lista'
        if c.is_date or 'dd/mm' in c.number_format.lower():
            return 'data'
        if '%' in c.number_format:
            return 'percentual'
        if monetaria(c) or isinstance(c.value, (float, int)):
            return 'numero'
        return 'texto'

    def valor_exibido(self, aba, endereco):
        c = self.wb[aba][endereco]
        valor = c.value
        if valor is None:
            return ''
        if c.data_type == 'f':
            padrao = self.formula_padrao(aba, endereco)
            if padrao and valor == padrao:
                nome = padrao[1:]
                sheet, faixa = next(self.wb.defined_names[nome].destinations)
                v = self.wb[sheet][faixa].value or 0
                return f'Padrão ({float(v)*100:.2f}%)'.replace('.', ',')
            return 'Calculado'
        if isinstance(valor, (date, datetime)):
            return valor.strftime('%d/%m/%Y')
        if isinstance(valor, (int, float)):
            if '%' in c.number_format:
                return f'{valor*100:.4f}'.rstrip('0').rstrip('.').replace('.', ',')+'%'
            if monetaria(c):
                _,taxa=configuracao(self.wb)
                return formatar_numero(valor/taxa)
            if c.number_format=='0':return formatar_numero(valor,0,False)
            casas=6 if '0.000000' in c.number_format else 2
            return formatar_numero(valor,casas)
        return str(valor)

    def converter(self, aba, endereco, texto):
        self.celula(aba, endereco)
        s = str(texto).strip()
        tipo = self.tipo(aba, endereco)
        if not s:
            if self.nomes_celulas.get((aba, endereco)) in ('Ano', 'Cotas', 'Mes_Ajuste', 'Inicio', 'Fim','Cambio_BRL'):
                raise ValueError('Este parâmetro é obrigatório e não pode ficar vazio.')
            return None if tipo in ('texto', 'lista', 'data') or self._fisico(aba, endereco) else 0
        if s.startswith('='):
            raise ValueError('Digite apenas dados. Fórmulas de cálculo são mantidas pelo programa.')
        if tipo == 'lista':
            opcoes = self.opcoes(aba, endereco)
            opcao = next((o for o in opcoes if o.casefold() == s.casefold()), None)
            if opcao is None:
                raise ValueError('Escolha uma das opções: '+', '.join(opcoes))
            return opcao
        if tipo == 'data':
            for formato in ('%d/%m/%Y', '%Y-%m-%d'):
                try:
                    return datetime.strptime(s, formato).date()
                except ValueError:
                    pass
            raise ValueError('Informe a data como dd/mm/aaaa.')
        if tipo in ('numero', 'percentual'):
            if tipo == 'numero' and '%' in s:
                raise ValueError('Este campo é numérico, não percentual.')
            v = numero_brasileiro(s.removesuffix('%'))
            if tipo == 'percentual' and (s.endswith('%') or abs(v) > 1):
                v /= 100
            if monetaria(self.wb[aba][endereco]):
                _,taxa=configuracao(self.wb);v=para_brl(v,taxa)
            for dv in self.validacoes.get(aba, {}).get(endereco, []):
                if dv.type not in ('decimal', 'whole'):
                    continue
                try:
                    menor, maior = float(dv.formula1), float(dv.formula2)
                except (ValueError, TypeError):
                    continue
                if not menor <= v <= maior or (dv.type == 'whole' and v != int(v)):
                    raise ValueError('Valor fora do intervalo permitido: '+('0% a 100%.' if tipo == 'percentual' else f'{menor:g} a {maior:g}.'))
            nome = self.nomes_celulas.get((aba, endereco))
            limites = {'Ano': (1901,9997), 'Cotas': (1,3), 'Mes_Ajuste': (1,12)}
            if nome in limites:
                a, b = limites[nome]
                if not a <= v <= b or v != int(v):
                    raise ValueError(f'{nome}: informe um inteiro entre {a} e {b}.')
            if nome=='Cambio_BRL' and v<=0:raise ValueError('O câmbio deve ser maior que zero.')
            return v
        return s

    @staticmethod
    def _fisico(aba, endereco):
        if aba.startswith('Entradas_Reforma_'):
            from .reforma import entrada
            return coordinate_from_string(endereco)[1] in (entrada('CBS','debito_informado'),entrada('IBS','debito_informado'))
        if not aba.startswith('Entradas_Estoque_'):
            return False
        from .layout import entrada_estoque
        return coordinate_from_string(endereco)[1] in [entrada_estoque(s, 'fisico') for s in range(3)]

    def definir(self, aba, endereco, texto):
        c = self.celula(aba, endereco)
        # Manter um campo com fórmula padrão sem digitar não troca a fórmula.
        if str(texto) == self.valor_exibido(aba, endereco):
            return
        valor = self.converter(aba, endereco, texto)
        self._atribuir(aba, endereco, valor)

    def _atribuir(self, aba, endereco, valor):
        c = self.celula(aba, endereco)
        if c.value != valor:
            c.value = valor
            # Textos como +conta e @descrição nunca viram fórmulas.
            if isinstance(valor, str) and not valor.startswith('='):
                c.data_type = 's'
            self.alteracoes.add((aba, endereco))

    def formula_padrao(self, aba, endereco):
        if not aba.startswith('Entradas_DRE_'):
            return None
        col, row = coordinate_from_string(endereco)
        inicio = ENT_DRE['pct_produtos']
        if inicio <= row <= ENT_DRE['pct_servicos'] and 2 <= column_index_from_string(col) <= 13:
            nome = f'Pct_{aba[len("Entradas_DRE_"):]}_{row-inicio}'
            if nome in self.wb.defined_names:
                return '='+nome
        return None

    def usar_padrao(self, aba, endereco):
        formula = self.formula_padrao(aba, endereco)
        if not formula:
            raise ValueError('Selecione um percentual mensal de custo em Entradas_DRE.')
        self._atribuir(aba, endereco, formula)

    def colar(self, aba, endereco, texto):
        self.celula(aba, endereco)
        col, row = coordinate_from_string(endereco)
        coluna = column_index_from_string(col)
        from openpyxl.utils import get_column_letter
        plano = []
        for dr, valores in enumerate(csv.reader(io.StringIO(texto), delimiter='\t')):
            for dc, valor in enumerate(valores):
                destino = f'{get_column_letter(coluna+dc)}{row+dr}'
                try:
                    convertido = self.converter(aba, destino, valor)
                except ValueError as exc:
                    raise ValueError(f'{aba} / {destino}: {exc}') from exc
                plano.append((destino, convertido))
        # Só aplica se TODOS os valores forem válidos e as células editáveis.
        for destino, valor in plano:
            self._atribuir(aba, destino, valor)
        return len(plano)

    def escolher_moeda(self,codigo,taxa):
        from .moedas import parametros,relatorio
        parametros(self.wb,codigo,taxa)
        novo='Relatorio_Moeda' not in self.wb
        relatorio(self.wb)
        if novo:
            from .formatos import finalizar,polir
            from .moedas import valor_nome
            ws=self.wb['Relatorio_Moeda'];empresa=valor_nome(self.wb,'Empresa');ano=valor_nome(self.wb,'Ano')
            finalizar(ws,empresa,ano);polir(ws,empresa,ano)
        self.visual_alterado=True
        self._indexar()

    def preparar_reforma(self):
        if 'Reforma_Modo' in self.wb.defined_names:
            return
        from .abas.reforma_consumo import gerar
        from .config import Config
        from .moedas import valor_nome
        slugs=[s[len('Entradas_DRE_'):] for s in self.wb.sheetnames if s.startswith('Entradas_DRE_')]
        antes=set(self.wb.sheetnames)
        cfg=Config(ano=int(valor_nome(self.wb,'Ano')),empresa=valor_nome(self.wb,'Empresa'))
        gerar(self.wb,cfg,dict(slugs=slugs),integracao=False)
        from .formatos import finalizar,polir
        for nome in set(self.wb.sheetnames)-antes:
            finalizar(self.wb[nome],cfg.empresa,cfg.ano);polir(self.wb[nome],cfg.empresa,cfg.ano)
        self.visual_alterado=True
        self._indexar()

    def atualizar_visual(self):
        from .formatos import polir
        def valor(nome):
            sheet, addr = next(self.wb.defined_names[nome].destinations)
            return self.wb[sheet][addr].value
        for ws in self.wb:
            polir(ws, valor('Empresa'), int(valor('Ano')))
        self.visual_alterado = True

    def salvar(self):
        if not self.pendente:
            return None
        if assinatura(self.arquivo) != self.assinatura:
            raise RuntimeError('O arquivo foi alterado fora do editor. Salve uma cópia dos dados necessários e recarregue a planilha antes de continuar; não foi sobrescrito.')
        configuracao(self.wb)
        from .interface import backup
        copia = backup(self.arquivo)
        from .formatos import identidade
        def valor(nome):
            sheet, faixa = next(self.wb.defined_names[nome].destinations)
            return self.wb[sheet][faixa].value
        for ws in self.wb:
            identidade(ws, valor('Empresa'), int(valor('Ano')))
        self.wb.calculation.calcMode = 'auto'
        self.wb.calculation.fullCalcOnLoad = True
        self.wb.calculation.forceFullCalc = True
        self.wb.calculation.calcOnSave = True
        # Regime/CBS/IBS têm efeito imediato na visibilidade, sem editar Excel.
        from .cli import sincronizar
        with tempfile.TemporaryDirectory(dir=self.arquivo.parent, prefix='.preenchimento-') as temp:
            novo = Path(temp)/self.arquivo.name
            self.wb.save(novo)
            sincronizar(novo)
            if assinatura(self.arquivo) != self.assinatura:
                raise RuntimeError('O arquivo foi alterado fora do editor durante a gravação. Não foi sobrescrito; recarregue antes de continuar.')
            os.replace(novo, self.arquivo)
        self.assinatura = assinatura(self.arquivo)
        self.alteracoes.clear()
        self.visual_alterado = False
        return copia

    def fechar(self):
        self.wb.close()
