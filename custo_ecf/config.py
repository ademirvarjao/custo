from dataclasses import dataclass, field
from datetime import date

@dataclass
class Estabelecimento:
    nome: str = 'matriz'
    cnpj: str = '00.000.000/0000-00'
    uf: str = 'RJ'
    tipo: str = 'Matriz'

@dataclass
class Config:
    ano: int = 2026
    empresa: str = 'Empresa'
    cnpj: str = '00.000.000/0000-00'
    estabelecimentos: list[Estabelecimento] = field(default_factory=lambda: [Estabelecimento()])
    regime: str = 'Trimestral'
    moeda: str = 'BRL'
    cambio_brl: float = 1
    irpj: float = .15
    adicional: float = .10
    limite_mensal: float = 20000
    csll: float = .09
    limite_compensacao: float = .30
    tolerancia: float = .01
    @property
    def inicio(self): return date(self.ano, 1, 1)
    @property
    def fim(self): return date(self.ano, 12, 31)
