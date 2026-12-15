"""Recálculo nativo: Microsoft Excel desktop prioritário; LibreOffice alternativo.

Excel é automatizado por COM em processo PowerShell isolado, sem pywin32.
Não usa instâncias abertas pelo usuário nem habilita macros ou links externos.
"""
import base64
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

MOTORES = ('auto', 'excel', 'libreoffice')

def _sem_console():
    return getattr(subprocess, 'CREATE_NO_WINDOW', 0) if sys.platform == 'win32' else 0
def localizar_libreoffice():
    """Procura no PATH, em override explícito e nas instalações padrão."""
    override=os.environ.get('CUSTO_ECF_LIBREOFFICE')
    if override:
        candidato=shutil.which(override) or (override if Path(override).is_file() else None)
        if not candidato:raise RuntimeError('CUSTO_ECF_LIBREOFFICE aponta para um executável inexistente.')
        return candidato
    exe=shutil.which('libreoffice') or shutil.which('soffice')
    if exe:return exe
    candidatos=[]
    if os.name=='nt':
        for variavel in ('ProgramFiles','ProgramW6432','ProgramFiles(x86)'):
            base=os.environ.get(variavel)
            if base:
                candidatos.extend(Path(base)/'LibreOffice'/'program'/n for n in ('soffice.com','soffice.exe'))
    candidatos.append(Path('/Applications/LibreOffice.app/Contents/MacOS/soffice'))
    return next((str(p) for p in candidatos if p.is_file()),None)


def excel_disponivel():
    """Detecta o registro COM sem abrir o Excel ou anexar a uma sessão existente."""
    if sys.platform != 'win32':
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Excel.Application\CLSID') as chave:
            return bool(winreg.QueryValue(chave, None))
    except (OSError, ImportError):
        return False


def selecionar_motor(motor='auto'):
    if motor not in MOTORES:
        raise ValueError('Motor inválido. Use auto, excel ou libreoffice.')
    if motor == 'excel':
        if not excel_disponivel():
            raise RuntimeError('Microsoft Excel desktop não encontrado. Instale e ative o Excel 2016+ no Windows. Excel Online e o visualizador não oferecem automação COM. Alternativa: --motor libreoffice.')
        return 'excel'
    if motor == 'auto' and excel_disponivel():
        return 'excel'
    if localizar_libreoffice():
        return 'libreoffice'
    raise RuntimeError('Nenhum aplicativo de recálculo disponível. Principal: Microsoft Excel desktop 2016+ no Windows; alternativa: LibreOffice Calc no PATH ou CUSTO_ECF_LIBREOFFICE. Validação NÃO executada.')


# Caminhos não são interpolados no script: entram como variáveis de ambiente.
# Não é necessário mudar a política de execução do computador.
EXCEL_SCRIPT = r'''
$ErrorActionPreference = 'Stop'
$excel = $null
$livro = $null
$codigo = 0
try {
    $excel = New-Object -ComObject Excel.Application
    Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class ExcelWindow { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId); }'
    [uint32]$excelProcess = 0
    $null = [ExcelWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelProcess)
    if ($excelProcess -gt 0) {
        [System.IO.File]::WriteAllText($env:CUSTO_ECF_EXCEL_PID, [string]$excelProcess)
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $livro = $excel.Workbooks.Open($env:CUSTO_ECF_EXCEL_ARQUIVO, 0, $false)
    if ($livro.ReadOnly) { throw 'A cópia temporária foi aberta como somente leitura.' }
    $excel.Calculation = -4105
    $livro.ForceFullCalculation = $true
    $excel.CalculateFullRebuild()
    $livro.Save()
} catch {
    [Console]::Error.WriteLine('Falha no Microsoft Excel: ' + $_.Exception.Message)
    $codigo = 1
} finally {
    if ($null -ne $livro) {
        try { $livro.Close($false) } catch {}
        $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($livro)
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
exit $codigo
'''


def _powershell():
    raiz = os.environ.get('SystemRoot', r'C:\Windows')
    exe = Path(raiz)/'System32'/'WindowsPowerShell'/'v1.0'/'powershell.exe'
    encontrado = str(exe) if exe.is_file() else shutil.which('powershell.exe')
    if not encontrado:
        raise RuntimeError('Windows PowerShell não encontrado para automatizar o Excel.')
    return encontrado


def _excel(arquivo, destino):
    shutil.copy2(arquivo, destino)
    # A cópia precisa ser gravável mesmo se o arquivo de origem era somente leitura.
    destino.chmod(destino.stat().st_mode | 0o200)
    with tempfile.TemporaryDirectory(prefix='custo-ecf-excel-') as tmp:
        pidfile = Path(tmp)/'excel.pid'
        env = os.environ.copy()
        env['CUSTO_ECF_EXCEL_ARQUIVO'] = str(destino)
        env['CUSTO_ECF_EXCEL_PID'] = str(pidfile)
        script = base64.b64encode(EXCEL_SCRIPT.encode('utf-16-le')).decode('ascii')
        try:
            result = subprocess.run([_powershell(), '-NoLogo', '-NoProfile', '-NonInteractive',
                                     '-EncodedCommand', script], env=env, capture_output=True,
                                    timeout=180, creationflags=_sem_console())
        except subprocess.TimeoutExpired as exc:
            # Encerra apenas o PID da instância criada por este recálculo.
            # Nunca executa taskkill /IM EXCEL.EXE.
            if pidfile.is_file():
                pid = pidfile.read_text().strip()
                if pid.isdigit():
                    subprocess.run(['taskkill', '/PID', pid, '/T', '/F'],capture_output=True,timeout=20,creationflags=_sem_console())
            raise RuntimeError('Tempo excedido no Microsoft Excel. Verifique ativação, diálogos de primeira execução e permissões da sessão Windows.') from exc
        if result.returncode:
            mensagem = result.stderr.decode('utf-8', errors='replace')
            raise RuntimeError(mensagem or 'Falha na automação do Microsoft Excel. Verifique instalação e ativação.')


def _libreoffice(arquivo, destino):
    exe = localizar_libreoffice()
    if not exe:
        raise RuntimeError('LibreOffice não encontrado. Use Microsoft Excel no Windows ou instale LibreOffice Calc.')
    with tempfile.TemporaryDirectory(prefix='custo-ecf-perfil-') as perfil:
        cmd = [exe, f'-env:UserInstallation={Path(perfil).as_uri()}', '--headless',
               '--convert-to', 'xlsx', '--outdir', str(destino.parent), str(arquivo)]
        result = subprocess.run(cmd,capture_output=True,text=True,timeout=180,creationflags=_sem_console())
        if result.returncode or not destino.exists():
            raise RuntimeError('Falha ao recalcular no LibreOffice: '+result.stdout+result.stderr)


def recalcular(arquivo, destino, motor='auto'):
    origem = Path(arquivo).resolve()
    if not origem.is_file() or origem.suffix.lower() != '.xlsx':
        raise ValueError('Informe um arquivo .xlsx existente.')
    pasta = Path(destino).resolve()
    pasta.mkdir(parents=True,exist_ok=True)
    saida = pasta/origem.name
    if saida == origem:
        raise ValueError('O recálculo interno exige uma pasta de destino diferente da origem.')
    if saida.exists():
        raise ValueError('O arquivo de destino já existe; use uma pasta vazia.')
    escolhido = selecionar_motor(motor)
    if escolhido == 'excel':
        _excel(origem,saida)
    else:
        _libreoffice(origem,saida)
    if not saida.is_file():
        raise RuntimeError('O aplicativo não gerou o arquivo recalculado.')
    return saida
