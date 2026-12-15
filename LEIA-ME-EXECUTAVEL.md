# Custo ECF — executável de linha de comando

## Download e uso

Escolha **custo-ecf-windows-x64.zip** para Windows 10/11 de 64 bits, ou **custo-ecf-linux-x64.zip** para Linux x86-64 com glibc 2.35+ (Ubuntu 22.04 ou posterior). Extraia o ZIP antes de usar. O pacote já inclui Python e openpyxl; não é necessário instalar Python.

Este é o programa de **linha de comando**, não uma interface gráfica. No Windows, abra PowerShell na pasta extraída e execute:

```powershell
.\custo-ecf.exe --help
.\custo-ecf.exe criar --ano 2026 --empresa "Minha empresa" --cnpj "00.000.000/0000-00" --estabelecimentos matriz --saida "custo-2026.xlsx"
.\custo-ecf.exe criar --ano 2026 --empresa "EXEMPLO FICTÍCIO" --cnpj "00.000.000/0000-00" --estabelecimentos matriz,filial1,filial2 --saida "exemplo.xlsx" --exemplo
.\custo-ecf.exe sincronizar "custo-2026.xlsx"
.\custo-ecf.exe validar "custo-2026.xlsx"
```

No Linux use `./custo-ecf` no lugar de `.\custo-ecf.exe`. Se necessário, execute `chmod +x custo-ecf` após extrair.

Para limpar as entradas, **faça uma cópia primeiro**, pois este comando sobrescreve o arquivo:

```powershell
.\custo-ecf.exe limpar "custo-2026.xlsx"
```

## Dependência de recálculo

`criar`, `limpar` e `sincronizar` não exigem Python, Excel ou LibreOffice instalados. **`validar` exige LibreOffice Calc instalado separadamente. O LibreOffice não está incluído no executável.**

No Windows, o programa procura a instalação padrão em `Program Files\LibreOffice\program` e também no PATH. Para instalação personalizada, configure:

```powershell
$env:CUSTO_ECF_LIBREOFFICE = "C:\caminho\LibreOffice\program\soffice.com"
```

No Linux, instale LibreOffice Calc pelo gerenciador de pacotes e deixe `libreoffice` no PATH. Os arquivos gerados precisam ser recalculados no Excel/LibreOffice para exibir resultados de fórmulas em leitores que usam caches.

## Testes e segurança

Cada binário desta publicação é compilado em seu sistema operacional e testado executando `criar`, `validar` com LibreOffice, `sincronizar` (inclusive regime anual) e `limpar`. O workflow também executa a suíte Python. Checksums SHA-256 acompanham os ZIPs.

Os binários não têm assinatura digital de editor. O Windows pode exibir aviso do SmartScreen. Confira a origem e o checksum; não é necessário executar como administrador nem desativar o antivírus. Os testes validam os cenários implementados, não certificam conformidade fiscal ou todas as combinações possíveis de entradas.

Consulte `README-PROJETO.md` e a aba Instrucoes da planilha para as premissas fiscais. A revisão do contador continua obrigatória.
