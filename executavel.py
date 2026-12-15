"""Duplo clique abre a interface; argumentos preservam a CLI legada."""
import sys


def main():
    if len(sys.argv) == 1:
        from custo_ecf.interface import iniciar_interface
        iniciar_interface()
    elif sys.argv[1] == '--teste-interface':
        from custo_ecf.teste_interface import main as testar
        testar(sys.argv[2:])
    else:
        # Um build --windowed não tem stdout/stderr. Evita falhas nos comandos
        # legados; para saída no terminal há o executável custo-ecf-cli.exe.
        import os
        if sys.stdout is None:
            sys.stdout = open(os.devnull, 'w')
        if sys.stderr is None:
            sys.stderr = open(os.devnull, 'w')
        from custo_ecf.cli import main as cli
        cli()


if __name__ == '__main__':
    main()
