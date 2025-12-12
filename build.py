#!/usr/bin/env python3
"""Script para gerar o executável do Copiador FRE → LAE.

Uso:
    python build.py

O executável será gerado na pasta 'dist/'.
"""

import subprocess
import sys
from pathlib import Path


def main():
    # Diretório do projeto
    project_dir = Path(__file__).parent

    # Comando PyInstaller
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onefile",           # Gera um único arquivo .exe
        "--windowed",          # Sem janela de console (GUI)
        "--name", "CopiadorFRE-LAE",
        "--clean",             # Limpa cache antes de buildar
        # Inclui os dados do customtkinter (necessário para temas)
        "--collect-data", "customtkinter",
        # Arquivo principal
        str(project_dir / "desktop_app.py"),
    ]

    print("=" * 60)
    print("Gerando executável do Copiador FRE → LAE")
    print("=" * 60)
    print()
    print("Comando:", " ".join(cmd))
    print()

    result = subprocess.run(cmd, cwd=project_dir)

    if result.returncode == 0:
        print()
        print("=" * 60)
        print("BUILD CONCLUÍDO COM SUCESSO!")
        print("=" * 60)
        print()
        print(f"Executável gerado em: {project_dir / 'dist' / 'CopiadorFRE-LAE.exe'}")
        print()
        print("Você pode distribuir este arquivo via SharePoint.")
        print("Os usuários só precisam baixar e executar - sem instalação!")
    else:
        print()
        print("ERRO: Build falhou. Verifique as mensagens acima.")
        sys.exit(1)


if __name__ == "__main__":
    main()
