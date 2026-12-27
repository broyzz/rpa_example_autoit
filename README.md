# Automação de janelas com Python e AutoIt

[![CI](https://github.com/broyzz/rpa_example_autoit/actions/workflows/ci.yml/badge.svg)](https://github.com/broyzz/rpa_example_autoit/actions/workflows/ci.yml)
[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](pyproject.toml)
[![Licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-green.svg)](LICENSE)

Robô que abre a Calculadora do Windows, faz uma soma, lê o resultado, confere e fecha a janela. Serve de base
para automatizar programas antigos, que não têm API.

> **In English:** a small, tested example of Windows GUI automation with Python and AutoIt. It opens Calculator,
> adds numbers, reads the result through the clipboard and checks it. CI runs it against the real application.

## Como rodar

1. Use Windows e instale o [AutoIt completo](https://www.autoitscript.com/site/autoit/downloads/). Ele registra o
   `AutoItX3`, usado pelo Python.
2. Instale o [uv](https://docs.astral.sh/uv/) e baixe o projeto:

```powershell
git clone https://github.com/broyzz/rpa_example_autoit.git
cd rpa_example_autoit
uv sync
```

3. Feche a Calculadora e execute. Não use o teclado nem o mouse até terminar:

```powershell
uv run rpa-autoit 123 123
```

Sem o uv: `pip install .` em um ambiente virtual e depois `rpa-autoit 123 123`.

O comando termina com código 0 se o resultado conferir e 1 se algo falhar.

## Usar no seu robô

```python
from rpa_autoit import AutoItDriver

driver = AutoItDriver()
driver.run("notepad.exe")
janela = driver.activate("[CLASS:Notepad]")
driver.send_to(janela, "Olá, mundo!", raw=True)
```

| Método | O que faz |
|---|---|
| `run(comando)` | Abre um programa |
| `activate(titulo)` | Espera a janela, ativa e devolve um identificador só dela |
| `send_to(janela, teclas)` | Digita, mas só se a janela estiver ativa |
| `copy_from(janela)` | Lê o conteúdo com `Ctrl+C` e restaura o texto copiado antes |
| `close_window(janela)` | Fecha e confirma que fechou |
| `window_checksum(janela, x1, y1, x2, y2)` | Resume os pixels de uma área em um número |
| `wait_area_change(janela, area, antes)` | Espera uma área da tela mudar |

As funções originais do AutoIt também funcionam pelo nome, como `driver.MouseClick("left", 10, 10)`.

Com `raw=False`, o AutoIt interpreta `+`, `^`, `!` e `#` como Shift, Ctrl, Alt e Win. Use `raw=True` para
digitar textos como estão.

## Por que não conferir pelos pixels?

O checksum muda com a resolução, a escala, o tema e a versão do Windows. Por isso, o robô lê o resultado pela
área de transferência e deixa o checksum só para perceber que a tela mudou.

## Limites

- Precisa de uma sessão aberta: não funciona com a tela bloqueada nem com a área de trabalho remota minimizada.
- Reconhece a Calculadora em português e em inglês.
- Se já houver uma Calculadora aberta, o robô para, para não mexer no que é seu.
- `copy_from` só restaura texto. Uma imagem copiada antes é perdida.

## Estrutura

```text
src/rpa_autoit/driver.py       camada sobre o AutoIt
src/rpa_autoit/calculadora.py  robô da Calculadora
src/rpa_autoit/__main__.py     comando rpa-autoit
tests/test_robo.py             testes com um AutoIt simulado
tests/test_desktop.py          teste com a Calculadora de verdade
```

## Desenvolvimento

```powershell
uv run pytest
uv run ruff check .
uv run mypy
```

O teste real controla o teclado e fica desligado por padrão. Para rodar: `uv run pytest -m desktop`. No GitHub
Actions, ele roda a cada envio, na Calculadora do Windows Server, que é a versão clássica.

Mudanças por versão no [CHANGELOG](CHANGELOG.md).

## Licença

[MIT](LICENSE)
