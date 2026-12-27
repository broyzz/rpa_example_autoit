# Histórico de mudanças

## 1.0.0 (2026-12-26)

### Adicionado
- Classe `Calculadora`, comando `rpa-autoit`, testes, CI e licença MIT.
- Teste com o AutoIt e a Calculadora de verdade no GitHub Actions.
- O robô só digita se a janela certa estiver ativa.

### Corrigido
- `main.py` chamava `close_window`, que não existia, e terminava em erro.
- O resultado era conferido por um checksum de pixels que só valia em um computador. Agora é lido com `Ctrl+C`.
- O robô só funcionava com o Windows em português.
- Falhas eram só impressas na tela, e o programa terminava como se tivesse funcionado.

### Atenção ao atualizar
- `exemplo_basico.py` e `main.py` deram lugar ao comando `rpa-autoit`.
- `wait_and_activate` virou `activate`, e `get_window_checksum` virou `window_checksum`. As duas agora lançam
  exceção em vez de devolver `False` ou `None`.

## 0.1.0 (2026-02-12)
- Primeira versão.
