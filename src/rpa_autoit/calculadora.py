"""Robô da Calculadora do Windows."""

import re
import time
from types import TracebackType
from typing import Self

from rpa_autoit.driver import AutoItDriver, AutoItError

# Título em português e em inglês, exato, para não pegar "Calculadora - Google Chrome".
TITLE = "[REGEXPTITLE:^(Calculadora|Calculator)$]"


class Calculadora:
    """Abre a Calculadora, faz contas e lê o resultado pela área de transferência.

    Use com ``with``, para fechar a janela mesmo se houver erro::

        with Calculadora(AutoItDriver()) as calc:
            print(calc.somar(123, 123))
    """

    def __init__(self, driver: AutoItDriver, timeout: int = 10) -> None:
        self.driver = driver
        self.timeout = timeout
        self._window: str | None = None

    @property
    def window(self) -> str:
        """Identificador da janela aberta por este robô."""
        if self._window is None:
            raise AutoItError("A Calculadora não está aberta. Use 'with Calculadora(...)'.")
        return self._window

    def abrir(self) -> None:
        """Abre a Calculadora. Recusa se já houver uma, para não mexer no que é do usuário."""
        if self.driver.WinExists(TITLE):
            raise AutoItError("Já existe uma Calculadora aberta. Feche-a antes de continuar.")
        self.driver.run("calc.exe")
        self._window = self.driver.activate(TITLE, self.timeout)
        time.sleep(0.5)  # A janela fica ativa um pouco antes de aceitar teclas.

    def fechar(self) -> None:
        """Fecha a janela, se estiver aberta."""
        if self._window is not None:
            window, self._window = self._window, None
            self.driver.close_window(window)

    def somar(self, *parcelas: int) -> int:
        """Soma números inteiros não negativos e devolve o que a Calculadora mostrou."""
        if len(parcelas) < 2 or any(p < 0 for p in parcelas):
            raise ValueError("Informe pelo menos dois números inteiros não negativos.")
        self.driver.send_to(self.window, "{ESC}")
        self.driver.send_to(self.window, "+".join(map(str, parcelas)), raw=True)
        self.driver.send_to(self.window, "{ENTER}")
        time.sleep(0.3)
        return ler_inteiro(self.driver.copy_from(self.window))

    def __enter__(self) -> Self:
        self.abrir()
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        self.fechar()


def ler_inteiro(texto: str) -> int:
    """Converte o texto da Calculadora, como ``1.234`` ou ``1,234``, em inteiro."""
    limpo = texto.strip()
    if not re.fullmatch(r"\d+|\d{1,3}(?:[.,\s]\d{3})+", limpo):
        raise AutoItError(f"Resultado inesperado na Calculadora: {texto!r}")
    return int(re.sub(r"\D", "", limpo))
