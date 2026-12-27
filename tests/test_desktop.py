"""Teste real, com o AutoIt e a Calculadora. Rode com: uv run pytest -m desktop"""

import pytest

from rpa_autoit import AutoItDriver, Calculadora


@pytest.mark.desktop
def test_calculadora_de_verdade() -> None:
    driver = AutoItDriver()
    area = (10, 40, 200, 120)  # Parte de cima da janela, onde fica o visor.
    with Calculadora(driver) as calculadora:
        antes = driver.window_checksum(calculadora.window, *area)
        assert calculadora.somar(123, 123) == 246
        driver.wait_area_change(calculadora.window, area, antes)
        assert calculadora.somar(1000, 234, 1) == 1235
