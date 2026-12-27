"""Demonstração: soma dois números na Calculadora e confere o resultado."""

import argparse
import logging
from collections.abc import Sequence

from rpa_autoit.calculadora import Calculadora
from rpa_autoit.driver import AutoItDriver, AutoItError

logger = logging.getLogger("rpa_autoit")


def main(argv: Sequence[str] | None = None) -> int:
    """Devolve 0 se o resultado conferir e 1 se houver erro."""
    parser = argparse.ArgumentParser(prog="rpa-autoit", description=__doc__)
    parser.add_argument("parcelas", type=int, nargs="*", help="números a somar (padrão: 123 123)")
    parcelas: list[int] = parser.parse_args(argv).parcelas or [123, 123]
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)-7s | %(message)s")

    try:
        driver = AutoItDriver()
        driver.tooltip("Robô em execução: não use o teclado nem o mouse")
        try:
            with Calculadora(driver) as calculadora:
                resultado = calculadora.somar(*parcelas)
        finally:
            driver.clear_tooltip()
    except (AutoItError, ValueError) as error:
        logger.error("%s", error)
        return 1

    conta = " + ".join(map(str, parcelas))
    if resultado != sum(parcelas):
        logger.error(
            "%s deveria dar %d, mas a Calculadora mostrou %d", conta, sum(parcelas), resultado
        )
        return 1
    logger.info("%s = %d, conferido", conta, resultado)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
