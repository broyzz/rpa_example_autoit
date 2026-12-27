"""Testes com um AutoIt de mentira: não abrem janelas nem usam o teclado."""

from typing import Any

import pytest

from rpa_autoit import AutoItDriver, AutoItError, Calculadora, WindowNotFoundError
from rpa_autoit.calculadora import TITLE, ler_inteiro


class AutoItFalso:
    """Imita só as funções do AutoItX usadas aqui, com uma calculadora por trás."""

    def __init__(self) -> None:
        self.aberta = False
        self.ativa = True
        self.aparece = True
        self.visor = ""
        self.area_de_transferencia = "texto do usuário"
        self.checksums = [1, 1, 2]

    def Run(self, comando: str) -> int:
        self.aberta = self.aparece
        return 42

    def WinExists(self, titulo: str) -> int:
        return int(self.aberta)

    def WinWait(self, titulo: str, texto: str, prazo: int) -> int:
        return int(self.aberta)

    def WinWaitActive(self, titulo: str, texto: str, prazo: int) -> int:
        return int(self.ativa)

    def WinActive(self, titulo: str) -> int:
        return int(self.ativa)

    def WinGetHandle(self, titulo: str) -> str:
        return "00AB"

    def WinGetPosX(self, titulo: str) -> int:
        return 100

    def WinGetPosY(self, titulo: str) -> int:
        return 200

    def WinClose(self, titulo: str) -> int:
        self.aberta = False
        return 1

    def WinWaitClose(self, titulo: str, texto: str, prazo: int) -> int:
        return int(not self.aberta)

    def Send(self, teclas: str, bruto: int) -> None:
        if teclas == "{ESC}":
            self.visor = ""
        elif teclas == "{ENTER}":
            self.visor = str(sum(map(int, self.visor.split("+"))))
        elif teclas == "^c":
            self.area_de_transferencia = self.visor
        else:
            assert bruto == 1, "sem o modo bruto, o AutoIt lê '+' como Shift"
            self.visor += teclas

    def ClipGet(self) -> str:
        return self.area_de_transferencia

    def ClipPut(self, texto: str) -> None:
        self.area_de_transferencia = texto

    def PixelChecksum(self, *area: int) -> int:
        self.area = area
        return self.checksums.pop(0)

    def __getattr__(self, nome: str) -> Any:
        if nome in {"WinSetState", "WinActivate", "ToolTip"}:
            return lambda *args: 1
        raise AttributeError(nome)


@pytest.fixture
def falso(monkeypatch: pytest.MonkeyPatch) -> AutoItFalso:
    monkeypatch.setattr("time.sleep", lambda _: None)
    return AutoItFalso()


def test_soma_fecha_e_devolve_a_area_de_transferencia(falso: AutoItFalso) -> None:
    with Calculadora(AutoItDriver(falso)) as calculadora:
        assert calculadora.window == "[HANDLE:00AB]"
        assert calculadora.somar(123, 123) == 246
    assert not falso.aberta
    assert falso.area_de_transferencia == "texto do usuário"


def test_fecha_mesmo_com_erro(falso: AutoItFalso) -> None:
    with pytest.raises(RuntimeError, match="falha"), Calculadora(AutoItDriver(falso)):
        raise RuntimeError("falha")
    assert not falso.aberta


def test_nao_mexe_na_calculadora_do_usuario(falso: AutoItFalso) -> None:
    falso.aberta = True
    with pytest.raises(AutoItError, match="Já existe"):
        Calculadora(AutoItDriver(falso)).abrir()
    assert falso.aberta


def test_nao_digita_sem_foco(falso: AutoItFalso) -> None:
    with Calculadora(AutoItDriver(falso)) as calculadora:
        falso.ativa = False
        with pytest.raises(WindowNotFoundError, match="perdeu o foco"):
            calculadora.somar(1, 2)
    assert falso.visor == ""


def test_janela_que_nao_abre(falso: AutoItFalso) -> None:
    falso.aparece = False
    with pytest.raises(WindowNotFoundError, match="não apareceu"):
        AutoItDriver(falso).activate(TITLE, timeout=1)


def test_checksum_usa_coordenadas_da_janela(falso: AutoItFalso) -> None:
    falso.aberta = True
    driver = AutoItDriver(falso)
    antes = driver.window_checksum("x", 1, 2, 3, 4)
    assert falso.area == (101, 202, 103, 204)
    assert driver.wait_area_change("x", (1, 2, 3, 4), antes) == 2


@pytest.mark.parametrize(
    ("texto", "valor"),
    [("246", 246), ("1.234", 1234), ("1,234,567\r\n", 1234567), ("1\xa0234", 1234)],
)
def test_le_resultado(texto: str, valor: int) -> None:
    assert ler_inteiro(texto) == valor


@pytest.mark.parametrize("texto", ["", "Erro", "1,5", "1.23", "-3"])
def test_recusa_resultado_estranho(texto: str) -> None:
    with pytest.raises(AutoItError, match="inesperado"):
        ler_inteiro(texto)


@pytest.mark.parametrize("parcelas", [(1,), (1, -2)])
def test_recusa_parcelas_invalidas(falso: AutoItFalso, parcelas: tuple[int, ...]) -> None:
    with Calculadora(AutoItDriver(falso)) as calculadora, pytest.raises(ValueError):
        calculadora.somar(*parcelas)
