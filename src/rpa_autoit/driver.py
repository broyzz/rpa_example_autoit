"""Camada fina sobre o AutoItX (COM), com esperas e erros claros."""

import time
from typing import Any

SW_RESTORE = 9


class AutoItError(RuntimeError):
    """Falha ao carregar ou usar o AutoIt."""


class WindowNotFoundError(AutoItError):
    """A janela não apareceu, ou não ficou ativa, dentro do prazo."""


def _load_autoit() -> Any:
    try:
        import win32com.client

        return win32com.client.Dispatch("AutoItX3.Control")
    except Exception as error:
        raise AutoItError(
            "Não foi possível carregar o AutoItX3. Instale o AutoIt completo "
            "(https://www.autoitscript.com/site/autoit/downloads/) e use Windows."
        ) from error


class AutoItDriver:
    """Controla janelas, teclado e pixels.

    Os métodos daqui cobrem o uso comum. Qualquer função nativa também pode ser chamada
    pelo nome original, por exemplo ``driver.MouseClick("left", 10, 10)``.

    Args:
        autoit: objeto COM já criado. Serve para os testes; por padrão, carrega o AutoItX3.
    """

    def __init__(self, autoit: Any = None) -> None:
        self.autoit = _load_autoit() if autoit is None else autoit

    def __getattr__(self, name: str) -> Any:
        # Só é chamado para nomes que não existem na classe. Sem esta guarda, um acesso
        # antes do __init__ terminar entraria em recursão infinita.
        if name == "autoit" or name.startswith("__"):
            raise AttributeError(name)
        return getattr(self.autoit, name)

    def tooltip(self, text: str, duration: float = 0, x: int = 1, y: int = 1) -> None:
        """Mostra um aviso na tela. Com ``duration``, espera e apaga."""
        self.autoit.ToolTip(text, x, y)
        if duration > 0:
            time.sleep(duration)
            self.clear_tooltip()

    def clear_tooltip(self) -> None:
        """Apaga o aviso da tela."""
        self.autoit.ToolTip("", 0, 0)

    def run(self, command: str) -> int:
        """Abre um programa e devolve o PID."""
        pid = int(self.autoit.Run(command))
        if pid == 0:
            raise AutoItError(f"Não foi possível abrir: {command}")
        return pid

    def activate(self, title: str, timeout: int = 10) -> str:
        """Espera a janela, ativa e devolve um título que aponta só para ela.

        O retorno (``[HANDLE:...]``) continua válido mesmo com outra janela de mesmo nome.
        """
        if not self.autoit.WinWait(title, "", timeout):
            raise WindowNotFoundError(f"A janela {title!r} não apareceu em {timeout}s.")
        handle = str(self.autoit.WinGetHandle(title))
        window = f"[HANDLE:{handle}]"
        self.autoit.WinSetState(window, "", SW_RESTORE)
        self.autoit.WinActivate(window)
        if not self.autoit.WinWaitActive(window, "", timeout):
            raise WindowNotFoundError(f"A janela {title!r} não ficou ativa em {timeout}s.")
        return window

    def send_to(self, window: str, keys: str, *, raw: bool = False) -> None:
        """Digita só se a janela estiver ativa, para não escrever no programa errado.

        Args:
            window: título ou ``[HANDLE:...]``.
            keys: teclas no formato do AutoIt, como ``{ENTER}`` e ``^c``.
            raw: digita o texto como está, sem interpretar ``+``, ``^``, ``!`` e ``#``.
        """
        if not self.autoit.WinActive(window):
            raise WindowNotFoundError(f"A janela {window!r} perdeu o foco; nada foi digitado.")
        self.autoit.Send(keys, int(raw))

    def copy_from(self, window: str, timeout: float = 3) -> str:
        """Copia o conteúdo com Ctrl+C e devolve o texto, restaurando o texto que já estava lá."""
        previous = self.autoit.ClipGet()
        self.autoit.ClipPut("")
        try:
            self.send_to(window, "^c")
            deadline = time.monotonic() + timeout
            while time.monotonic() < deadline:
                if text := str(self.autoit.ClipGet() or ""):
                    return text
                time.sleep(0.05)
            raise AutoItError(f"Nada foi copiado da janela {window!r} em {timeout}s.")
        finally:
            if isinstance(previous, str) and previous:
                self.autoit.ClipPut(previous)

    def close_window(self, window: str, timeout: int = 5) -> None:
        """Fecha a janela e confirma que ela sumiu."""
        self.autoit.WinClose(window)
        if not self.autoit.WinWaitClose(window, "", timeout):
            raise AutoItError(f"A janela {window!r} não fechou em {timeout}s.")

    def window_checksum(self, window: str, x1: int, y1: int, x2: int, y2: int) -> int:
        """Calcula o checksum dos pixels de uma área, em coordenadas relativas à janela.

        Serve para detectar que uma área mudou. O valor depende da resolução, da escala e do
        tema, então não compare números entre computadores.
        """
        if not self.autoit.WinExists(window):
            raise WindowNotFoundError(f"A janela {window!r} não existe.")
        left = int(self.autoit.WinGetPosX(window))
        top = int(self.autoit.WinGetPosY(window))
        return int(self.autoit.PixelChecksum(left + x1, top + y1, left + x2, top + y2))

    def wait_area_change(
        self, window: str, area: tuple[int, int, int, int], before: int, timeout: float = 5
    ) -> int:
        """Espera a área ficar diferente do checksum ``before`` e devolve o novo valor."""
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            if (current := self.window_checksum(window, *area)) != before:
                return current
            time.sleep(0.1)
        raise AutoItError(f"A área {area} não mudou em {timeout}s.")
