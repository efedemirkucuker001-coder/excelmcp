"""Excel MCP — profesyonel finansal tablo üreten MCP sunucusu."""

__version__ = "1.0.0"

__all__ = ["__version__", "main"]


def main() -> None:
    """Konsol giriş noktası (`excel-mcp` komutu)."""
    from .server import main as sunucuyu_baslat

    sunucuyu_baslat()
