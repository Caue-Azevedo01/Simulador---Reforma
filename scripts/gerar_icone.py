"""Gera o ícone do aplicativo (identidade BMS 2026): o símbolo do logotipo (faixa branca e faixas laranja) sobre um quadrado
azul-marinho de cantos arredondados. Saída: icone_simulador_bms_2026.ico (16 a 256 px) e icone_simulador_bms_2026.png (256 px).

O Windows guarda o ícone em cache pelo caminho do arquivo: ao mudar o desenho, grave com um nome novo e mude o sufixo do
APP_ID em painel_qt.py (e o caminho em criar_atalho.bat).

Uso:  python scripts/gerar_icone.py
"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

RAIZ = Path(__file__).resolve().parents[1]
NAVY_CLARO, NAVY_ESCURO = (0, 52, 140), (0, 26, 77)
LADO = 1024          # desenha grande e reduz (bordas suaves em todos os tamanhos)
NOME = "icone_simulador_bms_2026"


def fundo(lado: int) -> Image.Image:
    """Quadrado de cantos arredondados com degradê diagonal azul-marinho."""
    grad = Image.new("RGB", (lado, lado))
    px = grad.load()
    for y in range(lado):
        for x in range(lado):
            t = (x + y) / (2 * lado)
            px[x, y] = tuple(int(NAVY_CLARO[i] + (NAVY_ESCURO[i] - NAVY_CLARO[i]) * t) for i in range(3))
    mascara = Image.new("L", (lado, lado), 0)
    ImageDraw.Draw(mascara).rounded_rectangle([0, 0, lado - 1, lado - 1], radius=int(lado * 0.2), fill=255)
    out = Image.new("RGBA", (lado, lado), (0, 0, 0, 0))
    out.paste(grad, (0, 0), mascara)
    return out


def simbolo() -> Image.Image:
    """Símbolo (as três faixas) recortado do logo branco: tudo à esquerda da primeira coluna vazia depois dele."""
    logo = Image.open(RAIZ / "assets" / "logo_bms_2026_branco.png").convert("RGBA")
    alfa = logo.split()[3]
    largura = next(x for x in range(logo.width // 10, logo.width) if alfa.crop((x, 0, x + 1, logo.height)).getextrema()[1] <= 8)
    s = logo.crop((0, 0, largura, logo.height))
    return s.crop(s.getbbox())


def icone() -> Image.Image:
    img = fundo(LADO)
    s = simbolo()
    larg = int(LADO * 0.70)
    s = s.resize((larg, int(s.height * larg / s.width)), Image.LANCZOS)
    x0, y0 = (LADO - s.width) // 2, (LADO - s.height) // 2
    sombra = Image.new("RGBA", img.size, (0, 0, 0, 0))
    sombra.paste((0, 0, 0, 90), (x0 + 10, y0 + 14), s.split()[3])
    img.alpha_composite(sombra.filter(ImageFilter.GaussianBlur(14)))
    img.alpha_composite(s, (x0, y0))
    return img


def main() -> None:
    img = icone()
    png = RAIZ / f"{NOME}.png"
    ico = RAIZ / f"{NOME}.ico"
    img.resize((256, 256), Image.LANCZOS).save(png)
    tamanhos = [(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48), (64, 64), (96, 96), (128, 128), (256, 256)]
    img.resize((256, 256), Image.LANCZOS).save(ico, sizes=tamanhos)
    print(png)
    print(ico)


if __name__ == "__main__":
    main()
