"""Gera o ícone do aplicativo (identidade BMS): o "B" do logotipo em branco sobre azul-marinho, com traço dourado e
seta de tendência. Saída: icone_simulador_bms.ico (16 a 256 px) e icone_simulador_bms.png (256 px).

Uso:  python scripts/gerar_icone.py
"""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

RAIZ = Path(__file__).resolve().parents[1]
NAVY_CLARO, NAVY_ESCURO, OURO = (0, 52, 140), (0, 26, 77), (229, 154, 25)
LADO = 1024          # desenha grande e reduz (bordas suaves em todos os tamanhos)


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


def icone() -> Image.Image:
    img = fundo(LADO)
    d = ImageDraw.Draw(img)
    # "B" do logotipo BMS (branco), recortado do logo
    logo = Image.open(RAIZ / "assets" / "logo_bms_branco.png").convert("RGBA")
    b = logo.crop((0, 0, 505, 600))
    alt = int(LADO * 0.54)
    b = b.resize((int(b.width * alt / b.height), alt), Image.LANCZOS)
    x0, y0 = int(LADO * 0.14), int(LADO * 0.16)
    sombra = Image.new("RGBA", img.size, (0, 0, 0, 0))
    sombra.paste((0, 0, 0, 90), (x0 + 10, y0 + 14), b.split()[3])
    img.alpha_composite(sombra.filter(ImageFilter.GaussianBlur(14)))
    img.alpha_composite(b, (x0, y0))
    # traço dourado sob o B
    base_y = int(LADO * 0.80)
    d.rounded_rectangle([int(LADO * 0.14), base_y, int(LADO * 0.86), base_y + int(LADO * 0.045)], radius=int(LADO * 0.02), fill=OURO)
    # seta de tendência dourada (à direita do B): linha com juntas arredondadas e ponta alinhada ao último trecho
    pts = [(0.64, 0.56), (0.72, 0.43), (0.765, 0.49), (0.84, 0.30)]
    pts = [(int(LADO * x), int(LADO * y)) for x, y in pts]
    w = int(LADO * 0.05)
    d.line(pts, fill=OURO, width=w, joint="curve")
    for x, y in pts[:-1]:
        d.ellipse([x - w // 2, y - w // 2, x + w // 2, y + w // 2], fill=OURO)
    (xa, ya), (xb, yb) = pts[-2], pts[-1]
    comp = ((xb - xa) ** 2 + (yb - ya) ** 2) ** 0.5
    ux, uy = (xb - xa) / comp, (yb - ya) / comp                 # direção do último trecho
    ponta, larg = LADO * 0.11, LADO * 0.075
    topo = (xb + ux * ponta * 0.55, yb + uy * ponta * 0.55)
    base = (xb - ux * ponta * 0.45, yb - uy * ponta * 0.45)
    d.polygon([topo, (base[0] - uy * larg, base[1] + ux * larg), (base[0] + uy * larg, base[1] - ux * larg)], fill=OURO)
    return img


def main() -> None:
    img = icone()
    png = RAIZ / "icone_simulador_bms.png"
    ico = RAIZ / "icone_simulador_bms.ico"
    img.resize((256, 256), Image.LANCZOS).save(png)
    tamanhos = [(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48), (64, 64), (96, 96), (128, 128), (256, 256)]
    img.resize((256, 256), Image.LANCZOS).save(ico, sizes=tamanhos)
    print(png)
    print(ico)


if __name__ == "__main__":
    main()
