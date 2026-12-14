# -*- coding: utf-8 -*-
"""Emblema do Atlas (11/12): globo azul com órbita amarela, desenhado na hora com o Pillow (sem arquivo de imagem)."""
import math
import os
from PIL import Image, ImageDraw


_PNG = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'atlas_emblema.png')


def emblema(tam=64):
    """Emblema 3D (globo com a América do Sul e anel laranja) do atlas_emblema.png; sem o arquivo, desenha o simples."""
    try:
        return Image.open(_PNG).convert('RGBA').resize((tam, tam), Image.LANCZOS)
    except Exception:
        return _emblema_simples(tam)


def _emblema_simples(tam=64):
    S = 512   # desenha grande e reduz (borda lisa)
    c1, c2 = (30, 136, 229), (13, 71, 161)
    g = Image.new('RGBA', (S, S))
    gd = ImageDraw.Draw(g)
    for y in range(S):
        t = y / S
        gd.line((0, y, S, y), fill=tuple(int(c1[i] + (c2[i] - c1[i]) * t) for i in range(3)) + (255,))
    m = Image.new('L', (S, S), 0)
    ImageDraw.Draw(m).rounded_rectangle((0, 0, S - 1, S - 1), int(S * 0.24), fill=255)
    im = Image.new('RGBA', (S, S), (0, 0, 0, 0))
    im.paste(g, (0, 0), m)
    d = ImageDraw.Draw(im)
    cx = cy = S / 2
    R = S * 0.30
    w = int(S * 0.04)
    B = (255, 255, 255, 255)
    d.ellipse((cx - R, cy - R, cx + R, cy + R), outline=B, width=w)
    d.ellipse((cx - R * 0.45, cy - R, cx + R * 0.45, cy + R), outline=B, width=w)
    d.line((cx, cy - R, cx, cy + R), fill=B, width=w)
    for f in (-0.5, 0, 0.5):
        y = cy + R * f
        x = R * math.sqrt(1 - f * f)
        d.line((cx - x, y, cx + x, y), fill=B, width=w)
    orb = Image.new('RGBA', (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(orb).ellipse((cx - R * 1.45, cy - R * 0.42, cx + R * 1.45, cy + R * 0.42), outline=(255, 193, 7, 255), width=int(S * 0.035))
    im.alpha_composite(orb.rotate(-22, center=(cx, cy), resample=Image.BICUBIC))
    sx, sy, r = cx + R * 1.22, cy - R * 0.62, S * 0.05
    ImageDraw.Draw(im).ellipse((sx - r, sy - r, sx + r, sy + r), fill=(255, 193, 7, 255))
    return im.resize((tam, tam), Image.LANCZOS)


def salvar_ico(caminho):
    """Grava um .ico (16 a 256 px) para usar no atalho da Área de Trabalho."""
    emblema(256).save(caminho, format='ICO', sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
