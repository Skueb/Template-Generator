"""
Template Configuration
Supports ICHITA (TH Aeonik) and SRYA (TH Slussen) templates.

IMPORTANT — Thai font sizing:
  Word stores sizes in half-points (1pt = 2 half-points).
  Thai text uses the Complex Script size (szCs).
  sz  = Latin/Western text size
  szCs = Thai/Complex Script text size
  These CAN differ. The template has different szCs for some styles.
"""

from dataclasses import dataclass, field

# Font names as registered in Windows (must match the font's internal name)
FONT_ICHITA = "TH Aeonik"
FONT_SRYA = "TH Slussen"


@dataclass
class TemplateConfig:
    """
    All sz/szCs values are in HALF-POINTS (Word internal unit).
    Example: 24 = 12pt, 28 = 14pt, 58 = 29pt
    """

    # ── Font ──
    # Set per template: "TH Aeonik" for ICHITA, "TH Slussen" for SRYA
    font_name: str = FONT_ICHITA

    # ── ICHITA-Topic_1: Cover page main title ──
    # Bold, centered, 29pt for both Latin and Thai
    topic1_sz: int = 58       # 29pt Latin
    topic1_szCs: int = 58     # 29pt Thai

    # ── ICHITA-Topic_2: Cover page subtitle ──
    # Centered, color #788F9C
    # Latin 15.5pt, Thai 19.5pt (larger for readability)
    topic2_sz: int = 31       # 15.5pt Latin
    topic2_szCs: int = 39     # 19.5pt Thai

    # ── ICHITA-Topic_3: Section labels on cover ──
    # Color #2978FF, 14pt both
    topic3_sz: int = 28       # 14pt
    topic3_szCs: int = 28     # 14pt

    # ── ICHITA-Heading_1: Main section heading ──
    # Based on Heading 1, bold, blue left border #2978FF
    # Inherits Heading 1 base: 14pt bold
    h1_sz: int = 28           # 14pt Latin
    h1_szCs: int = 28         # 14pt Thai

    # ── ICHITA-Heading_2: Sub-heading ──
    # 12pt, NOT bold, color #2978FF, indented
    h2_sz: int = 24           # 12pt Latin
    h2_szCs: int = 24         # 12pt Thai

    # ── ICHITA-Normal: Body text ──
    # 12pt, justified, line spacing 360 exact
    # Normal base: sz=24 (12pt), szCs=24 (12pt)
    normal_sz: int = 24       # 12pt Latin
    normal_szCs: int = 24     # 12pt Thai

    # ── Table body ──
    table_sz: int = 24        # 12pt
    table_szCs: int = 24      # 12pt

    # ── Table header (first row) ──
    table_header_sz: int = 28   # 14pt
    table_header_szCs: int = 28 # 14pt
