"""
HVAC PDF Vision Engine - Uses Claude Vision to detect and translate ALL text in page images.
Catches text baked into images, vector-drawn text, and anything the PDF text layer misses.
"""

import base64
import json
import re
from dataclasses import dataclass, field

import anthropic
import fitz  # PyMuPDF


@dataclass
class VisionTextBlock:
    """A text block detected by Claude Vision."""
    french: str
    english: str
    bbox_pct: tuple  # (x0%, y0%, x1%, y1%) as percentages of page dimensions
    bbox_pts: tuple = field(default_factory=tuple)  # converted to PDF points


# ─────────────────────────────────────────────────────────────
# Page rendering
# ─────────────────────────────────────────────────────────────
def render_page_image(page, target_dpi=200) -> tuple[bytes, float]:
    """Render a PyMuPDF page to PNG bytes for the Vision API.
    Falls back to lower DPI if the image is too large (>20MB)."""
    for dpi in [target_dpi, 150, 100]:
        scale = dpi / 72.0
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_bytes = pix.tobytes("png")
        if len(img_bytes) < 20 * 1024 * 1024:  # 20MB API limit
            return img_bytes, dpi
    # Last resort: very low res
    pix = page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
    return pix.tobytes("png"), 72.0


# ─────────────────────────────────────────────────────────────
# Vision prompt
# ─────────────────────────────────────────────────────────────
VISION_PROMPT = """You are analyzing a French HVAC mechanical engineering drawing/blueprint. Your job is to find ALL French text visible in this image and translate it to English.

IMPORTANT RULES:
- Find EVERY piece of French text on the page: room labels, equipment tags, title blocks, notes, legends, schedules, stamps, annotations
- Skip text that is already in English
- Skip pure numbers, dimensions, and measurements (e.g., "200mm", "1500 CFM", "RTU-1")
- Keep room numbers and equipment codes as-is within translations
- Use standard North American HVAC terminology:
  DEPOT/DEPOT = STORAGE, CLASSE = CLASSROOM, BUREAU = OFFICE, GICLEURS = SPRINKLERS,
  CONDUIT = DUCT, PLAFOND = CEILING, ECLAIRAGE = LIGHTING, TOILETTES = WASHROOMS,
  MECANIQUE = MECHANICAL, VENTILATION = VENTILATION, CHAUFFAGE = HEATING,
  CLIMATISATION = AIR CONDITIONING, PLOMBERIE = PLUMBING, TUYAUTERIE = PIPING,
  SOUS-SOL = BASEMENT, REZ-DE-CHAUSSEE = GROUND FLOOR, TOITURE = ROOF,
  REGISTRE = DAMPER, DIFFUSEUR = DIFFUSER, EXTRACTEUR = EXHAUST FAN,
  CHAUDIERE = BOILER, SERPENTIN = COIL, GAINE = DUCT, PLENUM = PLENUM,
  AIR FRAIS = FRESH AIR, AIR VICIE = EXHAUST AIR, DEMOLITION = DEMOLITION
- For title block fields: Dessine par = Drawn by, Concu par = Designed by,
  Approuve par = Approved by, Echelle = Scale, Emis pour soumission = Issued for tender,
  Emis pour construction = Issued for construction

Provide the bounding box for each text as percentage coordinates [x_min, y_min, x_max, y_max] where (0,0) is the top-left corner and (100,100) is the bottom-right corner.

Return ONLY a JSON array with no other text, no markdown fences:
[{"french": "SALLE MECANIQUE", "english": "MECHANICAL ROOM", "bbox": [12.5, 34.2, 18.1, 36.0]}]

If the page has no French text, return: []"""


# ─────────────────────────────────────────────────────────────
# Claude Vision API call
# ─────────────────────────────────────────────────────────────
def analyze_page_with_vision(image_bytes: bytes, api_key: str,
                             page_width: float, page_height: float) -> list[VisionTextBlock]:
    """Send a page image to Claude Vision and get back detected text with translations."""
    client = anthropic.Anthropic(api_key=api_key)

    b64_image = base64.b64encode(image_bytes).decode("utf-8")

    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8192,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {
                        "type": "base64",
                        "media_type": "image/png",
                        "data": b64_image,
                    }
                },
                {
                    "type": "text",
                    "text": VISION_PROMPT,
                }
            ]
        }]
    )

    raw_text = response.content[0].text.strip()
    blocks = _parse_vision_response(raw_text, page_width, page_height)
    return blocks


def _parse_vision_response(raw: str, page_width: float, page_height: float) -> list[VisionTextBlock]:
    """Parse Claude Vision JSON response with multiple fallback strategies."""
    data = None

    # Strategy 1: direct JSON parse
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        pass

    # Strategy 2: extract from markdown code fence
    if data is None:
        fence_match = re.search(r'```(?:json)?\s*(\[.*?\])\s*```', raw, re.DOTALL)
        if fence_match:
            try:
                data = json.loads(fence_match.group(1))
            except json.JSONDecodeError:
                pass

    # Strategy 3: find array pattern
    if data is None:
        arr_match = re.search(r'\[.*\]', raw, re.DOTALL)
        if arr_match:
            try:
                data = json.loads(arr_match.group(0))
            except json.JSONDecodeError:
                pass

    if not data or not isinstance(data, list):
        return []

    blocks = []
    for item in data:
        if not isinstance(item, dict):
            continue
        french = item.get("french", "").strip()
        english = item.get("english", "").strip()
        bbox = item.get("bbox")

        if not french or not english or not bbox or len(bbox) != 4:
            continue

        # Validate bbox percentages
        x0, y0, x1, y1 = bbox
        if not (0 <= x0 < x1 <= 100 and 0 <= y0 < y1 <= 100):
            continue

        # Convert percentages to PDF points
        bbox_pts = (
            x0 / 100.0 * page_width,
            y0 / 100.0 * page_height,
            x1 / 100.0 * page_width,
            y1 / 100.0 * page_height,
        )

        blocks.append(VisionTextBlock(
            french=french,
            english=english,
            bbox_pct=(x0, y0, x1, y1),
            bbox_pts=bbox_pts,
        ))

    return blocks


# ─────────────────────────────────────────────────────────────
# Match vision results to text layer spans
# ─────────────────────────────────────────────────────────────
def _bbox_iou(a, b) -> float:
    """Intersection over Union of two bounding boxes (x0, y0, x1, y1)."""
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])

    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0

    inter = (ix1 - ix0) * (iy1 - iy0)
    area_a = (a[2] - a[0]) * (a[3] - a[1])
    area_b = (b[2] - b[0]) * (b[3] - b[1])
    union = area_a + area_b - inter

    return inter / union if union > 0 else 0.0


def _center_in_box(center, box, tolerance=5.0) -> bool:
    """Check if a center point falls within a box (with tolerance)."""
    return (box[0] - tolerance <= center[0] <= box[2] + tolerance and
            box[1] - tolerance <= center[1] <= box[3] + tolerance)


def _text_similarity(a: str, b: str) -> float:
    """Simple normalized character overlap similarity."""
    a_lower = a.lower().strip()
    b_lower = b.lower().strip()
    if a_lower == b_lower:
        return 1.0
    if not a_lower or not b_lower:
        return 0.0
    # Character-level overlap
    set_a = set(a_lower)
    set_b = set(b_lower)
    overlap = len(set_a & set_b)
    total = max(len(set_a), len(set_b))
    return overlap / total if total > 0 else 0.0


def match_vision_to_text_layer(vision_blocks: list[VisionTextBlock],
                                text_layer_spans: list[dict],
                                tolerance: float = 10.0):
    """Match vision-detected blocks to text layer spans.

    Returns:
        matched: list of (vision_block, span_info) tuples
        unmatched: list of VisionTextBlock not found in text layer
    """
    matched = []
    unmatched = []
    used_spans = set()

    for vblock in vision_blocks:
        best_span = None
        best_score = 0

        for i, span in enumerate(text_layer_spans):
            if i in used_spans:
                continue

            span_bbox = span["bbox"]
            v_bbox = vblock.bbox_pts

            # Spatial check: IoU or center containment
            iou = _bbox_iou(v_bbox, span_bbox)
            v_center = ((v_bbox[0] + v_bbox[2]) / 2, (v_bbox[1] + v_bbox[3]) / 2)
            s_center = ((span_bbox[0] + span_bbox[2]) / 2, (span_bbox[1] + span_bbox[3]) / 2)

            spatial = (iou > 0.2 or
                       _center_in_box(v_center, span_bbox, tolerance) or
                       _center_in_box(s_center, v_bbox, tolerance))

            if not spatial:
                continue

            # Text similarity check
            sim = _text_similarity(vblock.french, span["text"])
            score = iou + sim

            if score > best_score and sim > 0.3:
                best_score = score
                best_span = i

        if best_span is not None:
            used_spans.add(best_span)
            matched.append((vblock, text_layer_spans[best_span]))
        else:
            unmatched.append(vblock)

    return matched, unmatched


# ─────────────────────────────────────────────────────────────
# HVAC dictionary override
# ─────────────────────────────────────────────────────────────
def apply_hvac_overrides(vision_blocks: list[VisionTextBlock],
                         hvac_dict: dict) -> list[VisionTextBlock]:
    """Override vision translations with HVAC dictionary where there's an exact match."""
    for block in vision_blocks:
        stripped = block.french.strip().upper()
        for fr, en in hvac_dict.items():
            if stripped == fr.upper():
                block.english = en if block.french.isupper() else en.capitalize()
                break
    return vision_blocks
