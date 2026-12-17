from __future__ import annotations

import math

import aspose.words as aw

from core.utils.docs_util import ensure_path

_PRESETS = {
    'blue_tissue_paper': aw.drawing.PresetTexture.BLUE_TISSUE_PAPER,
    'bouquet': aw.drawing.PresetTexture.BOUQUET,
    'brown_marble': aw.drawing.PresetTexture.BROWN_MARBLE,
    'canvas': aw.drawing.PresetTexture.CANVAS,
    'cork': aw.drawing.PresetTexture.CORK,
    'denim': aw.drawing.PresetTexture.DENIM,
    'fish_fossil': aw.drawing.PresetTexture.FISH_FOSSIL,
    'granite': aw.drawing.PresetTexture.GRANITE,
    'green_marble': aw.drawing.PresetTexture.GREEN_MARBLE,
    'medium_wood': aw.drawing.PresetTexture.MEDIUM_WOOD,
    'newsprint': aw.drawing.PresetTexture.NEWSPRINT,
    'oak': aw.drawing.PresetTexture.OAK,
    'paper_bag': aw.drawing.PresetTexture.PAPER_BAG,
    'papyrus': aw.drawing.PresetTexture.PAPYRUS,
    'parchment': aw.drawing.PresetTexture.PARCHMENT,
    'pink_tissue_paper': aw.drawing.PresetTexture.PINK_TISSUE_PAPER,
    'purple_mesh': aw.drawing.PresetTexture.PURPLE_MESH,
    'recycled_paper': aw.drawing.PresetTexture.RECYCLED_PAPER,
    'sand': aw.drawing.PresetTexture.SAND,
    'stationery': aw.drawing.PresetTexture.STATIONERY,
    'walnut': aw.drawing.PresetTexture.WALNUT,
    'water_droplets': aw.drawing.PresetTexture.WATER_DROPLETS,
    'white_marble': aw.drawing.PresetTexture.WHITE_MARBLE,
    'woven_mat': aw.drawing.PresetTexture.WOVEN_MAT,
}
_FIELDS = {'preset_texture', 'texture_horizontal_scale', 'texture_vertical_scale'}


def inspect_texture(fill: aw.drawing.Fill) -> dict:
    tiled = fill.texture_tile
    preset = fill.preset_texture if tiled else aw.drawing.PresetTexture.NONE
    return {
        'textureTile': tiled,
        'presetTexture': preset.name.lower() if preset != aw.drawing.PresetTexture.NONE else None,
        'textureHorizontalScale': fill.texture_horizontal_scale if tiled else None,
        'textureVerticalScale': fill.texture_vertical_scale if tiled else None,
    }


def _scale(value, field: str) -> float | None:
    if value is None:
        return None
    message = f'{field} must be a positive finite number'
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(message)
    try:
        scale = float(value)
    except OverflowError as exc:
        raise ValueError(message) from exc
    if not math.isfinite(scale) or scale <= 0:
        raise ValueError(message)
    return scale


def apply_texture(fill: aw.drawing.Fill, texture: dict) -> None:
    if not isinstance(texture, dict):
        raise ValueError('texture must be an object')
    if unknown := texture.keys() - _FIELDS:
        raise ValueError(f'Unknown texture fields: {", ".join(sorted(unknown))}')
    name = texture.get('preset_texture')
    preset = None
    if name is not None:
        key = (
            name.strip().lower().replace('-', '_').replace(' ', '_')
            if isinstance(name, str)
            else ''
        )
        if key not in _PRESETS:
            raise ValueError(f'preset_texture must be one of: {", ".join(_PRESETS)}')
        preset = _PRESETS[key]
    horizontal = _scale(texture.get('texture_horizontal_scale'), 'texture_horizontal_scale')
    vertical = _scale(texture.get('texture_vertical_scale'), 'texture_vertical_scale')
    if preset is None:
        if horizontal is None and vertical is None:
            raise ValueError('Specify preset_texture or at least one texture scale')
        if not fill.texture_tile:
            raise ValueError('A non-tiled fill requires preset_texture before scaling')
    else:
        # Selecting a preset resets both scales.
        if fill.texture_tile:
            if horizontal is None:
                horizontal = fill.texture_horizontal_scale
            if vertical is None:
                vertical = fill.texture_vertical_scale
        fill.preset_textured(preset)
    if horizontal is not None:
        fill.texture_horizontal_scale = horizontal
    if vertical is not None:
        fill.texture_vertical_scale = vertical


def _shape_fill(doc: aw.Document, shape_index: int) -> aw.drawing.Fill:
    if isinstance(shape_index, bool) or not isinstance(shape_index, int):
        raise ValueError('shape_index must be a zero-based integer')
    shapes = doc.get_child_nodes(aw.NodeType.SHAPE, True)
    if not 0 <= shape_index < shapes.count:
        raise IndexError(
            f'shape_index out of range: {shape_index}; document has {shapes.count} shapes'
        )
    return shapes[shape_index].as_shape().fill


def get_shape_texture(doc_id: str, shape_index: int) -> dict:
    doc = aw.Document(str(ensure_path(doc_id)))
    return inspect_texture(_shape_fill(doc, shape_index))


def set_shape_texture(
    doc_id: str,
    shape_index: int,
    preset_texture: str | None = None,
    texture_horizontal_scale: float | None = None,
    texture_vertical_scale: float | None = None,
) -> None:
    path = ensure_path(doc_id)
    doc = aw.Document(str(path))
    apply_texture(
        _shape_fill(doc, shape_index),
        {
            'preset_texture': preset_texture,
            'texture_horizontal_scale': texture_horizontal_scale,
            'texture_vertical_scale': texture_vertical_scale,
        },
    )
    doc.save(str(path), aw.SaveFormat.DOCX)
