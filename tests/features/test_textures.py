import math

import aspose.words as aw
import pytest

import mcp_server as srv
from core import textures
from core.utils.docs_util import ensure_path


@pytest.fixture
def textured_doc():
    doc_id = srv.tool_create_document('textures.docx')['docId']
    doc = aw.Document()
    builder = aw.DocumentBuilder(doc)
    for _ in range(2):
        builder.insert_shape(aw.drawing.ShapeType.RECTANGLE, 60, 50)
        builder.insert_chart(aw.drawing.charts.ChartType.COLUMN, 200, 100)
    doc.save(str(ensure_path(doc_id)), aw.SaveFormat.DOCX)
    return doc_id


def _state(preset=None, horizontal=None, vertical=None):
    return {
        'textureTile': preset is not None,
        'presetTexture': preset,
        'textureHorizontalScale': horizontal,
        'textureVerticalScale': vertical,
    }


def test_texture_round_trip(textured_doc):
    doc_id = textured_doc
    assert srv.tool_get_shape_texture(doc_id, 2) == _state()
    assert srv.tool_get_chart_plot_area_texture(doc_id, 1) == _state()
    assert srv.tool_set_shape_texture(doc_id, 2, ' CANVAS ', 0.75, 1.25) == {}
    assert srv.tool_get_shape_texture(doc_id, 2) == _state('canvas', 0.75, 1.25)
    srv.tool_set_shape_texture(doc_id, 2, texture_vertical_scale=2)
    assert srv.tool_get_shape_texture(doc_id, 2) == _state('canvas', 0.75, 2)
    srv.tool_set_shape_texture(doc_id, 2, ' Blue-Tissue Paper ')
    assert srv.tool_get_shape_texture(doc_id, 2) == _state('blue_tissue_paper', 0.75, 2)
    srv.tool_format_chart_plot_area(
        doc_id,
        1,
        texture={
            'preset_texture': 'Denim',
            'texture_horizontal_scale': 1.5,
            'texture_vertical_scale': 0.5,
        },
        line_color='123456',
        line_width_points=2,
    )
    assert srv.tool_get_chart_plot_area_texture(doc_id, 1) == _state('denim', 1.5, 0.5)
    srv.tool_format_chart_plot_area(doc_id, 1, texture={'texture_horizontal_scale': 0.25})
    assert srv.tool_get_chart_plot_area_texture(doc_id, 1) == _state('denim', 0.25, 0.5)
    assert srv.tool_get_shape_texture(doc_id, 0) == _state()
    assert srv.tool_get_chart_plot_area_texture(doc_id, 0) == _state()
    doc = aw.Document(str(ensure_path(doc_id)))
    shapes = doc.get_child_nodes(aw.NodeType.SHAPE, True)
    shape = shapes[2].as_shape().fill
    plot = shapes[3].as_shape().chart.plot_area.format
    for fill, x, y in [(shape, 0.75, 2), (plot.fill, 0.25, 0.5)]:
        assert fill.texture_tile
        assert (fill.texture_horizontal_scale, fill.texture_vertical_scale) == (x, y)
    assert plot.stroke.visible and plot.stroke.weight == 2
    color = plot.stroke.fore_color
    assert (color.r, color.g, color.b) == (18, 52, 86)


@pytest.mark.parametrize(
    'options,message',
    [
        ({}, 'Specify preset_texture'),
        ({'texture_vertical_scale': 1}, 'non-tiled'),
        *[
            ({'preset_texture': value}, 'preset_texture must be one of')
            for value in ('', '  ', 'none', 'unknown', 1)
        ],
        *[
            ({'preset_texture': 'canvas', axis: value}, axis + ' must be a positive finite number')
            for axis in ('texture_horizontal_scale', 'texture_vertical_scale')
            for value in (False, True, 0, -1, math.inf, -math.inf, math.nan, '', '2', 10**400)
        ],
    ],
)
def test_invalid_texture(textured_doc, options, message):
    path = ensure_path(textured_doc)
    before = path.read_bytes()
    with pytest.raises(ValueError, match=message):
        srv.tool_set_shape_texture(textured_doc, 0, **options)
    with pytest.raises(ValueError, match=message):
        srv.tool_format_chart_plot_area(textured_doc, 0, texture=options, line_width_points=3)
    assert path.read_bytes() == before


@pytest.mark.parametrize('index,error', [(True, ValueError), (-1, IndexError), (4, IndexError)])
def test_texture_selectors(textured_doc, index, error):
    for tool in (srv.tool_get_shape_texture, srv.tool_set_shape_texture):
        with pytest.raises(error, match='shape_index'):
            tool(textured_doc, index)
    with pytest.raises(error, match='chart_index'):
        srv.tool_get_chart_plot_area_texture(textured_doc, index)


def test_invalid_chart_texture(textured_doc):
    for fill in ({'fill_color': '112233'}, {'gradient': {'color': '112233'}}):
        with pytest.raises(ValueError, match='texture cannot'):
            srv.tool_format_chart_plot_area(
                textured_doc, 0, texture={'preset_texture': 'canvas'}, **fill
            )
    with pytest.raises(ValueError, match='Unknown texture fields: texture_tile'):
        srv.tool_format_chart_plot_area(textured_doc, 0, texture={'texture_tile': True})
    with pytest.raises(ValueError, match='texture must be an object'):
        srv.tool_format_chart_plot_area(textured_doc, 0, texture='canvas')


def test_all_texture_presets():
    doc = aw.Document()
    shape = aw.DocumentBuilder(doc).insert_shape(aw.drawing.ShapeType.RECTANGLE, 60, 50)
    for preset in aw.drawing.PresetTexture:
        if preset != aw.drawing.PresetTexture.NONE:
            textures.apply_texture(shape.fill, {'preset_texture': preset.name})
            assert shape.fill.texture_tile
            assert shape.fill.preset_texture == preset


def test_texture_library_failure_propagates():
    class FailingFill:
        texture_tile = False

        def preset_textured(self, preset):
            raise RuntimeError('preset application failed')

    with pytest.raises(RuntimeError, match='preset application failed'):
        textures.apply_texture(FailingFill(), {'preset_texture': 'canvas'})
