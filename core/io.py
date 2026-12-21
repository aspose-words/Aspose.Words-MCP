from __future__ import annotations

import uuid
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import List, Optional, Tuple

import aspose.words as aw

from core.utils.docs_util import docx_path, ensure_path, get_data_dir
from core.word_html import apply_word_html_formatting


def create_document(name: Optional[str] = None) -> Tuple[str, str]:
    if name is None:
        name = 'hello.docx'
    doc_id = str(uuid.uuid4())
    doc = aw.Document()
    file_path = docx_path(doc_id)
    doc.save(str(file_path))
    return doc_id, name


DOCUMENT_INFORMATION_TYPES = {
    'NONE': aw.RemoveDocumentInformationType.NONE,
    'COMMENTS': aw.RemoveDocumentInformationType.COMMENTS,
    'REVISIONS': aw.RemoveDocumentInformationType.REVISIONS,
    'DOCUMENT_PROPERTIES': aw.RemoveDocumentInformationType.DOCUMENT_PROPERTIES,
    'REMOVE_PERSONAL_INFORMATION': aw.RemoveDocumentInformationType.REMOVE_PERSONAL_INFORMATION,
    'CUSTOM_XML_DATA': aw.RemoveDocumentInformationType.CUSTOM_XML_DATA,
    'HEADERS_FOOTERS_AND_WATERMARKS': (
        aw.RemoveDocumentInformationType.HEADERS_FOOTERS_AND_WATERMARKS
    ),
    'HIDDEN_TEXT': aw.RemoveDocumentInformationType.HIDDEN_TEXT,
    'HIDDEN_SHAPES': aw.RemoveDocumentInformationType.HIDDEN_SHAPES,
    'ALL': aw.RemoveDocumentInformationType.ALL,
}


def _information_mask(categories: list[str] | None) -> int:
    if categories is None:
        return 0
    if not isinstance(categories, list):
        raise ValueError('remove_information must be a list of category names')

    mask = 0
    has_none = False
    for category in categories:
        if not isinstance(category, str) or not category.strip():
            raise ValueError('remove_information entries must be non-blank strings')
        name = '_'.join(category.upper().replace('-', ' ').replace('_', ' ').split())
        if name not in DOCUMENT_INFORMATION_TYPES:
            choices = ', '.join(DOCUMENT_INFORMATION_TYPES)
            raise ValueError(
                f'Unknown remove_information category {category!r}. Expected {choices}'
            )
        has_none |= name == 'NONE'
        mask |= DOCUMENT_INFORMATION_TYPES[name]
    if has_none and mask:
        raise ValueError('remove_information cannot combine NONE with other categories')
    return mask


def cleanup_document(
    doc_id: str,
    symbolic_fonts: bool = False,
    unused_styles: bool = False,
    unused_lists: bool = False,
    duplicate_style: bool = False,
    unused_builtin_styles: bool = False,
    remove_information: list[str] | None = None,
) -> bool:
    flags = {
        'symbolic_fonts': symbolic_fonts,
        'unused_styles': unused_styles,
        'unused_lists': unused_lists,
        'duplicate_style': duplicate_style,
        'unused_builtin_styles': unused_builtin_styles,
    }
    for name, value in flags.items():
        if not isinstance(value, bool):
            raise ValueError(f'{name} must be a boolean')

    mask = _information_mask(remove_information)
    path = ensure_path(doc_id)
    if not any(flags.values()) and not mask:
        return True

    doc = aw.Document(str(path))
    if any(flags.values()):
        options = aw.CleanupOptions()
        options.symbolic_fonts = symbolic_fonts
        options.unused_styles = unused_styles
        options.unused_lists = unused_lists
        options.duplicate_style = duplicate_style
        options.unused_builtin_styles = unused_builtin_styles
        doc.cleanup(options)
    # In 26.12 removing a parent comment can leave its replies orphaned.
    if mask & aw.RemoveDocumentInformationType.COMMENTS:
        for node in doc.get_child_nodes(aw.NodeType.COMMENT, True).to_array():
            node.as_comment().remove_all_replies()

    # The Python binding accepts named IntEnum members only, not arbitrary OR masks.
    if mask == aw.RemoveDocumentInformationType.ALL:
        doc.remove_document_information(aw.RemoveDocumentInformationType.ALL)
    elif mask:
        for kind in DOCUMENT_INFORMATION_TYPES.values():
            if kind != aw.RemoveDocumentInformationType.ALL and mask & kind:
                doc.remove_document_information(kind)
    doc.save(str(path), aw.SaveFormat.DOCX)
    return True


def import_from_file(
    filename: str, load_format: Optional[str] = None, password: Optional[str] = None
) -> Tuple[str, str]:
    if not str(filename).strip():
        raise ValueError('filename must not be blank')
    root = get_data_dir().resolve()
    src_path = (root / filename).resolve()
    if not src_path.is_relative_to(root):
        raise ValueError('Source file must be inside the data directory')
    if not src_path.exists():
        raise FileNotFoundError(f'Source file not found: {filename}')
    if not src_path.is_file():
        raise ValueError(f'Source path is not a file: {filename}')

    if password is not None and (not isinstance(password, str) or not password.strip()):
        raise ValueError('password must be a non-blank string')

    if load_format is None:
        expected = {'.hwp': aw.LoadFormat.HWP, '.wpd': aw.LoadFormat.WORD_PERFECT}.get(
            src_path.suffix.lower()
        )
    else:
        key = (
            load_format.strip().lower().replace('-', '_').replace(' ', '_')
            if isinstance(load_format, str)
            else ''
        )
        formats = {
            'hwp': aw.LoadFormat.HWP,
            'word_perfect': aw.LoadFormat.WORD_PERFECT,
            'odt': aw.LoadFormat.ODT,
        }
        if key not in formats:
            raise ValueError("load_format must be 'hwp', 'word_perfect', 'odt' or omitted")
        expected = formats[key]

    if load_format is None and password is None:
        doc = aw.Document(str(src_path))
    else:
        options = aw.loading.LoadOptions()
        if load_format is not None:
            options.load_format = expected
        if password is not None:
            options.password = password
        doc = aw.Document(str(src_path), options)

    if load_format is None and doc.original_load_format == aw.LoadFormat.HTML:
        apply_word_html_formatting(doc, src_path)

    # Aspose can detect another format even with an explicit load hint.
    if expected is not None and doc.original_load_format != expected:
        if expected == aw.LoadFormat.ODT:
            raise ValueError('Expected an ODT document')
        if expected == aw.LoadFormat.HWP:
            raise ValueError('Expected an HWP 5.0 binary document')
        raise ValueError('Expected a WordPerfect 6.x or later document')

    doc_id = str(uuid.uuid4())
    dst = docx_path(doc_id)
    with NamedTemporaryFile(dir=dst.parent, delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        doc.save(str(temp_path), aw.SaveFormat.DOCX)
        temp_path.replace(dst)
    finally:
        temp_path.unlink(missing_ok=True)
    return doc_id, src_path.name


def copy(doc_id: str) -> str:
    src = ensure_path(str(doc_id))
    new_id = str(uuid.uuid4())
    dst = docx_path(new_id)
    doc = aw.Document(str(src))
    doc.save(str(dst), aw.SaveFormat.DOCX)
    return new_id


def save_as_new(doc_id: str, name: Optional[str] = None, fmt: str = 'docx') -> Tuple[str, str]:
    src_path = ensure_path(str(doc_id))
    new_id = str(uuid.uuid4())
    new_name = name or f'document.{fmt or "docx"}'
    doc = aw.Document(str(src_path))
    dst_path = docx_path(new_id)
    doc.save(str(dst_path), aw.SaveFormat.DOCX)
    return new_id, new_name


def get_document_path(doc_id: str) -> str:
    return str(ensure_path(str(doc_id)))


def get_document_bytes(doc_id: str) -> bytes:
    p = ensure_path(str(doc_id))
    return p.read_bytes()


def delete(doc_id: str) -> bool:
    path = ensure_path(str(doc_id))
    path.unlink()
    return True


def document_exists(doc_id: str) -> bool:
    return docx_path(str(doc_id)).exists()


def cleanup_data_dir() -> int:
    count = 0
    for p in get_data_dir().glob('*.docx'):
        p.unlink()
        count += 1
    return count


def merge(
    source_ids: List[str],
    append_document_with_new_page: Optional[bool] = None,
    resolve_theme_colors: Optional[bool] = None,
) -> str:
    if not source_ids:
        raise ValueError('sourceIds must be non-empty')
    first_path = ensure_path(source_ids[0])
    result_doc = aw.Document(str(first_path))
    import_format_options: Optional[aw.ImportFormatOptions] = None
    if resolve_theme_colors:
        import_format_options = aw.ImportFormatOptions()
        import_format_options.resolve_theme_colors = True
        for sid in source_ids[1:]:
            p = ensure_path(sid)
            src = aw.Document(str(p))
            for section_index in range(src.sections.count):
                section = src.sections[section_index]
                imported_section = result_doc.import_node(
                    src_node=section,
                    is_import_children=True,
                    import_format_mode=aw.ImportFormatMode.KEEP_SOURCE_FORMATTING,
                    import_format_options=import_format_options,
                )
                result_doc.sections.add(imported_section)
        new_id = str(uuid.uuid4())
        dst = docx_path(new_id)
        result_doc.save(str(dst))
        return new_id
    if append_document_with_new_page is not None:
        import_format_options = aw.ImportFormatOptions()
        import_format_options.append_document_with_new_page = append_document_with_new_page
    for sid in source_ids[1:]:
        p = ensure_path(sid)
        src = aw.Document(str(p))
        if import_format_options is None:
            result_doc.append_document(src, aw.ImportFormatMode.KEEP_SOURCE_FORMATTING)
            continue
        result_doc.append_document(
            src,
            aw.ImportFormatMode.KEEP_SOURCE_FORMATTING,
            import_format_options,
        )
    new_id = str(uuid.uuid4())
    dst = docx_path(new_id)
    result_doc.save(str(dst))
    return new_id
