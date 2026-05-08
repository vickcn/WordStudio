#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
WordStudio file import manager (DOC-only).

This module intentionally exposes only DOC/DOCX/ODT related import/process flow
through ContextParser.docx_parser.
"""

from __future__ import annotations

import logging
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional

try:
    from ContextParser import docx_parser
except Exception:
    try:
        from .ContextParser import docx_parser  # type: ignore
    except Exception:
        docx_parser = None


def _setup_logger() -> logging.Logger:
    logger = logging.getLogger('file_importers')
    if not logger.handlers:
        logger.setLevel(logging.INFO)
        handler = logging.StreamHandler()
        handler.setFormatter(logging.Formatter('[%(levelname)s] %(message)s'))
        logger.addHandler(handler)
    return logger


m_logger = _setup_logger()

m_type_map = {
    '.docx': 'docx',
    '.doc': 'docx',
    '.odt': 'docx',
}


def normalize_source_to_uri(source_input: str, document_id: Optional[str] = None) -> str:
    source_input = (source_input or '').strip()
    if not source_input:
        return f'doc://{document_id}' if document_id else ''
    if '://' in source_input:
        return source_input
    abs_path = os.path.abspath(os.path.expanduser(source_input))
    return f'file://{abs_path.replace(os.sep, "/")}'


@dataclass
class DocumentPathResolver:
    project_root: str = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

    def resolve(
        self,
        document_path: Optional[str],
        document_source_uri: Optional[str] = None,
        document_id: Optional[str] = None,
    ) -> Dict[str, Optional[str]]:
        source_input = document_source_uri or document_path or ''
        payload_source = normalize_source_to_uri(source_input, document_id)
        abs_path = os.path.abspath(document_path) if document_path else None
        return {
            'abs_path': abs_path,
            'document_source_uri': payload_source,
            'payload_source': payload_source,
            'source_key': payload_source,
        }


class FileImportManager:
    def __init__(self):
        self.logger = m_logger

    def get_parser_type(self, file_ext: str) -> str:
        return m_type_map.get(file_ext.lower(), file_ext.lstrip('.').lower())

    def get_parser_module(self, file_ext: str):
        parser_type = self.get_parser_type(file_ext)
        if parser_type == 'docx':
            return docx_parser
        return None

    def import_file(self, file_path: str, file_type: Optional[str] = None, **kwargs) -> Dict[str, Any]:
        file_ext = Path(file_path).suffix.lower()
        parser_type = (file_type or self.get_parser_type(file_ext)).lower()

        if parser_type != 'docx':
            return {
                'success': False,
                'error': f'unsupported parser type in WordStudio: {parser_type}',
                'parser_type': parser_type,
            }

        if docx_parser is None:
            return {
                'success': False,
                'error': 'docx_parser not available',
                'parser_type': 'docx',
            }

        preview_text = ''
        try:
            preview_text = docx_parser.preview(file_path)
        except Exception as e:
            self.logger.warning(f'preview failed: {e}')

        try:
            extract_result = docx_parser.extract(file_path=file_path, **kwargs)
        except Exception as e:
            return {
                'success': False,
                'error': str(e),
                'parser_type': 'docx',
            }

        return {
            'success': True,
            'parser_type': 'docx',
            'file_path': file_path,
            'text': preview_text,
            **extract_result,
        }

    def process_file(
        self,
        ret: Dict[str, Any],
        local_path: Optional[str] = None,
        filename: Optional[str] = None,
        **kwargs,
    ) -> bool:
        file_path = local_path or ret.get('file_path')
        if not file_path:
            ret.update({'success': False, 'error': 'missing file_path'})
            return False

        parser_type = self.get_parser_type(Path(file_path).suffix)
        if parser_type != 'docx':
            ret.update({'success': False, 'error': f'unsupported parser type: {parser_type}'})
            return False

        if docx_parser is None or not hasattr(docx_parser, 'process'):
            ret.update({'success': False, 'error': 'docx process parser unavailable'})
            return False

        try:
            process_result = docx_parser.process(file_path=file_path, **kwargs)
        except Exception as e:
            ret.update({'success': False, 'error': str(e)})
            return False

        full_text = '\n\n'.join(
            c.get('call_prompt', '')
            for c in process_result.get('chunks', [])
            if c.get('call_prompt')
        )

        ret.update(
            {
                'success': True,
                'parser_type': 'docx',
                'file_path': file_path,
                'text': full_text,
                **process_result,
            }
        )
        return True

    def run_stage_extract(
        self,
        local_path: str,
        filename: Optional[str] = None,
        config: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        kwargs = dict(config or {})
        return self.import_file(local_path, **kwargs)

    def run_stage_segment(
        self,
        local_path: str,
        stage_data: Dict[str, Any],
        filename: Optional[str] = None,
        config: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        if docx_parser is None:
            return {'success': False, 'error': 'docx_parser not available'}

        kwargs = dict(config or {})
        unit_paras = stage_data.get('unit_paras', [])
        metadata = stage_data.get('metadata', {})

        try:
            segments = docx_parser.segment(unit_paras=unit_paras, metadata=metadata, **kwargs)
        except Exception as e:
            return {'success': False, 'error': str(e)}

        return {
            'success': True,
            'parser_type': 'docx',
            'file_path': local_path,
            'segments': segments,
            'metadata': metadata,
        }

    def run_stage_chunk(
        self,
        local_path: str,
        stage_data: Dict[str, Any],
        filename: Optional[str] = None,
        config: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        if docx_parser is None:
            return {'success': False, 'error': 'docx_parser not available'}

        kwargs = dict(config or {})
        segments = stage_data.get('segments', [])
        metadata = stage_data.get('metadata', {})

        try:
            chunks = docx_parser.chunk(segments=segments, metadata=metadata, **kwargs)
        except Exception as e:
            return {'success': False, 'error': str(e)}

        return {
            'success': True,
            'parser_type': 'docx',
            'file_path': local_path,
            'chunks': chunks,
            'metadata': metadata,
        }

    def run_stage_process(
        self,
        local_path: str,
        filename: Optional[str] = None,
        config: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        if docx_parser is None:
            return {'success': False, 'error': 'docx_parser not available'}

        kwargs = dict(config or {})
        try:
            result = docx_parser.process(file_path=local_path, **kwargs)
        except Exception as e:
            return {'success': False, 'error': str(e)}

        return {
            'success': True,
            'parser_type': 'docx',
            'file_path': local_path,
            **result,
        }


def detect_file_change(*, path: str, prev_snapshot: Optional[Dict[str, Any]] = None) -> bool:
    if not path or not os.path.exists(path):
        return False
    st = os.stat(path)
    curr = {'mtime': int(st.st_mtime), 'size': int(st.st_size)}
    if not prev_snapshot:
        return True
    return prev_snapshot.get('mtime') != curr['mtime'] or prev_snapshot.get('size') != curr['size']


def detect_folder_change(
    *,
    path: str,
    prev_snapshot: Optional[Dict[str, Any]] = None,
    recursive: bool = True,
    include: Optional[List[str]] = None,
    exclude: Optional[List[str]] = None,
) -> bool:
    if not path or not os.path.exists(path):
        return False
    curr = {'mtime': int(os.path.getmtime(path))}
    if not prev_snapshot:
        return True
    return prev_snapshot.get('mtime') != curr['mtime']


if __name__ == '__main__':
    manager = FileImportManager()
    print('WordStudio DOC-only file_importers ready')
