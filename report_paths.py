#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Path helpers shared by the GUI and CLI.

The published layout keeps templates and reports inside the repository:

    templates/电赛报告模板.docx
    reports/<题号>/<题号>报告.docx

For the original local layout (../电赛), the path helpers fall back to the
legacy directory when the local reports directory is still empty.
"""

import os
import re
import sys

APP_ROOT = os.path.dirname(os.path.abspath(__file__))
LOCAL_REPORTS = os.path.join(APP_ROOT, 'reports')
LEGACY_REPORTS = os.path.join(os.path.dirname(APP_ROOT), '电赛')
LOCAL_TEMPLATE = os.path.join(APP_ROOT, 'templates', '电赛报告模板.docx')
LEGACY_TEMPLATE = os.path.join(LEGACY_REPORTS, '电赛报告模板.docx')

_INVALID_NAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def sanitize_filename_component(value):
    """Return a single safe path component for a report folder/file name."""
    text = str(value or '').strip()
    text = _INVALID_NAME_CHARS.sub('_', text)
    text = text.strip(' .')
    if text in ('', '.', '..'):
        return ''
    return text


def normalize_report_name(value):
    """Normalize a report name and drop a trailing .docx if present."""
    text = sanitize_filename_component(value)
    if text.lower().endswith('.docx'):
        text = text[:-5].rstrip(' .')
    return text


def _has_report_content(path):
    try:
        with os.scandir(path) as entries:
            for entry in entries:
                if entry.name != '.gitkeep':
                    return True
    except OSError:
        return False
    return False


def report_dir():
    """Directory where generated reports are stored."""
    override = os.environ.get('NUEDC_REPORT_DIR')
    if override:
        return os.path.abspath(os.path.expanduser(override))
    if _has_report_content(LOCAL_REPORTS):
        return LOCAL_REPORTS
    if os.path.isdir(LEGACY_REPORTS):
        return LEGACY_REPORTS
    return LOCAL_REPORTS


def template_path():
    """Path to the .docx template used to build reports."""
    override = os.environ.get('NUEDC_REPORT_TEMPLATE')
    if override:
        return os.path.abspath(os.path.expanduser(override))
    if os.path.isfile(LOCAL_TEMPLATE):
        return LOCAL_TEMPLATE
    if os.path.isfile(LEGACY_TEMPLATE):
        return LEGACY_TEMPLATE
    return LOCAL_TEMPLATE


def config_dir():
    """Per-user directory for last_config.json and other local state."""
    override = os.environ.get('NUEDC_CONFIG_DIR')
    if override:
        return os.path.abspath(os.path.expanduser(override))
    if os.name == 'nt':
        base = os.environ.get('APPDATA') or os.path.expanduser('~')
    elif sys.platform == 'darwin':
        base = os.path.join(os.path.expanduser('~'), 'Library', 'Application Support')
    else:
        base = os.environ.get('XDG_CONFIG_HOME') or os.path.join(os.path.expanduser('~'), '.config')
    return os.path.join(base, 'NUEDCReportAssistant')
