#!/usr/bin/env python3
from __future__ import annotations

from ..rules_common import RuleSpec, build_app_rule_registry
from . import page
from . import header_footer
from . import table
from . import text_style
from . import paragraph
from . import drawing_picture
from . import chart
from . import document_misc
from . import document_wide

RULE_REGISTRY: dict[str, RuleSpec] = build_app_rule_registry([
    page.RULE_SPECS,
    header_footer.RULE_SPECS,
    table.RULE_SPECS,
    text_style.RULE_SPECS,
    paragraph.RULE_SPECS,
    drawing_picture.RULE_SPECS,
    chart.RULE_SPECS,
    document_misc.RULE_SPECS,
    document_wide.RULE_SPECS,
])
