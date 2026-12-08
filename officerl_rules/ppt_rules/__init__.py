#!/usr/bin/env python3
from __future__ import annotations

from ..rules_common import RuleSpec, build_app_rule_registry
from . import text_slide
from . import media_animation
from . import transition
from . import chart_table
from . import smartart_theme
from . import shape_misc

RULE_REGISTRY: dict[str, RuleSpec] = build_app_rule_registry([
    text_slide.RULE_SPECS,
    media_animation.RULE_SPECS,
    transition.RULE_SPECS,
    chart_table.RULE_SPECS,
    smartart_theme.RULE_SPECS,
    shape_misc.RULE_SPECS,
])
