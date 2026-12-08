#!/usr/bin/env python3
from __future__ import annotations

from ..rules_common import RuleSpec, build_app_rule_registry
from . import cell
from . import sheet
from . import table_pivot
from . import chart
from . import formula_formatting
from . import drawing_misc
from . import data_validation
from . import sparkline
from . import protection

RULE_REGISTRY: dict[str, RuleSpec] = build_app_rule_registry([
    cell.RULE_SPECS,
    sheet.RULE_SPECS,
    table_pivot.RULE_SPECS,
    chart.RULE_SPECS,
    formula_formatting.RULE_SPECS,
    drawing_misc.RULE_SPECS,
    data_validation.RULE_SPECS,
    sparkline.RULE_SPECS,
    protection.RULE_SPECS,
])
