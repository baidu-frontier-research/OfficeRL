"""Where the Common Crawl corpus lives: crawled Office documents rendered to page-image sets.

taskgen.core.crawl_commoncrawl produces the sets; taskgen.synth_doc.style_reference picks
one set's screenshots per initial document, and taskgen.real_doc.fetch_real_docs reuses each set's
``original.<suffix>`` instead of fetching the file again.
"""

from pathlib import Path

DEFAULT_CC_DATA_ROOT = Path(__file__).resolve().parents[1] / "commoncrawl_data"
