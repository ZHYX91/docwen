"""Machine PDF page contracts use the same budget as execution."""

import pytest

from docwen_application.conversion_capabilities import CAPABILITY_BY_ID
from docwen_application.conversion_contracts import PDF_SPLIT_CUSTOM_CAPABILITY_ID, ConversionServiceError
from docwen_application.conversion_options import resolve_conversion_options
from docwen_core.page_selection import MAX_PDF_SPLIT_PAGES

pytestmark = pytest.mark.unit
_PARTITION = CAPABILITY_BY_ID[PDF_SPLIT_CUSTOM_CAPABILITY_ID]


def test_partition_advertises_and_accepts_the_full_page_budget_in_caller_order() -> None:
    rule = _PARTITION.options_schema["properties"]["pages"]
    assert rule["maxItems"] == rule["items"]["maximum"] == MAX_PDF_SPLIT_PAGES
    assert rule["minItems"] == rule["items"]["minimum"] == 1
    assert rule["uniqueItems"] is True
    pages = list(range(MAX_PDF_SPLIT_PAGES, 0, -1))
    assert resolve_conversion_options({"pages": pages}, _PARTITION)["pages"] == pages


@pytest.mark.parametrize("pages", [[], [0], [MAX_PDF_SPLIT_PAGES + 1], [3, 1, 3], [True], [1.0], [[]], [{}]])
def test_partition_rejects_invalid_pages_before_execution(pages: list[object]) -> None:
    with pytest.raises(ConversionServiceError) as error:
        resolve_conversion_options({"pages": pages}, _PARTITION)
    assert error.value.code == "option_value_invalid"
    assert error.value.details == {"option_key": "pages"}


def test_partition_checks_length_before_visiting_pages() -> None:
    class OversizedPages(list[int]):
        def __iter__(self):
            pytest.fail("oversized selection should fail before reading any items")

    with pytest.raises(ConversionServiceError) as error:
        resolve_conversion_options({"pages": OversizedPages(range(MAX_PDF_SPLIT_PAGES + 1))}, _PARTITION)
    assert error.value.code == "option_value_invalid"
