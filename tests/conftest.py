"""Shared pytest configuration and Excel fixtures.

Test layers (see agent_review/testing_guide.md):
- unit (no marker): no Excel, no API key, no network. Runs by default.
- @pytest.mark.excel: live Excel COM tests. Opt in with --run-excel.
- @pytest.mark.gemini: live Gemini API tests. Opt in with --run-gemini.

Excel tests never touch the user's open workbooks: they start a separate,
hidden Excel instance, create temporary workbooks in it, and close the
workbooks (without saving) and quit the instance afterwards, even when a
test fails.
"""

import sys
from collections.abc import Callable, Iterator
from typing import Any

import pytest

from excel_fixtures import (
    EMPLOYEE_MASTER,
    HR_TEXT_CELLS,
    PRODUCT_CATALOGUE,
    SALES_2026,
    SALES_ORDERS,
    create_workbook,
    environment_for_pid,
    quit_excel,
    start_hidden_excel,
)


def pytest_addoption(parser: pytest.Parser) -> None:
    parser.addoption(
        "--run-excel",
        action="store_true",
        default=False,
        help="run tests that need a live Microsoft Excel instance",
    )
    parser.addoption(
        "--run-gemini",
        action="store_true",
        default=False,
        help="run tests that call the live Gemini API",
    )


def pytest_collection_modifyitems(
    config: pytest.Config, items: list[pytest.Item]
) -> None:
    skip_excel = pytest.mark.skip(reason="needs --run-excel")
    skip_gemini = pytest.mark.skip(reason="needs --run-gemini")

    for item in items:
        if "excel" in item.keywords and not config.getoption("--run-excel"):
            item.add_marker(skip_excel)

        if "gemini" in item.keywords and not config.getoption("--run-gemini"):
            item.add_marker(skip_gemini)


@pytest.fixture(autouse=True)
def clean_undo_history() -> Iterator[None]:
    """The undo history is module-wide; no test may see another's entries."""

    from excella.undo import history

    history.clear()
    yield
    history.clear()


# ---------------------------------------------------------------------------
# Live Excel fixtures
# ---------------------------------------------------------------------------

@pytest.fixture(scope="session")
def excel_app() -> Iterator[Any]:
    """A dedicated, hidden Excel instance for the whole test session."""

    if sys.platform != "win32":
        pytest.skip("Excel COM tests require Windows")

    pytest.importorskip("xlwings")

    try:
        app = start_hidden_excel()
    except Exception as exc:  # noqa: BLE001 - any COM failure means "no Excel"
        pytest.skip(f"Excel is not available: {exc}")

    try:
        yield app
    finally:
        quit_excel(app)


WorkbookFactory = Callable[..., tuple[Any, str]]


@pytest.fixture
def new_workbook(excel_app: Any, tmp_path: Any) -> Iterator[WorkbookFactory]:
    """Create temporary workbooks; all are closed after the test."""

    created: list[Any] = []

    def factory(
        sheets: dict[str, list[list[Any]]],
        *,
        save_as: str | None = None,
        text_cells: dict[str, list[tuple[str, str]]] | None = None,
        active_sheet: str | None = None,
    ) -> tuple[Any, str]:
        book = create_workbook(
            excel_app,
            sheets,
            save_path=str(tmp_path / save_as) if save_as else None,
            text_cells=text_cells,
            active_sheet=active_sheet,
        )
        created.append(book)
        return book, f"{excel_app.pid}:{book.name}"

    yield factory

    for book in created:
        try:
            book.close()
        except Exception:  # noqa: BLE001 - already closed by the test
            pass


@pytest.fixture(scope="session")
def lookup_workbooks(excel_app: Any, tmp_path_factory: Any) -> Iterator[dict[str, Any]]:
    """Read-only Sales and HR workbooks shared by lookup tests.

    Tests must not modify these; tests that mutate data create their own
    workbook with ``new_workbook``.
    """

    folder = tmp_path_factory.mktemp("lookup_books")

    sales = create_workbook(
        excel_app,
        {"Sales": SALES_ORDERS, "Product Catalogue": PRODUCT_CATALOGUE},
        save_path=str(folder / "Excella_Lookup_Sales.xlsx"),
    )
    hr = create_workbook(
        excel_app,
        {"Employee's Master": EMPLOYEE_MASTER},
        save_path=str(folder / "Excella_Lookup_HR.xlsx"),
        text_cells=HR_TEXT_CELLS,
    )

    try:
        yield {
            "app": excel_app,
            "sales": sales,
            "sales_id": f"{excel_app.pid}:{sales.name}",
            "hr": hr,
            "hr_id": f"{excel_app.pid}:{hr.name}",
        }
    finally:
        for book in (sales, hr):
            try:
                book.close()
            except Exception:  # noqa: BLE001
                pass


@pytest.fixture
def sales_2026_book(new_workbook: WorkbookFactory) -> tuple[Any, str]:
    """The Sales_2026 aggregation workbook (fresh per test)."""

    return new_workbook({"Sales_2026": SALES_2026})


@pytest.fixture
def isolated_environment(excel_app: Any, monkeypatch: pytest.MonkeyPatch) -> Callable[[], Any]:
    """Restrict workbook discovery to the test Excel instance.

    search_columns (and anything else reading the environment) will only see
    the temporary test workbooks, never the user's open workbooks.
    """

    def provider() -> Any:
        return environment_for_pid(excel_app.pid)

    import excella.tools.columns as columns

    monkeypatch.setattr(columns, "get_excel_environment", provider)
    return provider
