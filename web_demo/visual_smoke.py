"""Visual and interaction smoke test for the standalone Pandas web demo."""
from pathlib import Path
from io import BytesIO
import shutil
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook

out = Path("qa-screenshots")
out.mkdir(exist_ok=True)
with sync_playwright() as p:
    executable = next((path for name in ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser"] if (path := shutil.which(name))), None)
    browser = p.chromium.launch(headless=True, executable_path=executable, args=["--no-sandbox"])
    page = browser.new_page(viewport={"width": 1440, "height": 900}, device_scale_factor=1, accept_downloads=True)
    errors = []
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.goto("http://127.0.0.1:18754/")
    page.wait_for_function("document.querySelector('#state').textContent === 'Processado com Pandas'")
    assert page.locator("#retained").inner_text() == "8"
    assert page.locator(".hero h1 span").evaluate("(el) => getComputedStyle(el).color") == "rgb(153, 77, 56)"
    page.screenshot(path=out / "pandas-cover.png")
    page.select_option("#dataset", "all")
    page.select_option("#group", "Categoria")
    page.wait_for_function("document.querySelector('#original').textContent === '18' && document.querySelector('#retained').textContent === '14' && document.querySelector('#shown').textContent.startsWith('3 linhas')")
    page.screenshot(path=out / "pandas-grouped.png")
    page.click("#tabOriginal")
    assert page.locator("#shown").inner_text().startswith("18 linhas")
    page.click("#reset")
    page.wait_for_function("document.querySelector('#retained').textContent === '8'")
    with page.expect_download() as info:
        page.click("#download")
    download = info.value
    assert download.suggested_filename == "vendas_tratadas.xlsx"
    workbook = load_workbook(BytesIO(download.path().read_bytes()), read_only=True)
    assert workbook.sheetnames == ["Dados tratados", "Dados originais", "Histórico"]
    workbook.close()
    page.set_viewport_size({"width": 375, "height": 812})
    page.wait_for_function("document.documentElement.scrollWidth <= innerWidth + 1", timeout=5000)
    assert page.locator("#download").is_enabled()
    page.screenshot(path=out / "pandas-mobile.png", full_page=True)
    assert not errors, errors
    browser.close()
print("Visual, transformations, Excel download and mobile smoke tests passed.")
