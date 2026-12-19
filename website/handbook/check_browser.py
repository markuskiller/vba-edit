"""Smoke-test the generated Read the Docs site with a single isolated Chromium session."""

import functools
import http.server
import os
import threading
from pathlib import Path

from playwright.sync_api import sync_playwright


def check_page(page, root):
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.on("response", lambda response: errors.append(response.url) if response.status >= 400 else None)
    page.emulate_media(color_scheme="light")
    page.goto(root)
    assert page.locator("html.dark").count() == 1
    assert page.locator('.setup [data-run="uvx"]').get_attribute("aria-pressed") == "true"
    assert page.locator(".vba-picker").count() == 0
    for app in ("excel", "word", "powerpoint", "access"):
        page.locator(f'.setup [data-tool="{app}"]').click()
        tool = f"{app}-vba"
        for mode, command in (("uvx", f"uvx {tool}"), ("installed", tool), ("exe", f".\\{tool}.exe")):
            page.locator(f'.setup [data-run="{mode}"]').click()
            assert page.locator("pre.cmd").first.inner_text().startswith(f"PS> {command} edit ")

    page.locator(".vba-actions a").first.click()
    assert page.locator('.setup [data-tool="access"]').get_attribute("aria-pressed") == "true"
    assert page.locator('.setup [data-run="exe"]').get_attribute("aria-pressed") == "true"
    terminal = page.locator(".term[data-cast]").first
    terminal.get_by_role("button", name="Replay").click()
    terminal.get_by_role("button", name="Skip").click()
    assert terminal.locator(".term-body").inner_text().strip()

    page.set_viewport_size({"width": 390, "height": 844})
    for path in ("", "quickstart.html", "search.html"):
        page.goto(root + path)
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth"), path
        # The hosted add-on fires this event after the theme has loaded.
        assert page.evaluate("""() => {
            let requests = 0;
            document.addEventListener("readthedocs-search-show", () => requests++);
            document.dispatchEvent(new CustomEvent("readthedocs-addons-data-ready"));
            document.querySelector(".searchbox input").dispatchEvent(new Event("focusin"));
            return requests === 1;
        }"""), path
    page.goto(root + "search.html?q=quickstart")
    page.locator('#search-results a[href*="quickstart.html"]').first.wait_for(state="attached")
    assert not errors, errors


def main():
    site = Path(os.environ["READTHEDOCS_OUTPUT"]) / "html"
    if not (site / "index.html").is_file():
        raise ValueError(f"Build the hosted edition first. No index.html in {site}")
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=str(site))
    with http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler) as server, sync_playwright() as pw:
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            with pw.chromium.launch() as browser:
                check_page(browser.new_page(), f"http://127.0.0.1:{server.server_port}/")
        finally:
            server.shutdown()
    print("Handbook controls, recordings, mobile layout and search passed.")


if __name__ == "__main__":
    main()
