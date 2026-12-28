"""Smoke-test the generated Read the Docs site with a single isolated Chromium session."""

import functools
import http.server
import os
import threading
from pathlib import Path

from playwright.sync_api import sync_playwright


def check_page(page, root, language):
    german = language == "de"
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.on("response", lambda response: errors.append(response.url) if response.status >= 400 else None)
    page.emulate_media(color_scheme="light")
    page.goto(root)
    assert page.locator("html.dark").count() == 1
    assert page.locator("html").get_attribute("lang") == language
    assert page.locator(".vba-languages [aria-current]").inner_text() == language.upper()
    default = "installed" if page.locator(".vba-edition.dev").count() else "uvx"
    assert page.locator(f'.setup [data-run="{default}"]').get_attribute("aria-pressed") == "true"
    assert page.locator(".vba-picker").count() == 0
    for app in ("excel", "word", "powerpoint", "access"):
        page.locator(f'.setup [data-tool="{app}"]').click()
        tool = f"{app}-vba"
        for mode, command in (("uvx", f"uvx {tool}"), ("installed", tool), ("exe", f".\\{tool}.exe")):
            page.locator(f'.setup [data-run="{mode}"]').click()
            assert page.locator("pre.cmd").first.inner_text().startswith(f"PS> {command} edit ")

    page.locator(".vba-actions a").first.click()
    page.wait_for_load_state("domcontentloaded")
    assert page.locator('.setup [data-tool="access"]').get_attribute("aria-pressed") == "true"
    assert page.locator('.setup [data-run="exe"]').get_attribute("aria-pressed") == "true"
    terminal = page.locator(".term[data-cast]").first
    terminal.get_by_role("button", name="Abspielen" if german else "Replay").click()
    terminal.get_by_role("button", name="Überspringen" if german else "Skip").click()
    assert terminal.locator(".term-body").inner_text().strip()

    page.set_viewport_size({"width": 390, "height": 844})
    for path in ("", "quickstart.html", "config-gen.html", "search.html"):
        page.goto(root + path)
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth"), path
        if path == "config-gen.html":
            for name in ("config-gen.png", "config-gen-references.png"):
                shot = page.locator(f'.shot img[src="_static/img/{name}"]')
                shot.scroll_into_view_if_needed()
                shot.evaluate("img => img.decode()")
                assert shot.evaluate("""img => img.naturalWidth === Number(img.getAttribute("width"))
                    && img.naturalHeight === Number(img.getAttribute("height"))"""), name
                shot.click()
                assert page.locator("dialog.vba-zoom[open] img").get_attribute("src").endswith("/" + name)
                page.keyboard.press("Escape")
        # The hosted add-on fires this event after the theme has loaded.
        assert page.evaluate("""() => {
            let requests = 0;
            document.addEventListener("readthedocs-search-show", () => requests++);
            document.dispatchEvent(new CustomEvent("readthedocs-addons-data-ready"));
            document.querySelector(".searchbox input").dispatchEvent(new Event("focusin"));
            return requests === 1;
        }"""), path
    page.goto(root + "search.html?q=" + ("schnelleinstieg" if german else "quickstart"))
    page.locator('#search-results a[href*="quickstart.html"]').first.wait_for(state="attached")
    if german:
        page.locator(".search-summary").filter(has_text="gefunden").wait_for()
    assert not errors, errors


def check_switch(page, base, version):
    suffix = f"/{version}/quickstart.html?app=word&run=exe#edit"
    page.set_viewport_size({"width": 390, "height": 844})
    page.goto(base + "en" + suffix)
    for code, title in (("de", "Schnelleinstieg"), ("en", "Quickstart")):
        page.locator(f'.vba-languages a[hreflang="{code}"]').click()
        # The setup script applies the query string on DOMContentLoaded.
        page.wait_for_url(base + code + suffix, wait_until="domcontentloaded")
        assert page.locator("h1").inner_text().startswith(title)
        assert page.locator('.setup [data-tool="word"]').get_attribute("aria-pressed") == "true"
        assert page.locator('.setup [data-run="exe"]').get_attribute("aria-pressed") == "true"
        assert page.locator("#edit").count() == 1


def main():
    site = Path(os.environ["READTHEDOCS_OUTPUT"]) / "html"
    version = os.environ.get("READTHEDOCS_VERSION", "latest")
    both = (site / "en" / version / "index.html").is_file()
    if not both and not (site / "index.html").is_file():
        raise ValueError(f"Build the hosted edition first. No documentation in {site}")
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=str(site))
    with http.server.ThreadingHTTPServer(("127.0.0.1", 0), handler) as server, sync_playwright() as pw:
        threading.Thread(target=server.serve_forever, daemon=True).start()
        try:
            with pw.chromium.launch() as browser:
                base = f"http://127.0.0.1:{server.server_port}/"
                if both:
                    for code in ("en", "de"):
                        check_page(browser.new_page(), f"{base}{code}/{version}/", code)
                    check_switch(browser.new_page(), base, version)
                else:
                    check_page(browser.new_page(), base, os.environ.get("READTHEDOCS_LANGUAGE", "en"))
        finally:
            server.shutdown()
    print("Documentation controls, recordings, mobile layout and search passed.")


if __name__ == "__main__":
    main()
