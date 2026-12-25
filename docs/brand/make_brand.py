"""Renders the ribbon icons and brand images. Needs: pip install playwright, and Microsoft Edge."""
import pathlib
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[2]
LINE, CORAL, TEAL = "#5A6472", "#F4603E", "#12A594"


def svg(body, box=32):
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {box} {box}" fill="none" stroke-linecap="round" stroke-linejoin="round">{body}</svg>'


def node(x, y, r=2.5, col=CORAL):
    return f'<rect x="{x - r}" y="{y - r}" width="{2 * r}" height="{2 * r}" rx=".8" fill="#fff" stroke="{col}" stroke-width="1.8"/>'


ICONS = {
    # picture with an arrow going in
    "import": f'<path d="M18 5H7a3 3 0 0 0-3 3v16a3 3 0 0 0 3 3h18a3 3 0 0 0 3-3v-9" stroke="{LINE}" stroke-width="1.8"/>'
              f'<path d="M5 23.5l6.5-7 5 5 3-3 7.5 6.5" stroke="{LINE}" stroke-width="1.8"/>'
              f'<path d="M24.5 3.5v8.6M20.6 8.6l3.9 3.9 3.9-3.9" stroke="{CORAL}" stroke-width="2.3"/>',
    # curve with anchor points
    "make": f'<path d="M5.5 24.5C5.5 9 26.5 23 26.5 7.5" stroke="{LINE}" stroke-width="2.2"/>'
            f'<path d="M5.5 24.5V11.5M26.5 7.5v13" stroke="{CORAL}" stroke-width="1.4"/>'
            f'<circle cx="5.5" cy="10" r="2.1" fill="{CORAL}"/><circle cx="26.5" cy="22" r="2.1" fill="{CORAL}"/>'
            + node(5.5, 25, 2.7) + node(26.5, 7, 2.7),
    # two matching shapes picked out of three
    "similar": f'<rect x="4" y="4" width="10" height="10" rx="2.2" fill="{CORAL}"/>'
               f'<rect x="4" y="18" width="10" height="10" rx="2.2" fill="{CORAL}"/>'
               f'<circle cx="23" cy="9" r="5" stroke="{LINE}" stroke-width="1.8"/>'
               f'<path d="M18.5 17.2l9.3 4-4 1.5-1.7 4z" fill="{LINE}" stroke="{LINE}" stroke-width="1.6"/>',
    # named objects in a list
    "list": f'<rect x="4" y="4.6" width="6" height="6" rx="1.4" fill="{CORAL}"/><circle cx="7" cy="16" r="3" fill="{TEAL}"/>'
            f'<path d="M7 21.6l3.4 5.8H3.6z" fill="{LINE}" stroke="{LINE}" stroke-width=".8"/>'
            f'<path d="M15 7.6h13M15 16h13M15 24.6h9" stroke="{LINE}" stroke-width="2.1"/>',
    # separate shapes held together by one selection frame
    "combine": f'<path d="M9 5.5h14M9 26.5h14M5.5 9v14M26.5 9v14" stroke="{CORAL}" stroke-width="1.6"/>'
               f'<circle cx="13" cy="13.2" r="3.4" fill="{LINE}"/><rect x="15.6" y="15.4" width="7" height="7" rx="1.6" fill="{TEAL}"/>'
               + node(5.5, 5.5) + node(26.5, 5.5) + node(5.5, 26.5) + node(26.5, 26.5),
    # keyboard
    "keys": f'<rect x="3" y="8" width="26" height="16.5" rx="3" stroke="{LINE}" stroke-width="1.8"/>'
            f'<path d="M8 13h.01M13.3 13h.01M18.7 13h.01M24 13h.01M8 19.6h.01M24 19.6h.01" stroke="{LINE}" stroke-width="2.8"/>'
            f'<path d="M12.6 19.6h6.8" stroke="{CORAL}" stroke-width="2.8"/>',
    # globe
    "lang": f'<circle cx="16" cy="16" r="12" stroke="{LINE}" stroke-width="1.8"/>'
            f'<path d="M16 4c-3.6 3.4-5.4 7.4-5.4 12s1.8 8.6 5.4 12c3.6-3.4 5.4-7.4 5.4-12S19.6 7.4 16 4z" stroke="{CORAL}" stroke-width="1.8"/>'
            f'<path d="M4.6 12h22.8M4.6 20h22.8" stroke="{LINE}" stroke-width="1.8"/>',
    # round arrow with a download arrow inside
    "update": f'<path d="M27.2 18.6A11.5 11.5 0 1 1 24.6 8.4" stroke="{LINE}" stroke-width="1.8"/><path d="M25.4 3.4v5.6h-5.6" stroke="{LINE}" stroke-width="1.8"/>'
              f'<path d="M16 10.6v9.8M11.8 16.4l4.2 4.2 4.2-4.2" stroke="{CORAL}" stroke-width="2.3"/>',
}

LOGO = '''<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop stop-color="#1E2B4D"/><stop offset="1" stop-color="#0B1224"/></linearGradient>
<linearGradient id="c" x1="0" y1="1" x2="1" y2="0"><stop stop-color="#FF8A5C"/><stop offset="1" stop-color="#F4502E"/></linearGradient></defs>
<rect width="128" height="128" rx="30" fill="url(#g)"/><rect x=".75" y=".75" width="126.5" height="126.5" rx="29.25" stroke="#fff" stroke-opacity=".12" stroke-width="1.5"/>
<path d="M32 92V42M96 36v50" stroke="#5EEAD4" stroke-width="3"/><circle cx="32" cy="40" r="6" fill="#5EEAD4"/><circle cx="96" cy="88" r="6" fill="#5EEAD4"/>
<path d="M32 92C32 30 96 98 96 36" stroke="url(#c)" stroke-width="10"/>
<rect x="22" y="82" width="20" height="20" rx="5" fill="#fff"/><rect x="86" y="26" width="20" height="20" rx="5" fill="#fff"/>'''


def main():
    (ROOT / "docs/brand/logo.svg").write_text(svg(LOGO, 128) + "\n", encoding="utf-8")
    with sync_playwright() as p:
        b = p.chromium.launch(channel="msedge")
        page = b.new_page()
        for name, body in ICONS.items():
            for px in (32, 40, 48, 64):
                page.set_viewport_size({"width": px, "height": px})
                page.set_content(f'<body style="margin:0">{svg(body).replace("<svg", f"<svg width={px} height={px} style=display:block", 1)}')
                page.screenshot(path=str(ROOT / f"src/icons/{name}-{px}.png"), omit_background=True)
        page.set_viewport_size({"width": 512, "height": 512})
        page.set_content(f'<body style="margin:0">{svg(LOGO, 128).replace("<svg", "<svg width=512 height=512 style=display:block", 1)}')
        page.screenshot(path=str(ROOT / "docs/brand/logo.png"), omit_background=True)
        b.close()


if __name__ == "__main__":
    main()
