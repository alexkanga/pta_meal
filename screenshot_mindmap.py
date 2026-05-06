import asyncio
import os
from playwright.async_api import async_playwright

async def mindmap_to_png(html_path, png_path):
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(
            viewport={'width': 1800, 'height': 1200},
            device_scale_factor=2
        )
        await page.goto(f'file://{html_path}', wait_until='networkidle')
        await page.wait_for_timeout(800)

        el = page.locator('#mindmap')
        bbox = await el.bounding_box()
        if not bbox:
            print('❌ #mindmap element not found')
            await browser.close()
            return

        # First expansion: ensure content is not clipped
        expand_w = max(1800, int(bbox['width'] + 200))
        expand_h = int(bbox['height'] + 200)
        await page.set_viewport_size({'width': expand_w, 'height': expand_h})
        await page.wait_for_timeout(300)

        # Draw connectors
        await page.evaluate('if(typeof drawAllLines==="function") drawAllLines()')
        await page.wait_for_timeout(300)

        # Second contraction: trim to actual content
        trim = await page.evaluate('''() => {
            const map = document.getElementById('mindmap');
            const nodes = map.querySelectorAll('.root-node,.branch-node,.sub-node,.leaf,.deep-node,.map-title');
            const mapRect = map.getBoundingClientRect();
            let maxR = 0, maxB = 0;
            nodes.forEach(n => {
                const r = n.getBoundingClientRect();
                maxR = Math.max(maxR, r.right - mapRect.left);
                maxB = Math.max(maxB, r.bottom - mapRect.top);
            });
            return { contentW: Math.ceil(maxR) + 120, contentH: Math.ceil(maxB) + 120 };
        }''')

        final_w = max(trim['contentW'], 1600)
        final_h = trim['contentH']
        await page.set_viewport_size({'width': final_w, 'height': final_h})
        await page.wait_for_timeout(200)

        # Redraw connectors after viewport change
        await page.evaluate('if(typeof drawAllLines==="function") drawAllLines()')
        await page.wait_for_timeout(300)

        await el.screenshot(path=png_path)
        await browser.close()

        size_kb = os.path.getsize(png_path) / 1024
        print(f'✅ {png_path} ({size_kb:.0f} KB) — {final_w}×{final_h}px viewport')

if __name__ == '__main__':
    html = '/home/z/my-project/architecture_mindmap.html'
    png = '/home/z/my-project/architecture_diagram.png'
    asyncio.run(mindmap_to_png(html, png))
