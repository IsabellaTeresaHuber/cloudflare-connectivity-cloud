import asyncio
import urllib.parse
from pathlib import Path
from playwright.async_api import async_playwright

async def html_to_pdf():
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page()
        
        # Load the HTML file using proper path handling
        html_file = Path('/Users/isabellahuber/CascadeProjects/2048/MSSP vs. Paygo/sovereignty.html').resolve()
        file_url = html_file.as_uri()
        await page.goto(file_url)
        
        # Generate PDF
        await page.pdf(
            path='/Users/isabellahuber/CascadeProjects/2048/MSSP vs. Paygo/Cloudflare-Data-Sovereignty-Infinigate.pdf',
            format='A4',
            print_background=True,
            margin={
                'top': '0mm',
                'right': '0mm',
                'bottom': '0mm',
                'left': '0mm'
            }
        )
        
        await browser.close()
        print("PDF erfolgreich erstellt: Cloudflare-Data-Sovereignty-Infinigate.pdf")

if __name__ == '__main__':
    asyncio.run(html_to_pdf())
