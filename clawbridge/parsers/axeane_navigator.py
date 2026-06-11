"""
axeane_navigator.py
Deterministic navigation to Saisie des écritures in the Axeane Kompta PWA.
Called by the agent before starting journal entry automation.
"""

from __future__ import annotations
import asyncio
import logging
from playwright.async_api import async_playwright, Page, BrowserContext

logger = logging.getLogger(__name__)

CDP_URL         = "http://localhost:9222"
PWA_ORIGIN      = "http://localhost"          # adjust if different port
ENTREPRISE_NAME = "CPR"
EXERCICE_NAME   = "EX 2026"


async def _select_context(page: Page, entreprise: str, exercice: str) -> None:
    """Pick entreprise + exercice in the DÉFINIR UN CONTEXTE COMPTABLE panel."""
    # Entreprise dropdown
    await page.locator("mat-select, select").first.click()
    await page.get_by_role("option", name=entreprise).click()

    # Exercice dropdown
    await page.locator("mat-select, select").nth(1).click()
    await page.get_by_role("option", name=exercice).click()

    logger.info("Context set: %s / %s", entreprise, exercice)


async def _open_saisie_ecritures(page: Page) -> None:
    """Navigate Comptabilité générale → Saisie des écritures."""
    # Click main menu item
    await page.get_by_text("Comptabilité générale", exact=True).click()
    # Click submenu item
    await page.get_by_text("Saisie des écritures", exact=True).click()
    logger.info("Navigated to Saisie des écritures")


async def navigate_to_saisie(
    entreprise: str = ENTREPRISE_NAME,
    exercice: str   = EXERCICE_NAME,
    cdp_url: str    = CDP_URL,
) -> None:
    """
    Connect to the running Axeane Kompta PWA via CDP and navigate to
    Saisie des écritures for the given entreprise/exercice context.
    """
    async with async_playwright() as pw:
        browser: BrowserContext = await pw.chromium.connect_over_cdp(cdp_url)
        pages = browser.contexts[0].pages if browser.contexts else []

        # Find the Axeane page
        page: Page | None = None
        for p in pages:
            if PWA_ORIGIN in p.url or "axeane" in p.url.lower():
                page = p
                break

        if page is None:
            # Fall back to first available page
            all_pages = [p for ctx in browser.contexts for p in ctx.pages]
            if not all_pages:
                raise RuntimeError(
                    "No pages found. Make sure Axeane Kompta is open "
                    f"and Chrome launched with --remote-debugging-port={cdp_url.split(':')[-1]}"
                )
            page = all_pages[0]

        await page.bring_to_front()
        await _select_context(page, entreprise, exercice)
        await _open_saisie_ecritures(page)


def run_navigation(
    entreprise: str = ENTREPRISE_NAME,
    exercice: str   = EXERCICE_NAME,
    cdp_url: str    = CDP_URL,
) -> None:
    """Sync wrapper — call this from the agent task handler."""
    asyncio.run(navigate_to_saisie(entreprise, exercice, cdp_url))
