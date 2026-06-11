"""
axeane_navigator.py
Deterministic navigation to Saisie des écritures in the Axeane Kompta PWA.
Called by the agent before starting journal entry automation.
"""

from __future__ import annotations
import asyncio
import logging
import os
from playwright.async_api import async_playwright, Page, Browser

logger = logging.getLogger(__name__)

CDP_URL         = "http://localhost:9222"
PWA_ORIGIN      = "axeane"
ENTREPRISE_NAME = "CPR"
EXERCICE_NAME   = "EX 2026"

# Read from env so credentials are never hardcoded in source
AXEANE_USER     = os.environ.get("AXEANE_USER", "RIHAB1")
AXEANE_PASSWORD = os.environ.get("AXEANE_PASSWORD", "")


async def _ensure_logged_in(page: Page) -> None:
    """
    If the login page is visible, fill credentials and click Connexion.
    Cloudflare Turnstile is bypassed because Edge autofills and the
    persistent profile usually carries a valid session cookie.
    If the challenge is still active, we wait up to 15s for it to self-resolve.
    """
    # Check if login form is present
    login_form = page.locator("input[placeholder*='dentifiant'], input[name*='login'], input[name*='username']")
    if await login_form.count() == 0:
        return  # Already authenticated

    logger.info("Login page detected — filling credentials")

    # Fill identifiant
    await login_form.first.fill(AXEANE_USER)

    # Fill mot de passe
    await page.locator("input[type='password']").fill(AXEANE_PASSWORD)

    # Wait for Turnstile to auto-verify (it usually resolves on its own within ~5s
    # when the browser profile is recognised as legitimate)
    try:
        await page.wait_for_function(
            """() => {
                const iframe = document.querySelector('iframe[src*="turnstile"], iframe[src*="challenges.cloudflare"]');
                if (!iframe) return true;  // no challenge, good
                // Turnstile sets a hidden input with a token when solved
                return !!document.querySelector('input[name="cf-turnstile-response"][value]:not([value=""])');
            }""",
            timeout=15_000,
        )
        logger.info("Turnstile resolved")
    except Exception:
        logger.warning("Turnstile did not auto-resolve in 15s — attempting login anyway")

    await page.get_by_role("button", name="Connexion").click()

    # Wait for the dashboard to appear (login redirect)
    await page.wait_for_url(lambda url: "login" not in url.lower(), timeout=20_000)
    logger.info("Login successful")


async def _select_context(page: Page, entreprise: str, exercice: str) -> None:
    await page.locator("mat-select, select").first.click()
    await page.get_by_role("option", name=entreprise).click()
    await page.locator("mat-select, select").nth(1).click()
    await page.get_by_role("option", name=exercice).click()
    logger.info("Context set: %s / %s", entreprise, exercice)


async def _open_saisie_ecritures(page: Page) -> None:
    await page.get_by_text("Comptabilité générale", exact=True).click()
    await page.get_by_text("Saisie des écritures", exact=True).click()
    logger.info("Navigated to Saisie des écritures")


async def navigate_to_saisie(
    entreprise: str = ENTREPRISE_NAME,
    exercice: str   = EXERCICE_NAME,
    cdp_url: str    = CDP_URL,
) -> None:
    async with async_playwright() as pw:
        browser: Browser = await pw.chromium.connect_over_cdp(cdp_url)
        all_pages = [p for ctx in browser.contexts for p in ctx.pages]

        page: Page | None = None
        for p in all_pages:
            if PWA_ORIGIN in p.url.lower():
                page = p
                break
        if page is None:
            page = all_pages[0] if all_pages else browser.contexts[0].pages[0]

        await page.bring_to_front()
        await _ensure_logged_in(page)
        await _select_context(page, entreprise, exercice)
        await _open_saisie_ecritures(page)


def run_navigation(
    entreprise: str = ENTREPRISE_NAME,
    exercice: str   = EXERCICE_NAME,
    cdp_url: str    = CDP_URL,
) -> None:
    """Sync wrapper — call this from the agent task handler."""
    asyncio.run(navigate_to_saisie(entreprise, exercice, cdp_url))
