import os
import re
import json
import base64
import random
import asyncio
from datetime import datetime, timedelta

from dotenv import load_dotenv
import requests
from playwright.async_api import async_playwright
from pydantic import BaseModel, Field
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.cell.rich_text import TextBlock, CellRichText
from openpyxl.cell.text import InlineFont

load_dotenv()

# DeepSeek (OpenAI-compatible API). `deepseek-flash` = DeepSeek-V4.1-Flash.
DEEPSEEK_MODEL = os.getenv("DEEPSEEK_MODEL", "deepseek-flash")
DEEPSEEK_BASE_URL = os.getenv("DEEPSEEK_BASE_URL", "https://api.deepseek.com")


# ── Pydantic Model ───────────────────────────────────────────────────────────

class PostSummary(BaseModel):
    summary: str = Field(description="A concise 1-2 sentence summary of the LinkedIn post.")


class BatchSummaries(BaseModel):
    summaries: list[str] = Field(
        description="List of concise 1-2 sentence summaries, one per post in the same order they were provided."
    )
    categories: list[str] = Field(
        description="List of event categories, one per post in the same order. Must be one of: 'conferences / keynotes / panels/ tradeshows / awards, webinars', 'sponsorships', 'community engagement', 'sustainability initiatives', 'student / career events', 'public holidays / major celebrations and observances', 'corporate milestones & partnerships', 'financial events', or 'N/A' if the post doesn't fit one of these categories."
    )




# ── Helper: Parse LinkedIn post age into months ──────────────────────────────

def parse_age_to_months(age_text: str) -> float:
    """Convert LinkedIn age text like '2d', '3w', '1mo', '1yr' to months."""
    age_text = age_text.strip().lower()

    match = re.match(r"(\d+)\s*(d|w|mo|yr|y|h|m)", age_text)
    if not match:
        return 0

    num = int(match.group(1))
    unit = match.group(2)

    if unit in ("h", "m"):
        return 0
    elif unit == "d":
        return num / 30
    elif unit == "w":
        return num / 4
    elif unit == "mo":
        return num
    elif unit in ("yr", "y"):
        return num * 12
    return 0


# ── Helpers: fast, resilient element extraction ──────────────────────────────

# LinkedIn's markup now uses hashed class names that change every deploy, so
# match on roles, componentkeys and data-testids instead.
#
# LinkedIn currently serves two different front ends for company feeds, and
# which one you get varies by account/session, so both are supported:
#   - "new" (SDUI): div[role=listitem] cards with componentkeys, no data-urn
#   - "old" (Ember): div.feed-shared-update-v2 cards carrying a data-urn
NEW_CARD_SELECTOR = "div[role='listitem'][componentkey*='update-card']"
OLD_CARD_SELECTOR = "div.feed-shared-update-v2[data-urn]"
POST_CARD_SELECTOR = f"{NEW_CARD_SELECTOR}, {OLD_CARD_SELECTOR}"

TEXT_SELECTORS = [
    "[data-testid='expandable-text-box']",                         # new layout
    ".feed-shared-update-v2__description .update-components-text",  # old layout
    ".update-components-update-v2__commentary",
]

# Old-layout cards state their URN outright.
DATA_URN_RE = re.compile(r"^urn:li:(activity|ugcPost|share):\d+$")

# Old-layout header line holding the age, e.g. "2h •" / "3w • Edited •".
OLD_AGE_SELECTOR = ".update-components-actor__sub-description"

# Collapsed posts end with the "… more" toggle's label.
MORE_SUFFIX_RE = re.compile(r"\s*…\s*more\s*$")

AGE_RE = re.compile(
    r"\b(\d+)\s*(hours|hour|hrs|hr|days|day|weeks|week|months|month|mo|years|year|yrs|yr|min|h|d|w|m|y)\b",
    re.I,
)

UNIT_MAP = {
    "h": "h", "hr": "h", "hrs": "h", "hour": "h", "hours": "h",
    "d": "d", "day": "d", "days": "d",
    "w": "w", "week": "w", "weeks": "w",
    "mo": "mo", "month": "mo", "months": "mo",
    "y": "yr", "yr": "yr", "yrs": "yr", "year": "yr", "years": "yr",
    "m": "m", "min": "m",
}


async def text_if_present(scope, selector: str) -> str:
    """inner_text for the first match, or '' straight away if it isn't there.

    count() answers immediately instead of auto-waiting the full 30s default,
    which is what made every missing selector cost half a minute.
    """
    try:
        loc = scope.locator(selector).first
        if await loc.count() == 0:
            return ""
        return (await loc.inner_text(timeout=2000)).strip()
    except Exception:
        return ""


def normalize_age(raw: str) -> str:
    """Pull a '2mo' / '3w' style age out of a messy LinkedIn string."""
    match = AGE_RE.search(raw)
    if not match:
        return ""
    unit = UNIT_MAP.get(match.group(2).lower(), "")
    return f"{match.group(1)}{unit}" if unit else ""


def _read_varint(data: bytes, pos: int) -> tuple[int, int]:
    value = shift = 0
    while pos < len(data):
        byte = data[pos]
        pos += 1
        value |= (byte & 0x7F) << shift
        shift += 7
        if not byte & 0x80:
            break
    return value, pos


# The key's leading protobuf tag says which kind of URN the post ID is.
URN_TYPES = {
    0x0A: "activity",  # keys starting 'Cg…'
    0x12: "ugcPost",   # keys starting 'Eg…'
}


def post_urn_from_key(key: str) -> str:
    """Decode the post URN packed into a card's comment-tools componentkey.

    Cards no longer carry a data-urn or permalink. The key looks like
    'EgsIgMC38JDBn8jQAQ-replaceableCommentTools...', where the leading token
    is a base64 protobuf: the first byte picks the URN type and the inner
    varint is the zigzag-encoded post ID.
    """
    token = key.split("-replaceableCommentTools")[0]
    try:
        data = base64.urlsafe_b64decode(token + "=" * (-len(token) % 4))
        urn_type = URN_TYPES.get(data[0])
        if not urn_type:
            return ""
        _, pos = _read_varint(data, 1)  # length of the wrapping message
        if data[pos] != 0x08:
            return ""
        value, _ = _read_varint(data, pos + 1)
    except Exception:
        return ""

    post_id = value >> 1
    # Post IDs embed a millisecond timestamp in their top bits — reject
    # anything that doesn't decode to a sane date.
    posted = (post_id >> 22) / 1000
    if not datetime(2010, 1, 1).timestamp() < posted < datetime.now().timestamp() + 86400:
        return ""
    return f"urn:li:{urn_type}:{post_id}"


def date_from_post_id(post_id: str) -> datetime:
    """Exact posting time — post IDs carry it as milliseconds in their top bits."""
    return datetime.fromtimestamp((int(post_id) >> 22) / 1000)


def format_post_date(posted: datetime) -> str:
    """Day Month Year, e.g. '9 October 2026'."""
    return f"{posted.day} {posted:%B %Y}"


def age_from_date(posted: datetime) -> str:
    """Post age in the '3d' / '2w' / '4mo' style the rest of the code uses."""
    delta = datetime.now() - posted
    days = delta.days
    if days < 1:
        return f"{delta.seconds // 3600}h"
    if days < 7:
        return f"{days}d"
    if days < 30:
        return f"{days // 7}w"
    if days < 365:
        return f"{days // 30}mo"
    return f"{days // 365}yr"


# Per card, a key that identifies the post: the old layout's data-urn, or the
# new layout's comment-tools componentkey (which encodes the post ID). Empty
# for cards still loading — those always get a full look.
CARD_KEYS_JS = """(selector) => Array.from(document.querySelectorAll(selector), card => {
    const urn = card.getAttribute('data-urn');
    if (urn) return urn;
    const tools = card.querySelector("[componentkey*='replaceableCommentTools']");
    return (tools && tools.getAttribute('componentkey')) || '';
})"""


async def extract_post_urn(post_el) -> str:
    # Old layout: the URN is an attribute on the card itself.
    data_urn = (await post_el.get_attribute("data-urn") or "").strip()
    if DATA_URN_RE.match(data_urn):
        return data_urn

    key_el = post_el.locator("[componentkey*='replaceableCommentTools']").first
    if await key_el.count() == 0:
        return ""
    return post_urn_from_key(await key_el.get_attribute("componentkey") or "")


# Header dates read "Oct 8 • Edited", or "Sep 13, 2025" for older years.
HEADER_DATE_RE = re.compile(r"^([A-Z][a-z]{2}) (\d{1,2})(?:, (\d{4}))?\b")


AGE_UNIT_DELTAS = {
    "m": timedelta(minutes=1), "h": timedelta(hours=1), "d": timedelta(days=1),
    "w": timedelta(weeks=1), "mo": timedelta(days=30), "yr": timedelta(days=365),
}


def date_from_header_date(line: str) -> datetime | None:
    match = HEADER_DATE_RE.match(line)
    if not match:
        return None
    month, day, year = match.groups()
    now = datetime.now()
    try:
        posted = datetime.strptime(f"{month} {day} {year or now.year}", "%b %d %Y")
    except ValueError:
        return None
    if not year and posted > now:
        posted = posted.replace(year=now.year - 1)
    return posted


async def extract_post_date(post_el, post_urn: str) -> datetime | None:
    """Date from the post ID, else from the header's 'Oct 8' / 'Yesterday' / '2w' line."""
    if post_urn:
        try:
            posted = date_from_post_id(post_urn.rsplit(":", 1)[-1])
            if datetime(2010, 1, 1) < posted < datetime.now() + timedelta(days=1):
                return posted
        except (ValueError, OverflowError, OSError):
            pass

    # Old layout keeps the age in a dedicated header span.
    old_age = await text_if_present(post_el, OLD_AGE_SELECTOR)
    try:
        lines = [old_age] if old_age else (await post_el.inner_text(timeout=2000)).splitlines()
    except Exception:
        return None
    for line in lines[:8]:
        line = line.strip()
        if line.lower() == "yesterday":
            return datetime.now() - timedelta(days=1)
        posted = date_from_header_date(line)
        if posted:
            return posted
        if len(line) < 20:
            age = normalize_age(line)
            if age:
                num, unit = re.match(r"(\d+)(\D+)", age).groups()
                return datetime.now() - int(num) * AGE_UNIT_DELTAS[unit]
    return None


async def extract_post_text(post_el) -> str:
    for selector in TEXT_SELECTORS:
        text = await text_if_present(post_el, selector)
        if text:
            return MORE_SUFFIX_RE.sub("", text)
    return ""


# Filled in as scraping proceeds, so an interrupted run can still be exported.
PARTIAL_POSTS: list[dict] = []


def save_progress(posts: list[dict], company_url: str) -> str:
    """Checkpoint scraped posts to JSON so an interrupted run isn't lost."""
    os.makedirs("output", exist_ok=True)
    company_slug = company_url.rstrip("/").split("/company/")[-1].split("/")[0]
    path = f"output/{company_slug}_raw_posts.json"
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(posts, fh, ensure_ascii=False, indent=2)
    return path


# ── Scrape LinkedIn Posts with Playwright (Async) ────────────────────────────

async def scrape_linkedin_posts(company_url: str, months_back: int) -> list[dict]:
    """Open LinkedIn, let user log in, then scrape company posts."""

    # Ensure URL ends with /posts/ — drop any ?query/#fragment first, or the
    # suffix lands inside the query string ("?feedView=all/posts/").
    company_url = company_url.strip().split("?")[0].split("#")[0]
    posts_url = company_url.rstrip("/")
    if not posts_url.endswith("/posts"):
        posts_url += "/posts/"
    else:
        posts_url += "/"

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)
        context = await browser.new_context(
            viewport={"width": 1280, "height": 900},
            user_agent="Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        )
        page = await context.new_page()

        # Step 1: Go to LinkedIn login
        print("Opening LinkedIn login page...")
        await page.goto("https://www.linkedin.com/login", wait_until="domcontentloaded")
        await asyncio.sleep(random.uniform(1.0, 2.0))

        # Step 2: Auto-login if credentials are in .env, otherwise wait for manual login
        li_email = os.getenv("LINKEDIN_EMAIL", "")
        li_password = os.getenv("LINKEDIN_PASSWORD", "")

        if li_email and li_password:
            print("Logging in automatically...")

            # Type email with random delays
            email_input = page.locator("#username")
            await email_input.click()
            await asyncio.sleep(random.uniform(0.3, 0.7))
            for char in li_email:
                await email_input.type(char, delay=random.randint(50, 150))
            await asyncio.sleep(random.uniform(0.5, 1.0))

            # Type password with random delays
            password_input = page.locator("#password")
            await password_input.click()
            await asyncio.sleep(random.uniform(0.3, 0.7))
            for char in li_password:
                await password_input.type(char, delay=random.randint(40, 130))
            await asyncio.sleep(random.uniform(0.5, 1.0))

            # Click sign in
            await page.locator("button[type='submit']").click()
            print("Credentials submitted. Waiting for redirect...")
        else:
            print("No LINKEDIN_EMAIL/LINKEDIN_PASSWORD in .env. Please log in manually...")

        await page.wait_for_url("**/feed/**", timeout=120000)
        print("Logged in!")

        # Past login, no element lookup should ever block for Playwright's 30s
        # default — a missing selector must fail fast, not stall the scrape.
        page.set_default_timeout(5000)
        page.set_default_navigation_timeout(60000)

        # Step 3: Navigate to company posts page
        print(f"Navigating to {posts_url}...")
        await page.goto(posts_url, wait_until="domcontentloaded")
        await asyncio.sleep(3)

        # Step 4: Click "Sort by" dropdown and select "Recent"
        print("Sorting by Recent...")
        try:
            # The trigger is a div[role=button] reading "Sort by: Top".
            sort_button = page.get_by_role("button", name=re.compile(r"Sort by", re.I)).first
            await sort_button.click(timeout=15000)
            await asyncio.sleep(1)

            recent_option = page.get_by_text("Recent", exact=True).filter(visible=True).first
            await recent_option.click()
            await asyncio.sleep(2)

            if "recent" in (await sort_button.inner_text()).lower():
                print("Sorted by Recent.")
            else:
                print("[!] Clicked Recent but the sort label didn't change. Continuing anyway.")
        except Exception as e:
            print(f"[!] Could not sort by Recent: {e}. Continuing with default sort.")

        try:
            await page.locator(POST_CARD_SELECTOR).first.wait_for(timeout=20000)
        except Exception:
            print("[!] No post cards appeared — LinkedIn's markup may have changed again.")

        # Step 5: Scroll and scrape posts
        print(f"Scraping posts (up to {months_back} months back)...")
        PARTIAL_POSTS.clear()
        posts = PARTIAL_POSTS
        seen_ids = set()
        stop_scraping = False
        scroll_count = 0
        no_new_posts_count = 0

        # Cards we're finished with (scraped, or given up on), keyed by their
        # stable per-post key. LinkedIn virtualizes the feed — cards scrolled
        # past get removed and new ones arrive as empty placeholders that fill
        # in later — so we can't track progress by card position/count.
        done_keys: set[str] = set()
        empty_attempts: dict[str, int] = {}
        cards = page.locator(POST_CARD_SELECTOR)

        while not stop_scraping:
            # One round trip for every card's key, so already-handled cards
            # are skipped without touching them individually.
            card_keys = await page.evaluate(CARD_KEYS_JS, POST_CARD_SELECTOR)

            new_posts_found = 0
            for index, card_key in enumerate(card_keys):
                if card_key and card_key in done_keys:
                    continue
                post_el = cards.nth(index)
                try:
                    post_urn = await extract_post_urn(post_el)
                    activity_id = post_urn.rsplit(":", 1)[-1] if post_urn else ""

                    # If the ID can't be decoded, still keep the post — dedupe
                    # on the card's componentkey and leave the link blank.
                    dedupe_key = post_urn or await post_el.get_attribute("componentkey") or ""
                    if not dedupe_key or dedupe_key in seen_ids:
                        if dedupe_key and card_key:
                            done_keys.add(card_key)
                        continue

                    # Get post date — the age drives the months-back cutoff
                    posted = await extract_post_date(post_el, post_urn)
                    age_text = age_from_date(posted) if posted else ""
                    post_date = format_post_date(posted) if posted else ""

                    # Check if we've gone past the time limit
                    if age_text:
                        age_months = parse_age_to_months(age_text)
                        if age_months >= months_back:
                            print(f"  Reached post aged '{age_text}' ({age_months:.1f} months). Stopping.")
                            stop_scraping = True
                            break

                    # Get post text
                    post_text = await extract_post_text(post_el)

                    if not post_text:
                        # Probably still a loading placeholder — retry it on the
                        # next passes, then give up (e.g. image-only posts).
                        if card_key:
                            empty_attempts[card_key] = empty_attempts.get(card_key, 0) + 1
                            if empty_attempts[card_key] >= 3:
                                done_keys.add(card_key)
                        continue

                    post_url = (
                        f"https://www.linkedin.com/feed/update/{post_urn}/"
                        if post_urn else ""
                    )

                    seen_ids.add(dedupe_key)
                    if card_key:
                        done_keys.add(card_key)
                    new_posts_found += 1
                    posts.append({
                        "text": post_text,
                        "age": age_text,
                        "date": post_date,
                        "url": post_url,
                        "activity_id": activity_id,
                    })
                    print(f"  [{len(posts)}] Scraped post ({post_date or 'no date'}): {post_text[:80]}...")

                    if len(posts) % 10 == 0:
                        save_progress(posts, company_url)

                except Exception as e:
                    continue

            if new_posts_found == 0:
                no_new_posts_count += 1
                pending = sum(1 for k in card_keys if not k or k not in done_keys)
                print(f"  (no new posts this pass — {len(card_keys)} cards on page, {pending} not yet readable)")
                if no_new_posts_count >= 4:
                    print("No new posts found after 4 scrolls. Stopping.")
                    break
            else:
                no_new_posts_count = 0

            if stop_scraping:
                break

            # Scroll down like a real human with a mouse wheel
            scroll_count += 1

            # Wheel events go to the element under the cursor, which starts at
            # (0,0) — LinkedIn's fixed nav bar, which doesn't scroll. Park the
            # cursor over the feed first.
            await page.mouse.move(random.randint(500, 900), random.randint(400, 700))

            before_y = await page.evaluate("window.scrollY")

            # Occasionally scroll up a little (like re-reading something)
            if random.random() < 0.15:
                await page.mouse.wheel(0, -random.randint(150, 300))
                await asyncio.sleep(random.uniform(0.5, 1.5))

            # A few big ticks — 40px ticks get swallowed by LinkedIn's scroll
            # containers and barely advance the feed.
            total_scroll = random.randint(900, 1500)
            scrolled = 0
            while scrolled < total_scroll:
                tick = min(random.randint(250, 400), total_scroll - scrolled)
                await page.mouse.wheel(0, tick)
                await asyncio.sleep(random.uniform(0.08, 0.2))
                scrolled += tick

            await asyncio.sleep(random.uniform(1.0, 2.0))

            # If the wheel didn't actually move the page, force it. Pulling the
            # last card into view scrolls whichever container is really
            # scrolling, so it works even when window.scrollY never changes.
            after_y = await page.evaluate("window.scrollY")
            if after_y - before_y < 100:
                if card_keys:
                    try:
                        await cards.last.scroll_into_view_if_needed(timeout=5000)
                    except Exception:
                        await page.evaluate(f"window.scrollBy(0, {total_scroll})")
                else:
                    await page.evaluate(f"window.scrollBy(0, {total_scroll})")
                await asyncio.sleep(random.uniform(0.5, 1.0))
                after_y = await page.evaluate("window.scrollY")
                if scroll_count <= 3:
                    print(f"  [!] Wheel scroll had no effect (y {before_y}→{after_y}); forced scroll instead.")

            # Some company feeds stop auto-loading and show a "Show more results"
            # button at the bottom instead.
            try:
                show_more = page.get_by_role(
                    "button", name=re.compile(r"^\s*(show more results|load more)", re.I)
                ).filter(visible=True)
                if await show_more.count():
                    await show_more.first.click(timeout=5000)
                    await asyncio.sleep(random.uniform(1.5, 2.5))
            except Exception:
                pass

            # Pause after scrolling — sometimes longer (reading a post)
            if random.random() < 0.15:
                await asyncio.sleep(random.uniform(2.5, 4.0))
            else:
                await asyncio.sleep(random.uniform(1.0, 2.0))

            if scroll_count % 5 == 0:
                print(f"  Scrolled {scroll_count} times, {len(posts)} posts so far...")

        print(f"\nDone! Scraped {len(posts)} posts.")
        if posts and not any(p["date"] for p in posts):
            print(
                "[!] No post dates were found — LinkedIn's markup has changed.\n"
                f"    The {months_back}-month limit was NOT applied, and the "
                "Post Age column will be blank."
            )
        await browser.close()

    return posts


# ── DeepSeek: Generate Summaries (batch of 10) ─────────────────────────────────

SUMMARY_CHUNK_SIZE = 10


def generate_summaries_batch(post_texts: list[str], post_dates: list[str]) -> list[str]:
    """Generate summaries for up to 10 posts in a single DeepSeek call.

    DeepSeek writes 'Event Name – Location'; the exact post date is put in
    front here, so the model never has to work out a date.
    """
    api_key = os.getenv("DEEPSEEK_API_KEY")
    if not api_key:
        print("    [!] DEEPSEEK_API_KEY is not set. Filling as empty.")
        return [""] * len(post_texts), ["N/A"] * len(post_texts)

    numbered_posts = ""
    for i, text in enumerate(post_texts, 1):
        numbered_posts += f"Post {i}:\n{text}\n\n"

    try:
        # DeepSeek's API is OpenAI-compatible. Strict json_schema isn't supported,
        # so this uses json_object mode (the JSON shape is spelled out in the
        # prompt) and validates with pydantic. Thinking is disabled — V4.1-Flash
        # defaults it on, and summarizing doesn't need it.
        resp = requests.post(
            f"{DEEPSEEK_BASE_URL.rstrip('/')}/chat/completions",
            headers={"Authorization": f"Bearer {api_key}"},
            json={
                "model": DEEPSEEK_MODEL,
                "temperature": 0.3,
                "response_format": {"type": "json_object"},
                "thinking": {"type": "disabled"},
                "messages": [
                    {
                        "role": "system",
                        "content": (
                            "You summarize LinkedIn posts concisely. "
                            "Output ONLY valid JSON matching the requested shape. "
                            "Return exactly one summary and one category per post, in the same order."
                        ),
                    },
                    {"role": "user", "content": f"""For each of the following {len(post_texts)} LinkedIn posts, read each post properly and provide TWO outputs:

1. A "summary" formatted as TWO SEPARATE LINES using newline characters (\\n):
    LINE 1: “Event Name – Location (City, Country)” (use – dashes to separate. Do NOT include a date — it is added automatically. For the location, use the verified city, country of the in-person event the post is referring to. If post refers to a linkedin announcement not tied to an actual event, use ‘LinkedIn’ for ‘Location’. For online events, use ‘Online Event’ for ‘Location’. Use your best judgement for the location, others could include ‘Webinar’, simply the ‘Country’ if the city is N/A or it is a general online event) 
    LINE 2: “One simple sentence explaining the event.”

2. A "category" — one of: conferences / keynotes / panels/ tradeshows / awards, webinars; sponsorships;  community engagement; sustainability initiatives; student / career events; public holidays / major celebrations and observances; corporate milestones & partnerships; financial events; or N/A if an event doesn’t fit into one of these in categories.

IMPORTANT: Each line MUST be separated by a newline character (\\n). Do NOT put everything on one line.

BELOW THAT TELL ME WHICH CATEGORY THE EVENT WOULD FALL UNDER HERE ARE SOME EXAMPLES OF WHAT IT COULD BE conferences / keynotes / panels/ tradeshows / awards, webinars; sponsorships;  community engagement; sustainability initiatives; student / career events; public holidays / major celebrations and observances; corporate milestones & partnerships; financial events

Examples of good responses:

"Enactus Canada National Championship Showcase – Montreal, Canada
Desjardins celebrates Saint Mary's University's victory at the Enactus Canada National Championship held at Complexe Desjardins.”

"Employer Recognition Awards – Online Event
Desjardins celebrates receiving six prestigious awards in 2026 for its commitment to inclusivity, employee onboarding, and workplace wellness.”

"Air Transat Partnership Announcement – N/A
Desjardins and Air Transat announced a strategic partnership to launch a new line of travel-focused credit cards.”

Respond with JSON in exactly this shape, with {len(post_texts)} items in each list:
{{"summaries": ["<summary for post 1>", ...], "categories": ["<category for post 1>", ...]}}

{numbered_posts}"""},
                ],
            },
            timeout=120,
        )
        resp.raise_for_status()
        content = resp.json()["choices"][0]["message"]["content"] or ""
        if not content.strip():
            raise ValueError("DeepSeek returned empty content")

        result = BatchSummaries.model_validate_json(content)

        # Ensure we have the right number of summaries and categories
        summaries = result.summaries
        categories = result.categories
        while len(summaries) < len(post_texts):
            summaries.append("")
        while len(categories) < len(post_texts):
            categories.append("N/A")
        summaries = [
            f"{date} – {summary}" if date and summary else summary
            for date, summary in zip(post_dates, summaries)
        ]
        return summaries[:len(post_texts)], categories[:len(post_texts)]
    except Exception as e:
        print(f"    [!] DeepSeek error: {e}. Filling as empty.")
        return [""] * len(post_texts), ["N/A"] * len(post_texts)


# ── Excel Export ─────────────────────────────────────────────────────────────

def save_to_excel(posts: list[dict], company_url: str) -> str:
    os.makedirs("output", exist_ok=True)

    company_slug = company_url.rstrip("/").split("/company/")[-1].split("/")[0]
    date_str = datetime.now().strftime("%Y-%m-%d")
    filename = f"output/{company_slug}_posts_{date_str}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "LinkedIn Posts"

    headers = ["Post Age", "Full Content", "Summary", "Category", "Post Link"]
    header_font = Font(bold=True, size=12)
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    bold_font = InlineFont(b=True)
    normal_font = InlineFont()

    for row_idx, post in enumerate(posts, 2):
        ws.cell(row=row_idx, column=1, value=post.get("date") or post.get("age", ""))
        ws.cell(row=row_idx, column=2, value=post.get("content", ""))

        # Format summary: first line bold, rest normal
        summary = post.get("summary", "")
        if summary and "\n" in summary:
            lines = summary.split("\n", 1)
            rich_text = CellRichText(
                TextBlock(bold_font, lines[0]),
                TextBlock(normal_font, "\n" + lines[1]),
            )
            ws.cell(row=row_idx, column=3).value = rich_text
        else:
            ws.cell(row=row_idx, column=3, value=summary)

        ws.cell(row=row_idx, column=3).alignment = Alignment(wrap_text=True)
        ws.cell(row=row_idx, column=4, value=post.get("category", ""))
        ws.cell(row=row_idx, column=5, value=post.get("link", ""))

    for col_idx, header in enumerate(headers, 1):
        max_len = len(header)
        for row in range(2, len(posts) + 2):
            val = ws.cell(row=row, column=col_idx).value
            if val:
                max_len = max(max_len, min(len(str(val)), 60))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = max_len + 4

    wb.save(filename)
    return filename


# ── Standalone Main ──────────────────────────────────────────────────────────

async def _standalone_main():
    print("\n📋 LinkedIn Post Exporter (Playwright)")
    print("=" * 45)

    company_url = input("Enter LinkedIn company URL: ").strip()
    months_back = input("How many months back? ").strip()
    months_back = int(months_back) if months_back else 3
    use_summary = input("Generate DeepSeek summaries? (yes/no): ").strip().lower() == "yes"

    # Step 1: Scrape posts — keep whatever we got if the run is cut short
    try:
        raw_posts = await scrape_linkedin_posts(company_url, months_back)
    except KeyboardInterrupt:
        raw_posts = list(PARTIAL_POSTS)
        print(f"\n⚠️  Interrupted — exporting the {len(raw_posts)} posts scraped so far.")
    except Exception as e:
        raw_posts = list(PARTIAL_POSTS)
        print(f"\n⚠️  Scrape stopped ({e}) — exporting the {len(raw_posts)} posts scraped so far.")

    if not raw_posts:
        print("\n⚠️  No posts found.")
        return

    # Step 2: Generate summaries if requested
    posts = []
    if use_summary:
        total_batches = (len(raw_posts) + SUMMARY_CHUNK_SIZE - 1) // SUMMARY_CHUNK_SIZE
        print(f"\nGenerating summaries for {len(raw_posts)} posts ({SUMMARY_CHUNK_SIZE} at a time)...")
        for batch_start in range(0, len(raw_posts), SUMMARY_CHUNK_SIZE):
            batch = raw_posts[batch_start:batch_start + SUMMARY_CHUNK_SIZE]
            batch_num = (batch_start // SUMMARY_CHUNK_SIZE) + 1

            print(f"  Batch {batch_num}/{total_batches} ({len(batch)} posts)...")
            texts = [raw["text"] for raw in batch]
            dates = [raw.get("date", "") for raw in batch]
            summaries, categories = generate_summaries_batch(texts, dates)

            for raw, summary, category in zip(batch, summaries, categories):
                posts.append({
                    "age": raw["age"],
                    "date": raw.get("date", ""),
                    "content": raw["text"],
                    "summary": summary,
                    "category": category,
                    "link": raw["url"],
                })
    else:
        print("\nSkipping summaries.")
        for raw in raw_posts:
            posts.append({
                "age": raw["age"],
                "date": raw.get("date", ""),
                "content": raw["text"],
                "summary": "",
                "category": "",
                "link": raw["url"],
            })

    # Step 3: Export
    filepath = save_to_excel(posts, company_url)
    print(f"\n✅ Exported {len(posts)} posts to {filepath}")


if __name__ == "__main__":
    asyncio.run(_standalone_main())