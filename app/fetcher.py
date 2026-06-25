from __future__ import annotations

import re
from typing import Any

import httpx

URL_RE = re.compile(
    r"(?:https?://)?(?:www\.)?"
    r"(?:x|twitter|fxtwitter|vxtwitter|fixupx)\.com/"
    r"([^/?#]+)/(?:article|status)/(\d+)",
    re.IGNORECASE,
)

FXTWITTER_API = "https://api.fxtwitter.com/{user}/status/{tweet_id}"
USER_AGENT = "x-article-to-docx/1.0"


class FetchError(Exception):
    pass


def parse_x_url(url: str) -> tuple[str, str]:
    match = URL_RE.search(url.strip())
    if not match:
        raise FetchError(
            "Invalid X URL. Expected format: "
            "https://x.com/username/article/123... or .../status/123..."
        )
    return match.group(1), match.group(2)


async def fetch_article(url: str) -> dict[str, Any]:
    user, tweet_id = parse_x_url(url)
    api_url = FXTWITTER_API.format(user=user, tweet_id=tweet_id)

    async with httpx.AsyncClient(timeout=60.0) as client:
        response = await client.get(api_url, headers={"User-Agent": USER_AGENT})
        if response.status_code != 200:
            raise FetchError(f"FxTwitter returned HTTP {response.status_code}")

        payload = response.json()
        if payload.get("code") != 200:
            raise FetchError(f"FxTwitter API error: {payload.get('message', payload)}")

        tweet = payload.get("tweet") or {}
        article = tweet.get("article")
        if not article:
            raise FetchError("This URL does not contain an X Article.")

        return article
