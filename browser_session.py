from __future__ import annotations

from pathlib import Path

from playwright.sync_api import sync_playwright

PORTAL_URL = "https://www.bpmellat.ir/portal/#/um/profile/roleChange"
PROFILE_DIR = Path.home() / "AppData" / "Local" / "BepardakhtCardInquiry" / "browser-profile"


def inspect_logged_in_page(page) -> None:
    """Print limited structural metadata without exposing URLs or field values."""
    print("\\n--- وضعیت صفحه ---")
    print(f"عنوان صفحه: {page.title()}")

    controls = page.locator("input, select, textarea, button")
    count = min(controls.count(), 100)
    print(f"\\nتعداد کنترل‌های قابل مشاهده (حداکثر ۱۰۰ مورد): {count}")
    for index in range(count):
        item = controls.nth(index)
        try:
            if not item.is_visible():
                continue
            tag = item.evaluate("(el) => el.tagName.toLowerCase()")
            kind = item.get_attribute("type") or ""
            name = item.get_attribute("name") or ""
            placeholder = item.get_attribute("placeholder") or ""
            aria = item.get_attribute("aria-label") or ""
            print(
                f"{index + 1}. tag={tag!r} type={kind!r} "
                f"name={name!r} placeholder={placeholder!r} "
                f"aria-label={aria!r}"
            )
        except Exception:
            continue


def main() -> None:
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    print("مرورگر امن بات در حال باز شدن است.")
    print("ورود و کد تأیید را فقط خودتان در پنجره مرورگر وارد کنید.")
    print("این ابزار هیچ فرمی را ارسال نمی‌کند و هیچ دکمه‌ای را کلیک نمی‌کند.")

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            user_data_dir=str(PROFILE_DIR),
            headless=False,
            accept_downloads=True,
            viewport={"width": 1440, "height": 950},
        )
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(PORTAL_URL, wait_until="domcontentloaded", timeout=60000)
        input(
            "\\nپس از ورود دستی به پرتال و باز کردن صفحه «استعلام نام دارنده کارت»، "
            "در همین پنجره Enter بزنید تا مشخصات ساختاری کنترل‌ها خوانده شود..."
        )
        inspect_logged_in_page(page)
        input("\\nبرای بستن مرورگر Enter بزنید...")
        context.close()


if __name__ == "__main__":
    main()
