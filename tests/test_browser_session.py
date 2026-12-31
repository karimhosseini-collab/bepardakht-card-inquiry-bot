import contextlib
import io
import unittest

from browser_session import inspect_logged_in_page


class FakeControl:
    def __init__(self, tag, kind="", name="", placeholder="", aria=""):
        self.tag = tag
        self.kind = kind
        self.name = name
        self.placeholder = placeholder
        self.aria = aria

    def is_visible(self):
        return True

    def evaluate(self, expression):
        return self.tag

    def get_attribute(self, key):
        return {
            "type": self.kind,
            "name": self.name,
            "placeholder": self.placeholder,
            "aria-label": self.aria,
        }.get(key)

    def inner_text(self, **kwargs):
        raise AssertionError("Inspector must not read visible button text")


class FakeLocator:
    def __init__(self, items):
        self.items = items

    def count(self):
        return len(self.items)

    def nth(self, index):
        return self.items[index]


class FakePage:
    def __init__(self):
        self.controls = [
            FakeControl("input", "text", "reference", "Enter reference"),
            FakeControl("button", "submit", "submit"),
        ]

    def title(self):
        return "Card inquiry"

    @property
    def url(self):
        raise AssertionError("Inspector must not read or print the page URL")

    def locator(self, selector):
        self.asserted_selector = selector
        return FakeLocator(self.controls)


class BrowserInspectorPrivacyTests(unittest.TestCase):
    def test_inspector_prints_structure_without_url_or_button_text(self):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            inspect_logged_in_page(FakePage())

        rendered = output.getvalue()
        self.assertIn("tag='input'", rendered)
        self.assertIn("placeholder='Enter reference'", rendered)
        self.assertNotIn("https://", rendered)
        self.assertNotIn("submit text", rendered)


if __name__ == "__main__":
    unittest.main()
