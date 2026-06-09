import unittest

from business_scraper import Business, _format_markdown_table


class TableOutputTests(unittest.TestCase):
    def test_formats_business_records_as_markdown_table(self):
        businesses = [
            Business(name="Acme Ltd", email="hello@acme.com", phone="+1 555 123 4567"),
            Business(name="", email="", phone=""),
        ]

        table = _format_markdown_table(businesses)

        self.assertIn("| Business Name | Email | Contact Number |", table)
        self.assertIn("| Acme Ltd | hello@acme.com | +1 555 123 4567 |", table)
        self.assertIn("| Not Available | Not Available | Not Available |", table)


if __name__ == "__main__":
    unittest.main()
