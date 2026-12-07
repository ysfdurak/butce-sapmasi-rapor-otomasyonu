import sys
import unittest
from unittest import mock

import bootstrap


class SqliteMissingTest(unittest.TestCase):
    """Windows denemesi (7 Aralık 2026): Anaconda, Anaconda Prompt dışında açılınca _sqlite3 DLL'ini
    bulamıyor; kullanıcı ham hata yerine ne yapacağını söyleyen ileti görmeli."""

    def test_sqlite_import_error_gives_clear_message(self):
        with mock.patch.dict(sys.modules, {"sqlite3": None}):
            with self.assertRaises(RuntimeError) as ctx:
                bootstrap.dependencies()
        message = str(ctx.exception)
        self.assertIn("sqlite3", message)
        self.assertIn("Anaconda Prompt", message)
        self.assertIn("python.org", message)

    def test_working_python_passes(self):
        bootstrap.dependencies()


if __name__ == "__main__":
    unittest.main()
