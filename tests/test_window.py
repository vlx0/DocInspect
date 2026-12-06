import os
import tempfile
import time
import tkinter as tk
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from app import Window
from test_inspector import package
from inspector import DC, CP


class InspectorWindowTest(unittest.TestCase):
    def test_select_document_view_author_then_recheck_changed_file(self):
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            if os.name == 'nt':
                raise
            self.skipTest(str(exc))
        self.addCleanup(root.destroy)
        root.withdraw()
        window = Window(root)

        def finish():
            deadline = time.monotonic() + 8
            while window.running and time.monotonic() < deadline:
                root.update()
                time.sleep(.01)
            self.assertFalse(window.running)
            return window.detail.get('1.0', 'end')

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp, 'Для отправки.docx')
            parts = package()
            parts['docProps/core.xml'] = (f'<c:coreProperties xmlns:c="{CP}" xmlns:d="{DC}">'
                                          '<d:creator>Рецензент</d:creator></c:coreProperties>')
            with ZipFile(path, 'w') as archive:
                for name, data in parts.items():
                    archive.writestr(name, data)
            with patch('app.filedialog.askopenfilenames', return_value=[str(path)]):
                window.add_button.invoke()
            self.assertIn('Рецензент', finish())
            path.write_bytes(b'damaged')
            window.retry.invoke()
            details = finish()
            self.assertNotIn('Рецензент', details)
            self.assertTrue(window.results[path].error)
