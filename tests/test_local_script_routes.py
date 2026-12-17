"""Verify the real launcher serves every script referenced by its UI."""
from pathlib import Path
import re
import threading
import unittest
from urllib.request import urlopen
from http.server import ThreadingHTTPServer
import local_server


class LocalScriptRouteTests(unittest.TestCase):
    def test_all_ui_scripts_are_served_by_production_handler(self):
        class QuietHandler(local_server.Handler):
            def log_message(self,*args):
                pass
        server=ThreadingHTTPServer(('127.0.0.1',0),QuietHandler)
        thread=threading.Thread(target=server.serve_forever,daemon=True)
        thread.start()
        try:
            root=Path(local_server.ROOT)
            html=(root/'排版工具.html').read_text(encoding='utf8')
            scripts=re.findall(r'<script\b[^>]*\bsrc="([^"]+)"',html)
            self.assertIn('toc-pagination.js',scripts)
            for script in scripts:
                with self.subTest(script=script),urlopen('http://127.0.0.1:'+str(server.server_port)+'/'+script) as response:
                    self.assertEqual(response.status,200)
                    self.assertEqual(response.headers['Cache-Control'],'no-store')
                    self.assertEqual(response.read(),(root/script).read_bytes())
        finally:
            server.shutdown();server.server_close();thread.join()


if __name__=='__main__':
    unittest.main()
