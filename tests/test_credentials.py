import os
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import keyring
from keyring.backend import KeyringBackend
from keyring.errors import PasswordDeleteError

from automation import credentials


class MemoryKeyring(KeyringBackend):
    priority = 1

    def __init__(self):
        super().__init__()
        self.store = {}

    def get_password(self, service, username):
        return self.store.get((service, username))

    def set_password(self, service, username, password):
        self.store[(service, username)] = password

    def delete_password(self, service, username):
        if (service, username) not in self.store:
            raise PasswordDeleteError(username)
        del self.store[(service, username)]


class CredentialTests(TestCase):
    def setUp(self):
        self.previous = keyring.get_keyring()
        self.memory = MemoryKeyring()
        keyring.set_keyring(self.memory)

    def tearDown(self):
        keyring.set_keyring(self.previous)

    def test_explicit_credentials_take_priority(self):
        credentials.save_credentials("saved-user", "saved-pass")
        self.assertEqual(credentials.resolve_credentials(("gui-user", "gui-pass")), ("gui-user", "gui-pass"))

    def test_env_variables_are_not_used(self):
        credentials.save_credentials("saved-user", "saved-pass")
        with patch.dict(os.environ, VERTEX_USERNAME="env-user", VERTEX_PASSWORD="env-pass"):
            self.assertEqual(credentials.resolve_credentials(), ("saved-user", "saved-pass"))
        credentials.clear_credentials()
        with patch.dict(os.environ, VERTEX_USERNAME="env-user", VERTEX_PASSWORD="env-pass"):
            self.assertEqual(credentials.resolve_credentials(), ("", ""))

    def test_vertex_url_validation_and_persistence(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from automation import vertex

        for bad in ("", "http://site.vertexinc.com", "ftp://site", "https://user:pw@site.com", "site.com"):
            with self.assertRaises(ValueError):
                vertex.validate_vertex_url(bad)
        previous = vertex.VERTEX_SETTINGS_FILE
        with TemporaryDirectory() as directory:
            vertex.VERTEX_SETTINGS_FILE = Path(directory) / "vertex_settings.json"
            try:
                self.assertEqual(vertex.load_vertex_url(), vertex.resolve_mode().vertex_url)
                vertex.save_vertex_url(" https://other.ondemand.vertexinc.com/ ")
                self.assertEqual(vertex.load_vertex_url(), "https://other.ondemand.vertexinc.com")
            finally:
                vertex.VERTEX_SETTINGS_FILE = previous

    def test_switching_user_removes_previous_password(self):
        credentials.save_credentials("first", "one")
        credentials.save_credentials("second", "two")
        self.assertEqual(credentials.saved_username(), "second")
        self.assertEqual(credentials.saved_password("first"), "")

    def test_clear_removes_everything(self):
        credentials.save_credentials("user", "pass")
        credentials.clear_credentials()
        self.assertEqual(self.memory.store, {})

    def test_gui_masks_password_and_passes_credentials(self):
        import argparse
        import customtkinter as ctk
        from automation import workflow

        credentials.save_credentials("saved-user", "saved-pass")
        original = ctk.CTk.mainloop
        seen = {}

        def exercise(app):
            seen["prefilled"] = app.vertex_username.get()
            seen["saved"] = app.collect_credentials()
            app.vertex_username.set("other-user")
            app.password_entry.insert(0, "typed-pass")
            seen["masked"] = app.password_entry.cget("show") == "\u2022"
            seen["typed"] = app.collect_credentials()
            seen["url"] = app.vertex_url.get()
            seen["partition"] = app.partition.get()
            seen["mode"] = app.mode_choice.get()
            app.mode_choice.set("eCommerce")
            app.change_mode()
            seen["ecommerce_url"] = app.vertex_url.get()
            seen["details"] = app.mode_details.get()
            app.close()

        ctk.CTk.mainloop = exercise
        previous_settings = workflow.vertex.VERTEX_SETTINGS_FILE
        settings_dir = TemporaryDirectory()
        workflow.vertex.VERTEX_SETTINGS_FILE = Path(settings_dir.name) / "vertex_settings.json"
        try:
            workflow.launch_gui(argparse.Namespace(codes=[], date=None, config=workflow.GENERATOR_CONFIG,
                                                   headless=True, generate_only=True))
            seen["saved_mode"] = workflow.vertex.load_selected_mode()
        finally:
            ctk.CTk.mainloop = original
            workflow.vertex.VERTEX_SETTINGS_FILE = previous_settings
            settings_dir.cleanup()
        self.assertTrue(seen["masked"])
        self.assertEqual(seen["prefilled"], "saved-user")
        self.assertEqual(seen["saved"], ("saved-user", "saved-pass"))
        self.assertEqual(seen["typed"], ("other-user", "typed-pass"))
        self.assertEqual(seen["mode"], "Brick & Mortar")
        self.assertEqual(seen["url"], "https://adusa2.ondemand.vertexinc.com")
        self.assertEqual(seen["ecommerce_url"], "https://peapoddigitallabs.ondemand.vertexinc.com")
        self.assertIn("Prism Store List", seen["details"])
        self.assertEqual(seen["saved_mode"], "ecommerce")
        self.assertIn(seen["partition"], workflow.vertex.PARTITION_CHOICES)
