import json
import os
import tempfile
import unittest

from storage import DataFileError, atomic_write_json, load_whitelist, read_json, save_whitelist


class StorageTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="bili-policy-", dir=os.path.dirname(os.path.dirname(__file__)))
        self.path = os.path.join(self.temp.name, "accounts", "123", "whitelist.json")
        os.makedirs(os.path.dirname(self.path), exist_ok=True)

    def tearDown(self):
        self.temp.cleanup()

    def test_missing_whitelist_is_an_empty_account_scoped_list(self):
        self.assertEqual(load_whitelist(self.path), {})

    def test_round_trip_add_remove_and_uid_normalization(self):
        users = save_whitelist(self.path, {"00042": {"name": "tester", "note": "keep"}})
        self.assertEqual(list(users), ["42"])
        self.assertEqual(load_whitelist(self.path)["42"]["note"], "keep")
        save_whitelist(self.path, {})
        self.assertEqual(load_whitelist(self.path), {})

    def test_corrupt_or_wrong_schema_list_is_not_silently_replaced(self):
        for content in ("{broken", "null", '{"schema_version":2,"users":{}}', '{"schema_version":1,"users":[]}'):
            with self.subTest(content=content):
                with open(self.path, "w", encoding="utf-8") as handle:
                    handle.write(content)
                with open(self.path, "rb") as handle:
                    before = handle.read()
                with self.assertRaises(DataFileError):
                    load_whitelist(self.path)
                with open(self.path, "rb") as handle:
                    self.assertEqual(handle.read(), before)

    def test_invalid_nested_entry_is_not_replaced(self):
        with open(self.path, "w", encoding="utf-8") as handle:
            json.dump({"schema_version": 1, "users": {"42": "bad"}}, handle)
        with open(self.path, "rb") as handle:
            before = handle.read()
        with self.assertRaises(DataFileError):
            load_whitelist(self.path)
        with open(self.path, "rb") as handle:
            self.assertEqual(handle.read(), before)

    def test_atomic_json_write_replaces_only_target(self):
        atomic_write_json(self.path, {"safe": True})
        self.assertEqual(read_json(self.path, strict=True), {"safe": True})
        self.assertEqual(os.listdir(os.path.dirname(self.path)), ["whitelist.json"])

    def test_invalid_whitelist_values_are_rejected(self):
        for users in ({"0": {}}, {"42": []}, {"42": {"note": 2}}):
            with self.subTest(users=users), self.assertRaises(DataFileError):
                save_whitelist(self.path, users)


if __name__ == "__main__":
    unittest.main()
