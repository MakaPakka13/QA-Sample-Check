import unittest

from qa_scanner.idle_save import IdleSaveController


class IdleSaveControllerTests(unittest.TestCase):
    def test_triggers_callback_after_idle_timeout(self):
        calls = []
        controller = IdleSaveController(idle_seconds=30, callback=lambda: calls.append("saved"), clock=lambda: 100.0)

        controller.mark_activity(now=10.0)
        controller.check_idle(now=39.0)
        self.assertEqual(calls, [])

        controller.check_idle(now=40.0)
        self.assertEqual(calls, ["saved"])

    def test_activity_resets_timer(self):
        calls = []
        controller = IdleSaveController(idle_seconds=30, callback=lambda: calls.append("saved"), clock=lambda: 100.0)

        controller.mark_activity(now=10.0)
        controller.check_idle(now=35.0)
        self.assertEqual(calls, [])

        controller.mark_activity(now=35.0)
        controller.check_idle(now=64.0)
        self.assertEqual(calls, [])

        controller.check_idle(now=66.0)
        self.assertEqual(calls, ["saved"])


if __name__ == "__main__":
    unittest.main()
