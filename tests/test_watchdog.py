"""اختبارات قفل البرنامج لما مفيش تاب مفتوح.

البرنامج كان بيفضل شغال للأبد بعد ما التاب يتقفل، فملف matching.exe يبقى ماسك
وماينفعش يتستبدل بنسخة جديدة. الاختبارات دي بتتأكد من قرار الخروج ومن التنضيف.
"""
import importlib.util
import pathlib
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

spec = importlib.util.spec_from_file_location("matching_launcher", ROOT / "matching_launcher.py")
ml = importlib.util.module_from_spec(spec)
sys.modules["matching_launcher"] = ml
spec.loader.exec_module(ml)


class WatchdogTest(unittest.TestCase):
    def test_timeout_is_between_three_and_five_minutes(self):
        # المدة المتفق عليها: من ٣ لـ٥ دقايق. أقل من كده ممكن يقفل وهو شغال،
        # وأكتر من كده الملف يفضل ماسك وقت طويل.
        self.assertGreaterEqual(ml.IDLE_EXIT, 180)
        self.assertLessEqual(ml.IDLE_EXIT, 300)

    def test_tab_that_is_beating_keeps_it_open(self):
        now = 1_000_000.0
        self.assertFalse(ml.should_exit(now, now))              # نبض لسه دلوقتي
        self.assertFalse(ml.should_exit(now, now - 299))        # لسه جوه المدة
        self.assertTrue(ml.should_exit(now, now - 300))         # عدت المدة بالظبط
        self.assertTrue(ml.should_exit(now, now - 1000))        # مفيش حد خالص

    def test_a_running_request_is_never_cut(self):
        now = 1_000_000.0
        # حتى لو عدت ساعات، لو فيه طلب بيتنفذ (حفظ مثلاً) مش بنقفل
        self.assertFalse(ml.should_exit(now, now - 99999, busy=1))
        self.assertFalse(ml.should_exit(now, now - 99999, busy=3))

    def test_exit_stops_servers_and_clears_the_state_file(self):
        stopped = []

        class FakeServer:
            def shutdown(self):
                stopped.append(1)

        with tempfile.TemporaryDirectory() as d:
            state = pathlib.Path(d) / ".matching_state.json"
            state.write_text('{"port": 1, "token": "x"}', encoding="utf-8")
            n = ml.stop_servers(servers=[FakeServer(), FakeServer()], state_file=state)
            self.assertEqual(n, 2, "لازم يقفل كل السيرفرات")
            self.assertEqual(len(stopped), 2)
            self.assertFalse(state.exists(), "ملف الحالة لازم يتمسح عشان الدوسة الجاية تبدأ جديدة")

    def test_a_server_that_fails_to_stop_does_not_block_the_exit(self):
        class BadServer:
            def shutdown(self):
                raise RuntimeError("boom")

        class GoodServer:
            def __init__(self):
                self.called = False

            def shutdown(self):
                self.called = True

        good = GoodServer()
        with tempfile.TemporaryDirectory() as d:
            state = pathlib.Path(d) / "state.json"
            state.write_text("{}", encoding="utf-8")
            n = ml.stop_servers(servers=[BadServer(), good], state_file=state)
            self.assertEqual(n, 1)
            self.assertTrue(good.called, "السيرفر التاني لازم يتقفل برضه")
            self.assertFalse(state.exists())

    def test_missing_state_file_is_not_an_error(self):
        with tempfile.TemporaryDirectory() as d:
            state = pathlib.Path(d) / "nope.json"
            self.assertEqual(ml.stop_servers(servers=[], state_file=state), 0)
            self.assertFalse(state.exists())


if __name__ == "__main__":
    unittest.main()
