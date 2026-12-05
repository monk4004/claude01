from xlsxmasker.app import Lifecycle, create_app


class Clock:
    def __init__(self):
        self.t = 1000.0

    def __call__(self):
        return self.t


def make():
    c = Clock()
    return Lifecycle(silence=300, grace=5, clock=c), c


def test_no_exit_before_first_tab():
    life, c = make()
    c.t += 10_000
    assert not life.should_exit()


def test_hidden_tab_throttled_to_once_a_minute_stays_alive():
    life, c = make()
    life.beat("a")
    for _ in range(30):          # 30분 동안 1분에 한 번만 신호
        c.t += 60
        assert not life.should_exit()
        life.beat("a")


def test_exit_shortly_after_last_tab_closes():
    life, c = make()
    life.beat("a"); life.beat("b")
    life.bye("a")
    c.t += 10
    assert not life.should_exit()  # b가 아직 열려 있음
    life.bye("b")
    c.t += 3
    assert not life.should_exit()
    c.t += 3
    assert life.should_exit()


def test_reload_cancels_exit():
    life, c = make()
    life.beat("a")
    life.bye("a")                 # 새로 고침: 작별 후 새 탭 신호
    c.t += 1
    life.beat("a2")
    c.t += 60
    assert not life.should_exit()


def test_silent_tab_eventually_exits_and_resume_after_sleep():
    life, c = make()
    life.beat("a")
    c.t += 301
    assert life.should_exit()
    life.resume()                 # 절전에서 깨어남
    assert not life.should_exit()


def test_no_exit_while_request_in_progress():
    life, c = make()
    life.beat("a"); life.bye("a")
    life.busy = 1
    c.t += 100
    assert not life.should_exit()


def test_endpoints():
    life, c = make()
    client = create_app(life).test_client()
    base = "http://127.0.0.1:5000"
    assert client.post("/api/heartbeat?tab=x", base_url=base).status_code == 200
    assert "x" in life.tabs
    assert client.post("/api/bye?tab=x", base_url=base).status_code == 204
    assert life.tabs == {} and life.bye_at is not None
    assert life.busy == 0
