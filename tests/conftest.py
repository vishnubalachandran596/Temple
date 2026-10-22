import pytest

from store_helpers import new_env


@pytest.fixture()
def store_env(monkeypatch):
    e = new_env(monkeypatch)
    e.app._excel_armed = False
    yield e
    if e.app._excel_timer:
        e.app._excel_timer.cancel()
    e.app._excel_armed = False
    st = e.app.STORE
    if st is not None:
        st.close()
