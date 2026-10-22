import pytest

from store_helpers import new_env


@pytest.fixture()
def store_env(monkeypatch):
    e = new_env(monkeypatch)
    yield e
    st = e.app.STORE
    if st is not None:
        st.close()
