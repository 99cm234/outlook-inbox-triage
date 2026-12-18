import pytest

from tests.fakes import make_world


@pytest.fixture
def world():
    return make_world()
