"""A dropped Exchange connection pauses and reconnects instead of failing emails (no Outlook needed)."""
import os
import sys
sys.path.insert(0, os.path.dirname(__file__))
from fake_mapi import NET, ComError, Server, backup, run


def test_classifies_network_errors():
    assert backup.is_network_error(ComError(*NET))
    assert backup.is_network_error(ComError(-2147352567, "Exception", (0, None, None, None, 0, -2147221227), None))
    assert not backup.is_network_error(ComError(-2147467259, "Erro não especificado", None, None))   # E_FAIL
    assert not backup.is_network_error(ValueError("verificação falhou"))


def test_blip_is_waited_out():
    # Two copy rounds fail, then one delete call: all retried, nothing counted as an error.
    server = Server(down=5 + 1, del_down=1)
    gen = backup._generation[0]
    st, _ = run(server)
    assert (st.saved, st.errors, st.stopped) == (5, 0, ""), (st.saved, st.errors, st.stopped)
    assert st.deleted == 5 and not server.items
    assert backup._generation[0] > gen   # workers were told to log on again


def test_gives_up_when_server_stays_down():
    st, _ = run(Server(down=10 ** 6))
    assert st.stopped == backup.OFFLINE_STOP
    assert (st.saved, st.deleted, st.errors) == (0, 0, 5)


if __name__ == "__main__":
    test_classifies_network_errors(); test_blip_is_waited_out(); test_gives_up_when_server_stays_down()
    print("reconnect ok")
