"""Password gates for the AMH hub. Passwords live in Streamlit Secrets, never in the code."""
import hmac
import time

import streamlit as st

MAX_TRIES = 5          # wrong attempts allowed before a short lock-out
LOCK_SECONDS = 60


def secret(name):
    """Read a password from Streamlit Secrets. Returns None if it is missing (the area then stays locked)."""
    try:
        value = st.secrets.get(name)
    except Exception:
        return None
    return str(value) if value not in (None, "") else None


def attempt(state, flag, given, expected, now=None):
    """Check one password try against `state` (a dict-like). Returns (ok, message)."""
    now = time.time() if now is None else now
    until = state.get(flag + "_until", 0)
    if now < until:
        return False, f"Too many attempts. Try again in {int(until - now) + 1} seconds."
    if hmac.compare_digest(str(given).encode("utf-8"), str(expected).encode("utf-8")):
        state[flag] = True
        state[flag + "_fails"] = 0
        return True, ""
    fails = state.get(flag + "_fails", 0) + 1
    state[flag + "_fails"] = fails
    if fails >= MAX_TRIES:
        state[flag + "_fails"] = 0
        state[flag + "_until"] = now + LOCK_SECONDS
        return False, f"Too many wrong attempts. Locked for {LOCK_SECONDS} seconds."
    return False, f"Wrong password ({MAX_TRIES - fails} tries left)."


def gate(flag, secret_name, title, prompt):
    """Show a password form until `flag` is unlocked. Returns True once the visitor is in."""
    if st.session_state.get(flag):
        return True
    st.subheader(title)
    expected = secret(secret_name)
    if not expected:
        st.error(f"`{secret_name}` is not set in this app's Secrets, so this area stays locked.")
        return False
    with st.form(f"form_{flag}"):
        pw = st.text_input(prompt, type="password")
        go = st.form_submit_button("Unlock")
    if go:
        ok, msg = attempt(st.session_state, flag, pw, expected)
        if ok:
            st.rerun()
        else:
            st.error(msg)
    return False


def lock_all():
    """Forget everything held for this visitor: logins, uploaded files and built reports."""
    for key in list(st.session_state.keys()):
        del st.session_state[key]
