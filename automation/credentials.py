import keyring
from keyring.errors import KeyringError, PasswordDeleteError

SERVICE = "VertexBCIAutomation"
# Keyring stores passwords per username, so the active username is kept under a fixed key.
USERNAME_KEY = "__active_username__"


def saved_username():
    try:
        return keyring.get_password(SERVICE, USERNAME_KEY) or ""
    except KeyringError:
        return ""


def saved_password(username):
    if not username:
        return ""
    try:
        return keyring.get_password(SERVICE, username) or ""
    except KeyringError:
        return ""


def save_credentials(username, password):
    if not username or not password:
        raise ValueError("Both username and password are required.")
    previous = saved_username()
    keyring.set_password(SERVICE, username, password)
    keyring.set_password(SERVICE, USERNAME_KEY, username)
    if previous and previous != username:
        _delete(previous)


def clear_credentials():
    username = saved_username()
    if username:
        _delete(username)
    _delete(USERNAME_KEY)


def _delete(key):
    try:
        keyring.delete_password(SERVICE, key)
    except (PasswordDeleteError, KeyringError):
        pass


def resolve_credentials(credentials=None):
    """Explicit values first, then the login saved in Windows Credential Manager."""
    if credentials and credentials[0] and credentials[1]:
        return credentials
    username = saved_username()
    return username, saved_password(username)
