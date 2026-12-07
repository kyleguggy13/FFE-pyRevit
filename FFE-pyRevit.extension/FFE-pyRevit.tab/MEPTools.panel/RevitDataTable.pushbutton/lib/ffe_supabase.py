# -*- coding: utf-8 -*-
"""Loadwise (FFE Mechanical) RPC client for IronPython 2.7 / CPython, with no Revit dependency.

SQL is owned by FFE-Mechanical/supabase/migrations (API v3). Every RPC needs a
signed-in @ffeinc.us account: call sign_in(email, password) once, then keep
client.session (it holds a refresh token, not the password) and pass it back as
Client(session=...) next time; on_session is called whenever it changes. Changes
are recorded under the account's name. Perform network requests away from the
Revit UI/ExternalEvent thread.
"""
import json
import re
import sys
import time

PROJECT_URL = "https://ncxylphudovrmvdgqsol.supabase.co"
PUBLISHABLE_KEY = "sb_publishable_VFbJW7ZQQh0Ro254lfXXvw_xesXNxTK"
COMPANY_DOMAIN = "ffeinc.us"
REFRESH_MARGIN_S = 60


OPERATIONS = ('list_projects', 'get_project', 'create_project', 'update_project', 'save_air_system',
              'delete_air_system', 'find_forma_project', 'ensure_forma_project', 'list_space_types', 'list_rooms',
              'save_room', 'delete_room', 'sync_revit_spaces', 'import_hap', 'list_hap_imports', 'get_hap_import',
              'delete_hap_import', 'import_excel', 'list_excel_imports', 'get_excel_import', 'delete_excel_import',
              'push_revit_spaces', 'list_revit_spaces', 'list_revit_parameters', 'list_space_links', 'save_space_link',
              'get_revit_model', 'disconnect_revit_model')
try:
    STRING_TYPES = (basestring,)
except NameError:
    STRING_TYPES = (str,)


def company_email(email):
    """True for an address at @ffeinc.us (the only accounts Loadwise accepts)."""
    if not isinstance(email, STRING_TYPES):
        return False
    return re.match(r"^[^@\s]+@" + re.escape(COMPANY_DOMAIN) + r"\Z", email.strip().lower()) is not None


class RpcError(Exception):
    def __init__(self, message, code=None, status=None, details=None):
        Exception.__init__(self, message)
        self.code = code
        self.status = status
        self.details = details


def _request(url, headers, payload):
    """Return (HTTP status, decoded JSON text); HTTP errors remain structured."""
    if sys.platform == "cli":
        from System.IO import StreamReader
        from System.Net import WebRequest, WebException
        from System.Text import Encoding
        request = WebRequest.Create(url)
        request.Method = "POST"
        request.ContentType = "application/json"
        request.Timeout = 30000
        request.ReadWriteTimeout = 30000
        request.AllowAutoRedirect = False
        for name, value in headers.items():
            request.Headers[name] = value
        data = Encoding.UTF8.GetBytes(payload)
        request.ContentLength = data.Length
        stream = request.GetRequestStream()
        try:
            stream.Write(data, 0, data.Length)
        finally:
            stream.Close()
        try:
            response = request.GetResponse()
        except WebException as error:
            response = error.Response
            if response is None:
                raise RpcError("Could not connect to Supabase.", "NETWORK_ERROR")
        try:
            reader = StreamReader(response.GetResponseStream())
            try:
                return int(response.StatusCode), reader.ReadToEnd()
            finally:
                reader.Close()
        finally:
            response.Close()
    from urllib.request import Request, build_opener, HTTPRedirectHandler
    from urllib.error import HTTPError

    class NoRedirect(HTTPRedirectHandler):
        def redirect_request(self, req, fp, code, msg, hdrs, newurl):
            return None

    request = Request(url, data=payload.encode("utf-8"), headers=dict(headers, **{"Content-Type": "application/json"}))
    try:
        response = build_opener(NoRedirect).open(request, timeout=30)
    except HTTPError as error:
        response = error
    try:
        return response.code, response.read().decode("utf-8")
    finally:
        response.close()


class Client(object):
    def __init__(self, url=PROJECT_URL, publishable_key=PUBLISHABLE_KEY, actor_name="", transport=None,
                 session=None, on_session=None):
        try:
            from urllib.parse import urlparse
        except ImportError:
            from urlparse import urlparse
        parsed = urlparse(url)
        if (parsed.scheme != "https" or not parsed.netloc or parsed.username or parsed.password
                or parsed.path not in ("", "/") or parsed.query or parsed.fragment):
            raise ValueError("Use the HTTPS Supabase project URL.")
        if not publishable_key.startswith("sb_publishable_"):
            raise ValueError("Use a Supabase publishable key.")
        if not isinstance(actor_name, STRING_TYPES) or len(actor_name.strip()) > 200:
            raise ValueError("Author names are limited to 200 characters.")
        self.url = url.rstrip("/")
        self.key = publishable_key
        self.actor_name = actor_name.strip()
        self.transport = transport or _request
        self.session = dict(session) if session else None
        self.on_session = on_session

    # ------------------------------------------------------------------ sign-in
    def _post(self, path, headers, body):
        # Keep CLR strings as Unicode until the HTTP transport encodes them as UTF-8.
        payload = json.dumps(body, ensure_ascii=False, allow_nan=False)
        try:
            return self.transport(self.url + path, headers, payload)
        except RpcError:
            raise
        except Exception:
            # A CLR WebException can also occur while opening the request stream.
            raise RpcError("Could not confirm the Loadwise request. Check your connection and retry.", "NETWORK_ERROR")

    def _auth(self, path, body, token=None):
        headers = {"apikey": self.key}
        if token:
            headers["Authorization"] = "Bearer " + token
        status, raw = self._post("/auth/v1/" + path, headers, body)
        try:
            result = json.loads(raw) if raw else {}
        except (ValueError, TypeError):
            raise RpcError("Supabase Auth returned an unreadable response.", "INVALID_RESPONSE", status)
        if not 200 <= status < 300:
            error = result if isinstance(result, dict) else {}
            raise RpcError(error.get("msg") or error.get("error_description") or error.get("message") or "Sign-in failed.",
                           error.get("error_code") or error.get("code") or "AUTH_FAILED", status)
        return result

    def _save(self, result, email):
        if not isinstance(result, dict) or not result.get("access_token") or not result.get("refresh_token"):
            raise RpcError("Supabase did not return a session.", "INVALID_RESPONSE")
        user = result.get("user") or {}
        expires_at = result.get("expires_at") or int(time.time()) + int(result.get("expires_in") or 3600)
        self.session = {"access_token": result["access_token"], "refresh_token": result["refresh_token"],
                        "expires_at": int(expires_at), "email": (user.get("email") or email or "").strip().lower()}
        if self.on_session:
            self.on_session(dict(self.session))
        return self.session

    def sign_in(self, email, password):
        """Sign in with an @ffeinc.us account and password. Keep client.session, never the password."""
        if not company_email(email):
            raise ValueError("Use your @" + COMPANY_DOMAIN + " email address.")
        email = email.strip().lower()
        return self._save(self._auth("token?grant_type=password", {"email": email, "password": password}), email)

    def refresh(self):
        """Exchange the refresh token for a new session; returns None (and forgets the session) if it was refused."""
        if not self.session:
            return None
        try:
            return self._save(self._auth("token?grant_type=refresh_token",
                                         {"refresh_token": self.session["refresh_token"]}), self.session.get("email"))
        except RpcError as error:
            if error.status in (400, 401, 403):
                self.sign_out(remote=False)
                return None
            raise

    def sign_out(self, remote=True):
        session, self.session = self.session, None
        if self.on_session:
            self.on_session(None)
        if remote and session:
            try:
                self._auth("logout?scope=local", {}, session["access_token"])
            except RpcError:
                pass

    def access_token(self):
        """A current access token, refreshed when it is about to expire, or None when sign-in is needed."""
        if self.session and self.session.get("expires_at", 0) - time.time() < REFRESH_MARGIN_S:
            self.refresh()
        return self.session["access_token"] if self.session else None

    # --------------------------------------------------------------------- RPCs
    def rpc(self, name, args=None):
        if not re.match(r"^ffe_v3_[a-z_]+\Z", name):
            raise ValueError("Use a version 3 Loadwise RPC.")
        def send(token):
            return self._post("/rest/v1/rpc/" + name,
                              {"apikey": self.key, "Authorization": "Bearer " + token}, args or {})

        token = self.access_token()
        if not token:
            raise RpcError("Sign in to Loadwise with your @" + COMPANY_DOMAIN + " account.", "SIGN_IN_REQUIRED", 401)
        status, raw = send(token)
        if status == 401 and self.refresh():
            status, raw = send(self.session["access_token"])
        if status == 401:
            if self.session:
                self.sign_out(remote=False)
            raise RpcError("Sign in to Loadwise again.", "SIGN_IN_REQUIRED", 401)
        try:
            result = json.loads(raw)
        except (ValueError, TypeError):
            raise RpcError("Supabase returned an unreadable response.", "INVALID_RESPONSE", status)
        if not 200 <= status < 300:
            error = result if isinstance(result, dict) else {}
            raise RpcError(error.get("message", "The shared data request failed."), error.get("code"), status, error.get("details"))
        if not isinstance(result, dict) or result.get("ok") is not True:
            raise RpcError("Supabase returned an unexpected response.", "INVALID_RESPONSE", status)
        return result

    def call(self, action, data=None):
        if action not in OPERATIONS or (data is not None and not isinstance(data, dict)):
            raise ValueError("Invalid Loadwise request.")
        request = dict(data or {})
        request["schemaVersion"] = 3
        if self.actor_name:
            request["actor"] = {"name": self.actor_name}
        return self.rpc("ffe_v3_" + action, {"p_request": request})


def _operation(action):
    def invoke(self, request=None):
        return self.call(action, request)
    invoke.__name__ = action
    invoke.__doc__ = "Call ffe_v3_" + action + " with a version 3 request dictionary."
    return invoke


for _action in OPERATIONS:
    setattr(Client, _action, _operation(_action))
