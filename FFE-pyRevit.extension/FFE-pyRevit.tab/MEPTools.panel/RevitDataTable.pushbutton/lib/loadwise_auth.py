# -*- coding: utf-8 -*-
"""Purpose: sign HVAC Data users in to Loadwise and keep their Supabase session.
Behaviors: prompt on the WPF dispatcher and restore or refresh on the cloud worker.
Revit API: Revit 2025/2026 (.NET 8), no document access.
Design: native password input and a Windows user-encrypted session shared by Revit processes.
"""
import json
import os

import clr
clr.AddReference("System.Security.Cryptography.ProtectedData")
clr.AddReference("System.Security.Principal.Windows")
from System import Environment, Guid
from System.IO import Directory, File
from System.Security.Cryptography import CryptographicException, DataProtectionScope, ProtectedData
from System.Security.Principal import WindowsIdentity
from System.Text import Encoding
from System.Threading import AbandonedMutexException, Mutex
from System.Windows import HorizontalAlignment, SizeToContent, TextWrapping, Thickness, Window, WindowStartupLocation
from System.Windows.Controls import Button, Label, Orientation, PasswordBox, StackPanel, TextBlock, TextBox

from ffe_supabase import Client, RpcError, company_email


class LoadwiseSession(object):
    """Serialize cloud work against the Windows user's rotating Supabase session."""

    def __init__(self):
        root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
        self._path = os.path.join(root, "FFE-pyRevit", "RevitDataTable", "loadwise-session.bin")
        identity = WindowsIdentity.GetCurrent()
        try:
            self._mutexName = "Local\\FFE-pyRevit.Loadwise." + identity.User.Value
        finally:
            identity.Dispose()

    def _Read(self):
        """Allow a fresh sign-in when the cached session is missing or invalid."""
        if not File.Exists(self._path):
            return None
        try:
            clear = ProtectedData.Unprotect(File.ReadAllBytes(self._path), None, DataProtectionScope.CurrentUser)
            session = json.loads(Encoding.UTF8.GetString(clear))
            if (isinstance(session, dict) and company_email(session.get("email")) and
                    session.get("access_token") and session.get("refresh_token")):
                session["expires_at"] = int(session["expires_at"])
                return session
        except (CryptographicException, KeyError, TypeError, ValueError):
            return None
        return None

    def _Save(self, session):
        """Write the encrypted replacement atomically while holding the session mutex."""
        if session is None:
            File.Delete(self._path)
            return
        Directory.CreateDirectory(os.path.dirname(self._path))
        clear = Encoding.UTF8.GetBytes(json.dumps(session))
        encrypted = ProtectedData.Protect(clear, None, DataProtectionScope.CurrentUser)
        temporary = self._path + "." + Guid.NewGuid().ToString("N") + ".tmp"
        try:
            File.WriteAllBytes(temporary, encrypted)
            if File.Exists(self._path):
                File.Replace(temporary, self._path, None)
            else:
                File.Move(temporary, self._path)
        finally:
            File.Delete(temporary)

    def Run(self, work, credentials=None):
        """Restore the latest session, then run a cloud operation on the worker."""
        mutex = Mutex(False, self._mutexName)
        try:
            try:
                mutex.WaitOne()
            except AbandonedMutexException:
                # Windows acquired the mutex on this thread when its previous owner exited.
                pass
            try:
                client = Client(session=self._Read(), on_session=self._Save)
                if not client.access_token():
                    if credentials is None:
                        raise RpcError("Sign in with your @ffeinc.us account.", "SIGN_IN_REQUIRED")
                    try:
                        client.sign_in(*credentials)
                    except RpcError as error:
                        message = "Could not sign in to Loadwise. Check your connection and try again."
                        if error.code == "email_not_confirmed":
                            message = "Confirm your Loadwise email address, then try again."
                        elif error.code == "invalid_credentials":
                            message = "Check your Loadwise email and password, then try again."
                        elif error.status == 429:
                            message = "Too many sign-in attempts. Wait a moment and try again."
                        raise RpcError(message, "SIGN_IN_FAILED", error.status)
                return work(client)
            finally:
                mutex.ReleaseMutex()
        finally:
            mutex.Dispose()


def PromptForLoadwiseSignIn(owner, email="", message=None):
    """Collect credentials in a native modal dialog. The caller handles HTTPS off-thread."""
    dialog = Window()
    dialog.Owner = owner
    dialog.Title = "Sign in to Loadwise"
    dialog.Width = 360
    dialog.SizeToContent = SizeToContent.Height
    dialog.WindowStartupLocation = WindowStartupLocation.CenterOwner
    dialog.ShowInTaskbar = False
    content = StackPanel()
    content.Margin = Thickness(20)
    dialog.Content = content

    status = TextBlock()
    status.TextWrapping = TextWrapping.Wrap
    status.Text = message or "Sign in with your @ffeinc.us account to use Loadwise."
    content.Children.Add(status)
    emailInput = TextBox()
    emailInput.Text = email
    passwordInput = PasswordBox()
    for labelText, field in (("_Email", emailInput), ("_Password", passwordInput)):
        label = Label()
        label.Content = labelText
        label.Target = field
        content.Children.Add(label)
        content.Children.Add(field)

    buttons = StackPanel()
    buttons.Orientation = Orientation.Horizontal
    buttons.HorizontalAlignment = HorizontalAlignment.Right
    buttons.Margin = Thickness(0, 16, 0, 0)
    content.Children.Add(buttons)
    signIn = Button()
    signIn.Content = "Sign in"
    signIn.IsDefault = True
    cancel = Button()
    cancel.Content = "Cancel"
    cancel.IsCancel = True
    cancel.Margin = Thickness(8, 0, 0, 0)
    for button in (signIn, cancel):
        button.MinWidth = 74
        buttons.Children.Add(button)

    def Submit(sender, args):
        if not company_email(emailInput.Text):
            status.Text = "Enter your @ffeinc.us email address."
            emailInput.Focus()
        elif not passwordInput.Password:
            status.Text = "Enter your Loadwise password."
            passwordInput.Focus()
        else:
            dialog.DialogResult = True

    signIn.Click += Submit
    firstField = passwordInput if email else emailInput
    dialog.Loaded += lambda sender, args: firstField.Focus()
    try:
        if dialog.ShowDialog():
            return emailInput.Text, passwordInput.Password
        return None
    finally:
        passwordInput.Clear()
