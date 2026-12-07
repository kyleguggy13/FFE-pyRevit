# -*- coding: utf-8 -*-
__title__ = "FFE-Keynotes"
__version__ = "v1.8"
__persistentengine__ = True
__min_revit_ver__ = 2024
__doc__ = """Version = v1.8
Date    = 10.15.2026
__________________________________________________________________
Description:
Persistent WebView2 keynote manager for an external text file or a Generic Annotation
library stored in Supabase.
__________________________________________________________________
How-To:
- Click the button to open the keynote manager.
- Edit structured Key, Text, and Parent values.
- Click Save to merge edits into the assigned keynote file and reload Revit keynotes.
- Choose Generic Annotation Only mode for Generic Annotation keynotes without a text file.
__________________________________________________________________
Last update:
- [10.15.2026] - v1.8 Select compatible WebView2 assemblies for Revit 2024 and pyRevit 7.
- [10.06.2026] - v1.7 Model-stored library UUIDs preserve associations across renames, moves, and storage conversions.
- [10.06.2026] - v1.6 Text File to Generic Annotation Only conversion reuses the existing Supabase library.
- [10.06.2026] - v1.5 Added user-entered renumbering for duplicate Generic Annotation keys and direct type-name repairs.
- [10.06.2026] - v1.4 New project setup can merge or remove existing Generic Annotation keynotes.
- [09.16.2026] - v1.3 Added Supabase annotation libraries and Supabase template setup.
- [07.30.2026] - v1.2 Marked keynotes placed in other Revit models that share the library.
- [07.22.2026] - v1.1 Added bounded undo/redo history for unsaved keynote edits.
- [07.22.2026] - v1.0 Graduating to v1.0 with a stable feature set and improved performance.
__________________________________________________________________
Author: Kyle Guggenheim"""


"""
TODO:
- Add realtime updates when a keynote is added or removed.
- Figure out how to work around Keynote's workset.
- When user 1 deletes note and saves it deletes the note for user 2 without refresh.
- If user 1 is editing note prevent other users from placing that note until it's released.
- When done placing generic annotation keynotes, app thinks user aborted: "Could not place Generic Annotation keynote '4.05': The user aborted the pick operation." 
- Refresh the view after keynote placement.
- Establish safeguards for using the correct Generic Annotation family type and leader arrowhead.
- Establish safeguards for using the correct keynote schedule for Revit Keynotes and Generic Annotations.


Key behaviors:
- Opens a modeless WebView2 window and keeps it alive with pyRevit's
  persistent engine.
- Opens on Revit's current monitor while retaining the saved window size.
- Reads and rewrites the keynote file assigned to the current Revit document.
- Edits structured tab-delimited keynote rows in a WebView.
- Saves with row-level merge checks, timestamped backups, sidecar file locks,
  Supabase mirror updates, and an immediate Revit keynote table reload.
- When a keynote key is renamed, writable placed/model keynote references using
  the old key are updated to the new key.
- Places saved rows as either Revit User Keynotes or FFE_Symbol_Keynote Generic
  Annotations.
- Provides row-specific utility actions without changing the selected keynote first.
- Supports promoting notes to parents and demoting parents while preserving their descendant hierarchy.

Revit API notes:
- Targets Revit 2026. Works with 2025.
- Revit 2024 uses .NET Framework; WebView2 selection also supports that host.
- Modeless refresh/save requests are routed through ExternalEvent so
  document API calls run in a valid Revit API context.

Design decisions:
- Reuse compatible loaded WebView2 assemblies before selecting pyRevit's runtime-specific DLLs.
- New setup asks how to handle existing FFE Generic Annotation keynote types and placements.
- Removal is staged in a Revit transaction group and rolled back if setup fails.
- Text File mode uses the assigned file, with explicit template-based creation.
- Generic Annotation Only mode stores its library exclusively in Supabase.
- Revit holds placed annotations, family types, and verified library identity metadata; note contents remain in Supabase.
- Text File mode retains the shared-file source of truth and Supabase mirror.
- Malformed source lines are shown and block save because the structured
  editor cannot safely preserve or repair arbitrary tab layouts.
"""


# ____________________________________________________________________ IMPORTS
import codecs
import hashlib
import json
import os
import shutil
import time
import traceback
import uuid

import clr
clr.AddReference("System")
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System import Activator, AppDomain, Guid, Int64, String, Uri
from System.Collections.Generic import List
from System.Reflection import Assembly, AssemblyName
from System.Windows import Clipboard, ResizeMode, Thickness, Visibility, Window, WindowStartupLocation
from System.Windows.Controls import Grid, TextBlock
from System.Windows.Interop import WindowInteropHelper

try:
    from pyrevit.runtime.types import DocumentEventUtils
except:
    DocumentEventUtils = None

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    ElementType,
    ExternalResourceReference,
    ExternalResourceTypes,
    Family,
    FilteredElementCollector,
    KeyBasedTreeEntriesLoadResults,
    KeynoteTable,
    Material,
    ModelPathUtils,
    PathType,
    Transaction,
    TransactionGroup,
    TransactionStatus,
    Viewport,
    ViewSheet,
    WorksetKind,
)
from Autodesk.Revit.UI import ExternalEvent, IExternalEventHandler, PostableCommand, RevitCommandId
from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, DataStorage, Entity, Schema, SchemaBuilder

from pyrevit import BIN_DIR, forms, revit, script


# ____________________________________________________________________ PYTHON COMPATIBILITY
try:
    unicode
except NameError:
    unicode = str


# ____________________________________________________________________ VARIABLES
revit_app = __revit__.Application
doc = revit.doc

PATH_SCRIPT = os.path.dirname(__file__)
PATH_SUPPORT = os.path.join(PATH_SCRIPT, "support")
PATH_INDEX = os.path.join(PATH_SUPPORT, "index.html")

APP_NAME = "FFE Keynote Manager"
APP_VERSION = "v1.3"
LOCAL_APP_NAME = "KeynoteManager"
GENERIC_KEYNOTE_FAMILY_NAME = "FFE_Symbol_Keynote (Type)"
GENERIC_KEYNOTE_NUMBER_PARAMETER = "Number"
GENERIC_KEYNOTE_TEXT_PARAMETER = "Text"
GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME = "Arrow Filled 20 Degree"
MODEL_HEALTH_SAFE_MODE_MISSING_KEY_COUNT = 5
MODEL_HEALTH_SAFE_MODE_RATIO = 0.20
MODEL_HEALTH_SAFE_MODE_RATIO_MIN_MISSING_KEYS = 2
MODEL_HEALTH_SAFE_MODE_RATIO_MIN_PLACED_KEYS = 5

SHARED_SUPABASE_SETTINGS_PARTS = (
    "FFE Inc",
    "FFE Revit Users - Documents",
    "00-General",
    "Revit_Add-Ins",
    "FFE-pyRevit",
    "Documentation",
    "supabase.json",
)
PROVIDED_SHARED_SUPABASE_SETTINGS_PATH = "C:\\Users\\kyleg\\FFE Inc\\FFE Revit Users - Documents\\00-General\\Revit_Add-Ins\\FFE-pyRevit\\Documentation\\supabase.json"
SUPABASE_URL_KEYS = ("url", "projectUrl", "projectURL", "supabaseUrl", "Supabase URL", "Project URL")
SUPABASE_ANON_KEY_KEYS = ("anonKey", "anon_key", "publishableKey", "publishable_key", "Publishable key", "Anon key", "Public anon key")
SUPABASE_CLIENT_ID_KEYS = ("clientId", "client_id", "Client ID")

LOGGER = script.get_logger()

try:
    WINDOW_REFS
except NameError:
    WINDOW_REFS = []


# ____________________________________________________________________ LOG ACTION
def log_action(action, log_status):
    """Log action to the user's shared JSON log without interrupting the tool."""
    try:
        target_doc = revit.doc
        application = target_doc.Application
        username = application.Username
        log_dir = os.path.join(
            os.path.expanduser("~"),
            "FFE Inc", "FFE Revit Users - Documents", "00-General",
            "Revit_Add-Ins", "FFE-pyRevit", "Logs"
        )
        log_file = os.path.join(log_dir, username + "_revit_log.json")
        data_entry = {
            "datetime": time.strftime("%Y-%m-%d %H:%M:%S"),
            "username": username,
            "doc_title": target_doc.Title,
            "doc_path": target_doc.PathName or "<Untitled>",
            "revit_version_number": application.VersionNumber,
            "revit_build": application.VersionBuild,
            "action": action,
            "status": log_status,
        }

        if not os.path.exists(log_dir):
            os.makedirs(log_dir)
        if not os.path.exists(log_file):
            with open(log_file, "w") as file_obj:
                json.dump({"action": []}, file_obj)

        with open(log_file, "r+") as file_obj:
            file_data = json.load(file_obj)
            file_data.setdefault("action", []).append(data_entry)
            file_obj.seek(0)
            json.dump(file_data, file_obj, indent=4)
            file_obj.truncate()
        return data_entry
    except Exception:
        LOGGER.debug(traceback.format_exc())
        return None


# ____________________________________________________________________ BASIC HELPERS
def safe_str(value):
    if value is None:
        return ""
    try:
        return str(value)
    except:
        try:
            return value.ToString()
        except:
            return ""


def safe_unicode(value):
    if value is None:
        return u""
    if isinstance(value, unicode):
        return value
    try:
        return unicode(value, "utf-8")
    except:
        try:
            return unicode(value)
        except:
            return u""


def json_dumps(value):
    return json.dumps(value, ensure_ascii=True)


def json_loads(value):
    return json.loads(value)


def ensure_dir(path):
    if not os.path.exists(path):
        os.makedirs(path)
    return path


def get_local_app_dir():
    base_folder = os.environ.get("LOCALAPPDATA")
    if not base_folder:
        base_folder = os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return ensure_dir(os.path.join(base_folder, "FFE-pyRevit", LOCAL_APP_NAME))


def get_webview_user_data_folder():
    return ensure_dir(os.path.join(get_local_app_dir(), "WebView2"))


def get_settings_path():
    return os.path.join(get_local_app_dir(), "window-state.json")


def get_supabase_settings_path():
    return os.path.join(get_local_app_dir(), "supabase-settings.json")


def get_generated_at():
    return time.strftime("%Y-%m-%d %H:%M:%S")


def get_document_title(target_doc):
    try:
        return safe_str(target_doc.Title)
    except:
        return "Untitled Revit Document"


def get_client_name():
    try:
        username = safe_str(revit_app.Username).strip()
        if username:
            return username
    except:
        pass

    username = safe_str(os.environ.get("USERNAME")).strip()
    computer = safe_str(os.environ.get("COMPUTERNAME")).strip()
    if username and computer:
        return "{0}@{1}".format(username, computer)
    if username:
        return username
    return "Unknown User"


def looks_like_uri_path(path):
    value = safe_str(path).strip()
    marker_index = value.find("://")
    if marker_index <= 0:
        return False

    prefix = value[:marker_index]
    return "/" not in prefix and "\\" not in prefix


def normalize_path(path):
    value = safe_str(path).strip()
    if not value:
        return ""

    # Revit returns cloud resources as URI-like display paths such as
    # "Autodesk Docs://Project/Model.rvt". os.path.abspath treats those as
    # relative filesystem paths and incorrectly prefixes the process cwd.
    if looks_like_uri_path(value):
        return value

    try:
        return os.path.normcase(os.path.abspath(value))
    except:
        return os.path.normcase(value)


def get_shared_supabase_settings_paths():
    paths = []
    user_folder = os.path.expanduser("~")

    if user_folder and user_folder != "~":
        paths.append(os.path.join(user_folder, *SHARED_SUPABASE_SETTINGS_PARTS))

    paths.append(PROVIDED_SHARED_SUPABASE_SETTINGS_PATH)

    unique_paths = []
    seen_paths = {}
    for path in paths:
        normalized_path = normalize_path(path)
        if not normalized_path or normalized_path in seen_paths:
            continue
        seen_paths[normalized_path] = True
        unique_paths.append(path)

    return unique_paths


def read_json_file(path):
    if not path or not os.path.exists(path):
        return None
    try:
        with open(path, "rb") as file_obj:
            raw_value = file_obj.read()

        if raw_value.startswith(codecs.BOM_UTF8):
            raw_value = raw_value[len(codecs.BOM_UTF8):]

        try:
            return json.loads(raw_value.decode("utf-8"))
        except:
            return json.loads(raw_value)
    except:
        return None


def write_json_file(path, payload):
    try:
        ensure_dir(os.path.dirname(path))
        with open(path, "w") as file_obj:
            file_obj.write(json.dumps(payload, ensure_ascii=True, indent=2))
    except:
        try:
            LOGGER.debug(traceback.format_exc())
        except:
            pass


def read_user_settings():
    settings = read_json_file(get_settings_path()) or {}
    if isinstance(settings, dict):
        return settings
    return {}


def normalize_placement_mode(value):
    value = safe_str(value).strip()
    if value == "genericAnnotation":
        return "genericAnnotation"
    return "userKeynote"


def get_saved_placement_mode():
    return normalize_placement_mode(read_user_settings().get("placementMode"))


def save_placement_mode_setting(value):
    placement_mode = normalize_placement_mode(value)
    settings = read_user_settings()
    settings["placementMode"] = placement_mode
    write_json_file(get_settings_path(), settings)
    return placement_mode


def normalize_supabase_config_key(key):
    value = safe_str(key).strip().lower()
    value = value.replace(" ", "")
    value = value.replace("_", "")
    value = value.replace("-", "")
    return value


def get_supabase_config_value(settings, allowed_keys):
    if not isinstance(settings, dict):
        return ""

    allowed_lookup = {}
    for key in allowed_keys:
        allowed_lookup[normalize_supabase_config_key(key)] = True

    for key, value in settings.items():
        if normalize_supabase_config_key(key) in allowed_lookup:
            result = safe_str(value).strip()
            if result:
                return result

    return ""


def iter_supabase_settings_candidates(value):
    if isinstance(value, dict):
        yield value
        for nested_value in value.values():
            if isinstance(nested_value, (dict, list, tuple)):
                for candidate in iter_supabase_settings_candidates(nested_value):
                    yield candidate
    elif isinstance(value, (list, tuple)):
        for item in value:
            for candidate in iter_supabase_settings_candidates(item):
                yield candidate


def extract_supabase_settings(value):
    partial_settings = {}

    for candidate in iter_supabase_settings_candidates(value):
        url = get_supabase_config_value(candidate, SUPABASE_URL_KEYS)
        anon_key = get_supabase_config_value(candidate, SUPABASE_ANON_KEY_KEYS)
        client_id = get_supabase_config_value(candidate, SUPABASE_CLIENT_ID_KEYS)

        if not url and not anon_key:
            continue

        settings = {
            "url": url,
            "anonKey": anon_key,
            "clientId": client_id,
        }

        if url and anon_key:
            return settings

        if not partial_settings:
            partial_settings = settings

    return partial_settings


def load_shared_supabase_settings():
    for path in get_shared_supabase_settings_paths():
        settings = extract_supabase_settings(read_json_file(path))
        if settings.get("url") or settings.get("anonKey"):
            settings["settingsSourcePath"] = path
            return settings

    return {}


def load_supabase_settings():
    """Load saved/shared connection settings without opening native input forms."""
    settings_path = get_supabase_settings_path()
    settings = read_json_file(settings_path) or {}

    url = safe_str(settings.get("url")).strip()
    anon_key = safe_str(settings.get("anonKey") or settings.get("publishableKey")).strip()
    client_id = safe_str(settings.get("clientId")).strip()
    settings_source_path = settings_path

    if not client_id:
        client_id = safe_str(uuid.uuid4())

    if not (url and anon_key):
        shared_settings = load_shared_supabase_settings()
        if shared_settings:
            if not url:
                url = safe_str(shared_settings.get("url")).strip()
            if not anon_key:
                anon_key = safe_str(shared_settings.get("anonKey")).strip()
            settings_source_path = safe_str(shared_settings.get("settingsSourcePath")).strip() or settings_source_path

    payload = {
        "url": url,
        "anonKey": anon_key,
        "clientId": client_id,
        "clientName": get_client_name(),
        "settingsPath": settings_path,
        "settingsSourcePath": settings_source_path,
        "configured": bool(url and anon_key),
    }

    if url or anon_key:
        settings.update({
            "url": url,
            "anonKey": anon_key,
            "clientId": client_id,
            "clientName": payload["clientName"],
            "settingsSourcePath": settings_source_path,
        })
        write_json_file(settings_path, settings)

    return payload


def save_supabase_settings(values):
    """Validate popup values and persist both fields together in the existing user config."""
    try:
        from urllib.parse import urlparse
    except ImportError:
        from urlparse import urlparse
    url = safe_str(values.get("url")).strip().rstrip("/")
    anon_key = safe_str(values.get("anonKey")).strip()
    try:
        parsed = urlparse(url)
        valid_url = (parsed.scheme in ("http", "https") and parsed.hostname and
                     not parsed.username and not parsed.password and not parsed.query and not parsed.fragment and
                     not any(char.isspace() for char in url))
    except ValueError:
        valid_url = False
    if not valid_url:
        raise Exception("Enter a valid Supabase project URL beginning with https:// or http://.")
    if not anon_key or any(char.isspace() for char in anon_key):
        raise Exception("Enter a Supabase publishable key or legacy anon key without spaces.")
    settings_path = get_supabase_settings_path()
    settings = read_json_file(settings_path) or {}
    settings.update({"url": url, "anonKey": anon_key,
                     "clientId": settings.get("clientId") or safe_str(uuid.uuid4()),
                     "clientName": get_client_name(), "settingsSourcePath": settings_path})
    write_json_file(settings_path, settings)
    saved = read_json_file(settings_path) or {}
    if saved.get("url") != url or saved.get("anonKey") != anon_key:
        raise Exception("Could not save Supabase settings. Check access to your local settings folder and retry.")


# ____________________________________________________________________ WEBVIEW HELPERS
def get_revit_install_dir():
    """
    Get the Revit installation directory, which is needed to load the bundled WebView2 assemblies. 
    This function tries multiple methods to find the path in case of different Revit versions or configurations.
    """
    try:
        app_path = revit_app.ApplicationPath
        if app_path and os.path.exists(app_path):
            return os.path.dirname(app_path)
    except:
        pass

    try:
        version = safe_str(revit_app.VersionNumber) or "2026"
    except:
        version = "2026"

    return os.path.join(
        os.environ.get("ProgramFiles", r"C:\Program Files"),
        "Autodesk",
        "Revit {0}".format(version)
    )


def get_loaded_webview2_assemblies():
    """Inspect managed WebView2 assemblies without loading another SDK version."""
    return [assembly for assembly in AppDomain.CurrentDomain.GetAssemblies()
            if assembly.GetName().Name.startswith("Microsoft.Web.WebView2.")]


def describe_webview2_assembly(assembly):
    """Include assembly identity and origin even for assemblies with no file location."""
    try:
        location = assembly.Location or "[location unavailable]"
    except Exception:
        location = "[location unavailable]"
    return "{0} | {1}".format(assembly.GetName().FullName, location)


def format_webview2_error(error, details=None):
    """Preserve failure details and explain recovery from persistent DLL bindings."""
    lines = list(details or [])
    try:
        loaded = get_loaded_webview2_assemblies()
        lines.extend("Loaded: " + describe_webview2_assembly(assembly) for assembly in loaded)
        if not loaded:
            lines.append("No managed WebView2 assemblies are loaded.")
    except Exception as inspection_error:
        lines.append("Could not inspect loaded assemblies: {0}".format(inspection_error))
    return ("{0}\n\nWebView2 assembly details:\n{1}\n\n"
            "Fully close and restart Revit after installing this fix or changing add-ins. "
            "A pyRevit reload cannot replace loaded DLLs. If the failure persists after "
            "restart, share these versions and paths to identify the conflicting or missing DLLs."
            ).format(error, "\n".join(lines))


def get_webview2_core_reference(wpf_assembly):
    """Read the WPF control's declared Core dependency rather than assuming compatibility."""
    references = [name for name in wpf_assembly.GetReferencedAssemblies()
                  if name.Name == "Microsoft.Web.WebView2.Core"]
    if len(references) != 1:
        raise Exception("The WebView2 WPF assembly must reference exactly one Core assembly.")
    return references[0].FullName


def webview2_core_identity(assembly_name):
    """Compare SDK identities including version, culture, and public key token."""
    return "Microsoft.Web.WebView2.Core," + assembly_name.FullName.split(",", 1)[1]


def is_same_webview2_assembly_file(assembly, other):
    """Recognize copies of the same SDK DLL loaded in separate CLR contexts."""
    if assembly == other:
        return True
    if assembly.GetName().FullName != other.GetName().FullName:
        return False
    try:
        location = assembly.Location
        other_location = other.Location
    except Exception:
        return False
    return bool(location and other_location and
                os.path.normcase(location) == os.path.normcase(other_location))


def load_webview2_types():
    """Select one compatible Core/WPF pair and verify the actual CLR dependency binding."""
    core_name = "Microsoft.Web.WebView2.Core"
    wpf_name = "Microsoft.Web.WebView2.Wpf"
    details = []
    try:
        loaded = get_loaded_webview2_assemblies()
        cores = [assembly for assembly in loaded if assembly.GetName().Name == core_name]
        wpfs = [assembly for assembly in loaded if assembly.GetName().Name == wpf_name]
        core = cores[0] if cores else None
        wpf = wpfs[0] if wpfs else None
        if (any(not is_same_webview2_assembly_file(core, other) for other in cores[1:]) or
                any(not is_same_webview2_assembly_file(wpf, other) for other in wpfs[1:])):
            raise Exception("Multiple WebView2 Core or WPF assemblies are loaded and "
                            "could not be verified as copies of the same DLL.")
        expected_core = core.GetName().FullName if core is not None else None
        expected_wpf = wpf.GetName().FullName if wpf is not None else None
        if wpf is not None:
            reference = get_webview2_core_reference(wpf)
            if expected_core and reference != expected_core:
                raise Exception("Loaded WebView2 WPF requires {0}, but Core is {1}.".format(
                    reference, expected_core))
            expected_core = reference

        directories = []
        for assembly in (core, wpf):
            if assembly is not None:
                try:
                    if assembly.Location:
                        directories.append(os.path.dirname(assembly.Location))
                except Exception:
                    pass  # A locationless assembly can still match an installed SDK.
        for directory in (BIN_DIR, get_revit_install_dir()):
            if directory not in directories:
                directories.append(directory)

        def inspect_file(directory, name):
            path = os.path.join(directory, name + ".dll")
            if not os.path.isfile(path):
                details.append("Not found: " + path)
                return None
            identity = AssemblyName.GetAssemblyName(path)
            details.append("Candidate: {0} | {1}".format(identity.FullName, path))
            if identity.Name != name:
                raise Exception("Unexpected assembly identity in {0}.".format(path))
            return path, identity

        core_path = wpf_path = None
        if expected_core is None:
            # Inspect both files before loading either; a partial pyRevit SDK can fall
            # back to Revit, but an installed mismatched pair must be reported.
            for directory in directories:
                core_file = inspect_file(directory, core_name)
                wpf_file = inspect_file(directory, wpf_name)
                if core_file and wpf_file:
                    if core_file[1].FullName != webview2_core_identity(wpf_file[1]):
                        raise Exception("WebView2 Core and WPF SDK identities do not match.")
                    core_path, wpf_path = core_file[0], wpf_file[0]
                    expected_core = core_file[1].FullName
                    expected_wpf = wpf_file[1].FullName
                    break
        else:
            for directory in directories:
                if core is None and core_path is None:
                    candidate = inspect_file(directory, core_name)
                    if candidate and candidate[1].FullName == expected_core:
                        core_path = candidate[0]
                if wpf is None and wpf_path is None:
                    candidate = inspect_file(directory, wpf_name)
                    if candidate and webview2_core_identity(candidate[1]) == expected_core:
                        wpf_path = candidate[0]
                        expected_wpf = candidate[1].FullName

        if (core is None and core_path is None) or (wpf is None and wpf_path is None):
            raise Exception("No compatible WebView2 Core/WPF pair was found{0}.".format(
                " for " + expected_core if expected_core else ""))
        if core is None:
            core = Assembly.LoadFrom(core_path)
        if core.GetName().FullName != expected_core:
            raise Exception("The CLR loaded a different WebView2 Core assembly than selected.")
        if wpf is None:
            wpfs = [Assembly.LoadFrom(wpf_path)]

        # Revit can load the same WPF DLL in multiple contexts. Keep both types
        # from one WPF instance and verify the Core it actually binds to.
        for index, candidate_wpf in enumerate(wpfs):
            try:
                if candidate_wpf.GetName().FullName != expected_wpf:
                    raise Exception("The CLR loaded a different WebView2 WPF assembly than selected.")
                if get_webview2_core_reference(candidate_wpf) != expected_core:
                    raise Exception("The selected WebView2 WPF assembly references a different Core SDK.")

                webview_type = candidate_wpf.GetType("Microsoft.Web.WebView2.Wpf.WebView2", True)
                creation_type = candidate_wpf.GetType(
                    "Microsoft.Web.WebView2.Wpf.CoreWebView2CreationProperties", True)
                bound_core = webview_type.GetProperty("CoreWebView2").PropertyType.Assembly
                if not is_same_webview2_assembly_file(core, bound_core):
                    raise Exception("WebView2 WPF bound to an unexpected Core assembly: {0}".format(
                        describe_webview2_assembly(bound_core)))
                break
            except Exception as candidate_error:
                if index == len(wpfs) - 1:
                    raise
                details.append("Could not use WPF: {0} | {1}".format(
                    describe_webview2_assembly(candidate_wpf), candidate_error))

        try:
            native_dir = os.path.dirname(bound_core.Location) if bound_core.Location else None
        except Exception:
            native_dir = None
        if native_dir and native_dir not in os.environ.get("PATH", "").split(os.pathsep):
            os.environ["PATH"] = native_dir + os.pathsep + os.environ.get("PATH", "")
        if hasattr(clr, "GetPythonType"):
            return clr.GetPythonType(webview_type), clr.GetPythonType(creation_type)
        # pythonnet does not expose GetPythonType; preserve the two callable constructors
        # without importing an ambiguous Microsoft.Web.WebView2 namespace.
        return (lambda: Activator.CreateInstance(webview_type),
                lambda: Activator.CreateInstance(creation_type))
    except Exception as error:
        raise Exception(format_webview2_error(error, details))


def make_file_uri(path):
    absolute_path = os.path.abspath(path).replace("\\", "/")
    return Uri("file:///" + absolute_path.replace(" ", "%20"))


# ____________________________________________________________________ KEYNOTE PATH HELPERS
def iterate_external_resource_references(refs, strict=False):
    if refs is None:
        if strict:
            raise Exception("Could not read the keynote table external references.")
        return []

    try:
        return list(dict(refs).items())
    except:
        pass

    try:
        return [(item.Key, item.Value) for item in refs]
    except:
        pass

    try:
        items = []
        enumerator = refs.GetEnumerator()
        while enumerator.MoveNext():
            current = enumerator.Current
            items.append((current.Key, current.Value))
        return items
    except:
        pass

    try:
        return list(refs.Items)
    except:
        if strict:
            raise Exception("Could not enumerate the keynote table external references.")
        return []


def get_reference_path(resource_ref):
    if resource_ref is None:
        return ""

    try:
        path = safe_str(resource_ref.InSessionPath).strip()
        if path:
            return path
    except:
        pass

    return ""


def get_keynote_file_reference_path(keynote_table):
    """Read the stored local/network path when the resource has no session path."""
    if not keynote_table.IsExternalFileReference():
        return ""
    file_ref = keynote_table.GetExternalFileReference()
    model_path = file_ref.GetPath()
    stored_path = safe_str(ModelPathUtils.ConvertModelPathToUserVisiblePath(model_path)).strip() if model_path else ""
    if not stored_path:
        return ""
    try:
        absolute_path = file_ref.GetAbsolutePath()
        if absolute_path:
            path = safe_str(ModelPathUtils.ConvertModelPathToUserVisiblePath(absolute_path)).strip()
            if path:
                return path
    except Exception:
        pass
    if os.path.isabs(stored_path) or looks_like_remote_resource(stored_path):
        return stored_path
    # Do not resolve relative/content paths against the manager's working directory.
    raise Exception("Could not resolve the assigned keynote file path: {0}".format(stored_path))


def is_empty_keynote_reference(resource_ref, resource_type):
    """Recognize an empty built-in reference; unknown or broken servers stay configured."""
    if resource_ref is None:
        return True
    try:
        if safe_str(resource_ref.InSessionPath).strip() or resource_ref.HasValidDisplayPath():
            return False
        info = iterate_external_resource_references(resource_ref.GetReferenceInformation(), strict=True)
        # Revit's built-in file server stores Path and PathType. PathType alone is
        # not an assignment: a new table can retain the default file path mode.
        # https://static.au-uw2-prd.autodesk.com/Class_Handout_SD125671_Get_Your_Linked_Data_from_Anywhere_with_the_Revit_API_Rahul_Bhobe_2.pdf
        if any(safe_str(value).strip() for key, value in info if safe_str(key) != "PathType"):
            return False
        server_id = safe_str(resource_ref.ServerId).lower()
        if server_id == "bd4f0f53-394a-4468-b37e-1e7949013382":
            return True
        # Revit can also supply a default reference without an assigned server.
        return (server_id == "00000000-0000-0000-0000-000000000000" and
                not resource_ref.IsValidReference(resource_type))
    except Exception:
        return False


def get_keynote_reference(target_doc, allow_unassigned=False):
    """
    Get the keynote table and file reference for the given document, or raise an exception if it cannot be accessed.
    """
    if target_doc is None:
        raise Exception("No active Revit document is available.")

    keynote_table = KeynoteTable.GetKeynoteTable(target_doc)
    if keynote_table is None:
        raise Exception("This document does not expose a Revit keynote table.")

    refs = None
    try:
        refs = keynote_table.GetExternalResourceReferences()
    except Exception as exc:
        raise Exception("Could not read the keynote table external reference: {0}".format(exc))

    references = iterate_external_resource_references(refs, strict=True)
    unresolved_reference = False
    for ref_type, resource_ref in references:
        keynote_path = get_reference_path(resource_ref)
        if keynote_path:
            return keynote_table, resource_ref, keynote_path
        try:
            keynote_path = get_keynote_file_reference_path(keynote_table)
        except Exception as exc:
            raise Exception("Could not read the stored keynote file reference: {0}".format(exc))
        if keynote_path:
            return keynote_table, resource_ref, keynote_path
        if not is_empty_keynote_reference(resource_ref, ref_type):
            unresolved_reference = True

    if unresolved_reference:
        raise Exception("The assigned keynote reference does not expose a readable file path.")
    if allow_unassigned:
        return keynote_table, None, ""
    raise Exception("This document does not have a file-based keynote table reference.")


def looks_like_remote_resource(path):
    """
    Detect if the path looks like a remote resource that cannot be read as a local file.
    """
    value = safe_str(path).lower()
    return (
        value.startswith("http://") or
        value.startswith("https://") or
        value.startswith("rsn://") or
        value.startswith("bim 360://") or
        value.startswith("acc://")
    )


# ____________________________________________________________________ FILE ENCODING HELPERS
def read_binary_file(path):
    with open(path, "rb") as file_obj:
        return file_obj.read()


def write_binary_file(path, data):
    with open(path, "wb") as file_obj:
        file_obj.write(data)


def detect_line_ending(text):
    if "\r\n" in text:
        return "\r\n"
    if "\n" in text:
        return "\n"
    if "\r" in text:
        return "\r"
    return "\r\n"


def decode_keynote_bytes(raw_bytes):
    if raw_bytes.startswith(codecs.BOM_UTF8):
        return raw_bytes[len(codecs.BOM_UTF8):].decode("utf-8"), "utf-8-sig"

    if raw_bytes.startswith(codecs.BOM_UTF16_LE):
        return raw_bytes[len(codecs.BOM_UTF16_LE):].decode("utf-16-le"), "utf-16-le-bom"

    if raw_bytes.startswith(codecs.BOM_UTF16_BE):
        return raw_bytes[len(codecs.BOM_UTF16_BE):].decode("utf-16-be"), "utf-16-be-bom"

    if b"\x00" in raw_bytes[:200]:
        try:
            return raw_bytes.decode("utf-16"), "utf-16"
        except:
            pass

    try:
        return raw_bytes.decode("utf-8"), "utf-8"
    except:
        pass

    try:
        return raw_bytes.decode("mbcs"), "mbcs"
    except:
        return raw_bytes.decode("latin-1"), "latin-1"


def encode_keynote_text(text, encoding):
    value = safe_unicode(text)
    encoding = safe_str(encoding) or "utf-8"

    if encoding == "utf-8-sig":
        return codecs.BOM_UTF8 + value.encode("utf-8")

    if encoding == "utf-16-le-bom":
        return codecs.BOM_UTF16_LE + value.encode("utf-16-le")

    if encoding == "utf-16-be-bom":
        return codecs.BOM_UTF16_BE + value.encode("utf-16-be")

    return value.encode(encoding)


def get_file_state(path):
    raw_bytes = read_binary_file(path)
    return {
        "fileHash": hashlib.sha256(raw_bytes).hexdigest(),
        "lastWriteUtc": os.path.getmtime(path),
        "size": len(raw_bytes),
    }


def check_file_write_available(path):
    if not os.path.exists(path):
        return False, "The keynote file does not exist."

    if not os.path.isfile(path):
        return False, "The keynote path is not a file."

    try:
        if os.access(path, os.W_OK) is False:
            return False, "The keynote file is not writable for the current Windows user."
    except:
        pass

    try:
        file_obj = open(path, "r+b")
        file_obj.close()
        return True, "The keynote file is writable."
    except Exception as exc:
        return False, "The keynote file could not be opened for writing: {0}".format(exc)


# ____________________________________________________________________ KEYNOTE PARSING / VALIDATION
def make_issue(severity, message, key="", line_number=None, code=""):
    """
    Create a structured issue dictionary for reporting problems with keynote entries.
     - severity: "error" or "warning"
     - message: human-readable description of the issue
     - key: the keynote key associated with the issue, if applicable
     - line_number: the line number in the source text where the issue was found, if applicable
     - code: a short identifier for the type of issue, useful for programmatic handling   
    """
    issue = {
        "severity": severity,
        "message": message,
        "key": key or "",
        "code": code or "",
    }
    if line_number is not None:
        issue["lineNumber"] = line_number
    return issue


def normalize_keynote_lines(text):
    value = safe_unicode(text)
    return value.replace("\r\n", "\n").replace("\r", "\n").split("\n")


def is_keynote_comment_line(line):
    return safe_unicode(line).lstrip().startswith(u"#")


def natural_sort_parts(value):
    value = safe_unicode(value).strip().lower()
    parts = []
    token = u""
    token_is_digit = None

    def append_token():
        if not token:
            return
        if token_is_digit:
            parts.append((0, int(token), len(token)))
        else:
            parts.append((1, token))

    for character in value:
        character_is_digit = character.isdigit()
        if token and character_is_digit != token_is_digit:
            append_token()
            token = character
        else:
            token += character
        token_is_digit = character_is_digit

    append_token()
    return tuple(parts)


def natural_entry_sort_key(entry):
    key = safe_unicode((entry or {}).get("key")).strip()
    text = safe_unicode((entry or {}).get("text")).strip()
    try:
        line_number = int((entry or {}).get("lineNumber") or 0)
    except:
        line_number = 0
    return (natural_sort_parts(key), key.lower(), text.lower(), line_number)


def escape_keynote_metadata_value(value):
    return safe_unicode(value).replace(u"\"", u"\\\"")


def format_keynote_encoding_label(encoding):
    value = safe_str(encoding).strip().lower()
    if value.startswith("utf-16"):
        return "UTF-16"
    if value == "utf-8-sig":
        return "UTF-8 BOM"
    if value == "utf-8":
        return "UTF-8"
    if value == "mbcs":
        return "Windows ANSI"
    if value == "latin-1":
        return "Latin-1"
    return safe_str(encoding).strip() or "UTF-8"


def make_keynote_metadata_header(source_path, encoding):
    return u'# @datastore("txt") @source("{0}") @encoding("{1}")'.format(
        escape_keynote_metadata_value(source_path),
        escape_keynote_metadata_value(format_keynote_encoding_label(encoding))
    )


def parse_keynote_text(text):
    entries = []
    issues = []

    for line_index, line in enumerate(normalize_keynote_lines(text)):
        line_number = line_index + 1
        if not line.strip():
            continue
        if is_keynote_comment_line(line):
            continue

        parts = line.split("\t")
        if len(parts) == 2:
            key = parts[0].strip()
            keynote_text = parts[1].strip()
            parent_key = ""
        elif len(parts) == 3:
            key = parts[0].strip()
            keynote_text = parts[1].strip()
            parent_key = parts[2].strip()
        else:
            issues.append(make_issue(
                "error",
                "Line {0} is not a valid keynote row. Expected 2 or 3 tab-delimited columns.".format(line_number),
                "",
                line_number,
                "malformedLine"
            ))
            continue

        entries.append({
            "id": "line-{0}".format(line_number),
            "key": key,
            "text": keynote_text,
            "parentKey": parent_key,
            "lineNumber": line_number,
        })

    return entries, issues


def validate_entries(entries, source_issues=None):
    issues = []
    entries = entries or []
    source_issues = source_issues or []

    for issue in source_issues:
        issues.append(issue)

    key_counts = {}
    key_to_entry = {}

    for entry in entries:
        key = safe_unicode(entry.get("key")).strip()
        text = safe_unicode(entry.get("text")).strip()
        parent_key = safe_unicode(entry.get("parentKey")).strip()
        line_number = entry.get("lineNumber")

        if not key:
            issues.append(make_issue("error", "Key is required.", key, line_number, "emptyKey"))

        for field_name, field_value in [("Key", key), ("Text", text), ("Parent", parent_key)]:
            if "\t" in field_value or "\r" in field_value or "\n" in field_value:
                issues.append(make_issue(
                    "error",
                    "{0} cannot contain tabs or line breaks.".format(field_name),
                    key,
                    line_number,
                    "invalidFieldCharacter"
                ))

        if key:
            key_counts[key] = key_counts.get(key, 0) + 1
            if key not in key_to_entry:
                key_to_entry[key] = entry

    for key, count in key_counts.items():
        if count > 1:
            issues.append(make_issue(
                "error",
                "Duplicate keynote key: {0}".format(key),
                key,
                None,
                "duplicateKey"
            ))

    for entry in entries:
        key = safe_unicode(entry.get("key")).strip()
        parent_key = safe_unicode(entry.get("parentKey")).strip()
        line_number = entry.get("lineNumber")

        if parent_key and parent_key not in key_to_entry:
            issues.append(make_issue(
                "error",
                "Parent key '{0}' was not found.".format(parent_key),
                key,
                line_number,
                "missingParent"
            ))

    parent_map = {}
    for entry in entries:
        key = safe_unicode(entry.get("key")).strip()
        parent_key = safe_unicode(entry.get("parentKey")).strip()
        if key:
            parent_map[key] = parent_key

    visited_cycles = set()
    for entry in entries:
        key = safe_unicode(entry.get("key")).strip()
        if not key or key in visited_cycles:
            continue

        chain = []
        seen = set()
        cursor = key
        while cursor:
            if cursor in seen:
                issues.append(make_issue(
                    "error",
                    "Parent cycle detected at key '{0}'.".format(cursor),
                    key,
                    entry.get("lineNumber"),
                    "parentCycle"
                ))
                for chain_key in chain:
                    visited_cycles.add(chain_key)
                break
            seen.add(cursor)
            chain.append(cursor)
            cursor = parent_map.get(cursor, "")

    if not entries:
        issues.append(make_issue(
            "warning",
            "The keynote file contains no readable keynote entries.",
            "",
            None,
            "emptyFile"
        ))

    return issues


def has_error_issues(issues):
    for issue in issues or []:
        if safe_str(issue.get("severity")).lower() == "error":
            return True
    return False


def canonicalize_entries(entries, line_ending, source_path="", encoding=""):
    entries = entries or []
    line_ending = line_ending or "\r\n"

    children = {}
    ordered_entries = []

    for entry in entries:
        normalized = {
            "key": safe_unicode(entry.get("key")).strip(),
            "text": safe_unicode(entry.get("text")).strip(),
            "parentKey": safe_unicode(entry.get("parentKey")).strip(),
            "lineNumber": entry.get("lineNumber"),
        }
        ordered_entries.append(normalized)
        parent_key = normalized["parentKey"]
        if parent_key not in children:
            children[parent_key] = []
        children[parent_key].append(normalized)

    for parent_key in children:
        children[parent_key].sort(key=natural_entry_sort_key)

    lines = [
        make_keynote_metadata_header(source_path, encoding),
        u'# --------------------- @table(categories:"Root Keynotes Table")',
    ]
    visited = set()

    def append_category_row(entry):
        lines.append(u"{0}\t{1}".format(entry["key"], entry["text"]))

    def append_keynote_row(entry):
        lines.append(u"{0}\t{1}\t{2}".format(entry["key"], entry["text"], entry["parentKey"]))

    def append_keynote_branch(entry):
        entry_key = entry["key"]
        if entry_key in visited:
            return
        visited.add(entry_key)
        append_keynote_row(entry)
        for child in children.get(entry_key, []):
            append_keynote_branch(child)

    for root_entry in children.get("", []):
        append_category_row(root_entry)

    lines.append(u'# --------------------- @table(keynotes:"Keynotes Table")')

    for root_entry in children.get("", []):
        for child_entry in children.get(root_entry["key"], []):
            append_keynote_branch(child_entry)

    for entry in sorted(ordered_entries, key=natural_entry_sort_key):
        if entry["parentKey"] and entry["key"] not in visited:
            append_keynote_branch(entry)

    if len(lines) <= 3:
        return u""

    return safe_unicode(line_ending).join(lines) + safe_unicode(line_ending)


# ____________________________________________________________________ PAYLOAD / SAVE HELPERS
def make_empty_model_health(status="notScanned", message="Model health has not been scanned."):
    return {
        "status": status,
        "message": message,
        "scannedAt": None,
        "safeModeRecommended": False,
        "signature": "",
        "placedKeyCount": 0,
        "placedCount": 0,
        "missingKeyCount": 0,
        "missingPlacedCount": 0,
        "missingRatio": 0,
        "userKeynoteCount": 0,
        "genericAnnotationCount": 0,
        "sheetCount": 0,
        "unsheetedCount": 0,
        "skippedCount": 0,
        "placedKeyMap": {},
        "placedKeynotes": [],
        "issues": [],
    }


# ____________________________________________________________________ SUPABASE ANNOTATION LIBRARY
LIBRARY_ASSOCIATION_SCHEMA_GUID = "c7faab32-7e9e-4b98-84f6-dbea18b8b03a"
LIBRARY_ASSOCIATION_FIELDS = {
    "libraryId": "LibraryId", "projectUrl": "ProjectUrl", "libraryKey": "LibraryKey",
    "storageMode": "StorageMode", "documentKey": "DocumentKey", "keynotePath": "KeynotePath",
    "annotationKey": "AnnotationKey",
}


def get_library_association_schema(create=False):
    schema = Schema.Lookup(Guid(LIBRARY_ASSOCIATION_SCHEMA_GUID))
    if schema is not None or not create:
        return schema
    builder = SchemaBuilder(Guid(LIBRARY_ASSOCIATION_SCHEMA_GUID))
    builder.SetSchemaName("FFEKeynoteLibraryAssociationV1")
    builder.SetReadAccessLevel(AccessLevel.Public)
    builder.SetWriteAccessLevel(AccessLevel.Public)
    for field_name in sorted(LIBRARY_ASSOCIATION_FIELDS.values()):
        builder.AddSimpleField(field_name, String)
    return builder.Finish()


def find_library_association_storage(target_doc, allow_conflicts=False):
    schema = get_library_association_schema()
    if schema is None:
        return []
    records = []
    for storage in FilteredElementCollector(target_doc).OfClass(DataStorage).ToElements():
        entity = storage.GetEntity(schema)
        if not entity.IsValid():
            continue
        record = {key: safe_unicode(entity.Get[String](schema.GetField(field))).strip()
                  for key, field in LIBRARY_ASSOCIATION_FIELDS.items()}
        # Invalid saved metadata must never become an unbound/new library.
        if not allow_conflicts:
            record["libraryId"] = str(uuid.UUID(record["libraryId"]))
        if not allow_conflicts and (not record["projectUrl"] or not record["libraryKey"] or record["storageMode"] not in ("file", "annotation")):
            raise Exception("The saved keynote library association is invalid. Use Change Library in Settings to repair it.")
        records.append((storage, record))
    identities = set((record["libraryId"], record["projectUrl"]) for storage, record in records)
    if len(identities) > 1 and not allow_conflicts:
        raise Exception("This model contains conflicting keynote library associations. Use Change Library in Settings to choose one.")
    return records


def read_library_association(target_doc):
    records = find_library_association_storage(target_doc)
    return records[0][1] if records else None


def write_library_association(target_doc, record, replace_existing=False):
    record = {key: safe_unicode(record.get(key)).strip() for key in LIBRARY_ASSOCIATION_FIELDS}
    record["libraryId"] = str(uuid.UUID(record["libraryId"]))
    if not record["projectUrl"] or not record["libraryKey"] or record["storageMode"] not in ("file", "annotation"):
        raise Exception("A verified Supabase library and project are required for the association.")
    records = find_library_association_storage(target_doc, allow_conflicts=replace_existing)
    if records and all(previous == record for storage, previous in records):
        return False
    transaction = Transaction(target_doc, "Associate FFE Keynote Library")
    try:
        transaction.Start()
        schema = get_library_association_schema(create=True)
        if not records:
            records = [(DataStorage.Create(target_doc), {})]
        for storage, previous in records:
            entity = Entity(schema)
            for key, field in LIBRARY_ASSOCIATION_FIELDS.items():
                entity.Set[String](schema.GetField(field), record[key])
            storage.SetEntity(entity)
        if transaction.Commit() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the library association.")
    except Exception:
        if transaction.GetStatus() == TransactionStatus.Started:
            transaction.RollBack()
        raise
    return True


def library_association_project_url():
    return safe_unicode(load_supabase_settings().get("url")).strip().rstrip("/").lower()


def checked_library_association(target_doc):
    record = read_library_association(target_doc)
    if record and record["projectUrl"] != library_association_project_url():
        raise Exception("This model's keynote library belongs to a different Supabase project. Restore its connection or use Change Library in Settings.")
    return record


def remember_library_association(target_doc, payload, snapshot):
    """Persist only verified identity metadata; note contents remain in Supabase."""
    previous = checked_library_association(target_doc) or {}
    identity = get_document_analytics_identity(target_doc)
    if identity["documentKeySource"] == "title":
        return payload
    record = make_library_association_record(target_doc, payload, snapshot, previous)
    payload["libraryId"] = record["libraryId"]
    payload["libraryKey"] = record["libraryKey"]
    try:
        if write_library_association(target_doc, record):
            payload.setdefault("issues", []).append(make_issue("warning",
                "The library association was saved in the model. Save/Sync Revit to persist and share it.", code="libraryAssociationSaved"))
    except Exception as exc:
        payload.setdefault("issues", []).append(make_issue("warning",
            "The library is connected, but its model association could not be saved: " + safe_str(exc) +
            " Resolve model ownership and Refresh, then Save/Sync Revit.", code="libraryAssociationWriteFailed"))
    return payload


def make_library_association_record(target_doc, payload, snapshot, previous=None):
    previous = previous or {}
    identity = get_document_analytics_identity(target_doc)
    return {"libraryId": snapshot["libraryId"], "projectUrl": library_association_project_url(),
              "libraryKey": snapshot["libraryKey"], "storageMode": payload.get("storageMode", "file"),
              "documentKey": identity["documentKey"],
              "keynotePath": normalize_path(payload.get("keynotePath") or previous.get("keynotePath") or ""),
              "annotationKey": snapshot.get("annotationLibraryKey") or previous.get("annotationKey") or
                  (snapshot["libraryKey"] if snapshot["libraryKey"].startswith("annotation:") else "annotation:" + snapshot["libraryId"])}


def resolve_file_library_association(target_doc, payload):
    record = checked_library_association(target_doc)
    if record:
        payload.update({"libraryId": record["libraryId"], "libraryKey": record["libraryKey"]})
    if not (payload.get("supabase") or {}).get("configured"):
        return payload
    try:
        snapshot = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": record["libraryId"]}) if record else \
            keynote_supabase_rpc("get_keynote_snapshot", {"p_library_key": payload["fileLibraryKey"]}, allow_missing=True)
    except Exception as exc:
        if not record or safe_str(exc).startswith("Could not access the Supabase keynote library."):
            payload.setdefault("issues", []).append(make_issue("warning", safe_str(exc), code="libraryAssociationLookupFailed"))
            return payload  # Cached UUID remains attached; the client must not create a replacement.
        raise
    if not record and snapshot.get("notFound") is True:
        return payload
    if snapshot.get("status") != "ready" or not snapshot.get("libraryId"):
        raise Exception(snapshot.get("message") or "Could not verify the keynote library association.")
    if snapshot.get("sourceType", "file") != "file":
        raise Exception("The associated library is in Generic Annotation Only mode. Select that mode in Settings.")
    payload.update({"libraryId": snapshot["libraryId"], "libraryKey": snapshot["libraryKey"]})
    if record and record.get("keynotePath") != payload["fileLibraryKey"]:
        snapshot = keynote_supabase_rpc("link_keynote_library_path", {
            "p_library_id": snapshot["libraryId"], "p_file_key": payload["fileLibraryKey"],
            "p_display_path": payload["keynotePath"]})
    elif snapshot.get("fileLibraryKey") and snapshot["fileLibraryKey"] != payload["fileLibraryKey"]:
        raise Exception("The library's keynote file moved to '{0}'. Reconnect Keynote File before saving or syncing this model.".format(
            snapshot.get("displayPath") or snapshot["fileLibraryKey"]))
    # Initial attachment is written after the file has actually been mirrored.
    if record or snapshot.get("fileHash") == payload.get("fileHash"):
        remember_library_association(target_doc, payload, snapshot)
    return payload


def reconcile_model_library_association(target_doc):
    record = checked_library_association(target_doc)
    if not record:
        return
    identity = get_document_analytics_identity(target_doc)
    if identity["documentKeySource"] == "title":
        raise Exception("Save this project before choosing its keynote library association.")
    if record.get("documentKey") == identity["documentKey"]:
        return
    choice = forms.CommandSwitchWindow.show([
        "Keep existing library", "Create independent library", "Cancel"],
        message="The Revit project path changed. For a renamed or moved model, keep the existing library. "
                "For a separate project copy, create an independent library. Text File copies will ask for a new keynote file.")
    if choice == "Keep existing library":
        record["documentKey"] = identity["documentKey"]
        write_library_association(target_doc, record)
    elif choice == "Create independent library":
        if fork_model_keynote_library(target_doc, record) is None:
            raise Exception("Independent library creation canceled. The original association was kept.")
    else:
        raise Exception("Library association choice canceled. Refresh to choose how this model will use keynotes.")


def get_storage_mode_preference(target_doc):
    settings = read_user_settings()
    key = get_document_analytics_identity(target_doc)["documentKey"]
    mode = (settings.get("storageModes") or {}).get(key)
    if mode is None:
        record = checked_library_association(target_doc)
        return record.get("storageMode") if record else None
    # Retain the user's selection from the unreleased RVT-storage implementation.
    return "annotation" if mode in ("model", "annotation") else "file"


def get_storage_mode(target_doc):
    return get_storage_mode_preference(target_doc) or "file"


def save_storage_mode(target_doc, mode):
    settings = read_user_settings()
    modes = settings.get("storageModes") or {}
    modes[get_document_analytics_identity(target_doc)["documentKey"]] = mode
    settings["storageModes"] = modes
    write_json_file(get_settings_path(), settings)


def annotation_library_key(target_doc):
    """Use the stored annotation alias, with the legacy central/cloud path for adoption."""
    record = checked_library_association(target_doc)
    if record:
        return record.get("annotationKey") or "annotation:" + record["libraryId"]
    identity = get_document_analytics_identity(target_doc)
    if identity["documentKeySource"] == "title":
        raise Exception("Save the Revit project before setting up Generic Annotation Only mode.")
    return "annotation:" + identity["documentKey"]


def check_keynote_rpc_result(result, allow_missing=False):
    """Recognize the deployed snapshot API's explicit not-found response only."""
    if not isinstance(result, dict):
        raise Exception("Supabase returned an invalid keynote response.")
    if result.get("status") == "error":
        if allow_missing and result.get("message") == "Keynote library was not found.":
            result["notFound"] = True
        else:
            raise Exception(result.get("message") or "Supabase rejected the request.")
    return result


def keynote_supabase_rpc(name, arguments, allow_missing=False):
    """Fetch canonical cloud data in the Revit event; credentials never enter status messages."""
    from System.Net import WebRequest
    from System.Text import Encoding
    from System.IO import StreamReader
    settings = load_supabase_settings()
    if not settings.get("configured"):
        raise Exception("Configure Supabase before using Generic Annotation Only mode.")
    request = WebRequest.Create(settings["url"].rstrip("/") + "/rest/v1/rpc/" + name)
    request.Method = "POST"
    request.ContentType = "application/json"
    request.Headers["apikey"] = settings["anonKey"]
    if settings["anonKey"].startswith("eyJ"):
        request.Headers["Authorization"] = "Bearer " + settings["anonKey"]
    request.Timeout = 15000
    request.ReadWriteTimeout = 15000
    data = Encoding.UTF8.GetBytes(json_dumps(arguments))
    request.ContentLength = data.Length
    stream = None
    response = None
    reader = None
    try:
        stream = request.GetRequestStream()
        stream.Write(data, 0, data.Length)
        stream.Close()
        stream = None
        response = request.GetResponse()
        reader = StreamReader(response.GetResponseStream())
        result = json_loads(reader.ReadToEnd()) or {}
    except Exception:
        raise Exception("Could not access the Supabase keynote library. Check the connection, configuration, and database migration, then retry.")
    finally:
        if reader is not None:
            reader.Close()
        if response is not None:
            response.Close()
        if stream is not None:
            stream.Close()
    return check_keynote_rpc_result(result, allow_missing=allow_missing)


def build_annotation_keynote_payload(target_doc, include_model_health=True, allow_converted_source=False, snapshot=None):
    payload = build_base_payload(target_doc, "ready", "")
    payload.update({"storageMode": "annotation", "displayPath": "Supabase: " + get_document_title(target_doc)})
    payload["preferences"]["placementMode"] = "genericAnnotation"
    try:
        reconcile_model_library_association(target_doc)
        payload["libraryKey"] = annotation_library_key(target_doc)
        if snapshot is None:
            association = checked_library_association(target_doc)
            snapshot = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": association["libraryId"]}) if association else \
                keynote_supabase_rpc("get_annotation_keynote_snapshot", {"p_library_key": payload["libraryKey"]})
        if not snapshot.get("libraryId"):
            raise Exception("Initialize the Supabase library using the storage selector.")
        payload.update(snapshot)
        if snapshot.get("sourceType") == "file" and not allow_converted_source:
            raise Exception("This library was converted to Text File mode. Select Text File in Settings to export and assign it in this document.")
        payload["entryCount"] = len(payload.get("entries") or [])
        payload["writeAvailable"] = True
        payload["issues"] = validate_entries(payload["entries"])
        payload["status"] = "invalidFormat" if has_error_issues(payload["issues"]) else "ready"
        payload["message"] = "Loaded {0} keynote entries from Supabase.".format(payload["entryCount"])
        if payload["status"] == "ready" and snapshot.get("sourceType") == "annotation":
            remember_library_association(target_doc, payload, snapshot)
        if include_model_health:
            payload["modelHealth"] = build_model_health(target_doc, payload)
            payload["sheetVisibleKeynotes"] = payload["modelHealth"].get("placedKeyMap") or {}
    except Exception as exc:
        payload.update({"status": "error", "message": safe_str(exc), "writeAvailable": False,
                        "issues": [make_issue("error", safe_str(exc), code="loadError")]})
    return payload


def sync_annotation_family_payload(target_doc, request):
    """Supabase has already committed. Roll back only failed Revit family updates."""
    group = None
    try:
        if get_storage_mode(target_doc) != "annotation":
            raise Exception("Switch to Generic Annotation Only mode before updating family types.")
        payload = build_annotation_keynote_payload(target_doc, include_model_health=False)
        if payload["status"] != "ready":
            raise Exception(payload["message"])
        if (payload["libraryKey"] != request.get("libraryKey") or
                payload.get("datasetVersion") != request.get("datasetVersion")):
            raise Exception("The Supabase library changed again. Refresh before updating family types.")
        baseline = request.get("baselineEntries") or []
        entries = payload["entries"]
        renames = make_key_rename_map(baseline, entries)
        renames.update(make_model_issue_key_rename_map(request.get("modelIssueResolutions"), entries))
        deleted = make_deleted_key_set(baseline, entries)
        group = TransactionGroup(target_doc, "Update Supabase Keynote Family Types")
        group.Start()
        summary = sync_generic_annotation_types(target_doc, entries, renames, deleted,
                                                request.get("modelIssueResolutions"), skip_unmatched=True)
        if summary.get("failedCount"):
            raise Exception(" ".join(summary.get("failures") or []))
        if group.Assimilate() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the family updates.")
        group = None
        return {"status": "ready", "message": "Supabase library saved. Revit family types are up to date.",
                "libraryKey": payload["libraryKey"], "datasetVersion": payload["datasetVersion"]}
    except Exception as exc:
        if group is not None and group.GetStatus() == TransactionStatus.Started:
            group.RollBack()
        return {"status": "warning", "message": "The Supabase library remains saved. Family updates failed: " + safe_str(exc)}


def template_entries(setup_payload):
    """The template comes from the read-only Supabase template endpoint."""
    content = (setup_payload.get("template") or {}).get("content")
    if not content:
        return None
    entries, issues = parse_keynote_text(safe_unicode(content))
    issues = validate_entries(entries, issues)
    if not entries or has_error_issues(issues):
        raise Exception("The Supabase keynote template is empty or invalid.")
    return entries


def write_and_assign_keynote_file(target_doc, path, entries):
    """Create a UTF-16 library and verify Revit assignment before changing modes."""
    if os.path.exists(path):
        raise Exception("Choose a new filename. Existing keynote files are not overwritten during setup.")
    content = canonicalize_entries(entries, "\r\n", path, "utf-16")
    raw_bytes = encode_keynote_text(content, "utf-16")
    stream = None
    try:
        from System.IO import FileMode, FileStream, FileAccess
        from System import Array, Byte
        stream = FileStream(path, FileMode.CreateNew, FileAccess.Write)
        data = Array[Byte](bytearray(raw_bytes))
        stream.Write(data, 0, len(data))
    finally:
        if stream is not None:
            stream.Dispose()
    try:
        assign_keynote_file(target_doc, path)
    except Exception as exc:
        raise Exception("The keynote file was created at '{0}', but assignment failed: {1}".format(path, exc))


def assign_keynote_file(target_doc, path):
    """Assign an existing file without changing its contents."""
    transaction = Transaction(target_doc, "Assign Keynote Text File")
    try:
        transaction.Start()
        table = KeynoteTable.GetKeynoteTable(target_doc)
        reference = ExternalResourceReference.CreateLocalResource(
            target_doc, ExternalResourceTypes.BuiltInExternalResourceTypes.KeynoteTable,
            ModelPathUtils.ConvertUserVisiblePathToModelPath(path), PathType.Absolute)
        results = KeyBasedTreeEntriesLoadResults()
        result = table.LoadFrom(reference, results)
        if safe_str(result) != "Success" or list(results.GetFailureMessages()):
            raise Exception("Revit could not load the keynote file ({0}).".format(result))
        if transaction.Commit() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the keynote file assignment.")
    except Exception:
        if transaction.GetStatus() == TransactionStatus.Started:
            transaction.RollBack()
        raise


def reconnect_keynote_file(target_doc):
    """Browse, validate, and reconnect a source even when reference detection fails."""
    group = None
    try:
        reconcile_model_library_association(target_doc)
        if get_document_analytics_identity(target_doc)["documentKeySource"] == "title":
            raise Exception("Save the Revit project, then retry reconnecting its keynote file.")
        path = forms.pick_file(file_ext="txt", title="Reconnect Keynote Text File")
        if not path:
            return {"status": "canceled", "message": "Keynote file reconnection canceled."}
        content, encoding = decode_keynote_bytes(read_binary_file(path))
        entries, parse_issues = parse_keynote_text(content)
        if has_error_issues(validate_entries(entries, parse_issues)):
            raise Exception("The selected keynote file has invalid rows or hierarchy. Correct the file before reconnecting it.")
        group = TransactionGroup(target_doc, "Reconnect Keynote Text File")
        group.Start()
        assign_keynote_file(target_doc, path)
        payload = build_keynote_payload(target_doc, storage_mode="file", source_path=path)
        if payload.get("status") != "ready":
            raise Exception(payload.get("message") or "Could not load the selected keynote file.")
        if group.Assimilate() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the keynote file reconnection.")
        group = None
        save_storage_mode(target_doc, "file")
        payload["message"] = "Reconnected '{0}' and assigned it to Revit.".format(path)
        return {"status": "ready", "payload": payload, "message": payload["message"]}
    except Exception as exc:
        if group is not None and group.GetStatus() == TransactionStatus.Started:
            group.RollBack()
        return {"status": "error", "message": safe_str(exc)}


def sync_converted_keynote_file(payload, source, annotation_key, target_doc=None):
    """Convert the existing library record, preserving its IDs and associated data."""
    if payload.get("status") != "ready":
        raise Exception(payload.get("message") or "Could not read the assigned file.")
    client = payload.get("supabase") or {}
    result = keynote_supabase_rpc("convert_annotation_keynote_library_to_file", {
        "p_annotation_key": annotation_key, "p_base_dataset_version": source["datasetVersion"],
        "p_file_key": payload["libraryKey"], "p_display_path": payload["keynotePath"],
        "p_encoding": payload["encoding"], "p_line_ending": payload["lineEnding"],
        "p_file_hash": payload["fileHash"], "p_last_write_utc": payload["lastWriteUtc"],
        "p_client_id": client.get("clientId", ""),
        "p_client_name": client.get("clientName", ""),
    })
    if result.get("status") != "ready" or result.get("libraryId") != source.get("libraryId"):
        raise Exception("Supabase did not confirm conversion of the existing library.")
    if target_doc is not None:
        remember_library_association(target_doc, payload, result)


def collect_existing_setup_keynotes(target_doc):
    """Inspect FFE keynote types, including unplaced notes, without changing the model."""
    instances_by_symbol = collect_generic_annotation_instances_by_symbol(target_doc)
    symbols = []
    notes = []
    instance_ids = []
    for symbol in (FilteredElementCollector(target_doc)
                   .OfCategory(BuiltInCategory.OST_GenericAnnotation).WhereElementIsElementType()):
        if symbol.Family.Name != GENERIC_KEYNOTE_FAMILY_NAME:
            continue
        symbols.append(symbol)
        number = get_lookup_parameter_text(symbol, [GENERIC_KEYNOTE_NUMBER_PARAMETER]).strip()
        description = get_lookup_parameter_text(symbol, [GENERIC_KEYNOTE_TEXT_PARAMETER]).strip()
        placed = instances_by_symbol.get(get_element_id_key(symbol)) or []
        # A blank, unplaced family base is available for future placement, not a note.
        type_name = get_element_name(symbol)
        named_keynote = (len(type_name) > 2 and type_name[:2].isdigit() and type_name[2] == ".") or type_name.startswith("DIVISION ")
        if not number and not description and not placed and not named_keynote:
            continue
        notes.append({"key": number or type_name, "text": description,
                      "symbol": symbol})
        instance_ids.extend([instance.Id for instance in placed])
    return {"notes": notes, "symbols": symbols, "instanceIds": instance_ids}


def choose_existing_setup_keynotes(existing):
    """Ask before importing notes or deleting their types and placed annotations."""
    merge = "Merge existing keynotes"
    remove = "Remove existing keynotes"
    choice = forms.CommandSwitchWindow.show(
        [merge, remove, "Cancel setup"],
        message=("This model contains {0} Generic Annotation keynote type(s) and {1} placed keynote(s).\n\n"
                 "Merge imports their numbers and descriptions into the new library and keeps the annotations.\n"
                 "Remove deletes the placed keynotes and their note types.\n"
                 "How should new project setup handle them?").format(
                     len(existing["notes"]), len(existing["instanceIds"]))
    )
    return "merge" if choice == merge else "remove" if choice == remove else None


def merge_existing_setup_keynotes(entries, existing):
    """Preserve model descriptions, deduplicate identical notes, and reject ambiguous keys."""
    merged = [dict(entry) for entry in entries]
    by_key = {safe_unicode(entry.get("key")).strip(): entry for entry in merged}
    model_by_key = {}
    for note in existing["notes"]:
        key = safe_unicode(note["key"]).strip()
        description = safe_unicode(note["text"]).strip()
        if key in model_by_key and model_by_key[key] != description:
            raise Exception("Existing Generic Annotation types use keynote '{0}' with different descriptions. "
                            "Resolve the duplicate number in Revit, then retry Merge.".format(key))
        model_by_key[key] = description
    for key, description in sorted(model_by_key.items()):
        if key in by_key:
            by_key[key]["text"] = description
            continue
        division = "DIVISION " + key[:2]
        parent = division if len(key) > 2 and key[:2].isdigit() and key[2] == "." and division in by_key else ""
        entry = {"id": "setup-model-" + key, "key": key, "text": description, "parentKey": parent}
        merged.append(entry)
        by_key[key] = entry
    issues = validate_entries(merged)
    if has_error_issues(issues):
        raise Exception("Existing model keynotes could not be merged: " + " ".join(
            issue["message"] for issue in issues if issue.get("severity") == "error"))
    return merged


def remove_existing_setup_keynotes(target_doc, existing):
    """Delete only detected FFE notes; keep a blank family base and roll back failures."""
    transaction = Transaction(target_doc, "Remove Existing Generic Annotation Keynotes")
    try:
        transaction.Start()
        notes = existing["notes"]
        if len(notes) == len(existing["symbols"]):
            names = set(get_element_name(symbol) for symbol in existing["symbols"])
            base_name = "FFE Keynote Base"
            suffix = 1
            while base_name in names:
                base_name = "FFE Keynote Base {0}".format(suffix)
                suffix += 1
            base = duplicate_family_symbol(target_doc, notes[0]["symbol"], base_name)
            set_parameter_text(get_writable_symbol_parameter(base, GENERIC_KEYNOTE_NUMBER_PARAMETER), "")
            set_parameter_text(get_writable_symbol_parameter(base, GENERIC_KEYNOTE_TEXT_PARAMETER), "")
        ids = List[ElementId]()
        for element_id in existing["instanceIds"]:
            ids.Add(element_id)
        for note in notes:
            ids.Add(note["symbol"].Id)
        target_doc.Delete(ids)
        if transaction.Commit() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the keynote removal.")
    except Exception:
        if transaction.GetStatus() == TransactionStatus.Started:
            transaction.RollBack()
        raise


def convert_file_keynote_payload_to_annotation(target_doc, file_payload):
    """Promote the existing file mirror, preserving its identity and related data."""
    if file_payload.get("status") != "ready":
        raise Exception(file_payload.get("message") or "Reconnect and load the keynote file before changing storage.")
    snapshot = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": file_payload["libraryId"]}) if file_payload.get("libraryId") else \
        keynote_supabase_rpc("get_keynote_snapshot", {"p_library_key": file_payload["libraryKey"]}, allow_missing=True)
    if snapshot.get("status") == "error" and snapshot.get("notFound") is True:
        return None  # A file never mirrored to Supabase has no existing record to convert.
    if snapshot.get("status") != "ready" or not snapshot.get("libraryId"):
        raise Exception("Could not confirm the existing file library. Refresh before changing storage.")
    settings = file_payload.get("supabase") or {}
    result = keynote_supabase_rpc("convert_file_keynote_library_to_annotation", {
        "p_file_key": file_payload["libraryKey"], "p_annotation_key": annotation_library_key(target_doc),
        "p_base_dataset_version": snapshot.get("datasetVersion"),
        "p_display_path": "Supabase: " + get_document_title(target_doc),
        "p_file_hash": file_payload["fileHash"], "p_entries": file_payload["entries"],
        "p_client_id": settings.get("clientId", ""), "p_client_name": settings.get("clientName", ""),
    })
    if result.get("status") != "ready" or result.get("libraryId") != snapshot["libraryId"]:
        raise Exception("Could not confirm conversion of the existing library. Refresh before retrying.")
    return result


def fork_model_keynote_library(target_doc, record):
    """Copy notes into a new library; leave original notes, claims, and analytics intact."""
    source = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": record["libraryId"]})
    mode = source["sourceType"]
    path = None
    group = None
    fork = None
    try:
        if mode == "file":
            path = forms.save_file(file_ext="txt", default_name="RevitKeynotes.txt", title="Create Independent Keynote File")
            if not path:
                return None
            # Re-read after Save As; current file contents are authoritative in file mode.
            original = build_keynote_payload(target_doc, include_model_health=False, storage_mode="file", resolve_association=False)
            if original.get("status") != "ready":
                raise Exception(original.get("message") or "Reconnect the original keynote file before copying its library.")
            source = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": record["libraryId"]})
            if source.get("sourceType") != mode:
                raise Exception("The original library's storage mode changed. Refresh before copying it.")
            entries = original["entries"]
        else:
            entries = source["entries"]
        group = TransactionGroup(target_doc, "Create Independent Keynote Library")
        group.Start()
        if mode == "file":
            write_and_assign_keynote_file(target_doc, path, entries)
            payload = build_keynote_payload(target_doc, include_model_health=False, storage_mode="file", source_path=path, resolve_association=False)
            if payload.get("status") != "ready":
                raise Exception(payload.get("message") or "Could not load the independent keynote file.")
        else:
            payload = {"storageMode": "annotation", "libraryKey": "annotation:" + uuid.uuid4().hex,
                       "displayPath": "Supabase: " + get_document_title(target_doc)}
        fork = keynote_supabase_rpc("fork_keynote_library", {
            "p_source_library_id": source["libraryId"], "p_base_dataset_version": source["datasetVersion"],
            "p_library_key": payload["libraryKey"], "p_display_path": payload.get("displayPath", ""),
            "p_source_type": mode, "p_seed_entries": entries if mode == "file" else None,
            "p_file_hash": payload.get("fileHash", ""), "p_last_write_utc": payload.get("lastWriteUtc"),
            "p_encoding": payload.get("encoding", "utf-8"), "p_line_ending": payload.get("lineEnding", "\r\n"),
        })
        if fork.get("status") != "ready" or not fork.get("libraryId") or fork["libraryId"] == source["libraryId"]:
            raise Exception("Supabase did not confirm an independent library.")
        write_library_association(target_doc, make_library_association_record(target_doc, payload, fork))
        if group.Assimilate() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the independent library association.")
        group = None
        save_storage_mode(target_doc, mode)
        return fork
    except Exception as exc:
        if group is not None and group.GetStatus() == TransactionStatus.Started:
            group.RollBack()
        message = safe_str(exc)
        if path:
            message += " Any new file remains at '{0}'; the previous Revit assignment and association were restored.".format(path)
        if fork and fork.get("libraryId"):
            message += " The new cloud library remains available. Use Change Library in Settings to reconnect it."
        raise Exception(message)


def change_model_library_association(target_doc, operation):
    group = None
    try:
        if get_document_analytics_identity(target_doc)["documentKeySource"] == "title":
            raise Exception("Save the Revit project before changing its library association.")
        if operation == "fork":
            record = checked_library_association(target_doc)
            if not record:
                raise Exception("Refresh to save the current library association before creating an independent library.")
            if fork_model_keynote_library(target_doc, record) is None:
                return {"status": "canceled", "message": "Independent library creation canceled."}
            mode = get_storage_mode(target_doc)
        elif operation == "choose":
            libraries = keynote_supabase_rpc("list_keynote_libraries", {}).get("libraries") or []
            if not libraries:
                raise Exception("No Supabase keynote libraries are available in this connection.")
            options = {"{0}. [{1}] {2}".format(index + 1, "Text File" if row["sourceType"] == "file" else "Generic Annotation",
                        row.get("displayPath") or row["libraryKey"]): row for index, row in enumerate(libraries)}
            choice = forms.SelectFromList.show(sorted(options), title="Choose Keynote Library", multiselect=False,
                                               button_name="Use Library")
            if not choice:
                return {"status": "canceled", "message": "Library association change canceled."}
            snapshot = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": options[choice]["libraryId"]})
            mode = snapshot["sourceType"]
            if mode == "file":
                path = snapshot.get("displayPath") or snapshot["libraryKey"]
                if not os.path.exists(path):
                    path = forms.pick_file(file_ext="txt", title="Reconnect Selected Library's Keynote File")
                    if not path:
                        return {"status": "canceled", "message": "Library file reconnection canceled."}
                payload = build_keynote_payload(target_doc, include_model_health=False, storage_mode="file", source_path=path, resolve_association=False)
                if payload.get("status") != "ready":
                    raise Exception(payload.get("message") or "The selected library's file is invalid.")
            else:
                payload = {"storageMode": "annotation"}
            group = TransactionGroup(target_doc, "Change Keynote Library Association")
            group.Start()
            if mode == "file":
                assign_keynote_file(target_doc, path)
                snapshot = keynote_supabase_rpc("link_keynote_library_path", {
                    "p_library_id": snapshot["libraryId"], "p_file_key": normalize_path(path), "p_display_path": path})
            write_library_association(target_doc, make_library_association_record(target_doc, payload, snapshot), replace_existing=True)
            if group.Assimilate() != TransactionStatus.Committed:
                raise Exception("Revit did not commit the library association change.")
            group = None
            save_storage_mode(target_doc, mode)
        else:
            raise Exception("Unknown library association action.")
        payload = build_keynote_payload(target_doc, storage_mode=mode)
        if payload.get("status") != "ready":
            raise Exception(payload.get("message") or "The selected library could not be loaded. Refresh to retry.")
        payload["message"] = "Library association updated. Save/Sync Revit to persist and share it."
        return {"status": "ready", "payload": payload, "message": payload["message"]}
    except Exception as exc:
        if group is not None and group.GetStatus() == TransactionStatus.Started:
            group.RollBack()
        return {"status": "error", "message": safe_str(exc)}


def setup_keynote_storage(target_doc, setup_payload):
    """Initialize storage, resolve existing model notes, or export the complete cloud library."""
    mode = setup_payload.get("storageMode")
    create_file = bool(setup_payload.get("createFile"))
    conversion_group = None
    setup_group = None
    exported_path = None
    converted_file_library = None
    try:
        reconcile_model_library_association(target_doc)
        if mode not in ("file", "annotation"):
            raise Exception("Unknown keynote storage mode.")
        if get_document_analytics_identity(target_doc)["documentKeySource"] == "title":
            raise Exception("Save the Revit project, then Refresh before setting up keynotes.")
        new_setup = bool(setup_payload.get("projectSetup") and not setup_payload.get("recoverySetup"))
        if new_setup:
            current = build_project_keynote_payload(target_doc, include_model_health=False)
            setup = current.get("projectSetup") or {}
            if setup.get("state") != "required" or not setup.get("canContinue"):
                raise Exception(setup.get("message") or "This project already has keynotes configured. Refresh before continuing.")
        converting_annotation = mode == "file" and get_storage_mode(target_doc) == "annotation"
        # A new project may have a stale local annotation preference, but no library to export.
        if setup_payload.get("projectSetup") and not setup_payload.get("recoverySetup"):
            converting_annotation = False
        if setup_payload.get("recoverySetup"):
            # Explicit recovery bypasses reference detection, but never replaces an
            # existing project cloud library with an empty division template.
            association = checked_library_association(target_doc)
            snapshot = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": association["libraryId"]}) if association else \
                keynote_supabase_rpc("get_annotation_keynote_snapshot", {
                    "p_library_key": annotation_library_key(target_doc)}, allow_missing=True)
            missing = snapshot.get("status") == "error" and snapshot.get("notFound") is True
            if not missing and (snapshot.get("status") != "ready" or not snapshot.get("libraryId")):
                raise Exception("Could not confirm the existing project cloud library. Check Settings and retry.")
            converting_annotation = mode == "file" and not missing
            new_setup = missing
        if new_setup and mode == "file":
            create_file = True
        existing = collect_existing_setup_keynotes(target_doc) if new_setup else None
        existing_action = None
        seed_entries = None
        if existing and existing["notes"]:
            # Download before the choice so no decision is carried across an async
            # template request; each retry inspects the current Revit model again.
            seed_entries = template_entries(setup_payload)
            if seed_entries is None:
                return {"status": "needsTemplate", "request": setup_payload}
            existing_action = choose_existing_setup_keynotes(existing)
            if existing_action is None:
                return {"status": "canceled", "message": "Project setup canceled. Existing keynotes were kept."}
            if existing_action == "merge":
                seed_entries = merge_existing_setup_keynotes(seed_entries, existing)
        if mode == "annotation":
            key = annotation_library_key(target_doc)
            file_payload = build_keynote_payload(target_doc, include_model_health=False, storage_mode="file")
            seed = file_payload["entries"] if file_payload["status"] == "ready" else None
            if seed_entries is not None:
                seed = seed_entries
            if existing_action == "remove":
                setup_group = TransactionGroup(target_doc, "Set Up Project Keynotes")
                setup_group.Start()
                remove_existing_setup_keynotes(target_doc, existing)
            if not existing_action and get_storage_mode(target_doc) == "file" and file_payload.get("libraryKey"):
                converted_file_library = convert_file_keynote_payload_to_annotation(target_doc, file_payload)
            if converted_file_library is None:
                keynote_supabase_rpc("ensure_annotation_keynote_library", {
                    "p_library_key": key, "p_display_path": "Supabase: " + get_document_title(target_doc),
                    "p_seed_entries": seed,
                })
        elif create_file or converting_annotation:
            entries = None if converting_annotation else (seed_entries if seed_entries is not None else template_entries(setup_payload))
            if entries is None and not converting_annotation:
                return {"status": "needsTemplate", "request": setup_payload}
            path = forms.save_file(file_ext="txt", default_name="RevitKeynotes.txt",
                                   title="Export Keynote Library to Text File" if converting_annotation else "Create Keynote Text File")
            if not path:
                return {"status": "canceled", "message": "Text file creation canceled."}
            if converting_annotation:
                # Read after Save As so the export includes edits saved while the dialog was open.
                source = build_annotation_keynote_payload(target_doc, include_model_health=False, allow_converted_source=True)
                if source.get("status") != "ready":
                    raise Exception(source.get("message") or "Could not load the Supabase library for export.")
                entries = source["entries"]
                conversion_group = TransactionGroup(target_doc, "Convert Keynote Library to Text File")
                conversion_group.Start()
            if existing_action:
                setup_group = TransactionGroup(target_doc, "Set Up Project Keynotes")
                setup_group.Start()
                if existing_action == "remove":
                    remove_existing_setup_keynotes(target_doc, existing)
            write_and_assign_keynote_file(target_doc, path, entries)
            exported_path = path
        payload = build_keynote_payload(target_doc, storage_mode=mode, source_path=exported_path,
                                        resolve_association=not converting_annotation)
        if payload.get("status") != "ready":
            raise Exception(payload.get("message") or "Could not load the configured keynote library. Refresh before retrying.")
        if existing_action == "merge":
            loaded = {entry["key"]: entry for entry in payload["entries"]}
            for note in existing["notes"]:
                entry = loaded.get(note["key"])
                if entry is None or safe_unicode(entry.get("text")).strip() != safe_unicode(note["text"]).strip():
                    raise Exception("The configured library did not retain all model keynotes. "
                                    "The library may have been created by another user. Existing annotations were kept; Refresh before retrying.")
        if setup_group is not None:
            if setup_group.Assimilate() != TransactionStatus.Committed:
                raise Exception("Revit did not commit project setup. Refresh before retrying.")
            setup_group = None
        if converting_annotation:
            sync_converted_keynote_file(payload, source, annotation_library_key(target_doc), target_doc)
            if conversion_group.Assimilate() != TransactionStatus.Committed:
                raise Exception("Supabase was updated, but Revit did not commit the file assignment. Refresh and retry conversion.")
            conversion_group = None
            payload["message"] = "Exported the complete library to '{0}', assigned it to Revit, and converted the existing Supabase library record.".format(path)
        save_storage_mode(target_doc, mode)
        if converted_file_library is not None:
            payload["message"] = "Switched to Generic Annotation Only using the existing Supabase library."
        if existing_action:
            payload["message"] += " " + ("Merged {0} existing Generic Annotation keynote type(s).".format(len(existing["notes"]))
                                         if existing_action == "merge" else
                                         "Removed {0} placed Generic Annotation keynote(s) and {1} note type(s).".format(
                                             len(existing["instanceIds"]), len(existing["notes"])))
        return {"status": "ready", "payload": payload, "message": payload["message"]}
    except Exception as exc:
        if setup_group is not None and setup_group.GetStatus() == TransactionStatus.Started:
            setup_group.RollBack()
        if conversion_group is not None and conversion_group.GetStatus() == TransactionStatus.Started:
            conversion_group.RollBack()
        message = safe_str(exc)
        if setup_group is not None:
            message += " Existing annotations and note types were restored. Refresh to check the library before retrying."
            if exported_path:
                message += " The new file remains at '{0}', but its Revit assignment was rolled back.".format(exported_path)
        if exported_path and conversion_group is not None:
            message += " The export remains at '{0}', but Revit assignment was rolled back and the mode was not changed. Refresh before retrying to check the Supabase outcome.".format(exported_path)
        return {"status": "error", "message": message}


def build_base_payload(target_doc, status, message):
    payload = {
        "name": APP_NAME,
        "version": APP_VERSION,
        "docTitle": get_document_title(target_doc),
        "keynotePath": "",
        "storageMode": "file",
        "projectSetup": {"state": "complete", "canContinue": False, "message": ""},
        "displayPath": "",
        "libraryKey": "",
        "encoding": "",
        "lineEnding": "\r\n",
        "lastWriteUtc": None,
        "fileHash": "",
        "writeAvailable": False,
        "writeMessage": "",
        "generatedAt": get_generated_at(),
        "supabase": load_supabase_settings(),
        "preferences": {
            "placementMode": get_saved_placement_mode(),
        },
        "status": status,
        "message": message,
        "entries": [],
        "issues": [],
        "entryCount": 0,
        "sheetVisibleKeynotes": {},
        "modelHealth": make_empty_model_health(),
    }
    payload.update(get_document_analytics_identity(target_doc))
    return payload


def build_project_keynote_payload(target_doc, include_model_health=True):
    """Resolve first-run setup without treating unavailable sources as new projects."""
    payload = build_base_payload(target_doc, "error", "")
    unassigned = False
    try:
        reconcile_model_library_association(target_doc)
        preference = get_storage_mode_preference(target_doc)
        try:
            table, reference, path = get_keynote_reference(target_doc, allow_unassigned=True)
        except Exception:
            # Configured annotations do not depend on a usable native keynote reference.
            if preference == "annotation":
                return build_annotation_keynote_payload(target_doc, include_model_health)
            raise
        if path:
            return build_keynote_payload(target_doc, include_model_health, storage_mode=preference or "file")
        unassigned = True

        if payload["documentKeySource"] == "title":
            message = "Save the Revit project, then Refresh before setting up keynotes."
            payload.update({"status": "setupRequired", "message": message,
                            "projectSetup": {"state": "required", "canContinue": False, "message": message}})
            return payload

        key = annotation_library_key(target_doc)
        association = checked_library_association(target_doc)
        snapshot = keynote_supabase_rpc("get_keynote_snapshot_by_id", {"p_library_id": association["libraryId"]}) if association else \
            keynote_supabase_rpc("get_annotation_keynote_snapshot", {"p_library_key": key}, allow_missing=True)
        if snapshot.get("status") == "error" and snapshot.get("notFound") is True:
            message = "Choose how this project will use keynotes."
            payload.update({"status": "setupRequired", "message": message,
                            "projectSetup": {"state": "required", "canContinue": True, "message": message}})
            return payload
        if snapshot.get("status") != "ready" or not snapshot.get("libraryId"):
            raise Exception("Could not confirm the project's keynote library. Check Settings and Refresh.")

        if preference != "file":
            payload = build_annotation_keynote_payload(target_doc, include_model_health, snapshot=snapshot)
            if preference is None and snapshot.get("sourceType") == "annotation" and payload.get("status") == "ready":
                save_storage_mode(target_doc, "annotation")
            return payload

        # Respect an explicit Text File preference even if another source exists in the cloud.
        payload = build_keynote_payload(target_doc, include_model_health, storage_mode="file")
        payload["message"] = ("This project has an existing Supabase keynote library. Select Generic Annotation Only in Settings to use it."
                              if snapshot.get("sourceType") == "annotation" else
                              "This project has an existing Text File library. Restore its keynote file assignment, or use Settings to recover it.")
        payload["issues"] = [make_issue("error", payload["message"], code="loadError")]
        return payload
    except Exception as exc:
        message = safe_str(exc)
        payload.update({"status": "error", "message": message,
                        "issues": [make_issue("error", message, code="projectSetupCheckFailed")]})
        # Reference inspection failures stay in the existing error view. Only a confirmed
        # unassigned table can display setup, and a failed cloud check disables creation.
        if unassigned:
            payload["projectSetup"] = {"state": "blocked", "canContinue": False,
                                       "message": message + " Check Settings and Refresh before continuing."}
        return payload


def build_keynote_payload(target_doc, include_model_health=True, storage_mode=None, source_path=None, resolve_association=True):
    payload = build_base_payload(target_doc, "error", "")

    try:
        if (storage_mode or get_storage_mode(target_doc)) == "annotation":
            return build_annotation_keynote_payload(target_doc, include_model_health)
        if resolve_association:
            reconcile_model_library_association(target_doc)
        if source_path is None:
            keynote_table, resource_ref, keynote_path = get_keynote_reference(target_doc)
        else:
            # A successful LoadFrom already verified assignment. Use the selected
            # path to load data instead of repeating failed reference discovery.
            keynote_path = source_path
        payload["keynotePath"] = keynote_path
        payload["displayPath"] = keynote_path
        payload["libraryKey"] = normalize_path(keynote_path)
        payload["fileLibraryKey"] = normalize_path(keynote_path)
        if resolve_association:
            association = checked_library_association(target_doc)
            if association:
                payload.update({"libraryId": association["libraryId"], "libraryKey": association["libraryKey"]})

        if looks_like_remote_resource(keynote_path):
            payload["status"] = "unsupported"
            payload["message"] = "The current keynote table is a remote resource. This manager supports local and network file paths in v1."
            payload["issues"] = [make_issue("error", payload["message"], "", None, "unsupportedReference")]
            return payload

        if not os.path.exists(keynote_path):
            payload["status"] = "missingFile"
            payload["message"] = "The keynote file was not found: {0}".format(keynote_path)
            payload["issues"] = [make_issue("error", payload["message"], "", None, "missingFile")]
            return payload

        raw_bytes = read_binary_file(keynote_path)
        text, encoding = decode_keynote_bytes(raw_bytes)
        line_ending = detect_line_ending(text)
        entries, parse_issues = parse_keynote_text(text)
        issues = validate_entries(entries, parse_issues)
        file_state = get_file_state(keynote_path)
        write_ok, write_message = check_file_write_available(keynote_path)
        if not write_ok:
            issues.append(make_issue("warning", write_message, "", None, "writeUnavailable"))
        model_health = make_empty_model_health()
        if include_model_health:
            model_health = build_model_health(target_doc, {
                "libraryKey": payload["libraryKey"],
                "displayPath": keynote_path,
                "keynotePath": keynote_path,
                "encoding": encoding,
                "lineEnding": line_ending,
                "fileHash": file_state.get("fileHash"),
                "lastWriteUtc": file_state.get("lastWriteUtc"),
                "entries": entries,
                "entryCount": len(entries),
            })

        payload.update({
            "status": "invalidFormat" if has_error_issues(issues) else "ready",
            "message": "Loaded {0} keynote entries from the shared keynote file.".format(len(entries)),
            "encoding": encoding,
            "lineEnding": line_ending,
            "lastWriteUtc": file_state.get("lastWriteUtc"),
            "fileHash": file_state.get("fileHash"),
            "writeAvailable": write_ok,
            "writeMessage": write_message,
            "entries": entries,
            "issues": issues,
            "entryCount": len(entries),
            "sheetVisibleKeynotes": model_health.get("placedKeyMap") or {},
            "modelHealth": model_health,
        })

        if has_error_issues(issues):
            payload["message"] = "Loaded {0} entries, but validation errors must be fixed before saving.".format(len(entries))
        elif resolve_association:
            resolve_file_library_association(target_doc, payload)

    except Exception as exc:
        payload["status"] = "error"
        payload["message"] = safe_str(exc) or "Could not read the keynote file."
        payload["issues"] = [make_issue("error", payload["message"], "", None, "loadError")]
        try:
            LOGGER.debug(traceback.format_exc())
        except:
            pass

    return payload


def create_backup_file(keynote_path):
    timestamp = time.strftime("%Y%m%d-%H%M%S")
    keynote_dir = os.path.dirname(keynote_path)
    base_name = os.path.basename(keynote_path)
    backup_name = "{0}.{1}.bak".format(base_name, timestamp)

    candidate_dirs = [
        os.path.join(keynote_dir, "_FFE_Keynote_Backups"),
        os.path.join(get_local_app_dir(), "Backups"),
    ]

    last_error = None
    for backup_dir in candidate_dirs:
        try:
            ensure_dir(backup_dir)
            backup_path = os.path.join(backup_dir, backup_name)
            shutil.copy2(keynote_path, backup_path)
            return backup_path
        except Exception as exc:
            last_error = exc

    raise Exception("Could not create a keynote backup: {0}".format(last_error))


def reload_revit_keynotes(target_doc):
    keynote_table, resource_ref, keynote_path = get_keynote_reference(target_doc)
    load_results = KeyBasedTreeEntriesLoadResults()
    transaction = Transaction(target_doc, "Reload Keynote Table")

    try:
        transaction.Start()
        load_result = keynote_table.LoadFrom(resource_ref, load_results)
        transaction.Commit()
    except:
        try:
            transaction.RollBack()
        except:
            pass
        raise

    failure_messages = []
    try:
        for failure_message in load_results.GetFailureMessages():
            failure_messages.append(safe_str(failure_message.GetDescriptionText()))
    except:
        pass

    if failure_messages:
        raise Exception("Revit reported keynote reload failures: {0}".format(" | ".join(failure_messages)))

    if safe_str(load_result).lower() in ["false", "0"]:
        raise Exception("Revit did not reload the keynote table successfully.")

    return keynote_path


def get_element_id_key(element):
    try:
        return int(element.Id.Value)
    except:
        pass

    try:
        return int(element.Id.IntegerValue)
    except:
        return safe_str(getattr(element, "Id", ""))


def get_parameter_text(parameter):
    if parameter is None:
        return ""

    try:
        value = parameter.AsString()
        if value:
            return safe_unicode(value).strip()
    except:
        pass

    try:
        value = parameter.AsValueString()
        if value:
            return safe_unicode(value).strip()
    except:
        pass

    return ""


def get_keynote_builtin_parameter_ids():
    parameter_ids = []
    for parameter_name in ["KEYNOTE_PARAM", "KEY_VALUE"]:
        try:
            parameter_id = getattr(BuiltInParameter, parameter_name)
            if parameter_id not in parameter_ids:
                parameter_ids.append(parameter_id)
        except:
            pass
    return parameter_ids


def get_keynote_parameters(element):
    parameters = []
    for parameter_id in get_keynote_builtin_parameter_ids():
        try:
            parameter = element.get_Parameter(parameter_id)
            if parameter is not None and parameter not in parameters:
                parameters.append(parameter)
        except:
            pass
    return parameters


def get_lookup_parameter_text(element, parameter_names):
    for parameter_name in parameter_names or []:
        try:
            value = get_parameter_text(element.LookupParameter(parameter_name))
            if value:
                return value
        except:
            pass
    return ""


def get_keynote_tag_key(tag):
    key = get_lookup_parameter_text(tag, ["Key Value", "Keynote Key"])
    if key:
        return key

    for parameter in get_keynote_parameters(tag):
        key = get_parameter_text(parameter)
        if key:
            return key
    return ""


def get_element_name(element):
    if element is None:
        return ""

    try:
        parameter = element.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        value = get_parameter_text(parameter)
        if value:
            return value
    except:
        pass

    try:
        return safe_unicode(element.Name).strip()
    except:
        return ""


def get_generic_annotation_keynote_family(target_doc):
    if target_doc is None:
        return None

    try:
        category = target_doc.Settings.Categories.get_Item(BuiltInCategory.OST_GenericAnnotation)
        category_id = category.Id
    except:
        return None

    try:
        families = FilteredElementCollector(target_doc).OfClass(Family)
    except:
        return None
    for family in families:
        try:
            if family.Name == GENERIC_KEYNOTE_FAMILY_NAME and family.FamilyCategory.Id == category_id:
                return family
        except:
            continue

    return None


def get_family_symbols(target_doc, family):
    symbols = []
    if target_doc is None or family is None:
        return symbols

    try:
        symbol_ids = family.GetFamilySymbolIds()
    except:
        return symbols

    for symbol_id in symbol_ids:
        try:
            symbol = target_doc.GetElement(symbol_id)
            if symbol is not None:
                symbols.append(symbol)
        except:
            continue

    return symbols


def get_generic_annotation_symbol_key(symbol):
    key = get_lookup_parameter_text(symbol, [GENERIC_KEYNOTE_NUMBER_PARAMETER])
    if key:
        return key
    return get_element_name(symbol)


def generic_annotation_symbol_matches_key(symbol, key):
    key = safe_unicode(key).strip()
    if not key:
        return False
    return (
        get_lookup_parameter_text(symbol, [GENERIC_KEYNOTE_NUMBER_PARAMETER]) == key or
        get_element_name(symbol) == key
    )


def get_generic_annotation_instance_symbol(target_doc, instance):
    try:
        symbol = instance.Symbol
        if symbol is not None:
            return symbol
    except:
        pass

    try:
        return target_doc.GetElement(instance.GetTypeId())
    except:
        return None


def iter_generic_annotation_keynote_instances(target_doc):
    if target_doc is None:
        return

    instances = (
        FilteredElementCollector(target_doc)
        .OfCategory(BuiltInCategory.OST_GenericAnnotation)
        .WhereElementIsNotElementType()
    )

    for instance in instances:
        symbol = get_generic_annotation_instance_symbol(target_doc, instance)
        if symbol is None:
            continue
        try:
            family = symbol.Family
            if family is not None and family.Name == GENERIC_KEYNOTE_FAMILY_NAME:
                yield instance, symbol
        except:
            continue


def collect_generic_annotation_instances_by_symbol(target_doc):
    result = {}
    for instance, symbol in iter_generic_annotation_keynote_instances(target_doc):
        symbol_key = get_element_id_key(symbol)
        if symbol_key not in result:
            result[symbol_key] = []
        result[symbol_key].append(instance)
    return result


def make_generic_annotation_sync_summary():
    return {
        "familyFound": False,
        "createdCount": 0,
        "updatedCount": 0,
        "migratedCount": 0,
        "retypedCount": 0,
        "deletedCount": 0,
        "preservedCount": 0,
        "failedCount": 0,
        "failures": [],
    }


def record_generic_annotation_sync_failure(summary, message):
    summary["failedCount"] += 1
    if len(summary["failures"]) < 10:
        summary["failures"].append(safe_str(message))


def get_writable_symbol_parameter(symbol, parameter_name):
    try:
        parameter = symbol.LookupParameter(parameter_name)
    except:
        parameter = None

    if parameter is None:
        raise Exception("Type '{0}' is missing the '{1}' parameter.".format(get_element_name(symbol), parameter_name))

    try:
        if parameter.IsReadOnly:
            raise Exception("Type '{0}' has a read-only '{1}' parameter.".format(get_element_name(symbol), parameter_name))
    except AttributeError:
        pass

    return parameter


def get_writable_builtin_symbol_parameter(symbol, parameter_id, parameter_label):
    try:
        parameter = symbol.get_Parameter(parameter_id)
    except:
        parameter = None

    if parameter is None:
        raise Exception("Type '{0}' is missing the '{1}' parameter.".format(get_element_name(symbol), parameter_label))

    try:
        if parameter.IsReadOnly:
            raise Exception("Type '{0}' has a read-only '{1}' parameter.".format(get_element_name(symbol), parameter_label))
    except AttributeError:
        pass

    return parameter


def get_element_id_value(element_id):
    try:
        return int(element_id.Value)
    except:
        pass

    try:
        return int(element_id.IntegerValue)
    except:
        return safe_str(element_id)


def get_leader_arrowhead_type(target_doc):
    if target_doc is None:
        return None

    try:
        element_types = (
            FilteredElementCollector(target_doc)
            .OfClass(ElementType)
            .WhereElementIsElementType()
        )
    except:
        return None

    for element_type in element_types:
        try:
            if (
                safe_str(element_type.FamilyName).strip() == "Arrowhead" and
                get_element_name(element_type) == GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME
            ):
                return element_type
        except:
            continue

    return None


def set_parameter_text(parameter, value):
    value = safe_unicode(value)
    if get_parameter_text(parameter) == value:
        return False

    set_result = parameter.Set(value)
    if safe_str(set_result).lower() in ["false", "0"]:
        raise Exception("Revit rejected parameter value '{0}'.".format(value))
    return True


def set_symbol_type_name(symbol, value):
    value = safe_unicode(value).strip()
    if get_element_name(symbol) == value:
        return False

    direct_name_error = ""
    try:
        symbol.Name = value
        return True
    except Exception as exc:
        direct_name_error = safe_str(exc)

    try:
        parameter = symbol.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
    except:
        parameter = None

    if parameter is not None:
        try:
            if parameter.IsReadOnly:
                raise Exception("Type name is read-only.")
        except AttributeError:
            pass
        set_result = parameter.Set(value)
        if safe_str(set_result).lower() in ["false", "0"]:
            raise Exception("Revit rejected type name '{0}'.".format(value))
        return True

    raise Exception("Could not rename Generic Annotation type to '{0}': {1}".format(value, direct_name_error))


def set_generic_annotation_symbol_leader_arrowhead(symbol, leader_arrowhead_type):
    if leader_arrowhead_type is None:
        raise Exception("Arrowhead type '{0}' was not found.".format(GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME))

    parameter = get_writable_builtin_symbol_parameter(
        symbol,
        BuiltInParameter.LEADER_ARROWHEAD,
        "Leader Arrowhead"
    )

    try:
        if get_element_id_value(parameter.AsElementId()) == get_element_id_value(leader_arrowhead_type.Id):
            return False
    except:
        pass

    set_result = parameter.Set(leader_arrowhead_type.Id)
    if safe_str(set_result).lower() in ["false", "0"]:
        raise Exception("Revit rejected Leader Arrowhead '{0}'.".format(GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME))
    return True


def set_generic_annotation_symbol_values(symbol, key, text, leader_arrowhead_type):
    old_name = get_element_name(symbol)
    changed = False
    changed = set_symbol_type_name(symbol, key) or changed
    changed = set_parameter_text(
        get_writable_symbol_parameter(symbol, GENERIC_KEYNOTE_NUMBER_PARAMETER),
        key
    ) or changed
    changed = set_parameter_text(
        get_writable_symbol_parameter(symbol, GENERIC_KEYNOTE_TEXT_PARAMETER),
        text
    ) or changed
    changed = set_generic_annotation_symbol_leader_arrowhead(symbol, leader_arrowhead_type) or changed
    return changed, bool(old_name and old_name != safe_unicode(key).strip())


def choose_generic_annotation_symbol(symbols, key):
    key = safe_unicode(key).strip()
    matching = [symbol for symbol in symbols if generic_annotation_symbol_matches_key(symbol, key)]
    for symbol in matching:
        if get_element_name(symbol) == key:
            return symbol
    return matching and matching[0] or None


def duplicate_family_symbol(target_doc, base_symbol, new_type_name):
    duplicate_result = base_symbol.Duplicate(safe_unicode(new_type_name).strip())
    try:
        symbol = target_doc.GetElement(duplicate_result)
        if symbol is not None:
            return symbol
    except:
        pass
    return duplicate_result


def change_generic_annotation_instances_type(instances_by_symbol, old_symbol, new_symbol, summary):
    old_symbol_key = get_element_id_key(old_symbol)
    new_symbol_key = get_element_id_key(new_symbol)
    remaining_instances = []

    for instance in list(instances_by_symbol.get(old_symbol_key) or []):
        try:
            instance.ChangeTypeId(new_symbol.Id)
            summary["retypedCount"] += 1
            if new_symbol_key not in instances_by_symbol:
                instances_by_symbol[new_symbol_key] = []
            instances_by_symbol[new_symbol_key].append(instance)
        except Exception as exc:
            remaining_instances.append(instance)
            record_generic_annotation_sync_failure(
                summary,
                "Could not retype Generic Annotation instance {0}: {1}".format(
                    get_element_id_key(instance),
                    exc
                )
            )

    instances_by_symbol[old_symbol_key] = remaining_instances
    return not remaining_instances


def delete_generic_annotation_symbol_if_unused(target_doc, symbol, instances_by_symbol, summary, reason):
    symbol_key = get_element_id_key(symbol)
    if instances_by_symbol.get(symbol_key):
        summary["preservedCount"] += 1
        return False

    try:
        target_doc.Delete(symbol.Id)
        summary["deletedCount"] += 1
        return True
    except Exception as exc:
        summary["preservedCount"] += 1
        record_generic_annotation_sync_failure(
            summary,
            "Could not delete {0} Generic Annotation type '{1}': {2}".format(
                reason,
                get_element_name(symbol),
                exc
            )
        )
        return False


def sync_generic_annotation_types(target_doc, entries, key_renames, deleted_keys, model_issue_resolutions=None, skip_unmatched=False):
    summary = make_generic_annotation_sync_summary()
    family = get_generic_annotation_keynote_family(target_doc)
    if family is None:
        return summary

    summary["familyFound"] = True
    symbols = get_family_symbols(target_doc, family)
    if skip_unmatched:
        affected_keys = set(safe_unicode(entry.get("key")).strip() for entry in entries or [])
        affected_keys.update((key_renames or {}).keys())
        affected_keys.update(deleted_keys or [])
        affected_keys.update(safe_unicode(item.get("issueKey")).strip() for item in model_issue_resolutions or [])
        if not any(get_generic_annotation_symbol_key(symbol) in affected_keys or
                   get_element_name(symbol) in affected_keys for symbol in symbols):
            return summary
    if not symbols:
        record_generic_annotation_sync_failure(
            summary,
            "Family '{0}' does not contain a type to synchronize.".format(GENERIC_KEYNOTE_FAMILY_NAME)
        )
        return summary

    leader_arrowhead_type = get_leader_arrowhead_type(target_doc)
    if leader_arrowhead_type is None:
        record_generic_annotation_sync_failure(
            summary,
            "Arrowhead type '{0}' was not found. Load or create it before synchronizing Generic Annotation keynotes.".format(
                GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME
            )
        )
        return summary

    instances_by_symbol = collect_generic_annotation_instances_by_symbol(target_doc)
    deleted_symbol_keys = set()
    active_keys = set([
        safe_unicode(entry.get("key")).strip()
        for entry in entries or []
        if safe_unicode(entry.get("key")).strip()
    ])
    transaction = Transaction(target_doc, "Sync Generic Annotation Keynotes")

    try:
        transaction.Start()

        # "Keep both" text-mismatch resolutions preserve the keynote-file row on
        # its existing key and move the placed family type to the newly-created
        # keynote key before the normal file-to-family synchronization runs.
        for resolution in model_issue_resolutions or []:
            if (
                safe_str(resolution.get("source")).strip() != "keepBoth" or
                safe_str(resolution.get("resolutionType")).strip() != "genericAnnotationTextMismatch"
            ):
                continue

            old_key = safe_unicode(resolution.get("issueKey")).strip()
            new_key = safe_unicode(resolution.get("newKey")).strip()
            family_type_name = safe_unicode(resolution.get("familyTypeName")).strip()
            family_type_text = safe_unicode(resolution.get("familyTypeText")).strip()
            if not old_key or not new_key or new_key not in active_keys:
                record_generic_annotation_sync_failure(
                    summary,
                    "Could not keep both Generic Annotation texts for keynote '{0}' because the new keynote key was unavailable.".format(
                        old_key
                    )
                )
                continue

            source_symbol = None
            for symbol in symbols:
                if family_type_name and get_element_name(symbol) != family_type_name:
                    continue
                if generic_annotation_symbol_matches_key(symbol, old_key):
                    source_symbol = symbol
                    break

            if source_symbol is None:
                record_generic_annotation_sync_failure(
                    summary,
                    "Could not find Generic Annotation type '{0}' for keynote '{1}' to create keynote '{2}'.".format(
                        family_type_name or old_key,
                        old_key,
                        new_key
                    )
                )
                continue

            try:
                changed, migrated = set_generic_annotation_symbol_values(
                    source_symbol,
                    new_key,
                    family_type_text,
                    leader_arrowhead_type
                )
                if changed:
                    summary["updatedCount"] += 1
                if migrated:
                    summary["migratedCount"] += 1
            except Exception as exc:
                record_generic_annotation_sync_failure(
                    summary,
                    "Could not migrate Generic Annotation type '{0}' to keynote '{1}': {2}".format(
                        family_type_name or old_key,
                        new_key,
                        exc
                    )
                )

        for entry in entries or []:
            key = safe_unicode(entry.get("key")).strip()
            text = safe_unicode(entry.get("text")).strip()
            if not key:
                continue

            target_symbol = choose_generic_annotation_symbol(symbols, key)
            previous_keys = [
                old_key for old_key, new_key in (key_renames or {}).items()
                if safe_unicode(new_key).strip() == key
            ]
            previous_symbols = []
            for previous_key in previous_keys:
                previous_symbols.extend([
                    symbol for symbol in symbols
                    if get_element_id_key(symbol) not in deleted_symbol_keys and
                    generic_annotation_symbol_matches_key(symbol, previous_key)
                ])

            if target_symbol is None and previous_symbols:
                target_symbol = previous_symbols[0]
            if target_symbol is None:
                continue

            try:
                changed, migrated = set_generic_annotation_symbol_values(
                    target_symbol,
                    key,
                    text,
                    leader_arrowhead_type
                )
                if changed:
                    summary["updatedCount"] += 1
                if migrated:
                    summary["migratedCount"] += 1
            except Exception as exc:
                record_generic_annotation_sync_failure(
                    summary,
                    "Could not synchronize Generic Annotation type '{0}' for keynote '{1}': {2}".format(
                        get_element_name(target_symbol),
                        key,
                        exc
                    )
                )
                continue

            redundant_symbols = []
            for symbol in symbols:
                symbol_key = get_element_id_key(symbol)
                if symbol_key == get_element_id_key(target_symbol) or symbol_key in deleted_symbol_keys:
                    continue
                if generic_annotation_symbol_matches_key(symbol, key) or symbol in previous_symbols:
                    redundant_symbols.append(symbol)

            for redundant_symbol in redundant_symbols:
                if not change_generic_annotation_instances_type(
                    instances_by_symbol,
                    redundant_symbol,
                    target_symbol,
                    summary
                ):
                    summary["preservedCount"] += 1
                    continue
                if delete_generic_annotation_symbol_if_unused(
                    target_doc,
                    redundant_symbol,
                    instances_by_symbol,
                    summary,
                    "redundant"
                ):
                    deleted_symbol_keys.add(get_element_id_key(redundant_symbol))

        for deleted_key in deleted_keys or []:
            if deleted_key in active_keys:
                continue
            for symbol in symbols:
                symbol_key = get_element_id_key(symbol)
                if symbol_key in deleted_symbol_keys:
                    continue
                if not generic_annotation_symbol_matches_key(symbol, deleted_key):
                    continue
                if delete_generic_annotation_symbol_if_unused(
                    target_doc,
                    symbol,
                    instances_by_symbol,
                    summary,
                    "deleted-keynote"
                ):
                    deleted_symbol_keys.add(symbol_key)

        if transaction.Commit() != TransactionStatus.Committed:
            raise Exception("Revit did not commit Generic Annotation synchronization.")
    except Exception as exc:
        try:
            transaction.RollBack()
        except:
            pass
        summary["updatedCount"] = 0
        summary["migratedCount"] = 0
        summary["retypedCount"] = 0
        summary["deletedCount"] = 0
        record_generic_annotation_sync_failure(
            summary,
            "Generic Annotation synchronization was rolled back: {0}".format(exc)
        )

    return summary


def element_is_on_non_user_workset(target_doc, element):
    try:
        workset = target_doc.GetWorksetTable().GetWorkset(element.WorksetId)
    except:
        return False

    try:
        return workset.Kind != WorksetKind.UserWorkset
    except:
        return safe_str(getattr(workset, "Kind", "")) != "UserWorkset"


def collect_sheet_visible_keynotes(target_doc):
    result = {}
    if target_doc is None:
        return result

    tags = (
        FilteredElementCollector(target_doc)
        .OfCategory(BuiltInCategory.OST_KeynoteTags)
        .WhereElementIsNotElementType()
    )

    for tag in tags:
        if not element_is_on_non_user_workset(target_doc, tag):
            continue

        key = safe_unicode(get_keynote_tag_key(tag)).strip()
        if key:
            result[key] = True

    for instance, symbol in iter_generic_annotation_keynote_instances(target_doc):
        key = safe_unicode(get_generic_annotation_symbol_key(symbol)).strip()
        if key:
            result[key] = True

    return result


def is_valid_element_id_value(value):
    try:
        return int(value) > 0
    except:
        return bool(value and safe_str(value) not in ["", "-1"])


def get_document_central_path(target_doc):
    if target_doc is None:
        return ""

    try:
        model_path = target_doc.GetWorksharingCentralModelPath()
        if model_path:
            path = safe_str(ModelPathUtils.ConvertModelPathToUserVisiblePath(model_path)).strip()
            if path:
                return path
    except:
        pass

    return ""


def get_document_path(target_doc):
    if target_doc is None:
        return ""

    try:
        return safe_str(target_doc.PathName).strip()
    except:
        return ""


def get_document_analytics_identity(target_doc):
    title = get_document_title(target_doc)
    central_path = get_document_central_path(target_doc)
    document_path = get_document_path(target_doc)
    key_source = "title"
    key_value = title

    if central_path:
        key_source = "centralPath"
        key_value = central_path
    elif document_path:
        key_source = "path"
        key_value = document_path

    if key_source == "title":
        document_key = "title:{0}".format(title)
    else:
        document_key = normalize_path(key_value)

    return {
        "documentKey": document_key,
        "documentKeySource": key_source,
        "documentTitle": title,
        "documentPath": document_path,
        "centralPath": central_path,
    }


def element_is_sheet(element):
    if element is None:
        return False

    try:
        if isinstance(element, ViewSheet):
            return True
    except:
        pass

    try:
        safe_unicode(element.SheetNumber)
        return True
    except:
        return False


def make_sheet_analytics_info(sheet):
    if sheet is None:
        return None

    try:
        sheet_id = safe_str(get_element_id_key(sheet))
    except:
        sheet_id = ""

    try:
        sheet_number = safe_unicode(sheet.SheetNumber).strip()
    except:
        sheet_number = ""

    sheet_name = get_element_name(sheet)

    if not (sheet_id or sheet_number or sheet_name):
        return None

    return {
        "id": sheet_id,
        "number": sheet_number,
        "name": sheet_name,
    }


def get_analytics_builtin_parameter_text(element, parameter_name):
    try:
        return get_parameter_text(element.get_Parameter(getattr(BuiltInParameter, parameter_name)))
    except:
        return ""


def make_view_analytics_info(view):
    if view is None:
        return None

    try:
        view_id = safe_str(get_element_id_key(view))
    except:
        view_id = ""

    view_name = get_element_name(view)
    if not (view_id or view_name):
        return None

    title_on_sheet = get_analytics_builtin_parameter_text(view, "VIEW_DESCRIPTION") or view_name
    family_and_type = get_analytics_builtin_parameter_text(view, "VIEW_FAMILY_AND_TYPE_SCHEDULES")
    if not family_and_type:
        try:
            view_type = view.Document.GetElement(view.GetTypeId())
            family_name = safe_unicode(view_type.FamilyName).strip()
            type_name = get_element_name(view_type)
            family_and_type = u": ".join(value for value in (family_name, type_name) if value)
        except:
            pass

    return {
        "id": view_id,
        "name": view_name,
        "titleOnSheet": title_on_sheet,
        "familyAndType": family_and_type,
    }


def sheet_analytics_key(sheet_info):
    if not sheet_info:
        return ""
    return safe_str(sheet_info.get("id")).strip() or safe_unicode(sheet_info.get("number")).strip()


def add_sheet_to_view_lookup(result, view_id_value, sheet_info):
    if not is_valid_element_id_value(view_id_value):
        return

    sheet_key = sheet_analytics_key(sheet_info)
    if not sheet_key:
        return

    if view_id_value not in result:
        result[view_id_value] = []

    for existing in result[view_id_value]:
        if sheet_analytics_key(existing) == sheet_key:
            return

    result[view_id_value].append(sheet_info)


def build_view_sheet_lookup(target_doc):
    result = {}
    if target_doc is None:
        return result

    try:
        viewports = (
            FilteredElementCollector(target_doc)
            .OfClass(Viewport)
            .WhereElementIsNotElementType()
        )
    except:
        return result

    for viewport in viewports:
        try:
            view_id = viewport.ViewId
            view_id_value = get_element_id_value(view_id)
            sheet = target_doc.GetElement(viewport.SheetId)
            sheet_info = make_sheet_analytics_info(sheet)
            if sheet_info:
                sheet_info["detailNumber"] = get_analytics_builtin_parameter_text(viewport, "VIEWPORT_DETAIL_NUMBER")
            add_sheet_to_view_lookup(result, view_id_value, sheet_info)
        except:
            continue

    return result


def get_element_owner_view(target_doc, element):
    try:
        owner_view_id = element.OwnerViewId
    except:
        return None, None

    owner_view_id_value = get_element_id_value(owner_view_id)
    if not is_valid_element_id_value(owner_view_id_value):
        return None, None

    try:
        return target_doc.GetElement(owner_view_id), owner_view_id_value
    except:
        return None, owner_view_id_value


def get_element_sheet_infos(target_doc, element, view_sheet_lookup):
    owner_view, owner_view_id_value = get_element_owner_view(target_doc, element)
    if owner_view is None and not is_valid_element_id_value(owner_view_id_value):
        return [], None

    view_info = make_view_analytics_info(owner_view)
    if element_is_sheet(owner_view):
        sheet_info = make_sheet_analytics_info(owner_view)
        return sheet_info and [sheet_info] or [], view_info

    return list(view_sheet_lookup.get(owner_view_id_value) or []), view_info


def make_keynote_analytics_row(key, entry):
    return {
        "keynoteKey": safe_unicode(key).strip(),
        "keynoteText": safe_unicode((entry or {}).get("text")).strip(),
        "parentKey": safe_unicode((entry or {}).get("parentKey")).strip(),
        "inLibrary": bool(entry),
        "placed": False,
        "placedCount": 0,
        "userKeynoteCount": 0,
        "genericAnnotationCount": 0,
        "sheetCount": 0,
        "unsheetedCount": 0,
        "elementIds": [],
        "placements": [],
        "sheets": [],
        "_elementIdMap": {},
        "_sheetMap": {},
    }


def analytics_sheet_sort_key(sheet_info):
    if not sheet_info:
        return ""
    return "{0}|{1}|{2}".format(
        safe_unicode(sheet_info.get("number")).strip(),
        safe_unicode(sheet_info.get("name")).strip(),
        safe_unicode(sheet_info.get("id")).strip()
    ).lower()


def sort_analytics_rows(rows):
    return sorted(rows, key=lambda row: safe_unicode(row.get("keynoteKey")).lower())


def record_sheet_analytics(row, sheet_info, source_type, view_info):
    sheet_key = sheet_analytics_key(sheet_info)
    if not sheet_key:
        row["unsheetedCount"] += 1
        return

    sheet_map = row["_sheetMap"]
    if sheet_key not in sheet_map:
        sheet_map[sheet_key] = {
            "id": safe_str(sheet_info.get("id")).strip(),
            "number": safe_unicode(sheet_info.get("number")).strip(),
            "name": safe_unicode(sheet_info.get("name")).strip(),
            "count": 0,
            "userKeynoteCount": 0,
            "genericAnnotationCount": 0,
            "viewIds": {},
        }

    sheet_row = sheet_map[sheet_key]
    sheet_row["count"] += 1
    if source_type == "userKeynote":
        sheet_row["userKeynoteCount"] += 1
    elif source_type == "genericAnnotation":
        sheet_row["genericAnnotationCount"] += 1

    if view_info:
        view_id = safe_str(view_info.get("id")).strip()
        if view_id:
            if view_id not in sheet_row["viewIds"]:
                view_name = safe_unicode(view_info.get("name")).strip()
                sheet_row["viewIds"][view_id] = {
                    "View Name": view_name,
                    "Title on Sheet": safe_unicode(view_info.get("titleOnSheet")).strip() or view_name,
                    "Family and Type": safe_unicode(view_info.get("familyAndType")).strip(),
                    "Detail Number": safe_unicode(sheet_info.get("detailNumber")).strip(),
                    "count": 0,
                }
            sheet_row["viewIds"][view_id]["count"] += 1


def record_keynote_analytics_placement(rows_by_key, entry_by_key, key, source_type, element, target_doc, view_sheet_lookup):
    key = safe_unicode(key).strip()
    if not key:
        return False

    if key not in rows_by_key:
        rows_by_key[key] = make_keynote_analytics_row(key, entry_by_key.get(key))

    row = rows_by_key[key]
    row["placed"] = True
    row["placedCount"] += 1
    if source_type == "userKeynote":
        row["userKeynoteCount"] += 1
    elif source_type == "genericAnnotation":
        row["genericAnnotationCount"] += 1

    sheet_infos, view_info = get_element_sheet_infos(target_doc, element, view_sheet_lookup)
    element_id = safe_str(get_element_id_key(element)).strip()
    if element_id and element_id not in row["_elementIdMap"]:
        row["_elementIdMap"][element_id] = True
        row["elementIds"].append(element_id)
        row["placements"].append({
            "elementId": element_id,
            "sourceType": source_type,
            "view": view_info or {},
            "sheets": sheet_infos or [],
        })

    if sheet_infos:
        for sheet_info in sheet_infos:
            record_sheet_analytics(row, sheet_info, source_type, view_info)
    else:
        row["unsheetedCount"] += 1

    return True


def finalize_keynote_analytics_rows(rows_by_key):
    rows = []
    for row in rows_by_key.values():
        sheet_values = []
        for sheet_row in row.get("_sheetMap", {}).values():
            sheet_values.append(sheet_row)
        sheet_values = sorted(sheet_values, key=analytics_sheet_sort_key)
        row["sheetCount"] = len(sheet_values)
        row["sheets"] = sheet_values
        row["placed"] = bool(row.get("placedCount"))
        row["elementIds"] = sorted(row.get("elementIds") or [])
        row.pop("_elementIdMap", None)
        row.pop("_sheetMap", None)
        rows.append(row)

    return sort_analytics_rows(rows)


def summarize_keynote_analytics_rows(rows):
    sheet_keys = set()
    placed_key_count = 0
    placed_count = 0
    user_keynote_count = 0
    generic_annotation_count = 0
    unsheeted_count = 0
    orphan_key_count = 0
    placed_key_map = {}

    for row in rows or []:
        key = safe_unicode(row.get("keynoteKey")).strip()
        if row.get("placed"):
            placed_key_count += 1
            if key:
                placed_key_map[key] = True
        if row.get("placed") and not row.get("inLibrary"):
            orphan_key_count += 1
        placed_count += int(row.get("placedCount") or 0)
        user_keynote_count += int(row.get("userKeynoteCount") or 0)
        generic_annotation_count += int(row.get("genericAnnotationCount") or 0)
        unsheeted_count += int(row.get("unsheetedCount") or 0)
        for sheet in row.get("sheets") or []:
            sheet_key = sheet_analytics_key(sheet)
            if sheet_key:
                sheet_keys.add(sheet_key)

    return {
        "placedKeyCount": placed_key_count,
        "placedCount": placed_count,
        "userKeynoteCount": user_keynote_count,
        "genericAnnotationCount": generic_annotation_count,
        "sheetCount": len(sheet_keys),
        "unsheetedCount": unsheeted_count,
        "orphanKeyCount": orphan_key_count,
        "placedKeyMap": placed_key_map,
    }


def collect_keynote_analytics(target_doc, keynote_payload):
    keynote_payload = keynote_payload or {}
    entry_by_key = {}
    rows_by_key = {}
    view_sheet_lookup = build_view_sheet_lookup(target_doc)

    for entry in keynote_payload.get("entries") or []:
        key = safe_unicode(entry.get("key")).strip()
        if not key:
            continue
        entry_by_key[key] = entry
        if key not in rows_by_key:
            rows_by_key[key] = make_keynote_analytics_row(key, entry)

    user_keynote_scanned_count = 0
    generic_annotation_scanned_count = 0
    skipped_count = 0

    tags = (
        FilteredElementCollector(target_doc)
        .OfCategory(BuiltInCategory.OST_KeynoteTags)
        .WhereElementIsNotElementType()
    )
    for tag in ([] if keynote_payload.get("storageMode") == "annotation" else tags):
        key = safe_unicode(get_keynote_tag_key(tag)).strip()
        if record_keynote_analytics_placement(
            rows_by_key,
            entry_by_key,
            key,
            "userKeynote",
            tag,
            target_doc,
            view_sheet_lookup
        ):
            user_keynote_scanned_count += 1
        else:
            skipped_count += 1

    for instance, symbol in iter_generic_annotation_keynote_instances(target_doc):
        key = safe_unicode(get_generic_annotation_symbol_key(symbol)).strip()
        if record_keynote_analytics_placement(
            rows_by_key,
            entry_by_key,
            key,
            "genericAnnotation",
            instance,
            target_doc,
            view_sheet_lookup
        ):
            generic_annotation_scanned_count += 1
        else:
            skipped_count += 1

    rows = finalize_keynote_analytics_rows(rows_by_key)
    summary = summarize_keynote_analytics_rows(rows)
    identity = get_document_analytics_identity(target_doc)

    analytics = {
        "datasetVersion": keynote_payload.get("datasetVersion", 0),
        "storageMode": keynote_payload.get("storageMode", "file"),
        "libraryId": keynote_payload.get("libraryId") or "",
        "libraryKey": keynote_payload.get("libraryKey") or "",
        "fileLibraryKey": keynote_payload.get("fileLibraryKey") or "",
        "displayPath": keynote_payload.get("displayPath") or keynote_payload.get("keynotePath") or "",
        "keynotePath": keynote_payload.get("keynotePath") or "",
        "encoding": keynote_payload.get("encoding") or "utf-8",
        "lineEnding": keynote_payload.get("lineEnding") or "\r\n",
        "fileHash": keynote_payload.get("fileHash") or "",
        "lastWriteUtc": keynote_payload.get("lastWriteUtc"),
        "entries": keynote_payload.get("entries") or [],
        "entryCount": len(keynote_payload.get("entries") or []),
        "analyticsRows": rows,
        "analyticsRowCount": len(rows),
        "collectedAt": get_generated_at(),
        "userKeynoteScannedCount": user_keynote_scanned_count,
        "genericAnnotationScannedCount": generic_annotation_scanned_count,
        "skippedCount": skipped_count,
    }
    analytics.update(identity)
    analytics.update(summary)
    return analytics


def make_generic_annotation_repair_type(symbol):
    """Identify a scanned type and its values so repair can reject stale selections."""
    return {"id": safe_str(get_element_id_key(symbol)), "name": get_element_name(symbol),
            "key": get_generic_annotation_symbol_key(symbol),
            "text": get_lookup_parameter_text(symbol, [GENERIC_KEYNOTE_TEXT_PARAMETER])}


def repair_generic_annotation_model_issue(target_doc, request):
    """Repair selected FFE types atomically without changing the keynote library."""
    transaction = None
    try:
        if request.get("documentKey") != get_document_analytics_identity(target_doc)["documentKey"]:
            raise Exception("The active model changed. Refresh the model issues before retrying.")
        action = request.get("action")
        key = safe_unicode(request.get("issueKey")).strip()
        expected = request.get("types") or []
        if not key or action not in ("renameType", "renumberDuplicateTypes"):
            raise Exception("Unknown Generic Annotation repair.")
        if (action == "renameType" and len(expected) != 1) or (action == "renumberDuplicateTypes" and len(expected) < 2):
            raise Exception("Refresh the model issues before choosing types to repair.")
        family = get_generic_annotation_keynote_family(target_doc)
        symbols = get_family_symbols(target_doc, family)
        by_id = {safe_str(get_element_id_key(symbol)): symbol for symbol in symbols}
        selected = []
        for scanned in expected:
            symbol = by_id.get(safe_str(scanned.get("id")))
            if symbol is None or make_generic_annotation_repair_type(symbol) != scanned or scanned.get("key") != key:
                raise Exception("A selected keynote type changed or was removed. Refresh the model issues before retrying.")
            selected.append(symbol)
        selected_ids = set(safe_str(get_element_id_key(symbol)) for symbol in selected)
        if len(selected_ids) != len(selected):
            raise Exception("The repair contains duplicate type selections. Refresh and retry.")
        assignments = {}
        if action == "renumberDuplicateTypes":
            current_ids = set(safe_str(get_element_id_key(symbol)) for symbol in symbols
                              if get_generic_annotation_symbol_key(symbol) == key)
            if current_ids != selected_ids:
                raise Exception("The duplicate keynote types changed. Refresh the model issues before retrying.")
            for assignment in request.get("newKeys") or []:
                identity = safe_str(assignment.get("id"))
                entered_key = safe_unicode(assignment.get("key"))
                new_key = entered_key.strip()
                if identity not in selected_ids or identity in assignments:
                    raise Exception("Enter one new key for each selected type.")
                if not new_key or any(character in entered_key for character in ("\t", "\r", "\n")):
                    raise Exception("Each key must be nonblank and contain no tabs or line breaks.")
                assignments[identity] = new_key
            if set(assignments) != selected_ids:
                raise Exception("Enter one new key for each selected type.")
            if len(set(assignments.values())) != len(assignments):
                raise Exception("Enter a distinct key for each type. One type may keep the original key.")
            for symbol in symbols:
                if safe_str(get_element_id_key(symbol)) not in selected_ids:
                    if get_generic_annotation_symbol_key(symbol) in assignments.values() or get_element_name(symbol) in assignments.values():
                        raise Exception("A requested key or type name is already used by another keynote type. Choose unused keys.")
            for symbol in selected:
                get_writable_symbol_parameter(symbol, GENERIC_KEYNOTE_NUMBER_PARAMETER)
        else:
            keeper = selected[0]
            if get_lookup_parameter_text(keeper, [GENERIC_KEYNOTE_NUMBER_PARAMETER]) != key:
                raise Exception("The type's Number parameter changed. Refresh the model issues before retrying.")
            # A name held by a different keynote must never be overwritten.
            for symbol in symbols:
                if get_element_name(symbol) == key and get_element_id_key(symbol) != get_element_id_key(keeper):
                    raise Exception("A type named '{0}' already exists. Renumber the duplicate keys first.".format(key))
        transaction = Transaction(target_doc, "Repair Generic Annotation Keynote Types")
        transaction.Start()
        if action == "renumberDuplicateTypes":
            # Release selected names first so assignments can reuse or swap them safely.
            for symbol in selected:
                new_key = assignments[safe_str(get_element_id_key(symbol))]
                if get_element_name(symbol) != new_key:
                    set_symbol_type_name(symbol, "FFE_Keynote_Repair_" + uuid.uuid4().hex)
            for symbol in selected:
                new_key = assignments[safe_str(get_element_id_key(symbol))]
                set_parameter_text(get_writable_symbol_parameter(symbol, GENERIC_KEYNOTE_NUMBER_PARAMETER), new_key)
                set_symbol_type_name(symbol, new_key)
        else:
            set_symbol_type_name(keeper, key)
        if transaction.Commit() != TransactionStatus.Committed:
            raise Exception("Revit did not commit the type repair.")
        message = ("Renamed the Generic Annotation type to '{0}'.".format(key) if action == "renameType" else
                   "Assigned distinct keys to {0} Generic Annotation types. All types, descriptions, and placements were preserved.".format(len(selected)))
        return {"status": "ready", "message": message}
    except Exception as exc:
        if transaction is not None and transaction.GetStatus() == TransactionStatus.Started:
            transaction.RollBack()
        return {"status": "warning", "message": "The type repair was not completed: " + safe_str(exc)}


def make_model_health_issue(severity, code, key, message, row=None, details="", type_names=None, resolution=None, repair=None):
    row = row or {}
    issue = {
        "severity": severity or "warning",
        "code": code or "modelHealthIssue",
        "key": safe_unicode(key).strip(),
        "message": safe_unicode(message).strip(),
        "details": safe_unicode(details).strip(),
        "placedCount": int(row.get("placedCount") or 0),
        "userKeynoteCount": int(row.get("userKeynoteCount") or 0),
        "genericAnnotationCount": int(row.get("genericAnnotationCount") or 0),
        "sheetCount": int(row.get("sheetCount") or 0),
        "unsheetedCount": int(row.get("unsheetedCount") or 0),
        "elementIds": [
            safe_str(element_id).strip()
            for element_id in row.get("elementIds") or []
            if safe_str(element_id).strip()
        ],
        "sheets": row.get("sheets") or [],
    }
    if type_names:
        issue["typeNames"] = [safe_unicode(name).strip() for name in type_names if safe_unicode(name).strip()]
    if resolution:
        issue["resolution"] = {
            "resolutionType": safe_unicode(resolution.get("resolutionType")).strip(),
            "familyTypeName": safe_unicode(resolution.get("familyTypeName")).strip(),
            "familyTypeText": safe_unicode(resolution.get("familyTypeText")).strip(),
            "fileText": safe_unicode(resolution.get("fileText")).strip(),
        }
    if repair:
        issue["repair"] = repair
    return issue


def get_symbol_parameter_health_state(symbol, parameter_name):
    result = {
        "present": False,
        "readOnly": False,
        "value": "",
    }

    try:
        parameter = symbol.LookupParameter(parameter_name)
    except:
        parameter = None

    if parameter is None:
        return result

    result["present"] = True
    result["value"] = get_parameter_text(parameter)
    try:
        result["readOnly"] = bool(parameter.IsReadOnly)
    except:
        result["readOnly"] = False

    return result


def append_generic_annotation_model_health_issues(target_doc, entry_by_key, issues):
    family = get_generic_annotation_keynote_family(target_doc)
    if family is None:
        return

    symbols = get_family_symbols(target_doc, family)
    if not symbols:
        issues.append(make_model_health_issue(
            "warning",
            "genericAnnotationFamilyHasNoTypes",
            "",
            "Generic Annotation family '{0}' does not contain any types.".format(GENERIC_KEYNOTE_FAMILY_NAME)
        ))
        return

    if get_leader_arrowhead_type(target_doc) is None:
        issues.append(make_model_health_issue(
            "warning",
            "genericAnnotationLeaderArrowheadMissing",
            "",
            "Arrowhead type '{0}' was not found for Generic Annotation keynote types.".format(
                GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME
            )
        ))

    instances_by_symbol = collect_generic_annotation_instances_by_symbol(target_doc)
    symbols_by_key = {}

    for symbol in symbols:
        type_name = get_element_name(symbol)
        number_state = get_symbol_parameter_health_state(symbol, GENERIC_KEYNOTE_NUMBER_PARAMETER)
        text_state = get_symbol_parameter_health_state(symbol, GENERIC_KEYNOTE_TEXT_PARAMETER)
        symbol_key = safe_unicode(number_state.get("value")).strip() or type_name
        instance_count = len(instances_by_symbol.get(get_element_id_key(symbol)) or [])
        row = {
            "placedCount": instance_count,
            "genericAnnotationCount": instance_count,
        }

        if symbol_key:
            if symbol_key not in symbols_by_key:
                symbols_by_key[symbol_key] = []
            symbols_by_key[symbol_key].append(symbol)

        if not number_state.get("present"):
            issues.append(make_model_health_issue(
                "warning",
                "genericAnnotationMissingNumberParameter",
                symbol_key,
                "Generic Annotation type '{0}' is missing the '{1}' parameter.".format(
                    type_name,
                    GENERIC_KEYNOTE_NUMBER_PARAMETER
                ),
                row
            ))
        elif number_state.get("readOnly"):
            issues.append(make_model_health_issue(
                "warning",
                "genericAnnotationReadOnlyNumberParameter",
                symbol_key,
                "Generic Annotation type '{0}' has a read-only '{1}' parameter.".format(
                    type_name,
                    GENERIC_KEYNOTE_NUMBER_PARAMETER
                ),
                row
            ))

        if not text_state.get("present"):
            issues.append(make_model_health_issue(
                "warning",
                "genericAnnotationMissingTextParameter",
                symbol_key,
                "Generic Annotation type '{0}' is missing the '{1}' parameter.".format(
                    type_name,
                    GENERIC_KEYNOTE_TEXT_PARAMETER
                ),
                row
            ))
        elif text_state.get("readOnly"):
            issues.append(make_model_health_issue(
                "warning",
                "genericAnnotationReadOnlyTextParameter",
                symbol_key,
                "Generic Annotation type '{0}' has a read-only '{1}' parameter.".format(
                    type_name,
                    GENERIC_KEYNOTE_TEXT_PARAMETER
                ),
                row
            ))

        if number_state.get("value") and type_name and number_state.get("value") != type_name:
            issues.append(make_model_health_issue(
                "warning",
                "genericAnnotationTypeNameMismatch",
                symbol_key,
                "Generic Annotation type '{0}' has Number '{1}'.".format(
                    type_name,
                    number_state.get("value")
                ),
                row,
                "The type name and Number parameter should match the keynote key.",
                repair={"action": "renameType", "types": [make_generic_annotation_repair_type(symbol)]}
            ))

        if symbol_key in entry_by_key and text_state.get("present"):
            expected_text = safe_unicode(entry_by_key[symbol_key].get("text")).strip()
            current_text = safe_unicode(text_state.get("value")).strip()
            if expected_text != current_text:
                issues.append(make_model_health_issue(
                    "warning",
                    "genericAnnotationTextMismatch",
                    symbol_key,
                    "Generic Annotation type '{0}' text does not match the keynote file.".format(type_name),
                    row,
                    "Family type text: {0} | Text file: {1}".format(current_text, expected_text),
                    None,
                    {
                        "resolutionType": "genericAnnotationTextMismatch",
                        "familyTypeName": type_name,
                        "familyTypeText": current_text,
                        "fileText": expected_text,
                    }
                ))

    for symbol_key, key_symbols in symbols_by_key.items():
        if len(key_symbols) < 2:
            continue
        type_names = [get_element_name(symbol) for symbol in key_symbols]
        issues.append(make_model_health_issue(
            "warning",
            "genericAnnotationDuplicateTypes",
            symbol_key,
            "{0} Generic Annotation types match keynote key '{1}'.".format(len(key_symbols), symbol_key),
            {
                "placedCount": sum([len(instances_by_symbol.get(get_element_id_key(symbol)) or []) for symbol in key_symbols]),
                "genericAnnotationCount": sum([len(instances_by_symbol.get(get_element_id_key(symbol)) or []) for symbol in key_symbols]),
            },
            "Types: {0}".format(", ".join(type_names)),
            type_names,
            repair={"action": "renumberDuplicateTypes", "types": [make_generic_annotation_repair_type(symbol)
                     for symbol in sorted(key_symbols, key=get_element_name)]}
        ))


def model_health_issue_sort_key(issue):
    severity = safe_unicode(issue.get("severity")).lower()
    severity_rank = severity == "error" and "0" or "1"
    return "{0}|{1}|{2}".format(
        severity_rank,
        safe_unicode(issue.get("code")).lower(),
        safe_unicode(issue.get("key")).lower()
    )


def make_model_health_signature(analytics, issues, keynote_payload):
    signature_rows = []
    for issue in issues or []:
        signature_rows.append({
            "severity": issue.get("severity") or "",
            "code": issue.get("code") or "",
            "key": issue.get("key") or "",
            "placedCount": issue.get("placedCount") or 0,
            "genericAnnotationCount": issue.get("genericAnnotationCount") or 0,
            "elementIds": issue.get("elementIds") or [],
            "typeNames": issue.get("typeNames") or [],
            "resolution": issue.get("resolution") or {},
        })

    source = json.dumps({
        "documentKey": analytics.get("documentKey") or "",
        "libraryKey": keynote_payload.get("libraryKey") or analytics.get("libraryKey") or "",
        "fileHash": keynote_payload.get("fileHash") or analytics.get("fileHash") or "",
        "placedKeyCount": analytics.get("placedKeyCount") or 0,
        "orphanKeyCount": analytics.get("orphanKeyCount") or 0,
        "issues": signature_rows,
    }, ensure_ascii=True, sort_keys=True)
    return hashlib.sha256(source.encode("utf-8")).hexdigest()


def collect_generic_annotation_resolution_sources(target_doc):
    """Collect the best family-type source for each Generic Annotation keynote key."""
    result = {}
    family = get_generic_annotation_keynote_family(target_doc)
    if family is None:
        return result

    instances_by_symbol = collect_generic_annotation_instances_by_symbol(target_doc)
    for symbol in get_family_symbols(target_doc, family):
        key = safe_unicode(get_generic_annotation_symbol_key(symbol)).strip()
        if not key:
            continue

        symbol_id_key = get_element_id_key(symbol)
        candidate = {
            "resolutionType": "missingGenericAnnotationKey",
            "familyTypeName": get_element_name(symbol),
            "familyTypeText": get_lookup_parameter_text(symbol, [GENERIC_KEYNOTE_TEXT_PARAMETER]),
            "instanceCount": len(instances_by_symbol.get(symbol_id_key) or []),
        }
        existing = result.get(key)
        if existing is None or candidate["instanceCount"] > existing.get("instanceCount", 0):
            result[key] = candidate

    return result


def build_model_health_from_analytics(target_doc, keynote_payload, analytics):
    keynote_payload = keynote_payload or {}
    analytics = analytics or {}
    issues = []
    entry_by_key = {}

    for entry in keynote_payload.get("entries") or []:
        key = safe_unicode(entry.get("key")).strip()
        if key:
            entry_by_key[key] = entry

    generic_annotation_sources = collect_generic_annotation_resolution_sources(target_doc)
    missing_key_count = 0
    missing_placed_count = 0
    for row in analytics.get("analyticsRows") or []:
        if not row.get("placed") or row.get("inLibrary"):
            continue
        missing_key_count += 1
        missing_placed_count += int(row.get("placedCount") or 0)
        missing_key = safe_unicode(row.get("keynoteKey")).strip()
        resolution = None
        if int(row.get("genericAnnotationCount") or 0):
            resolution = generic_annotation_sources.get(missing_key)
        issues.append(make_model_health_issue(
            "error",
            "placedKeyMissingFromLibrary",
            missing_key,
            "Placed keynote key '{0}' was not found in the active keynote file.".format(
                missing_key
            ),
            row,
            "Choose the family type to add this keynote to the text file, or choose a text-file keynote to replace the family type.",
            None,
            resolution
        ))

    if keynote_payload.get("storageMode") == "annotation":
        for key, source in generic_annotation_sources.items():
            if key in entry_by_key or source.get("instanceCount"):
                continue
            resolution = dict(source)
            resolution["resolutionType"] = "unplacedGenericAnnotationKey"
            issues.append(make_model_health_issue(
                "warning", "genericAnnotationUnlistedType", key,
                "Generic Annotation type '{0}' is not in the Supabase library.".format(source["familyTypeName"]),
                None, "Use Family Type to add this unused keynote, or choose a replacement from the Supabase library.",
                None, resolution))

    append_generic_annotation_model_health_issues(target_doc, entry_by_key, issues)
    issues = sorted(issues, key=model_health_issue_sort_key)

    placed_key_count = int(analytics.get("placedKeyCount") or 0)
    missing_ratio = placed_key_count and (float(missing_key_count) / float(placed_key_count)) or 0
    safe_mode_recommended = (
        missing_key_count >= MODEL_HEALTH_SAFE_MODE_MISSING_KEY_COUNT or
        (
            missing_key_count >= MODEL_HEALTH_SAFE_MODE_RATIO_MIN_MISSING_KEYS and
            placed_key_count >= MODEL_HEALTH_SAFE_MODE_RATIO_MIN_PLACED_KEYS and
            missing_ratio >= MODEL_HEALTH_SAFE_MODE_RATIO
        )
    )
    status = safe_mode_recommended and "safeMode" or (issues and "issues" or "ready")
    message = "Model health scan found no model/keynote mismatches."
    if issues:
        message = "Model health scan found {0} issue(s).".format(len(issues))
    if safe_mode_recommended:
        message = "Safe Mode recommended: {0} placed keynote key(s) are missing from the active keynote file.".format(
            missing_key_count
        )

    health = make_empty_model_health(status, message)
    health.update({
        "scannedAt": analytics.get("collectedAt") or get_generated_at(),
        "safeModeRecommended": bool(safe_mode_recommended),
        "placedKeyCount": placed_key_count,
        "placedCount": int(analytics.get("placedCount") or 0),
        "missingKeyCount": missing_key_count,
        "missingPlacedCount": missing_placed_count,
        "missingRatio": missing_ratio,
        "userKeynoteCount": int(analytics.get("userKeynoteCount") or 0),
        "genericAnnotationCount": int(analytics.get("genericAnnotationCount") or 0),
        "sheetCount": int(analytics.get("sheetCount") or 0),
        "unsheetedCount": int(analytics.get("unsheetedCount") or 0),
        "skippedCount": int(analytics.get("skippedCount") or 0),
        "placedKeyMap": analytics.get("placedKeyMap") or {},
        "placedKeynotes": [
            row
            for row in analytics.get("analyticsRows") or []
            if row.get("placed")
        ],
        "issues": issues,
    })
    health["signature"] = make_model_health_signature(analytics, issues, keynote_payload)
    return health


def build_model_health(target_doc, keynote_payload, analytics=None):
    try:
        analytics = analytics or collect_keynote_analytics(target_doc, keynote_payload)
        return build_model_health_from_analytics(target_doc, keynote_payload, analytics)
    except Exception as exc:
        try:
            LOGGER.debug(traceback.format_exc())
        except:
            pass
        health = make_empty_model_health(
            "error",
            "Could not scan model health: {0}".format(safe_str(exc))
        )
        health["issues"] = [make_model_health_issue(
            "warning",
            "modelHealthScanFailed",
            "",
            health["message"]
        )]
        health["signature"] = hashlib.sha256(health["message"].encode("utf-8")).hexdigest()
        return health


def collect_keynote_analytics_payload(target_doc):
    try:
        keynote_payload = build_keynote_payload(target_doc, include_model_health=False)
        if not keynote_payload.get("libraryKey"):
            return {
                "status": "error",
                "message": keynote_payload.get("message") or "No keynote library is available for analytics.",
                "issues": keynote_payload.get("issues") or [],
            }

        if has_error_issues(keynote_payload.get("issues") or []):
            return {
                "status": "error",
                "message": "Fix keynote file validation errors before collecting analytics.",
                "issues": keynote_payload.get("issues") or [],
            }

        analytics = collect_keynote_analytics(target_doc, keynote_payload)
        message = (
            "Collected analytics for {0} placed keynote key(s), {1} placed annotation(s), and {2} sheet(s)."
        ).format(
            analytics.get("placedKeyCount", 0),
            analytics.get("placedCount", 0),
            analytics.get("sheetCount", 0)
        )
        if analytics.get("orphanKeyCount"):
            message += " Found {0} placed key(s) that are not in the keynote file.".format(
                analytics.get("orphanKeyCount")
            )

        model_health = build_model_health(target_doc, keynote_payload, analytics)

        return {
            "status": "ready",
            "message": message,
            "analytics": analytics,
            "modelHealth": model_health,
            "issues": [issue for issue in keynote_payload.get("issues") or []
                       if safe_str(issue.get("code")).startswith("libraryAssociation")],
        }
    except Exception as exc:
        try:
            LOGGER.debug(traceback.format_exc())
        except:
            pass
        return {
            "status": "error",
            "message": "Could not collect keynote analytics: {0}".format(safe_str(exc)),
            "issues": [make_issue("error", safe_str(exc), "", None, "analyticsCollectionFailed")],
        }


def iter_keynote_reference_candidates(target_doc):
    seen = set()

    collectors = [
        FilteredElementCollector(target_doc).WhereElementIsNotElementType(),
        FilteredElementCollector(target_doc).WhereElementIsElementType(),
        FilteredElementCollector(target_doc).OfClass(Material),
    ]

    for collector in collectors:
        try:
            for element in collector:
                element_key = get_element_id_key(element)
                if not element_key or element_key in seen:
                    continue
                seen.add(element_key)
                yield element
        except:
            continue


def update_model_keynote_references(target_doc, key_renames):
    key_renames = key_renames or {}
    summary = {
        "renamedKeyCount": len(key_renames),
        "updatedCount": 0,
        "readOnlyCount": 0,
        "failedCount": 0,
        "unchangedCount": 0,
        "failures": [],
    }

    if not key_renames:
        return summary

    transaction = Transaction(target_doc, "Update Renamed Keynote References")

    try:
        transaction.Start()
        updated_element_ids = set()

        for element in iter_keynote_reference_candidates(target_doc):
            element_updated = False
            element_key = get_element_id_key(element)

            for parameter in get_keynote_parameters(element):
                current_key = get_parameter_text(parameter)
                next_key = key_renames.get(current_key)
                if not next_key:
                    continue

                try:
                    if parameter.IsReadOnly:
                        summary["readOnlyCount"] += 1
                        continue
                except:
                    pass

                try:
                    set_result = parameter.Set(next_key)
                    if safe_str(set_result).lower() in ["false", "0"]:
                        summary["failedCount"] += 1
                        if len(summary["failures"]) < 10:
                            summary["failures"].append("Element {0}: Revit rejected keynote value '{1}'.".format(element_key, next_key))
                        continue
                    element_updated = True
                except Exception as exc:
                    summary["failedCount"] += 1
                    if len(summary["failures"]) < 10:
                        summary["failures"].append("Element {0}: {1}".format(element_key, exc))

            if element_updated and element_key not in updated_element_ids:
                updated_element_ids.add(element_key)
                summary["updatedCount"] += 1

        transaction.Commit()
    except:
        try:
            transaction.RollBack()
        except:
            pass
        raise

    return summary


def restore_backup_file(backup_path, keynote_path):
    if backup_path and os.path.exists(backup_path):
        shutil.copy2(backup_path, keynote_path)


def get_sync_sidecar_path(keynote_path):
    return "{0}.ffe-sync.json".format(keynote_path)


def get_sync_lock_path(keynote_path):
    return "{0}.ffe-sync.lock".format(keynote_path)


def write_sync_sidecar(keynote_path, payload):
    write_json_file(get_sync_sidecar_path(keynote_path), payload)


def acquire_sync_lock(lock_path, timeout_seconds=10, stale_seconds=120):
    start_time = time.time()

    while True:
        try:
            fd = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            try:
                lock_payload = json_dumps({
                    "clientName": get_client_name(),
                    "createdAt": get_generated_at(),
                })
                try:
                    os.write(fd, lock_payload)
                except TypeError:
                    os.write(fd, lock_payload.encode("utf-8"))
            finally:
                os.close(fd)
            return lock_path
        except OSError:
            try:
                if os.path.exists(lock_path):
                    lock_age = time.time() - os.path.getmtime(lock_path)
                    if lock_age > stale_seconds:
                        os.remove(lock_path)
                        continue
            except:
                pass

            if time.time() - start_time >= timeout_seconds:
                raise Exception("Timed out waiting for the keynote sync lock: {0}".format(lock_path))

            time.sleep(0.25)


def release_sync_lock(lock_path):
    try:
        if lock_path and os.path.exists(lock_path):
            os.remove(lock_path)
    except:
        pass


def normalize_merge_entry(entry):
    entry = entry or {}
    return {
        "id": safe_str(entry.get("id")),
        "key": safe_unicode(entry.get("key")).strip(),
        "text": safe_unicode(entry.get("text")).strip(),
        "parentKey": safe_unicode(entry.get("parentKey")).strip(),
        "lineNumber": entry.get("lineNumber"),
    }


def merge_entry_fields_equal(first_entry, second_entry):
    first_entry = normalize_merge_entry(first_entry)
    second_entry = normalize_merge_entry(second_entry)
    return (
        first_entry["key"] == second_entry["key"] and
        first_entry["text"] == second_entry["text"] and
        first_entry["parentKey"] == second_entry["parentKey"]
    )


def keyed_entries(entries):
    result = {}
    for entry in entries or []:
        normalized = normalize_merge_entry(entry)
        if normalized["key"]:
            result[normalized["key"]] = normalized
    return result


def indexed_entries(entries):
    result = {}
    for entry in entries or []:
        normalized = normalize_merge_entry(entry)
        if normalized["id"]:
            result[normalized["id"]] = normalized
    return result


def make_save_changes(baseline_entries, desired_entries):
    baseline_by_id = indexed_entries(baseline_entries)
    desired_by_id = indexed_entries(desired_entries)
    changes = []
    seen_ids = set()

    for baseline in baseline_entries or []:
        base_entry = normalize_merge_entry(baseline)
        if not base_entry["id"]:
            continue
        desired_entry = desired_by_id.get(base_entry["id"])
        seen_ids.add(base_entry["id"])

        if desired_entry is None:
            changes.append({
                "type": "delete",
                "base": base_entry,
                "next": None,
            })
        elif not merge_entry_fields_equal(base_entry, desired_entry):
            changes.append({
                "type": "update",
                "base": base_entry,
                "next": normalize_merge_entry(desired_entry),
            })

    for desired in desired_entries or []:
        desired_entry = normalize_merge_entry(desired)
        if not desired_entry["id"] or desired_entry["id"] in seen_ids:
            continue
        changes.append({
            "type": "insert",
            "base": None,
            "next": desired_entry,
        })

    return changes


def make_key_rename_map(baseline_entries, desired_entries):
    desired_by_id = indexed_entries(desired_entries)
    key_renames = {}

    for baseline in baseline_entries or []:
        base_entry = normalize_merge_entry(baseline)
        desired_entry = desired_by_id.get(base_entry["id"])
        if not desired_entry:
            continue

        old_key = base_entry["key"]
        new_key = normalize_merge_entry(desired_entry)["key"]
        if old_key and new_key and old_key != new_key:
            key_renames[old_key] = new_key

    return key_renames


def make_model_issue_key_rename_map(model_issue_resolutions, desired_entries):
    """Build family/reference migrations selected from Safe Mode missing-key errors."""
    desired_by_key = keyed_entries(desired_entries)
    key_renames = {}

    for resolution in model_issue_resolutions or []:
        if safe_str(resolution.get("source")).strip() != "textFile":
            continue
        old_key = safe_unicode(resolution.get("issueKey")).strip()
        new_key = safe_unicode(resolution.get("replacementKey")).strip()
        if old_key and new_key and old_key != new_key and new_key in desired_by_key:
            key_renames[old_key] = new_key

    return key_renames


def make_deleted_key_set(baseline_entries, desired_entries):
    desired_by_id = indexed_entries(desired_entries)
    deleted_keys = set()

    for baseline in baseline_entries or []:
        base_entry = normalize_merge_entry(baseline)
        if base_entry["id"] and base_entry["id"] not in desired_by_id and base_entry["key"]:
            deleted_keys.add(base_entry["key"])

    return deleted_keys


def current_entry_changed(current_entry, baseline_entry):
    if current_entry is None:
        return True
    return not merge_entry_fields_equal(current_entry, baseline_entry)


def find_entry_index(entries, key):
    for index, entry in enumerate(entries or []):
        if normalize_merge_entry(entry)["key"] == key:
            return index
    return -1


def make_conflict_issue(message, key):
    return make_issue("error", message, key or "", None, "rowConflict")


def merge_keynote_entries(current_entries, baseline_entries, desired_entries):
    """
    Merge the desired keynote entries with the current entries, using the baseline entries to detect conflicts.
        - current_entries: the list of entries currently in the shared keynote file
    """
    current_list = [normalize_merge_entry(entry) for entry in (current_entries or [])]
    current_by_key = keyed_entries(current_list)
    conflicts = []
    changes = make_save_changes(baseline_entries, desired_entries)

    for change in changes:
        change_type = change.get("type")
        base_entry = change.get("base")
        next_entry = change.get("next")

        if change_type == "insert":
            if current_by_key.get(next_entry["key"]):
                conflicts.append(make_conflict_issue(
                    "A keynote with key '{0}' already exists in the shared file.".format(next_entry["key"]),
                    next_entry["key"]
                ))
            continue

        current_entry = current_by_key.get(base_entry["key"])
        if current_entry_changed(current_entry, base_entry):
            conflicts.append(make_conflict_issue(
                "Key '{0}' changed in the shared file before your save.".format(base_entry["key"]),
                base_entry["key"]
            ))
            continue

        if change_type == "update" and next_entry["key"] != base_entry["key"]:
            existing_target = current_by_key.get(next_entry["key"])
            if existing_target and existing_target["key"] != base_entry["key"]:
                conflicts.append(make_conflict_issue(
                    "A keynote with key '{0}' already exists in the shared file.".format(next_entry["key"]),
                    next_entry["key"]
                ))

    if conflicts:
        return None, conflicts

    for change in changes:
        change_type = change.get("type")
        base_entry = change.get("base")
        next_entry = change.get("next")

        if change_type == "insert":
            current_list.append(next_entry)
            current_by_key[next_entry["key"]] = next_entry
            continue

        entry_index = find_entry_index(current_list, base_entry["key"])
        if entry_index < 0:
            continue

        if change_type == "delete":
            removed = current_list.pop(entry_index)
            current_by_key.pop(removed["key"], None)
            continue

        if change_type == "update":
            old_key = base_entry["key"]
            new_key = next_entry["key"]
            current_list[entry_index] = next_entry
            current_by_key.pop(old_key, None)
            current_by_key[new_key] = next_entry
            if old_key != new_key:
                for entry in current_list:
                    if entry["parentKey"] == old_key:
                        entry["parentKey"] = new_key

    validation_issues = validate_entries(current_list, [])
    if has_error_issues(validation_issues):
        return None, validation_issues

    return current_list, []


def save_keynote_payload(target_doc, save_payload):
    save_payload = save_payload or {}
    mode = get_storage_mode(target_doc)
    if save_payload.get("storageMode", "file") != mode:
        return {"status": "error", "message": "The active storage mode changed. Refresh before saving."}
    if mode == "annotation":
        return {"status": "error", "message": "Generic Annotation Only libraries must be saved directly to Supabase."}

    try:
        source_has_malformed = bool(save_payload.get("sourceHasMalformed"))
        if source_has_malformed:
            return {
                "status": "error",
                "message": "The source file contains malformed rows. Refresh after fixing those lines outside the manager before saving.",
                "issues": [make_issue("error", "Malformed source rows block structured save.", "", None, "malformedLine")],
            }

        keynote_table, resource_ref, current_path = get_keynote_reference(target_doc)
        requested_path = safe_str(save_payload.get("keynotePath"))
        if normalize_path(current_path) != normalize_path(requested_path):
            return {
                "status": "error",
                "message": "The document keynote path changed. Refresh before saving.",
                "issues": [make_issue("error", "The document keynote path changed.", "", None, "pathChanged")],
            }

        if not os.path.exists(current_path):
            return {
                "status": "error",
                "message": "The keynote file no longer exists: {0}".format(current_path),
                "issues": [make_issue("error", "The keynote file no longer exists.", "", None, "missingFile")],
            }

        entries = save_payload.get("entries") or []
        baseline_entries = save_payload.get("baselineEntries") or []
        issues = validate_entries(entries, [])
        if has_error_issues(issues):
            return {
                "status": "error",
                "message": "Validation errors must be fixed before saving.",
                "issues": issues,
            }

        encoding = safe_str(save_payload.get("encoding")) or "utf-8"
        line_ending = save_payload.get("lineEnding") or "\r\n"
        key_renames = make_key_rename_map(baseline_entries, entries)
        model_issue_key_renames = make_model_issue_key_rename_map(
            save_payload.get("modelIssueResolutions") or [],
            entries
        )
        for old_key, new_key in model_issue_key_renames.items():
            if old_key not in key_renames:
                key_renames[old_key] = new_key
        deleted_keys = make_deleted_key_set(baseline_entries, entries)
        reference_update = {}
        generic_annotation_sync = make_generic_annotation_sync_summary()
        lock_path = get_sync_lock_path(current_path)
        backup_path = ""
        merged_entries = []

        acquire_sync_lock(lock_path)

        try:
            write_ok, write_message = check_file_write_available(current_path)
            if not write_ok:
                return {
                    "status": "error",
                    "message": write_message,
                    "issues": [make_issue("error", write_message, "", None, "writeUnavailable")],
                    "payload": build_keynote_payload(target_doc),
                }

            raw_bytes = read_binary_file(current_path)
            current_text, current_encoding = decode_keynote_bytes(raw_bytes)
            current_line_ending = detect_line_ending(current_text)
            current_entries, current_parse_issues = parse_keynote_text(current_text)
            current_issues = validate_entries(current_entries, current_parse_issues)
            if has_error_issues(current_issues):
                return {
                    "status": "error",
                    "message": "The shared keynote file changed into an invalid format. Refresh after fixing the text file.",
                    "issues": current_issues,
                    "payload": build_keynote_payload(target_doc),
                }

            merged_entries, merge_issues = merge_keynote_entries(current_entries, baseline_entries, entries)
            if merge_issues:
                return {
                    "status": "conflict",
                    "message": "Some keynote rows changed in the shared file before your save. Refresh to review the latest file.",
                    "issues": merge_issues,
                    "payload": build_keynote_payload(target_doc),
                }

            if current_encoding:
                encoding = current_encoding
            if current_line_ending:
                line_ending = current_line_ending

            keynote_text = canonicalize_entries(merged_entries, line_ending, current_path, encoding)
            encoded = encode_keynote_text(keynote_text, encoding)
            backup_path = create_backup_file(current_path)
            write_binary_file(current_path, encoded)
            reload_revit_keynotes(target_doc)
            reference_update = update_model_keynote_references(target_doc, key_renames)
        except Exception as exc:
            restore_backup_file(backup_path, current_path)
            try:
                reload_revit_keynotes(target_doc)
            except:
                pass
            return {
                "status": "error",
                "message": "The keynote save failed. The previous file was restored when a backup was available: {0}".format(exc),
                "backupPath": backup_path,
                "issues": [make_issue("error", safe_str(exc), "", None, "reloadFailed")],
                "payload": build_keynote_payload(target_doc),
            }
        finally:
            release_sync_lock(lock_path)

        try:
            generic_annotation_sync = sync_generic_annotation_types(
                target_doc,
                merged_entries,
                key_renames,
                deleted_keys,
                save_payload.get("modelIssueResolutions") or []
            )
        except Exception as exc:
            generic_annotation_sync = make_generic_annotation_sync_summary()
            record_generic_annotation_sync_failure(
                generic_annotation_sync,
                "Generic Annotation synchronization could not start: {0}".format(exc)
            )
        payload = build_keynote_payload(target_doc)
        result_issues = payload.get("issues") or []
        if reference_update.get("readOnlyCount"):
            result_issues.append(make_issue(
                "warning",
                "{0} keynote reference parameter(s) matched renamed keys but were read-only.".format(reference_update.get("readOnlyCount")),
                "",
                None,
                "keynoteReferenceReadOnly"
            ))
        if reference_update.get("failedCount"):
            result_issues.append(make_issue(
                "warning",
                "{0} keynote reference parameter(s) could not be updated after key renaming.".format(reference_update.get("failedCount")),
                "",
                None,
                "keynoteReferenceUpdateFailed"
            ))
        if generic_annotation_sync.get("preservedCount"):
            result_issues.append(make_issue(
                "warning",
                "{0} Generic Annotation keynote type(s) were preserved because they are still in use or could not be removed.".format(
                    generic_annotation_sync.get("preservedCount")
                ),
                "",
                None,
                "genericAnnotationTypePreserved"
            ))
        if generic_annotation_sync.get("failedCount"):
            result_issues.append(make_issue(
                "warning",
                "{0} Generic Annotation keynote synchronization action(s) could not be completed.".format(
                    generic_annotation_sync.get("failedCount")
                ),
                "",
                None,
                "genericAnnotationSyncFailed"
            ))
        try:
            file_state = get_file_state(current_path)
            write_sync_sidecar(current_path, {
                "libraryKey": normalize_path(current_path),
                "encoding": payload.get("encoding") or encoding,
                "lineEnding": payload.get("lineEnding") or line_ending,
                "fileHash": file_state.get("fileHash"),
                "lastWriteUtc": file_state.get("lastWriteUtc"),
                "size": file_state.get("size"),
                "savedAt": get_generated_at(),
                "clientName": get_client_name(),
                "keyRenames": key_renames,
                "keynoteReferenceUpdate": reference_update,
                "genericAnnotationSync": generic_annotation_sync,
                "source": "sharedFileCanonical",
            })
        except Exception as exc:
            result_issues.append(make_issue(
                "warning",
                "Saved the shared keynote file, but could not write sync metadata: {0}".format(exc),
                "",
                None,
                "sidecarWriteFailed"
            ))
        message = "Merged keynote edits into the shared file and reloaded Revit keynotes."
        if key_renames:
            message += " Updated {0} model keynote reference(s) for renamed keys.".format(
                reference_update.get("updatedCount", 0)
            )
        if generic_annotation_sync.get("updatedCount") or generic_annotation_sync.get("deletedCount"):
            message += " Synchronized {0} and removed {1} Generic Annotation keynote type(s).".format(
                generic_annotation_sync.get("updatedCount", 0),
                generic_annotation_sync.get("deletedCount", 0)
            )

        return {
            "status": "ready",
            "message": message,
            "backupPath": backup_path,
            "keyRenames": key_renames,
            "keynoteReferenceUpdate": reference_update,
            "genericAnnotationSync": generic_annotation_sync,
            "issues": result_issues,
            "payload": payload,
        }

    except Exception as exc:
        try:
            LOGGER.debug(traceback.format_exc())
        except:
            pass
        return {
            "status": "error",
            "message": safe_str(exc) or "Could not save the keynote file.",
            "issues": [make_issue("error", safe_str(exc), "", None, "saveError")],
        }


def get_keynote_payload_entry(keynote_payload, entry_id, key):
    entry_id = safe_str(entry_id).strip()
    key = safe_unicode(key).strip()
    matched_by_key = None
    if not key:
        return None

    for entry in (keynote_payload or {}).get("entries") or []:
        entry_key = safe_unicode(entry.get("key")).strip()
        if entry_key == key and matched_by_key is None:
            matched_by_key = entry
        if entry_id:
            if safe_str(entry.get("id")).strip() == entry_id and entry_key == key:
                return entry
        elif entry_key == key:
            return entry
    return matched_by_key


def keynote_payload_has_entry_key(keynote_payload, entry_id, key):
    return get_keynote_payload_entry(keynote_payload, entry_id, key) is not None


def copy_text_to_clipboard(value):
    try:
        Clipboard.SetText(safe_unicode(value))
        return True, ""
    except Exception as exc:
        try:
            LOGGER.debug(traceback.format_exc())
        except:
            pass
        return False, safe_str(exc)


def get_keynote_tag_default_type(target_doc):
    try:
        category = target_doc.Settings.Categories.get_Item(BuiltInCategory.OST_KeynoteTags)
    except:
        category = None

    if not category:
        return None

    try:
        return target_doc.GetElement(target_doc.GetDefaultFamilyTypeId(category.Id))
    except:
        return None


def place_user_keynote(uiapp, target_doc, place_payload, keynote_payload):
    if keynote_payload.get("storageMode") == "annotation":
        return {"status": "warning", "message": "Supabase libraries support Generic Annotation placement only."}
    place_payload = place_payload or {}
    entry_id = safe_str(place_payload.get("id")).strip()
    key = safe_unicode(place_payload.get("key")).strip()
    clipboard_copied = False
    clipboard_error = ""
    command_id = None

    if not key:
        return {
            "status": "warning",
            "message": "Save this keynote with a key before placing it in Revit.",
        }

    if not keynote_payload_has_entry_key(keynote_payload, entry_id, key):
        return {
            "status": "warning",
            "message": "This keynote is no longer available in the shared keynote file. Refresh before placing it in Revit.",
        }

    clipboard_copied, clipboard_error = copy_text_to_clipboard(key)

    if DocumentEventUtils is None:
        fallback_message = "Could not place keynote automatically because pyRevit's document event helper was not available."
        if clipboard_copied:
            fallback_message += " Key copied to clipboard."
        elif clipboard_error:
            fallback_message += " Clipboard copy was unavailable."
        return {
            "status": "warning",
            "message": fallback_message,
        }

    if get_keynote_tag_default_type(target_doc) is None:
        return {
            "status": "warning",
            "message": "No default Keynote Tag type is loaded in this project.",
        }

    try:
        reload_revit_keynotes(target_doc)
    except Exception as exc:
        return {
            "status": "warning",
            "message": "Could not reload the current keynote table before placement: {0}".format(safe_str(exc)),
        }

    try:
        command_id = RevitCommandId.LookupPostableCommandId(PostableCommand.UserKeynote)
    except Exception as exc:
        return {
            "status": "warning",
            "message": "Could not find Revit's User Keynote command: {0}".format(safe_str(exc)),
        }

    if command_id is None:
        return {
            "status": "warning",
            "message": "Revit's User Keynote command was not available.",
        }

    try:
        if hasattr(uiapp, "CanPostCommand") and not uiapp.CanPostCommand(command_id):
            return {
                "status": "warning",
                "message": "Revit cannot start User Keynote placement in the current context.",
            }
    except:
        pass

    try:
        DocumentEventUtils.PostCommandAndUpdateNewElementProperties(
            uiapp,
            target_doc,
            PostableCommand.UserKeynote,
            "Set User Keynote Key",
            BuiltInParameter.KEY_VALUE,
            key
        )
    except Exception as exc:
        return {
            "status": "warning",
            "message": "Could not start Revit User Keynote placement: {0}".format(safe_str(exc)),
        }

    message = "Starting Revit User Keynote placement for key '{0}'.".format(key)
    message += " The placed keynote will use the selected row key."
    if clipboard_error:
        message += " Clipboard copy was unavailable, but automatic key assignment was started."

    return {
        "status": "ready",
        "message": message,
    }


def get_active_uidocument(uiapp, target_doc):
    try:
        uidoc = uiapp.ActiveUIDocument
    except:
        uidoc = None

    if uidoc is None:
        return None, "No active Revit document is available."

    try:
        if uidoc.Document != target_doc:
            return None, "Activate the Revit document associated with this Keynote Manager before continuing."
    except:
        return None, "Could not confirm the active Revit document."

    return uidoc, ""


def select_revit_element(uiapp, target_doc, select_payload):
    select_payload = select_payload or {}
    element_id_text = safe_str(select_payload.get("elementId")).strip()
    uidoc, active_document_error = get_active_uidocument(uiapp, target_doc)

    if uidoc is None:
        return {
            "status": "warning",
            "message": active_document_error,
        }

    try:
        element_id = ElementId(Int64.Parse(element_id_text))
    except:
        return {
            "status": "warning",
            "message": "Element ID '{0}' is not valid.".format(element_id_text),
        }

    try:
        element = target_doc.GetElement(element_id)
    except:
        element = None

    if element is None:
        return {
            "status": "warning",
            "message": "Revit element {0} was not found. Refresh the keynote placement scan.".format(
                element_id_text
            ),
        }

    selected_ids = List[ElementId]()
    selected_ids.Add(element.Id)
    try:
        uidoc.Selection.SetElementIds(selected_ids)
    except Exception as exc:
        return {
            "status": "warning",
            "message": "Could not select Revit element {0}: {1}".format(
                element_id_text,
                safe_str(exc)
            ),
        }

    try:
        uidoc.ShowElements(element)
    except:
        return {
            "status": "ready",
            "message": "Selected Revit element {0}. It could not be brought into the active view.".format(
                element_id_text
            ),
        }

    return {
        "status": "ready",
        "message": "Selected Revit element {0}.".format(element_id_text),
    }


def get_valid_generic_annotation_base_symbol(symbols):
    for symbol in symbols or []:
        try:
            get_writable_symbol_parameter(symbol, GENERIC_KEYNOTE_NUMBER_PARAMETER)
            get_writable_symbol_parameter(symbol, GENERIC_KEYNOTE_TEXT_PARAMETER)
            get_writable_builtin_symbol_parameter(
                symbol,
                BuiltInParameter.LEADER_ARROWHEAD,
                "Leader Arrowhead"
            )
            return symbol
        except:
            continue
    return None


def ensure_generic_annotation_keynote_symbol(target_doc, key, text):
    summary = make_generic_annotation_sync_summary()
    family = get_generic_annotation_keynote_family(target_doc)
    if family is None:
        return None, summary, "Load the Generic Annotation family '{0}' before placing symbol keynotes.".format(
            GENERIC_KEYNOTE_FAMILY_NAME
        )

    summary["familyFound"] = True
    symbols = get_family_symbols(target_doc, family)
    if not symbols:
        return None, summary, "Family '{0}' does not contain a type to duplicate.".format(
            GENERIC_KEYNOTE_FAMILY_NAME
        )

    leader_arrowhead_type = get_leader_arrowhead_type(target_doc)
    if leader_arrowhead_type is None:
        return None, summary, "Load or create the Arrowhead type '{0}' before placing symbol keynotes.".format(
            GENERIC_KEYNOTE_LEADER_ARROWHEAD_NAME
        )

    symbol = choose_generic_annotation_symbol(symbols, key)
    transaction = Transaction(target_doc, "Prepare Generic Annotation Keynote")

    try:
        transaction.Start()

        if symbol is None:
            base_symbol = get_valid_generic_annotation_base_symbol(symbols)
            if base_symbol is None:
                raise Exception(
                    "No type in family '{0}' has writable '{1}' and '{2}' parameters.".format(
                        GENERIC_KEYNOTE_FAMILY_NAME,
                        GENERIC_KEYNOTE_NUMBER_PARAMETER,
                        GENERIC_KEYNOTE_TEXT_PARAMETER
                    )
                )
            symbol = duplicate_family_symbol(target_doc, base_symbol, key)
            if symbol is None:
                raise Exception("Revit did not return the duplicated Generic Annotation type.")
            summary["createdCount"] += 1

        changed, migrated = set_generic_annotation_symbol_values(
            symbol,
            key,
            text,
            leader_arrowhead_type
        )
        if changed:
            summary["updatedCount"] += 1
        if migrated:
            summary["migratedCount"] += 1

        try:
            if not symbol.IsActive:
                symbol.Activate()
                target_doc.Regenerate()
        except Exception as exc:
            raise Exception("Could not activate Generic Annotation type '{0}': {1}".format(key, exc))

        transaction.Commit()
    except Exception as exc:
        try:
            transaction.RollBack()
        except:
            pass
        return None, summary, safe_str(exc)

    return symbol, summary, ""


def place_generic_annotation_keynote(uiapp, target_doc, place_payload, keynote_payload):
    place_payload = place_payload or {}
    if keynote_payload.get("storageMode") == "annotation" and (
        keynote_payload.get("status") != "ready" or
        place_payload.get("datasetVersion") != keynote_payload.get("datasetVersion") or
        place_payload.get("libraryKey") != keynote_payload.get("libraryKey")
    ):
        return {"status": "warning", "message": "Supabase is unavailable or the note changed. Refresh before placing."}
    entry_id = safe_str(place_payload.get("id")).strip()
    key = safe_unicode(place_payload.get("key")).strip()

    if not key:
        return {
            "status": "warning",
            "message": "Save this keynote with a key before placing it in Revit.",
        }

    entry = get_keynote_payload_entry(keynote_payload, entry_id, key)
    if entry is None:
        return {
            "status": "warning",
            "message": "This keynote is no longer available in the shared keynote file. Refresh before placing it in Revit.",
        }

    uidoc, active_document_error = get_active_uidocument(uiapp, target_doc)
    if uidoc is None:
        return {
            "status": "warning",
            "message": active_document_error,
        }

    text = safe_unicode(entry.get("text")).strip()
    symbol, summary, prepare_error = ensure_generic_annotation_keynote_symbol(target_doc, key, text)
    if symbol is None:
        return {
            "status": "warning",
            "message": "Could not prepare Generic Annotation keynote '{0}': {1}".format(key, prepare_error),
            "genericAnnotationSync": summary,
        }

    try:
        if hasattr(uidoc, "CanPlaceElementType") and not uidoc.CanPlaceElementType(symbol):
            return {
                "status": "warning",
                "message": "Revit cannot place Generic Annotation keynote '{0}' in the active view.".format(key),
                "genericAnnotationSync": summary,
            }
    except:
        pass

    try:
        uidoc.PromptForFamilyInstancePlacement(symbol)
    except Exception as exc:
        try:
            exception_name = safe_str(exc.GetType().Name)
        except:
            exception_name = exc.__class__.__name__

        if exception_name == "OperationCanceledException":
            return {
                "status": "ready",
                "message": "Finished Generic Annotation keynote placement for key '{0}'.".format(key),
                "genericAnnotationSync": summary,
            }

        return {
            "status": "warning",
            "message": "Could not place Generic Annotation keynote '{0}': {1}".format(key, safe_str(exc)),
            "genericAnnotationSync": summary,
        }

    return {
        "status": "ready",
        "message": "Finished Generic Annotation keynote placement for key '{0}'.".format(key),
        "genericAnnotationSync": summary,
    }


# ____________________________________________________________________ EXTERNAL EVENT
class KeynoteManagerEventHandler(IExternalEventHandler):
    def __init__(self):
        self.window = None
        self.pending_action = None
        self.pending_payload = None

    def GetName(self):
        return "FFE Keynote Manager Bridge"

    def queue_refresh(self):
        self.pending_action = "refresh"
        self.pending_payload = None

    def queue_save(self, payload):
        self.pending_action = "save"
        self.pending_payload = payload

    def queue_collect_analytics(self):
        self.pending_action = "collectAnalytics"
        self.pending_payload = None

    def queue_select_element(self, payload):
        self.pending_action = "selectElement"
        self.pending_payload = payload

    def queue_place_user_keynote(self, payload):
        self.pending_action = "placeUserKeynote"
        self.pending_payload = payload

    def queue_place_generic_annotation(self, payload):
        self.pending_action = "placeGenericAnnotation"
        self.pending_payload = payload

    def clear_pending(self):
        self.pending_action = None
        self.pending_payload = None

    def Execute(self, uiapp):
        window = self.window
        action = self.pending_action
        payload = self.pending_payload
        self.clear_pending()

        if window is None:
            return

        if action == "repairModelIssue":
            result = repair_generic_annotation_model_issue(window.document, payload or {})
            try:
                result["modelHealth"] = build_model_health(window.document, window.keynote_payload)
            except Exception as exc:
                result["message"] += " The model scan could not refresh: {0}. Use Collect Analytics to retry.".format(exc)
            window.call_keynote_app("handleModelIssueRepairResult", result)
            return

        if action == "configureSupabase":
            try:
                save_supabase_settings(payload or {})
            except Exception as exc:
                window.call_keynote_app("handleSupabaseSettingsResult", {"status": "error", "message": safe_str(exc)})
                return
            keynote_payload = build_project_keynote_payload(window.document)
            window.set_payload(keynote_payload)
            window.call_keynote_app("handleSupabaseSettingsResult", {"status": "ready", "payload": keynote_payload})
            return

        if action == "setupStorage":
            result = setup_keynote_storage(window.document, payload or {})
            if result.get("payload"):
                window.set_payload(result["payload"])
            window.call_keynote_app("handleStorageResult", result)
            return

        if action == "reconnectFile":
            result = reconnect_keynote_file(window.document)
            if result.get("payload"):
                window.set_payload(result["payload"])
            window.call_keynote_app("handleStorageResult", result)
            return

        if action == "changeLibraryAssociation":
            result = change_model_library_association(window.document, (payload or {}).get("operation"))
            if result.get("payload"):
                window.set_payload(result["payload"])
            window.call_keynote_app("handleStorageResult", result)
            return

        if action == "syncAnnotationFamily":
            result = sync_annotation_family_payload(window.document, payload or {})
            window.call_keynote_app("handleFamilySyncResult", result)
            return

        if action == "refresh":
            keynote_payload = build_project_keynote_payload(window.document)
            window.set_payload(keynote_payload)
            window.send_keynote_payload(force=True)
            window.send_status(keynote_payload.get("status"), keynote_payload.get("message"))
            return

        if action == "save":
            result = save_keynote_payload(window.document, payload)
            if result.get("payload"):
                window.set_payload(result.get("payload"))
            window.send_save_result(result)
            return

        if action == "collectAnalytics":
            result = collect_keynote_analytics_payload(window.document)
            window.send_analytics_result(result)
            return

        if action == "selectElement":
            result = select_revit_element(uiapp, window.document, payload)
            window.send_status(result.get("status"), result.get("message"))
            return

        if action == "placeUserKeynote":
            keynote_payload = build_keynote_payload(window.document)
            result = place_user_keynote(uiapp, window.document, payload, keynote_payload)
            window.send_status(result.get("status"), result.get("message"))
            return

        if action == "placeGenericAnnotation":
            keynote_payload = build_keynote_payload(window.document)
            result = place_generic_annotation_keynote(uiapp, window.document, payload, keynote_payload)
            window.send_status(result.get("status"), result.get("message"))
            return

        window.send_status("warning", "No keynote manager action was queued.")


# ____________________________________________________________________ WEBVIEW WINDOW
class KeynoteManagerWindow(Window):
    """
    Modeless WPF window hosting a WebView2 control for managing Revit keynote files, with communication routed through an ExternalEvent handler.
        - Initializes WebView2 and loads the local index.html file as the UI.
    """
    def __init__(self, webview_type, creation_properties_type, keynote_payload, event_handler, external_event):
        """
        Initialize the keynote manager window with the given WebView2 types, initial payload, and ExternalEvent handler.
         - webview_type: the WPF WebView2 control type
         - creation_properties_type: the type for configuring WebView2 creation properties
         - keynote_payload: the initial data payload to send to the web app after loading
         - event_handler: the instance of KeynoteManagerEventHandler that will handle refresh/save requests from the web app
         - external_event: the ExternalEvent instance associated with the event handler, used for invoking actions in Revit's API context
        """
        Window.__init__(self)

        try:
            WindowInteropHelper(self).Owner = __revit__.MainWindowHandle
            self.ShowInTaskbar = True
        except:
            pass

        self.document = doc
        self.keynote_payload = keynote_payload
        self.event_handler = event_handler
        self.external_event = external_event
        self.has_sent_payload = False
        self.has_dirty_edits = False
        self.close_discard_confirmed = False
        self.index_uri = make_file_uri(PATH_INDEX)

        self.Title = self.get_window_title()
        self.Width = 1320
        self.Height = 860
        self.MinWidth = 480
        self.MinHeight = 620
        # With Revit as the native owner, WPF centers on Revit's current monitor.
        self.WindowStartupLocation = WindowStartupLocation.CenterScreen
        self.ResizeMode = ResizeMode.CanResize
        self.apply_saved_window_state()

        self.browser = webview_type()
        self.status_text = TextBlock()
        self.status_text.Margin = Thickness(18)
        self.status_text.Text = "Initializing FFE Keynote Manager WebView2..."

        try:
            creation_properties = creation_properties_type()
            creation_properties.UserDataFolder = get_webview_user_data_folder()
            self.browser.CreationProperties = creation_properties
        except Exception as exc:
            self.status_text.Text = format_webview2_error(
                "Could not configure WebView2 user data folder:\n{0}".format(exc))

        content_grid = Grid()
        content_grid.Children.Add(self.browser)
        content_grid.Children.Add(self.status_text)
        self.Content = content_grid

        self.Loaded += self.on_loaded
        self.Closing += self.on_closing
        self.Closed += self.on_closed
        self.browser.CoreWebView2InitializationCompleted += self.on_core_webview2_initialized
        self.browser.NavigationCompleted += self.on_navigation_completed

    def get_window_title(self):
        doc_title = self.keynote_payload.get("docTitle") or get_document_title(self.document)
        return "{0} - {1}".format(APP_NAME, doc_title)

    def apply_saved_window_state(self):
        """Restore size only so old screen coordinates cannot override Revit's monitor."""
        state = read_user_settings()
        try:
            width = float(state.get("width") or 0)
            height = float(state.get("height") or 0)

            if width >= self.MinWidth:
                self.Width = width
            if height >= self.MinHeight:
                self.Height = height
        except:
            pass

    def save_window_state(self):
        """Persist size and retire coordinates saved by earlier versions."""
        try:
            state = read_user_settings()
            state.pop("left", None)
            state.pop("top", None)
            state.update({
                "width": float(self.Width),
                "height": float(self.Height),
            })
            write_json_file(get_settings_path(), state)
        except:
            pass

    def set_payload(self, keynote_payload):
        self.keynote_payload = keynote_payload or build_base_payload(self.document, "error", "No keynote payload.")
        self.Title = self.get_window_title()

    def on_loaded(self, sender, args):
        self.status_text.Visibility = Visibility.Visible
        self.status_text.Text = "Loading FFE Keynote Manager from:\n{0}".format(self.index_uri.AbsoluteUri)
        try:
            self.browser.EnsureCoreWebView2Async()
        except Exception as exc:
            self.status_text.Text = format_webview2_error("Could not initialize WebView2:\n{0}".format(exc))

    def on_core_webview2_initialized(self, sender, args):
        try:
            if args.IsSuccess:
                self.browser.CoreWebView2.WebMessageReceived += self.on_web_message_received
                self.browser.CoreWebView2.Navigate(self.index_uri.AbsoluteUri)
            else:
                message = "WebView2 initialization failed."
                try:
                    message = "{0}\n{1}".format(message, args.InitializationException)
                except:
                    pass
                self.status_text.Text = format_webview2_error(message)
        except:
            self.status_text.Text = format_webview2_error(
                "WebView2 initialized but navigation failed:\n{0}".format(traceback.format_exc()))

    def on_navigation_completed(self, sender, args):
        try:
            if not args.IsSuccess:
                self.status_text.Visibility = Visibility.Visible
                self.status_text.Text = "FFE Keynote Manager navigation failed.\nURI: {0}\nWeb error: {1}".format(
                    self.index_uri.AbsoluteUri,
                    safe_str(args.WebErrorStatus)
                )
                return
        except:
            pass

        self.status_text.Visibility = Visibility.Collapsed
        self.send_keynote_payload()

    def confirm_discard_changes(self):
        if not self.has_dirty_edits:
            return True

        return bool(forms.alert(
            "Close the manager and discard unsaved keynote edits?",
            title="Discard Unsaved Changes",
            ok=False,
            yes=True,
            no=True,
            warn_icon=True
        ))

    def on_closing(self, sender, args):
        if self.close_discard_confirmed:
            return

        if not self.confirm_discard_changes():
            try:
                args.Cancel = True
            except:
                pass
            return

        self.close_discard_confirmed = True

    def on_closed(self, sender, args):
        self.save_window_state()
        try:
            self.external_event.Dispose()
        except:
            pass
        try:
            self.browser.Dispose()
        except:
            pass
        try:
            WINDOW_REFS.remove(self)
        except:
            pass

    def execute_script(self, script_text):
        try:
            self.browser.ExecuteScriptAsync(script_text)
        except:
            self.status_text.Visibility = Visibility.Visible
            self.status_text.Text = "Could not send data to the Keynote Manager web app:\n{0}".format(
                traceback.format_exc()
            )

    def call_keynote_app(self, method_name, payload):
        self.execute_script(
            "window.ffeKeynotes && window.ffeKeynotes.{0}({1});".format(
                method_name,
                json_dumps(payload)
            )
        )

    def send_keynote_payload(self, force=False):
        if self.has_sent_payload and not force:
            return
        self.has_sent_payload = True
        self.call_keynote_app("loadData", self.keynote_payload)

    def send_status(self, status, message):
        self.call_keynote_app("setStatus", {
            "status": status or "idle",
            "message": message or "",
        })

    def send_save_result(self, result):
        self.call_keynote_app("handleSaveResult", result or {})

    def send_analytics_result(self, result):
        self.call_keynote_app("handleAnalyticsResult", result or {})

    def request_refresh_from_app(self):
        self.call_keynote_app("requestRefresh", {})

    def raise_external_event(self, action_name, failure_target="save"):
        try:
            self.external_event.Raise()
        except Exception as exc:
            self.event_handler.clear_pending()
            result = {
                "status": "error",
                "message": "Could not raise the Revit {0} event: {1}".format(action_name, exc),
            }
            if failure_target == "analytics":
                self.send_analytics_result(result)
            elif failure_target == "family":
                self.call_keynote_app("handleFamilySyncResult", result)
            elif failure_target == "storage":
                self.call_keynote_app("handleStorageResult", result)
            elif failure_target == "settings":
                self.call_keynote_app("handleSupabaseSettingsResult", result)
            elif failure_target == "repair":
                self.call_keynote_app("handleModelIssueRepairResult", result)
            elif failure_target == "status":
                self.send_status(result.get("status"), result.get("message"))
            else:
                self.send_save_result(result)

    def on_web_message_received(self, sender, args):
        raw_message = ""
        try:
            raw_message = args.TryGetWebMessageAsString()
        except:
            try:
                raw_message = args.WebMessageAsJson
            except:
                raw_message = ""

        if not raw_message:
            return

        try:
            message = json_loads(raw_message)
        except:
            return

        message_type = message.get("type")

        if message_type == "appReady":
            self.send_keynote_payload()
            return

        if message_type == "dirtyStateChanged":
            self.has_dirty_edits = bool(message.get("dirty"))
            return

        if message_type == "placementModeChanged":
            placement_mode = save_placement_mode_setting(message.get("placementMode"))
            try:
                preferences = self.keynote_payload.get("preferences") or {}
                preferences["placementMode"] = placement_mode
                self.keynote_payload["preferences"] = preferences
            except:
                pass
            return

        if message_type == "refreshData":
            self.event_handler.queue_refresh()
            self.send_status("warning", "Refreshing keynote file...")
            self.raise_external_event("refresh")
            return

        if message_type == "syncAnnotationFamily":
            self.event_handler.pending_action = "syncAnnotationFamily"
            self.event_handler.pending_payload = message.get("payload") or {}
            self.raise_external_event("update keynote family types", "family")
            return

        if message_type == "repairModelIssue":
            self.event_handler.pending_action = "repairModelIssue"
            self.event_handler.pending_payload = message.get("payload") or {}
            self.raise_external_event("repair keynote types", "repair")
            return

        if message_type == "setupStorage":
            self.event_handler.pending_action = "setupStorage"
            self.event_handler.pending_payload = message.get("payload") or {}
            self.raise_external_event("set up keynote storage", "storage")
            return

        if message_type == "reconnectFile":
            self.event_handler.pending_action = "reconnectFile"
            self.event_handler.pending_payload = None
            self.raise_external_event("reconnect keynote file", "storage")
            return

        if message_type == "changeLibraryAssociation":
            self.event_handler.pending_action = "changeLibraryAssociation"
            self.event_handler.pending_payload = message.get("payload") or {}
            self.raise_external_event("change library association", "storage")
            return

        if message_type == "configureSupabase":
            self.event_handler.pending_action = "configureSupabase"
            self.event_handler.pending_payload = message.get("payload") or {}
            self.raise_external_event("save Supabase settings", "settings")
            return

        if message_type == "saveKeynotes":
            self.event_handler.queue_save(message.get("payload") or {})
            self.send_status("warning", "Saving keynote file and reloading Revit...")
            self.raise_external_event("save")
            return

        if message_type == "collectAnalytics":
            self.event_handler.queue_collect_analytics()
            self.send_status("warning", "Collecting keynote analytics from the active Revit document...")
            self.raise_external_event("collect analytics", "analytics")
            return

        if message_type == "selectElement":
            select_payload = {
                "elementId": safe_str(message.get("elementId")).strip(),
            }
            self.event_handler.queue_select_element(select_payload)
            self.send_status(
                "warning",
                "Selecting Revit element {0}...".format(select_payload.get("elementId"))
            )
            self.raise_external_event("select element", "status")
            return

        if message_type == "placeUserKeynote":
            place_payload = message.get("payload") or {}
            key = safe_unicode(place_payload.get("key")).strip()
            self.event_handler.queue_place_user_keynote(place_payload)
            self.send_status(
                "warning",
                "Starting Revit User Keynote placement{0}...".format(
                    key and " for key '{0}'".format(key) or ""
                )
            )
            self.raise_external_event("place user keynote")
            return

        if message_type == "placeGenericAnnotation":
            place_payload = message.get("payload") or {}
            key = safe_unicode(place_payload.get("key")).strip()
            self.event_handler.queue_place_generic_annotation(place_payload)
            self.send_status(
                "warning",
                "Preparing Generic Annotation keynote placement{0}...".format(
                    key and " for key '{0}'".format(key) or ""
                )
            )
            self.raise_external_event("place generic annotation keynote")
            return

        if message_type == "closeWindow":
            self.close_discard_confirmed = True
            if message.get("discardConfirmed"):
                self.has_dirty_edits = False
            self.Close()


# ____________________________________________________________________ WINDOW LIFETIME
def focus_existing_window():
    for window in list(WINDOW_REFS):
        try:
            if window.IsVisible:
                window.Activate()
                window.request_refresh_from_app()
                return True
        except:
            try:
                WINDOW_REFS.remove(window)
            except:
                pass
    return False


# ____________________________________________________________________ MAIN
if not os.path.exists(PATH_INDEX):
    forms.alert(
        "The FFE Keynote Manager web app was not found:\n{0}".format(PATH_INDEX),
        title=APP_NAME,
        exitscript=True
    )

if not focus_existing_window():
    try:
        keynote_payload = build_project_keynote_payload(doc)
        WebView2, CoreWebView2CreationProperties = load_webview2_types()
    except Exception as startup_error:
        forms.alert(
            "Could not start the FFE Keynote Manager.\n\n{0}".format(startup_error),
            title=APP_NAME,
            exitscript=True
        )

    handler = KeynoteManagerEventHandler()
    external_event = ExternalEvent.Create(handler)
    window = KeynoteManagerWindow(
        WebView2,
        CoreWebView2CreationProperties,
        keynote_payload,
        handler,
        external_event
    )
    handler.window = window
    WINDOW_REFS.append(window)
    window.Show()
    log_action("FFE-Keynotes", "Success")
