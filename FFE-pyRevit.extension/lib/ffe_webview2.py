# -*- coding: utf-8 -*-
"""Purpose: select a compatible WebView2 WPF/Core pair for FFE commands.
Behaviors: reuse loaded controls, verify their CLR binding, and report failures.
Revit API: supports Revit 2025/2026 and the legacy .NET Framework host.
Design: resolve types from a specific WPF assembly so SDKs can coexist.
"""
import os

import clr
from System import Activator, AppDomain
from System.Reflection import Assembly, AssemblyName
from pyrevit import BIN_DIR, HOST_APP


def get_revit_install_dir():
    """Find the Revit install directory, including custom installations."""
    try:
        return os.path.dirname(HOST_APP.proc_path)
    except Exception:
        return os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"),
                            "Autodesk", "Revit {0}".format(HOST_APP.version))


def get_loaded_webview2_assemblies():
    """Inspect managed WebView2 assemblies without loading another SDK version."""
    return [assembly for assembly in AppDomain.CurrentDomain.GetAssemblies()
            if assembly.GetName().Name.startswith("Microsoft.Web.WebView2.")]


def get_assembly_location(assembly):
    """Return the DLL path when the CLR exposes one."""
    try:
        return assembly.Location or ""
    except Exception:
        return ""


def describe_webview2_assembly(assembly):
    """Include assembly identity and origin in diagnostics."""
    return "{0} | {1}".format(assembly.GetName().FullName,
                              get_assembly_location(assembly) or "[location unavailable]")


def format_webview2_error(error, details=None):
    """Preserve the original failure, assembly identities, and recovery guidance."""
    lines = list(details or [])
    try:
        loaded = get_loaded_webview2_assemblies()
        lines.extend("Loaded: " + describe_webview2_assembly(assembly) for assembly in loaded)
        if not loaded:
            lines.append("No managed WebView2 assemblies are loaded.")
    except Exception as inspection_error:
        lines.append("Could not inspect loaded assemblies: {0}".format(inspection_error))
    return ("{0}\n\nWebView2 assembly details:\n{1}\n\n"
            "Fully close and restart Revit after updating the extension or changing add-ins. "
            "A pyRevit reload cannot replace loaded DLLs. If the failure persists after "
            "restart, share these versions and paths to identify the conflicting or missing DLLs."
            ).format(error, "\n".join(lines))


def get_webview2_core_reference(wpf_assembly):
    """Read the WPF control's declared Core dependency."""
    references = [name.FullName for name in wpf_assembly.GetReferencedAssemblies()
                  if name.Name == "Microsoft.Web.WebView2.Core"]
    if len(references) != 1:
        raise Exception("The WebView2 WPF assembly must reference exactly one Core assembly.")
    return references[0]


def webview2_core_identity(wpf_name):
    """Infer the corresponding Core identity when inspecting WPF metadata on disk."""
    return "Microsoft.Web.WebView2.Core," + wpf_name.FullName.split(",", 1)[1]


def is_same_webview2_assembly_file(assembly, other):
    """Allow the same DLL loaded in multiple contexts."""
    if assembly == other:
        return True
    location = get_assembly_location(assembly)
    other_location = get_assembly_location(other)
    return bool(location and other_location and
                os.path.normcase(location) == os.path.normcase(other_location) and
                assembly.GetName().FullName == other.GetName().FullName)


def verify_webview2_binding(wpf, expected_wpf, expected_core, matching_cores):
    """Get both WPF types from one assembly and verify the Core it actually uses."""
    if wpf.GetName().FullName != expected_wpf:
        raise Exception("The CLR loaded a different WebView2 WPF assembly than selected.")
    if get_webview2_core_reference(wpf) != expected_core:
        raise Exception("The selected WebView2 WPF assembly references a different Core SDK.")

    webview_type = wpf.GetType("Microsoft.Web.WebView2.Wpf.WebView2", True)
    creation_type = wpf.GetType("Microsoft.Web.WebView2.Wpf.CoreWebView2CreationProperties", True)
    bound_core = webview_type.GetProperty("CoreWebView2").PropertyType.Assembly
    if not any(is_same_webview2_assembly_file(core, bound_core) for core in matching_cores):
        raise Exception("WebView2 WPF bound to an unexpected Core assembly: {0}".format(
            describe_webview2_assembly(bound_core)))
    return webview_type, creation_type, bound_core


def load_webview2_types():
    """Return constructors for one verified pair, preferring a loaded WPF control."""
    core_name = "Microsoft.Web.WebView2.Core"
    wpf_name = "Microsoft.Web.WebView2.Wpf"
    details = []
    try:
        loaded = get_loaded_webview2_assemblies()
        cores = [assembly for assembly in loaded if assembly.GetName().Name == core_name]
        wpfs = [assembly for assembly in loaded if assembly.GetName().Name == wpf_name]
        install_dirs = (BIN_DIR, get_revit_install_dir())
        pyrevit_dirs = (os.path.normcase(BIN_DIR), os.path.normcase(os.path.join(BIN_DIR, "isolated")))

        def is_outside_pyrevit(assembly):
            directory = os.path.dirname(get_assembly_location(assembly))
            return os.path.normcase(directory) not in pyrevit_dirs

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

        def find_dependency(owner, name, expected_core):
            # Resolve a missing counterpart from its partner's directory first.
            owner_dir = os.path.dirname(get_assembly_location(owner))
            checked = set()
            for directory in (owner_dir,) + install_dirs:
                if not directory or os.path.normcase(directory) in checked:
                    continue
                checked.add(os.path.normcase(directory))
                candidate = inspect_file(directory, name)
                if candidate:
                    identity = candidate[1]
                    core_identity = identity.FullName if name == core_name else webview2_core_identity(identity)
                    if core_identity == expected_core:
                        return candidate
            return None

        def load_core(path, expected_core):
            core = Assembly.LoadFrom(path)
            if core.GetName().FullName != expected_core:
                raise Exception("The CLR loaded a different WebView2 Core assembly than selected.")
            return core

        selection = None
        if wpfs:
            # Revit and pyRevit can each have a complete SDK in different load contexts.
            # Prefer pyRevit's loaded control when both are usable, and verify each context.
            for wpf in sorted(wpfs, key=is_outside_pyrevit):
                try:
                    expected_core = get_webview2_core_reference(wpf)
                    matching_cores = [core for core in cores if core.GetName().FullName == expected_core]
                    if not matching_cores:
                        if cores:
                            raise Exception("Loaded WebView2 WPF requires {0}, but no loaded Core matches.".format(
                                expected_core))
                        candidate = find_dependency(wpf, core_name, expected_core)
                        if candidate is None:
                            raise Exception("No compatible WebView2 Core DLL was found for {0}.".format(expected_core))
                        core = load_core(candidate[0], expected_core)
                        cores.append(core)
                        matching_cores = [core]
                    selection = verify_webview2_binding(wpf, wpf.GetName().FullName, expected_core, matching_cores)
                    break
                except Exception as error:
                    details.append("Could not use WPF: {0} | {1}".format(describe_webview2_assembly(wpf), error))
        elif cores:
            for core in sorted(cores, key=is_outside_pyrevit):
                expected_core = core.GetName().FullName
                candidate = find_dependency(core, wpf_name, expected_core)
                if candidate:
                    wpf = Assembly.LoadFrom(candidate[0])
                    matching_cores = [other for other in cores if other.GetName().FullName == expected_core]
                    selection = verify_webview2_binding(wpf, candidate[1].FullName, expected_core, matching_cores)
                    break
        else:
            # Inspect both files before loading either so a partial SDK can fall back safely.
            for directory in install_dirs:
                core_file = inspect_file(directory, core_name)
                wpf_file = inspect_file(directory, wpf_name)
                if core_file and wpf_file:
                    expected_core = core_file[1].FullName
                    if expected_core != webview2_core_identity(wpf_file[1]):
                        raise Exception("WebView2 Core and WPF SDK identities do not match.")
                    core = load_core(core_file[0], expected_core)
                    wpf = Assembly.LoadFrom(wpf_file[0])
                    selection = verify_webview2_binding(wpf, wpf_file[1].FullName, expected_core, [core])
                    break

        if selection is None:
            raise Exception("No compatible WebView2 Core/WPF pair could be used.")
        webview_type, creation_type, bound_core = selection
        native_dir = os.path.dirname(get_assembly_location(bound_core))
        if native_dir and native_dir not in os.environ.get("PATH", "").split(os.pathsep):
            os.environ["PATH"] = native_dir + os.pathsep + os.environ.get("PATH", "")
        if hasattr(clr, "GetPythonType"):
            return clr.GetPythonType(webview_type), clr.GetPythonType(creation_type)
        # pythonnet does not expose GetPythonType. Instantiate the verified types directly.
        return (lambda: Activator.CreateInstance(webview_type),
                lambda: Activator.CreateInstance(creation_type))
    except Exception as error:
        raise Exception(format_webview2_error(error, details))
