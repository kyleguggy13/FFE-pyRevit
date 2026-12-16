"""Exercise the shared WebView2 loader with fake CLR and file boundaries.

Verify selection before loading, dependency binding after loading, and diagnostics.
The live Revit 2024/2025/2026 checks are in keynote_annotation_acceptance.md.
"""
import ast
import ntpath
import pathlib
import types
import unittest


EXTENSION = pathlib.Path(__file__).resolve().parents[1] / 'FFE-pyRevit.extension'
LOADER = EXTENSION / 'lib/ffe_webview2.py'
SCRIPT = EXTENSION / 'FFE-pyRevit.tab/DesignTools.panel/Keynotes.pushbutton/script.py'
CORE = 'Microsoft.Web.WebView2.Core'
WPF = 'Microsoft.Web.WebView2.Wpf'
OLD = '1.0.1343.22'
NEW = '1.0.4129.50'
PYREVIT = r'C:\pyRevit\bin\netfx'
REVIT = r'C:\Autodesk\Revit 2024'
REVIT_2026 = r'C:\Program Files\Autodesk\Revit 2026'
REVIT_2026_SDK = '1.0.2478.35'


class Identity:
    def __init__(self, name, version, token='2a8ab48044d2601e'):
        self.Name = name
        self.FullName = '{}, Version={}, Culture=neutral, PublicKeyToken={}'.format(name, version, token)


class FakeAssembly:
    """Model file metadata separately from the Core actually bound by the CLR."""
    def __init__(self, name, version, directory, host, reference=None, token='2a8ab48044d2601e'):
        self.identity = Identity(name, version, token)
        self.Location = ntpath.join(directory, name + '.dll')
        self.reference = reference or Identity(CORE, version, token)
        self.host = host
        self.bound_core = None
        self.webview_python_type = type('WebView2', (), {})
        self.creation_python_type = type('CoreWebView2CreationProperties', (), {})

    def GetName(self):
        return self.identity

    def GetReferencedAssemblies(self):
        return [self.reference]

    def GetType(self, name, throw_on_error):
        if name.endswith('.WebView2'):
            def get_property(property_name):
                assert property_name == 'CoreWebView2'
                core = self.bound_core or next(a for a in self.host.loaded
                                               if a.GetName().FullName == self.reference.FullName)
                return types.SimpleNamespace(PropertyType=types.SimpleNamespace(Assembly=core))
            return types.SimpleNamespace(python_type=self.webview_python_type, GetProperty=get_property)
        assert name.endswith('.CoreWebView2CreationProperties')
        return types.SimpleNamespace(python_type=self.creation_python_type)


class LoaderHost:
    """Record disk inspections and loads so rejected pairs cannot pollute the process."""
    def __init__(self):
        self.files = {}
        self.loaded = []
        self.loads = []
        self.inspections = []
        self.redirects = {}

    def add_pair(self, directory, version):
        return (self.add(CORE, directory, version), self.add(WPF, directory, version))

    def add(self, name, directory, version, **kwargs):
        assembly = FakeAssembly(name, version, directory, self, **kwargs)
        self.files[assembly.Location] = assembly
        return assembly

    def inspect(self, path):
        self.inspections.append(path)
        return self.files[path].GetName()

    def load(self, path):
        self.loads.append(path)
        assembly = self.redirects.get(path, self.files[path])
        self.loaded.append(assembly)
        return assembly


class WebView2TestCase(unittest.TestCase):
    def setUp(self):
        self.host = LoaderHost()
        self.environ = {'PATH': r'C:\Windows'}
        tree = ast.parse(LOADER.read_text(encoding='utf-8'))
        definitions = [node for node in tree.body if isinstance(node, ast.FunctionDef)]
        self.api = {
            'os': types.SimpleNamespace(
                path=types.SimpleNamespace(dirname=ntpath.dirname, join=ntpath.join,
                                           normcase=ntpath.normcase,
                                           isfile=lambda path: path in self.host.files),
                environ=self.environ, pathsep=';'),
            'Assembly': types.SimpleNamespace(LoadFrom=self.host.load),
            'AssemblyName': types.SimpleNamespace(GetAssemblyName=self.host.inspect),
            'AppDomain': types.SimpleNamespace(CurrentDomain=types.SimpleNamespace(
                GetAssemblies=lambda: self.host.loaded)),
            'clr': types.SimpleNamespace(GetPythonType=lambda reflected: reflected.python_type),
            'BIN_DIR': PYREVIT,
        }
        exec(compile(ast.Module(body=definitions, type_ignores=[]), str(LOADER), 'exec'), self.api)
        self.api['get_revit_install_dir'] = lambda: REVIT

    def load(self):
        return self.api['load_webview2_types']()


class WebView2Tests(WebView2TestCase):
    def test_prefers_pyrevit_pair_and_preserves_constructor_interface(self):
        core, wpf = self.host.add_pair(PYREVIT, NEW)
        self.host.add_pair(REVIT, OLD)
        result = self.load()
        self.assertEqual((wpf.webview_python_type, wpf.creation_python_type), result)
        self.assertEqual([core.Location, wpf.Location], self.host.loads)
        self.assertEqual([core.Location, wpf.Location], self.host.inspections)
        self.assertTrue(self.environ['PATH'].startswith(PYREVIT + ';'))
        path = self.environ['PATH']
        self.assertEqual(result, self.load())
        self.assertEqual(path, self.environ['PATH'])
        self.assertEqual(2, len(self.host.loads))

    def test_reuses_loaded_pair_without_inspecting_or_loading_files(self):
        core, wpf = self.host.add_pair(REVIT, OLD)
        self.host.loaded.extend([core, wpf])
        self.host.add_pair(PYREVIT, NEW)
        self.assertEqual(wpf.webview_python_type, self.load()[0])
        self.assertEqual([], self.host.loads)
        self.assertEqual([], self.host.inspections)

    def test_reuses_revit_2026_pair_loaded_in_two_contexts_with_pyrevit_winforms(self):
        core, wpf = self.host.add_pair(REVIT_2026, REVIT_2026_SDK)
        other_core, other_wpf = self.host.add_pair(REVIT_2026, REVIT_2026_SDK)
        other_core.Location = other_core.Location.swapcase()
        winforms = self.host.add('Microsoft.Web.WebView2.WinForms', PYREVIT, NEW)
        wpf.bound_core = core
        other_wpf.bound_core = other_core
        self.host.loaded.extend([wpf, other_core, winforms, core, other_wpf])

        self.assertEqual((wpf.webview_python_type, wpf.creation_python_type), self.load())
        self.assertEqual([], self.host.loads)
        self.assertEqual([], self.host.inspections)
        self.assertTrue(self.environ['PATH'].startswith(REVIT_2026 + ';'))

    def test_revit_2026_and_pyrevit_wpf_pairs_can_coexist(self):
        revit_core, revit_wpf = self.host.add_pair(REVIT_2026, REVIT_2026_SDK)
        isolated_dir = ntpath.join(PYREVIT, 'isolated')
        pyrevit_core, pyrevit_wpf = self.host.add_pair(isolated_dir, NEW)
        self.host.loaded.extend([revit_wpf, revit_core, pyrevit_core, pyrevit_wpf])

        self.assertEqual((pyrevit_wpf.webview_python_type, pyrevit_wpf.creation_python_type), self.load())
        self.assertEqual([], self.host.loads)
        self.assertEqual([], self.host.inspections)
        self.assertTrue(self.environ['PATH'].startswith(isolated_dir + ';'))

    def test_uses_revit_pair_when_pyrevit_wpf_binds_to_a_different_sdk(self):
        revit_core, revit_wpf = self.host.add_pair(REVIT_2026, REVIT_2026_SDK)
        pyrevit_core, pyrevit_wpf = self.host.add_pair(PYREVIT, NEW)
        pyrevit_wpf.bound_core = revit_core
        self.host.loaded.extend([pyrevit_core, revit_wpf, pyrevit_wpf, revit_core])

        self.assertEqual((revit_wpf.webview_python_type, revit_wpf.creation_python_type), self.load())
        self.assertEqual([], self.host.loads)
        self.assertEqual([], self.host.inspections)
        self.assertTrue(self.environ['PATH'].startswith(REVIT_2026 + ';'))

    def test_uses_revit_pair_when_only_pyrevit_core_is_also_loaded(self):
        revit_core, revit_wpf = self.host.add_pair(REVIT_2026, REVIT_2026_SDK)
        pyrevit_core, _ = self.host.add_pair(PYREVIT, NEW)
        self.host.loaded.extend([pyrevit_core, revit_wpf, revit_core])

        self.assertEqual(revit_wpf.webview_python_type, self.load()[0])
        self.assertEqual([], self.host.loads)

    def test_tries_another_wpf_context_when_the_first_binds_to_an_incompatible_core(self):
        core, wpf = self.host.add_pair(REVIT, OLD)
        other_core, other_wpf = self.host.add_pair(REVIT, OLD)
        wpf.bound_core = self.host.add(CORE, PYREVIT, NEW)
        other_wpf.bound_core = other_core
        self.host.loaded.extend([core, wpf, other_core, other_wpf])

        self.assertEqual(other_wpf.webview_python_type, self.load()[0])
        self.assertEqual([], self.host.loads)

        other_wpf.bound_core = wpf.bound_core
        with self.assertRaisesRegex(Exception, 'bound to an unexpected Core'):
            self.load()
        self.assertEqual([], self.host.loads)

    def test_loaded_core_selects_matching_wpf_from_its_directory(self):
        core, wpf = self.host.add_pair(REVIT, OLD)
        self.host.loaded.append(core)
        self.host.add_pair(PYREVIT, NEW)
        self.assertEqual(wpf.webview_python_type, self.load()[0])
        self.assertEqual([wpf.Location], self.host.loads)

    def test_loaded_core_can_find_matching_wpf_in_another_directory(self):
        core = self.host.add(CORE, r'C:\OtherAddin', NEW)
        self.host.loaded.append(core)
        _, wpf = self.host.add_pair(PYREVIT, NEW)
        self.host.add_pair(REVIT, OLD)
        self.assertEqual(wpf.webview_python_type, self.load()[0])
        self.assertEqual([wpf.Location], self.host.loads)

    def test_loaded_wpf_selects_its_declared_core_dependency(self):
        core, wpf = self.host.add_pair(REVIT, OLD)
        self.host.loaded.append(wpf)
        self.host.add_pair(PYREVIT, NEW)
        self.assertEqual(wpf.webview_python_type, self.load()[0])
        self.assertEqual([core.Location], self.host.loads)

    def test_unavailable_pyrevit_pair_falls_back_to_revit_without_mixing(self):
        for partial in (False, True):
            with self.subTest(partial=partial):
                self.setUp()
                if partial:
                    self.host.add(CORE, PYREVIT, NEW)
                core, wpf = self.host.add_pair(REVIT, OLD)
                self.assertEqual(wpf.webview_python_type, self.load()[0])
                self.assertEqual([core.Location, wpf.Location], self.host.loads)

    def test_missing_files_report_paths_and_restart_guidance(self):
        with self.assertRaisesRegex(Exception, 'No compatible WebView2') as failure:
            self.load()
        self.assertIn(ntpath.join(PYREVIT, CORE + '.dll'), str(failure.exception))
        self.assertIn(ntpath.join(REVIT, WPF + '.dll'), str(failure.exception))
        self.assertIn('Fully close and restart Revit', str(failure.exception))
        self.assertEqual([], self.host.loads)

    def test_mismatched_installed_pair_is_rejected_before_loading(self):
        core = self.host.add(CORE, PYREVIT, OLD)
        wpf = self.host.add(WPF, PYREVIT, NEW)
        self.host.add_pair(REVIT, OLD)
        with self.assertRaisesRegex(Exception, 'SDK identities do not match') as failure:
            self.load()
        for value in (OLD, NEW, core.Location, wpf.Location):
            self.assertIn(value, str(failure.exception))
        self.assertEqual([], self.host.loads)

    def test_loaded_incompatible_pair_is_rejected_without_new_loads(self):
        core = self.host.add(CORE, REVIT, OLD)
        wpf = self.host.add(WPF, PYREVIT, NEW)
        self.host.loaded.extend([core, wpf])
        with self.assertRaisesRegex(Exception, 'Loaded WebView2 WPF requires') as failure:
            self.load()
        for value in (OLD, NEW, core.Location, wpf.Location):
            self.assertIn(value, str(failure.exception))
        self.assertEqual([], self.host.loads)

    def test_loaded_core_cannot_fall_back_to_an_incompatible_wpf(self):
        core = self.host.add(CORE, r'C:\OtherAddin', NEW)
        self.host.loaded.append(core)
        self.host.add_pair(REVIT, OLD)
        with self.assertRaisesRegex(Exception, 'No compatible WebView2'):
            self.load()
        self.assertEqual([], self.host.loads)

    def test_public_key_identity_must_match_before_loading(self):
        self.host.add(CORE, PYREVIT, NEW)
        self.host.add(WPF, PYREVIT, NEW, token='different')
        with self.assertRaisesRegex(Exception, 'SDK identities do not match'):
            self.load()
        self.assertEqual([], self.host.loads)

    def test_declared_reference_is_checked_after_loading(self):
        core, wpf = self.host.add_pair(PYREVIT, NEW)
        wpf.reference = Identity(CORE, OLD)
        with self.assertRaisesRegex(Exception, 'references a different Core SDK'):
            self.load()

    def test_actual_core_binding_is_checked_beyond_declared_reference(self):
        core, wpf = self.host.add_pair(PYREVIT, NEW)
        wrong_core = self.host.add(CORE, REVIT, OLD)
        wpf.bound_core = wrong_core
        with self.assertRaisesRegex(Exception, 'bound to an unexpected Core') as failure:
            self.load()
        self.assertIn(wrong_core.Location, str(failure.exception))

    def test_core_load_redirect_is_rejected_before_loading_wpf(self):
        core, _ = self.host.add_pair(PYREVIT, NEW)
        self.host.redirects[core.Location] = self.host.add(CORE, REVIT, OLD)
        with self.assertRaisesRegex(Exception, 'different WebView2 Core assembly than selected'):
            self.load()
        self.assertEqual([core.Location], self.host.loads)

    def test_wpf_load_redirect_is_rejected_even_if_it_references_selected_core(self):
        _, wpf = self.host.add_pair(PYREVIT, NEW)
        redirected = self.host.add(WPF, REVIT, OLD, reference=Identity(CORE, NEW))
        self.host.redirects[wpf.Location] = redirected
        with self.assertRaisesRegex(Exception, 'different WebView2 WPF assembly than selected'):
            self.load()

    def test_selects_matching_wpf_when_cores_from_two_sdks_are_loaded(self):
        revit_core, revit_wpf = self.host.add_pair(REVIT_2026, REVIT_2026_SDK)
        pyrevit_core = self.host.add(CORE, PYREVIT, NEW)
        self.host.loaded.extend([pyrevit_core, revit_core])

        self.assertEqual(revit_wpf.webview_python_type, self.load()[0])
        self.assertEqual([revit_wpf.Location], self.host.loads)

    def test_pythonnet_returns_callable_constructors_from_selected_types(self):
        _, wpf = self.host.add_pair(PYREVIT, NEW)
        self.api['clr'] = types.SimpleNamespace()
        self.api['Activator'] = types.SimpleNamespace(CreateInstance=lambda reflected: reflected.python_type())
        webview, creation = self.load()
        self.assertIsInstance(webview(), wpf.webview_python_type)
        self.assertIsInstance(creation(), wpf.creation_python_type)

    def test_async_failure_includes_versions_paths_and_original_exception(self):
        core, wpf = self.host.add_pair(PYREVIT, NEW)
        self.host.loaded.extend([core, wpf])
        tree = ast.parse(SCRIPT.read_text(encoding='utf-8'))
        window = next(node for node in tree.body if isinstance(node, ast.ClassDef)
                      and node.name == 'KeynoteManagerWindow')
        handler = next(node for node in window.body if isinstance(node, ast.FunctionDef)
                       and node.name == 'on_core_webview2_initialized')
        exec(compile(ast.Module(body=[handler], type_ignores=[]), str(SCRIPT), 'exec'), self.api)
        status = types.SimpleNamespace(Text='')
        args = types.SimpleNamespace(IsSuccess=False, InitializationException='Method not found: constructor')
        self.api['on_core_webview2_initialized'](types.SimpleNamespace(status_text=status), None, args)
        for value in ('Method not found: constructor', NEW, core.Location, wpf.Location,
                      'Fully close and restart Revit', 'pyRevit reload cannot replace loaded DLLs'):
            self.assertIn(value, status.Text)


if __name__ == '__main__':
    unittest.main()
