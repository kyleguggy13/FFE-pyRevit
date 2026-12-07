# -*- coding: utf-8 -*-
"""Purpose: verify Loadwise v3 sync, field ownership and project storage offline.
Behaviors: no preview writes, exact IDs, repeatable sync and transaction rollback.
Revit API: 2025/2026 storage uses the saved-table fixtures.
Design: real command helpers run with injected transports and storage boundaries.
"""
import importlib.util
import json
import pathlib
import sys
import unittest
import uuid
from unittest import mock

import test_saved_tables as fixtures
from test_loadwise_client import session

LIBRARY = pathlib.Path(__file__).resolve().parents[1] / 'lib'
sys.path.insert(0, str(LIBRARY))
sys.modules.setdefault('saved_tables', fixtures.saved)


def load(name):
    spec = importlib.util.spec_from_file_location(name, LIBRARY / (name + '.py'))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


cloud = load('cloud_publish')
rpc = load('ffe_supabase')
PROJECT = '00000000-0000-4000-8000-000000000002'
HEAD = '00000000-0000-4000-8000-000000000004'
SPACE = 'space-unique'
MODEL = {'modelId': '00000000-0000-4000-8000-000000000010', 'modelName': 'Clinic_MEP', 'source': 'central'}
OTHER_MODEL = {'modelId': '00000000-0000-4000-8000-000000000011', 'modelName': 'Clinic_MEP copy',
               'connectedAt': '2026-11-30T15:04:05Z', 'connectedBy': 'Another user'}


def snapshot():
    return {'documentKey': 'temporary-bridge', 'documentTitle': 'Mechanical',
            'rows': [{'id': '9007199254740993', 'uniqueId': SPACE, 'number': '002', 'name': 'Office',
                      'level': 'Level 2', 'areaValue': 120.000004, 'heightValue': 9.0,
                      'parameters': {'Hidden': {'v': 12.5, 's': '12.5 CFM'}, 'Unset': {'v': None}}, 'parameterValues': {'p1': 12.5}, 'lpd': 99, 'occupants': 100}],
            'selectedParameterIds': ['1'], 'skippedCount': 0, 'issues': [], 'savedTables': ['local']}


class PublishTests(unittest.TestCase):
    def test_catalog_uses_v3_without_registry_or_pagination_and_honors_binding(self):
        client = mock.Mock()
        client.list_projects.return_value = {'ok': True, 'items': [{'projectId': PROJECT, 'name': 'Mechanical'}]}
        self.assertEqual({'projects': [{'id': PROJECT, 'name': 'Mechanical'}], 'projectId': PROJECT},
                         cloud.LoadCatalog(client, PROJECT, PROJECT))
        client.list_projects.assert_called_once_with()
        self.assertEqual([mock.call.list_projects()], client.mock_calls)
        with self.assertRaises(ValueError): cloud.LoadCatalog(client, PROJECT, HEAD)
        with self.assertRaises(ValueError): cloud.LoadCatalog(client, HEAD)

    def test_cloud_catalog_rechecks_forma_and_never_offers_a_foreign_manual_project(self):
        client = mock.Mock()
        client.list_projects.return_value = {'items': [{'projectId': PROJECT, 'name': 'Mechanical'}]}
        context = {'available': True, 'formaProjectId': HEAD}
        client.find_forma_project.return_value = {'project': {'projectId': PROJECT}}
        self.assertEqual(PROJECT, cloud.LoadCatalog(client, formaContext=context)['projectId'])
        client.find_forma_project.assert_called_with({'formaProjectId': HEAD})
        with self.assertRaises(ValueError): cloud.LoadCatalog(client, HEAD, formaContext=context)
        with self.assertRaises(ValueError): cloud.LoadCatalog(client, preferredProjectId=HEAD, formaContext=context)
        client.find_forma_project.return_value = {'project': None}
        with self.assertRaisesRegex(ValueError, 'Start this Autodesk Forma project'):
            cloud.LoadCatalog(client, formaContext=context)
        with self.assertRaises(ValueError): cloud.LoadCatalog(client, formaContext={'available': False})
        client.find_forma_project.side_effect = OSError('Offline')
        with self.assertRaises(OSError): cloud.LoadCatalog(client, formaContext=context)
        client.ensure_forma_project.assert_not_called()

    def test_preview_keeps_all_parameters_and_preserves_ids_and_warnings(self):
        data = snapshot()
        data['rows'].append({'uniqueId': 'unplaced', 'areaValue': 0, 'heightValue': None})
        data.update(skippedCount=1, issues=['Skipped unreadable Space'])
        review = cloud.PrepareSync(data, PROJECT)
        self.assertEqual(1, review['skippedCount'])
        self.assertEqual(['Skipped unreadable Space'], review['warnings'])
        self.assertEqual({'uniqueId': SPACE, 'elementId': '9007199254740993', 'number': '002',
                          'name': 'Office', 'level': 'Level 2', 'parameters': data['rows'][0]['parameters']},
                         review['request']['spaces'][0])
        self.assertEqual({'uniqueId': 'unplaced', 'number': '', 'name': '', 'level': '', 'parameters': {}},
                         review['request']['spaces'][1])
        self.assertEqual(PROJECT, review['request']['projectId'])
        uuid.UUID(review['reviewId'])
        self.assertEqual(12.5, data['rows'][0]['parameterValues']['p1'])

    def test_group_selection_filters_on_host_and_deduplicates_overlapping_members(self):
        data = snapshot()
        data['rows'] += [dict(data['rows'][0], uniqueId='other', areaValue=float('inf')),
                         dict(data['rows'][0], uniqueId='second', number='003')]
        data['spaceGroups'] = [
            {'id': PROJECT, 'name': 'West', 'members': [SPACE, 'gone']},
            {'id': HEAD, 'name': 'Offices', 'members': [SPACE, 'second']}]
        review = cloud.PrepareSync(data, PROJECT, [PROJECT, HEAD, PROJECT])
        self.assertEqual([SPACE, 'second'], [space['uniqueId'] for space in review['request']['spaces']])
        self.assertEqual({'projectId', 'spaces'}, set(review['request']))
        self.assertFalse(review['scope']['allSpaces'])
        self.assertEqual(1, review['scope']['excludedCount'])
        self.assertEqual(1, review['scope']['unavailableCount'])
        self.assertEqual(2, len(review['scope']['groups']))
        self.assertIn('1 group member', review['warnings'][0])
        # Membership is frozen along with the payload, including across retries.
        data['spaceGroups'][0]['members'] = ['other']
        client = mock.Mock()
        client.push_revit_spaces.return_value = {'created': 2, 'updated': 0, 'unchanged': 0, 'newlyMissing': []}
        cloud.SyncReview(client, review)
        cloud.SyncReview(client, review)
        self.assertEqual(1, client.push_revit_spaces.call_count)
        self.assertEqual([SPACE, 'second'], [space['uniqueId'] for space in client.push_revit_spaces.call_args.args[0]['spaces']])

    def test_empty_unknown_ambiguous_and_unavailable_group_scopes_never_sync_all(self):
        data = snapshot()
        data['spaceGroups'] = [{'id': HEAD, 'name': 'Deleted Spaces', 'members': ['gone']}]
        for ids in ([], [PROJECT], [HEAD]):
            with self.subTest(ids=ids), self.assertRaises(ValueError): cloud.PrepareSync(data, PROJECT, ids)
        data['spaceGroups'] *= 2
        with self.assertRaises(ValueError): cloud.PrepareSync(data, PROJECT, [HEAD])
        self.assertTrue(cloud.PrepareSync(snapshot(), PROJECT)['scope']['allSpaces'])

    def test_invalid_parameter_values_and_duplicate_ids_fail_before_network(self):
        for change in ({'parameters': {'Bad': {'v': float('inf')}}}, {'parameters': {'Bad': {'v': []}}},
                       {'id': 9007199254740993}, {'uniqueId': ''}):
            data = snapshot(); data['rows'][0].update(change)
            with self.subTest(change=change), self.assertRaises(ValueError): cloud.PrepareSync(data, PROJECT)
        data = snapshot(); data['rows'] *= 2
        with self.assertRaises(ValueError): cloud.PrepareSync(data, PROJECT)

    def test_chunk_retry_resumes_the_frozen_batch_and_partial_scope_never_finalizes(self):
        data = snapshot()
        data['rows'] = [dict(data['rows'][0], uniqueId=str(i)) for i in range(401)]
        review = cloud.PrepareSync(data, PROJECT)
        self.assertEqual([200, 200, 1], [len(chunk['spaces']) for chunk in review['chunks']])
        self.assertEqual([False, False, True], [chunk['final'] for chunk in review['chunks']])
        calls = []
        def transport(url, headers, payload):
            request = json.loads(payload)['p_request']
            calls.append((url, headers, request))
            if len(calls) == 2: raise OSError('Connection closed')
            return 200, json.dumps({'ok': True, 'created': len(request['spaces']), 'updated': 0,
                                    'unchanged': 0, 'newlyMissing': [HEAD] if request['final'] else []})
        client = rpc.Client(transport=transport, session=session())
        with self.assertRaises(rpc.RpcError) as raised: cloud.SyncReview(client, review)
        self.assertEqual("NETWORK_ERROR", raised.exception.code)
        result = cloud.SyncReview(client, review)
        self.assertEqual(calls[1], calls[2])
        self.assertEqual(401, result['created'])
        self.assertEqual(802, result['parameterCount'])
        self.assertEqual([HEAD], result['newlyMissing'])
        self.assertTrue(calls[0][0].endswith('/rest/v1/rpc/ffe_v3_push_revit_spaces'))
        self.assertTrue(all(headers == {'apikey': rpc.PUBLISHABLE_KEY, 'Authorization': 'Bearer user-token'}
                            for _, headers, _ in calls))
        self.assertNotIn('actor', calls[0][2])
        data['spaceGroups'] = [{'id': HEAD, 'name': 'Subset', 'members': ['0']}]
        self.assertFalse(cloud.PrepareSync(data, PROJECT, [HEAD])['chunks'][0]['final'])
        data['skippedCount'] = 1
        self.assertFalse(cloud.PrepareSync(data, PROJECT)['chunks'][-1]['final'])


    def test_outlines_are_sent_when_read_and_chunks_stay_small(self):
        data = snapshot()
        data['rows'] = [dict(data['rows'][0], uniqueId=str(i)) for i in range(14)]
        square = {'loops': [[[0, 0], [10, 0], [10, 10], [0, 10]]]}
        big = {'loops': [[[i, i % 2] for i in range(2000)], [[i, i % 2] for i in range(2000)], [[i, 1 + i % 2] for i in range(1000)]]}
        outlines = dict({'0': square, '1': None}, **{str(i): big for i in range(2, 13)})
        review = cloud.PrepareSync(data, PROJECT, parameterData={
            'spaces': {row['uniqueId']: {} for row in data['rows']}, 'catalog': [], 'issues': [],
            'skippedCount': 0, 'unavailableCount': 0, 'outlines': outlines})
        spaces = review['request']['spaces']
        self.assertEqual(square, spaces[0]['outline'])
        self.assertIsNone(spaces[1]['outline'], 'a Space that is not enclosed clears its outline')
        self.assertNotIn('outline', spaces[13], 'an unread boundary keeps the outline Loadwise has')
        # 50,000 outline points at most per request: eleven 5,000-point Spaces do not fit in one.
        self.assertEqual([11, 3], [len(chunk['spaces']) for chunk in review['chunks']])
        self.assertEqual([False, True], [chunk['final'] for chunk in review['chunks']])
        bad = dict(outlines, **{'0': {'loops': [[[0, 0], [1, float('nan')], [1, 1]]]}})
        with self.assertRaises(ValueError):
            cloud.PrepareSync(data, PROJECT, parameterData={'spaces': {row['uniqueId']: {} for row in data['rows']},
                              'catalog': [], 'issues': [], 'skippedCount': 0, 'unavailableCount': 0, 'outlines': bad})


def document(path='', central=None, cloud=None, title='Clinic_MEP_jsmith'):
    """A Revit document reduced to what ReadModelIdentity reads."""
    def cloudPath():
        if isinstance(cloud, Exception):
            raise cloud
        return cloud
    return mock.Mock(Title=title, PathName=path, IsModelInCloud=cloud is not None, IsWorkshared=central is not None,
                     GetWorksharingCentralModelPath=lambda: central, GetCloudModelPath=cloudPath)


DB = mock.Mock(ModelPathUtils=mock.Mock(ConvertModelPathToUserVisiblePath=lambda path: path))


class ModelIdentityTests(unittest.TestCase):
    def test_model_id_follows_where_the_model_lives(self):
        central = cloud.ReadModelIdentity(document('C:\\Users\\js\\Clinic_MEP_jsmith.rvt',
                                                   central='\\\\server\\Jobs\\2601\\Clinic_MEP.rvt'), DB)
        self.assertEqual(('central', 'Clinic_MEP'), (central['source'], central['modelName']))
        otherUser = cloud.ReadModelIdentity(document('D:\\Local\\Clinic_MEP_kg.rvt',
                                                     central='//SERVER/jobs/2601/clinic_mep.RVT'), DB)
        self.assertEqual(central['modelId'], otherUser['modelId'], "every user's local copy is the same model")
        copy = cloud.ReadModelIdentity(document('\\\\server\\Jobs\\2655\\Clinic_MEP.rvt'), DB)
        self.assertEqual('file', copy['source'])
        self.assertNotEqual(central['modelId'], copy['modelId'], 'a copy saved for another job is a different model')
        self.assertEqual(5, uuid.UUID(copy['modelId']).version)
        self.assertEqual(copy['modelId'], cloud.ModelIdFromPath(' \\\\Server\\jobs\\2655\\clinic_mep.rvt '))
        accented = cloud.ReadModelIdentity(document('C:\\Projets\\Clinique_\u00e9t\u00e9.rvt'), DB)
        self.assertEqual('Clinique_\u00e9t\u00e9', accented['modelName'])
        self.assertIsNone(cloud.ReadModelIdentity(document(''), DB), 'an unsaved model has no ID yet')

    def test_cloud_models_use_the_cloud_model_guid(self):
        guid = '6e1f3c2a-0d4b-4a7e-9c55-21a0f4b8d901'
        model = cloud.ReadModelIdentity(document('Autodesk Docs://Clinic/Clinic_MEP.rvt',
                                                 cloud=mock.Mock(GetModelGUID=lambda: guid), title='Clinic_MEP'), DB)
        self.assertEqual({'modelId': guid, 'modelName': 'Clinic_MEP', 'source': 'cloud'}, model)
        with self.assertRaisesRegex(ValueError, 'cloud model'):
            cloud.ReadModelIdentity(document(cloud=RuntimeError('offline')), DB)

    def test_every_chunk_carries_the_model_and_replace_is_sent_once(self):
        data = snapshot()
        data['rows'] = [dict(data['rows'][0], uniqueId=str(i)) for i in range(401)]
        review = cloud.PrepareSync(data, PROJECT, model=MODEL)
        self.assertEqual([MODEL['modelId']] * 3, [chunk['modelId'] for chunk in review['chunks']])
        self.assertEqual(['Clinic_MEP'] * 3, [chunk['modelName'] for chunk in review['chunks']])
        self.assertNotIn('modelId', cloud.PrepareSync(snapshot(), PROJECT)['chunks'][0])
        client = mock.Mock()
        client.push_revit_spaces.side_effect = [OSError('Connection closed'), {'created': 200, 'updated': 0, 'unchanged': 0},
                                                {'created': 200, 'updated': 0, 'unchanged': 0},
                                                {'created': 1, 'updated': 0, 'unchanged': 0, 'newlyMissing': []}]
        review['replaceModel'] = True
        with self.assertRaises(OSError):
            cloud.SyncReview(client, review)
        cloud.SyncReview(client, review)
        sent = [call.args[0] for call in client.push_revit_spaces.call_args_list]
        self.assertEqual([True, True, None, None], [chunk.get('replaceModel') for chunk in sent],
                         'a retried first chunk still replaces; later chunks come from the connected model')
        self.assertNotIn('replaceModel', review['chunks'][0], 'the frozen chunks are never changed')

    def test_model_errors_from_loadwise_become_clear_messages(self):
        review = cloud.PrepareSync(snapshot(), PROJECT, model=MODEL)
        for code, text in (('MODEL_MISMATCH', 'Another Revit model'), ('MODEL_ID_REQUIRED', 'Save the model')):
            client = mock.Mock()
            client.push_revit_spaces.side_effect = rpc.RpcError(code, '22023', 400)
            with self.subTest(code=code), self.assertRaisesRegex(ValueError, text):
                cloud.SyncReview(client, review)
        client.push_revit_spaces.side_effect = rpc.RpcError('INVALID_OUTLINE', '22023', 400)
        with self.assertRaises(rpc.RpcError):
            cloud.SyncReview(client, review)

    def test_preview_reports_the_connected_model_before_anything_is_sent(self):
        review = cloud.PrepareSync(snapshot(), PROJECT, model=MODEL)
        client = mock.Mock()
        client.get_revit_model.return_value = {'ok': True, 'model': OTHER_MODEL, 'sync': {'spaceCount': 40}}
        cloud.CheckConnectedModel(client, review)
        summary = cloud.PreviewSummary(review)
        self.assertEqual((True, OTHER_MODEL, 0, MODEL), (summary['modelConflict'], summary['connectedModel'],
                                                         summary['unrecordedSpaceCount'], summary['model']))
        client.get_revit_model.return_value = {'ok': True, 'model': dict(OTHER_MODEL, modelId=MODEL['modelId']), 'sync': None}
        self.assertFalse(cloud.CheckConnectedModel(client, review)['modelConflict'])
        client.get_revit_model.return_value = {'ok': True, 'model': None, 'sync': {'spaceCount': 40}}
        cloud.CheckConnectedModel(client, review)
        self.assertEqual((False, 40), (review['modelConflict'], review['unrecordedSpaceCount']))
        client.get_revit_model.return_value = {'ok': True, 'model': None, 'sync': None}
        self.assertEqual(0, cloud.CheckConnectedModel(client, review)['unrecordedSpaceCount'])
        client.push_revit_spaces.assert_not_called()
        # A Loadwise database without the migration: sync as before, the server ignores the model fields.
        client.get_revit_model.side_effect = rpc.RpcError('Could not find the function', 'PGRST202', 404)
        self.assertFalse(cloud.CheckConnectedModel(client, cloud.PrepareSync(snapshot(), PROJECT, model=MODEL))['modelConflict'])
        client.get_revit_model.side_effect = rpc.RpcError('Down', 'NETWORK_ERROR')
        with self.assertRaises(rpc.RpcError):
            cloud.CheckConnectedModel(client, review)

    def test_release_asks_loadwise_only_with_a_model_id(self):
        client = mock.Mock()
        client.disconnect_revit_model.return_value = {'ok': True, 'disconnected': False, 'model': OTHER_MODEL}
        self.assertEqual({'projectId': PROJECT, 'released': False}, cloud.ReleaseModel(client, PROJECT, MODEL))
        client.disconnect_revit_model.assert_called_once_with({'projectId': PROJECT, 'modelId': MODEL['modelId']})
        client.reset_mock()
        self.assertEqual({'projectId': PROJECT, 'released': False}, cloud.ReleaseModel(client, PROJECT, None))
        client.disconnect_revit_model.assert_not_called()


class IdentityTests(unittest.TestCase):
    def setUp(self):
        self.host = fixtures.StoreHost()
        info = fixtures.DataStorage(42)
        self.host.elements.append(info)
        self.host.document.ProjectInformation = info
        self.store = cloud.CloudProjectStore(self.host.document, self.host.db, self.host.sdk)

    def test_read_creates_nothing_and_ensure_writes_only_once(self):
        self.assertIsNone(self.store.Read())
        self.assertEqual({}, self.host.schemas)
        self.assertEqual([], self.host.transactions)
        self.assertTrue(self.store.Ensure(PROJECT))
        self.assertEqual(PROJECT, self.store.Read())
        self.assertFalse(self.store.Ensure(PROJECT))
        self.assertEqual(1, len(self.host.transactions))
        self.assertTrue(self.host.transactions[0].disposed)

    def test_readonly_unlinked_model_and_other_owner_cannot_create_identity(self):
        self.host.document.IsReadOnly = True
        with self.assertRaises(ValueError):
            self.store.Ensure(PROJECT)
        self.host.document.IsReadOnly = False
        self.host.document.IsWorkshared = True
        self.host.allowCheckout = False
        with self.assertRaises(ValueError):
            self.store.Ensure(PROJECT)
        self.assertEqual([], self.host.transactions)

    def test_commit_failure_rolls_back_identity_and_disposes_transaction(self):
        self.host.commitFails = True
        with self.assertRaises(ValueError):
            self.store.Ensure(PROJECT)
        self.assertIsNone(self.store.Read())
        self.assertTrue(self.host.transactions[0].rolledBack)
        self.assertTrue(self.host.transactions[0].disposed)

    def test_linked_readonly_model_reuses_identity_but_never_rebinds(self):
        self.store.Ensure(PROJECT)
        self.host.document.IsReadOnly = True
        self.assertFalse(self.store.Ensure(PROJECT))
        with self.assertRaises(ValueError):
            self.store.Ensure(str(uuid.uuid4()))
        self.assertEqual(PROJECT, self.store.Read())

    def test_clear_removes_the_connection_so_another_project_can_be_chosen(self):
        self.assertFalse(self.store.Clear())
        self.assertEqual([], self.host.transactions, 'nothing to clear writes nothing')
        self.store.Ensure(PROJECT)
        self.assertTrue(self.store.Clear())
        self.assertIsNone(self.store.Read())
        self.assertEqual('Disconnect HVAC Data from Loadwise project', self.host.transactions[-1].name)
        self.assertTrue(self.host.transactions[-1].disposed)
        self.assertTrue(self.store.Ensure(HEAD))
        self.assertEqual(HEAD, self.store.Read())

    def test_clear_never_writes_a_readonly_or_unowned_model_and_rolls_back_failures(self):
        self.store.Ensure(PROJECT)
        count = len(self.host.transactions)
        self.host.document.IsReadOnly = True
        with self.assertRaises(ValueError):
            self.store.Clear()
        self.host.document.IsReadOnly = False
        self.host.document.IsWorkshared = True
        self.host.allowCheckout = False
        with self.assertRaises(ValueError):
            self.store.Clear()
        self.assertEqual(count, len(self.host.transactions))
        self.host.allowCheckout = True
        self.host.commitFails = True
        with self.assertRaises(ValueError):
            self.store.Clear()
        self.assertTrue(self.host.transactions[-1].rolledBack)
        self.assertEqual(PROJECT, self.store.Read())


if __name__ == '__main__':
    unittest.main()
