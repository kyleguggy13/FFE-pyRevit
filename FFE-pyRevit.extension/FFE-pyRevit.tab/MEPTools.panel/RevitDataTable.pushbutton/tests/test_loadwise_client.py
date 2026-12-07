import json
import os
import sys
import time
import unittest
import uuid

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'lib'))
from ffe_supabase import Client, RpcError, OPERATIONS, _request
from revit_spaces import SpacesPayload, SyncSpaces, SpacesSnapshot, PushSpaces


def session(expires_at=None, access_token='user-token', refresh_token='refresh-token'):
    return {'access_token': access_token, 'refresh_token': refresh_token,
            'expires_at': expires_at if expires_at is not None else int(time.time()) + 3600,
            'email': 'tester@ffeinc.us'}


class ClientTests(unittest.TestCase):
    def test_v3_envelope_and_attribution(self):
        calls = []
        def transport(url, headers, body):
            calls.append((url, headers, json.loads(body)))
            return 200, json.dumps({'ok': True})
        client = Client(actor_name='  Tester ', transport=transport, session=session())
        payload = {'projectId': str(uuid.uuid4()), 'name': 'Project'}
        client.create_project(payload)
        self.assertTrue(calls[0][0].endswith('/rest/v1/rpc/ffe_v3_create_project'))
        self.assertEqual(calls[0][1]['Authorization'], 'Bearer user-token')
        body = calls[0][2]['p_request']
        self.assertEqual(body['schemaVersion'], 3)
        self.assertEqual(body['actor'], {'name': 'Tester'})
        self.assertNotIn('actor', payload)
        self.assertEqual(len(OPERATIONS), 28)

    def test_push_preserves_unicode_parameter_names_units_and_values(self):
        bodies = []

        def transport(url, headers, body):
            bodies.append(body.encode('utf-8'))
            return 200, '{"ok":true}'

        name = 'Area (ft\u00b2)'
        request = {'spaces': [{'uniqueId': 'space', 'parameters': {name: {'v': 12.5, 's': '12.5 ft\u00b2'}}}],
                   'parameters': [{'name': name, 'unit': 'ft\u00b2'}]}
        Client(transport=transport, session=session()).push_revit_spaces(request)
        self.assertIn(b'ft\xc2\xb2', bodies[0])
        self.assertEqual(json.loads(bodies[0])['p_request'], dict(request, schemaVersion=3))

    def test_reads_without_actor_and_invalid_configuration(self):
        seen = []
        client = Client(session=session(), transport=lambda url, headers, body: (
            seen.append(json.loads(body)) or (200, '{"ok":true,"items":[]}')))
        self.assertEqual(client.list_projects()['items'], [])
        self.assertNotIn('actor', seen[0]['p_request'])
        with self.assertRaises(ValueError): client.call('commit_draft', {})
        with self.assertRaises(ValueError): Client(url='http://example.com')
        with self.assertRaises(ValueError): Client(publishable_key='sb_secret_bad')
        with self.assertRaises(ValueError): Client(actor_name='x' * 201)
        odd = Client(session=session(), transport=lambda url, headers, body: (200, '{"items":[]}'))
        with self.assertRaises(RpcError): odd.list_projects()

    def test_conflict_error_keeps_postgres_details(self):
        client = Client(session=session(), transport=lambda url, headers, body: (
            400, '{"message":"Room changed","code":"40001","details":"reload"}'))
        with self.assertRaises(RpcError) as error: client.save_room({'room': {}})
        self.assertEqual(error.exception.code, '40001')
        self.assertEqual(error.exception.status, 400)
        self.assertEqual(error.exception.details, 'reload')

    def test_first_sign_in_and_restored_session_use_the_company_token(self):
        calls = []
        saved = []

        def transport(url, headers, body):
            calls.append((url, headers, json.loads(body)))
            if '/auth/' in url:
                return 200, json.dumps(dict(session(), user={'email': 'tester@ffeinc.us'}))
            return 200, '{"ok":true}'

        client = Client(transport=transport, on_session=saved.append)
        with self.assertRaises(RpcError) as missing:
            client.push_revit_spaces({})
        self.assertEqual(missing.exception.code, 'SIGN_IN_REQUIRED')
        with self.assertRaises(ValueError):
            client.sign_in('tester@example.com', 'password')
        self.assertEqual(calls, [])

        client.sign_in(' Tester@FFEINC.US ', 'p\u00e4ssword')
        self.assertTrue(calls[0][0].endswith('/auth/v1/token?grant_type=password'))
        self.assertEqual(calls[0][2], {'email': 'tester@ffeinc.us', 'password': 'p\u00e4ssword'})
        self.assertEqual(saved, [session(expires_at=saved[0]['expires_at'])])
        Client(transport=transport, session=saved[0]).push_revit_spaces({})
        self.assertEqual(len(calls), 2)
        self.assertEqual(calls[1][1]['Authorization'], 'Bearer user-token')

    def test_expired_token_refreshes_before_push_and_saves_rotated_session(self):
        calls = []
        saved = []

        def transport(url, headers, body):
            calls.append((url, headers, json.loads(body)))
            if '/auth/' in url:
                return 200, json.dumps(session(access_token='new-token', refresh_token='new-refresh'))
            return 200, '{"ok":true}'

        client = Client(transport=transport, session=session(expires_at=0), on_session=saved.append)
        client.push_revit_spaces({'projectId': 'test-project'})
        self.assertTrue(calls[0][0].endswith('/auth/v1/token?grant_type=refresh_token'))
        self.assertEqual(calls[0][2], {'refresh_token': 'refresh-token'})
        self.assertEqual(calls[1][1]['Authorization'], 'Bearer new-token')
        self.assertEqual(saved[0]['refresh_token'], 'new-refresh')
        self.assertEqual(saved[0]['email'], 'tester@ffeinc.us')

    def test_rejected_token_refreshes_once_and_replays_the_same_push(self):
        calls = []

        def transport(url, headers, body):
            calls.append((url, headers, body))
            if '/auth/' in url:
                return 200, json.dumps(dict(session(access_token='rotated'), user={'email': 'tester@ffeinc.us'}))
            if headers['Authorization'] == 'Bearer user-token':
                return 401, '{"message":"JWT expired"}'
            return 200, '{"ok":true}'

        Client(transport=transport, session=session()).push_revit_spaces({'syncId': 'same-sync'})
        self.assertEqual(len(calls), 3)
        self.assertEqual(calls[0][::2], calls[2][::2])
        self.assertEqual(calls[2][1]['Authorization'], 'Bearer rotated')

    def test_revoked_refresh_clears_session_and_rate_limit_preserves_it(self):
        for status, auth_code, code, saved_sessions in (
                (400, 'refresh_token_not_found', 'SIGN_IN_REQUIRED', [None]),
                (429, 'over_request_rate_limit', 'over_request_rate_limit', [])):
            with self.subTest(status=status):
                calls = []
                saved = []

                def transport(url, headers, body):
                    calls.append(url)
                    return status, json.dumps({'error_code': auth_code})

                client = Client(transport=transport, session=session(expires_at=0), on_session=saved.append)
                with self.assertRaises(RpcError) as error:
                    client.push_revit_spaces({})
                self.assertEqual(error.exception.code, code)
                self.assertEqual(saved, saved_sessions)
                self.assertEqual(len(calls), 1)
                self.assertIn('grant_type=refresh_token', calls[0])

    def test_actual_cpython_http_transport_does_not_follow_redirects(self):
        from http.server import BaseHTTPRequestHandler, HTTPServer
        import threading
        requests = []
        class Handler(BaseHTTPRequestHandler):
            def log_message(self, *args): pass
            def do_POST(self):
                requests.append((self.path, self.headers.get('apikey'), self.headers.get('Authorization')))
                self.rfile.read(int(self.headers.get('Content-Length', '0')))
                self.send_response(302)
                self.send_header('Location', '/must-not-follow')
                self.end_headers()
                self.wfile.write(b'{"message":"redirect"}')
        server = HTTPServer(('127.0.0.1', 0), Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.daemon = True
        thread.start()
        try:
            status, body = _request('http://127.0.0.1:%d/rpc' % server.server_address[1], {'apikey': 'test-key'}, '{}')
            self.assertEqual(status, 302)
            self.assertEqual(json.loads(body)['message'], 'redirect')
            self.assertEqual(requests, [('/rpc', 'test-key', None)])
        finally:
            server.shutdown()
            server.server_close()
            thread.join()


class RevitSpacesTests(unittest.TestCase):
    def rows(self):
        return [{'id': '9007199254740993', 'uniqueId': 'space-unique', 'number': ' 002 ', 'name': 'Office',
                 'level': 'Level 2', 'areaValue': 120.000004, 'heightValue': 9.0, 'parameterValues': {'p1': 'x'}},
                {'uniqueId': 'space-2', 'number': '003', 'name': 'Unplaced', 'areaValue': None, 'heightValue': None}]

    def test_payload_sends_only_revit_owned_fields_with_string_ids(self):
        payload = SpacesPayload(self.rows(), 'office')
        self.assertEqual(payload['spaceTypeId'], 'office')
        first, second = payload['spaces']
        self.assertEqual(first, {'uniqueId': 'space-unique', 'elementId': '9007199254740993', 'number': '002',
                                 'name': 'Office', 'level': 'Level 2', 'area': 120.0, 'ceilingHeight': 9.0})
        self.assertNotIn('area', second)
        self.assertNotIn('ceilingHeight', second)

    def test_invalid_rows_are_rejected_before_any_request(self):
        for change in ({'uniqueId': ''}, {'id': 9007199254740993}, {'areaValue': -1}, {'areaValue': float('nan')},
                       {'areaValue': True}, {'number': 'x' * 51}):
            rows = self.rows()
            rows[0].update(change)
            with self.assertRaises(ValueError): SpacesPayload(rows)
        with self.assertRaises(ValueError): SpacesPayload([self.rows()[0], self.rows()[0]])

    def test_sync_sends_the_project(self):
        sent = []
        class Fake(object):
            def sync_revit_spaces(self, request):
                sent.append(request)
                return {'ok': True}
        project_id = str(uuid.uuid4())
        SyncSpaces(Fake(), project_id, self.rows())
        self.assertEqual(sent[0]['projectId'], project_id)
        self.assertNotIn('spaceTypeId', sent[0])


class PushSpacesTests(unittest.TestCase):
    def rows(self, count=3):
        return [{'uniqueId': 'uid-{0}'.format(i), 'id': str(1939673 + i), 'number': str(115 + i), 'name': 'ADL',
                 'level': 'Level 1', 'parameters': {
                     'Specified Supply Airflow': {'v': 2697.5308641975303, 's': '2698 CFM'},
                     'FFE_Space_Air Handling Unit_Mark': {'v': '34-AHU-1', 's': '34-AHU-1'},
                     'Occupiable': {'v': True}, 'Comments': {'v': None}}} for i in range(count)]

    def test_snapshot_keeps_every_parameter_and_rounds_floats(self):
        space = SpacesSnapshot(self.rows(1))[0]
        self.assertEqual(space['elementId'], '1939673')
        self.assertEqual(space['parameters']['Specified Supply Airflow'], {'v': 2697.530864, 's': '2698 CFM'})
        self.assertEqual(space['parameters']['Occupiable'], {'v': True})
        self.assertEqual(space['parameters']['Comments'], {'v': None})

    def test_invalid_snapshots_are_rejected_before_any_request(self):
        for change in ({'parameters': {'Area': 180.5}}, {'parameters': {'Area': {'v': float('nan')}}},
                       {'parameters': {'Area': {'v': [1]}}}, {'parameters': {'Area': {'v': 1, 'unit': 'SF'}}},
                       {'parameters': {'': {'v': 1}}}, {'parameters': ['Area']}, {'id': 1939673}, {'uniqueId': None}):
            rows = self.rows(1)
            rows[0].update(change)
            with self.assertRaises(ValueError): SpacesSnapshot(rows)
        with self.assertRaises(ValueError): SpacesSnapshot(self.rows(1) + self.rows(1))

    def test_push_sends_chunks_with_one_sync_id_and_only_the_last_is_final(self):
        sent = []
        class Fake(object):
            def push_revit_spaces(self, request):
                sent.append(request)
                return {'ok': True, 'created': len(request['spaces']), 'updated': 0, 'unchanged': 0,
                        'newlyMissing': ['old'] if request['final'] else [], 'sync': {'syncId': request['syncId']}}
        project_id = str(uuid.uuid4())
        catalog = [{'name': 'Specified Supply Airflow', 'storageType': 'Double', 'unit': 'CFM', 'group': 'Mechanical - Flow'}]
        result = PushSpaces(Fake(), project_id, self.rows(5), catalog, chunk_size=2)
        self.assertEqual([len(r['spaces']) for r in sent], [2, 2, 1])
        self.assertEqual([r['final'] for r in sent], [False, False, True])
        self.assertEqual(len(set(r['syncId'] for r in sent)), 1)
        self.assertEqual(sent[0]['parameters'][0], {'name': 'Specified Supply Airflow', 'storageType': 'Double', 'unit': 'CFM',
                                                    'group': 'Mechanical - Flow', 'isShared': False, 'isType': False})
        self.assertNotIn('parameters', sent[1])
        self.assertEqual(sent[0]['projectId'], project_id)
        self.assertEqual((result['created'], result['newlyMissing'], result['chunks']), (5, ['old'], 3))

    def test_empty_or_oversized_pushes_are_refused(self):
        class Fake(object):
            def push_revit_spaces(self, request): raise AssertionError('no request expected')
        with self.assertRaises(ValueError): PushSpaces(Fake(), 'p', [])
        with self.assertRaises(ValueError): PushSpaces(Fake(), 'p', self.rows(1), chunk_size=1001)
        with self.assertRaises(ValueError): PushSpaces(Fake(), 'p', self.rows(1), [{'name': 'A'}, {'name': 'A'}])


if __name__ == '__main__':
    unittest.main()
