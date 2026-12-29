"""Testy lokalne eksportu; odpowiedzi Tufina są zastąpione przykładowym XML.

Przed uruchomieniem zmień API_SecureAPP.txt na API_SecureAPP.py,
uruchom python -m unittest discover -s tests -v i przywróć rozszerzenie .txt.
"""
import importlib.util
from io import BytesIO
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch, mock_open
import xml.etree.ElementTree as ET

import openpyxl
import requests


SOURCE = Path(__file__).resolve().parents[1] / "API_SecureAPP.py"
spec = importlib.util.spec_from_file_location("secureapp", SOURCE)
app = importlib.util.module_from_spec(spec)
spec.loader.exec_module(app)


def workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, headers in {
        "servers": ["id", "name", "details", "comment", "member id", "application name"],
        "services": ["id", "name", "details", "comment", "member id"],
        "connections": ["id", "name", "comment", "application name", "sourceIDs", "service IDs", "destination IDs"],
    }.items():
        wb.create_sheet(name).append(headers)
    return wb


def host(address="10.0.0.1", name="host"):
    return ET.fromstring(f"<network_object><type>host</type><name>{name}</name><ip>{address}</ip></network_object>")


def service(port=443, name="https"):
    return ET.fromstring(f"<service><type>tcp_service</type><name>{name}</name><min>{port}</min><max>{port}</max></service>")


def group(tag, name, *members):
    refs = ''.join(f"<member><id>{member}</id></member>" for member in members)
    return ET.fromstring(f"<{tag}><type>group</type><name>{name}</name>{refs}</{tag}>")


def json_reply(data, status=200):
    reply = Mock(status_code=status)
    reply.json.return_value = data
    if status >= 400:
        reply.raise_for_status.side_effect = requests.HTTPError(f'HTTP {status}')
    return reply


def gql_rule(rule_id='g1', name='connection', number='1', title='section Line_123 title'):
    return {'id': rule_id, 'name': name, 'idOnDevice': number, 'sectionTitle': title,
            'device': {'id': 'opaque-device-id', 'name': 'firewall'},
            'policy': {'name': 'sf-d-fw-prod-app_policy'}}


def rest_rule(name='connection', number='1'):
    rule = ET.Element('rule')
    ET.SubElement(rule, 'name').text = name
    if number is not None:
        ET.SubElement(rule, 'rule_number').text = number
    binding = ET.SubElement(rule, 'binding')
    ET.SubElement(ET.SubElement(binding, 'policy'), 'name').text = 'sf-d-fw-prod-app_policy'
    ET.SubElement(ET.SubElement(binding, 'device'), 'name').text = 'firewall'
    return rule


class ExportTests(unittest.TestCase):
    def setUp(self):
        self.wb = workbook()
        app.initialize_workbook(self.wb)
        # Każde niezamockowane połączenie sieciowe oznacza błąd testu.
        self.network = patch.object(app.requests, 'get', side_effect=AssertionError("Unexpected HTTP"))
        self.network.start()
        self.addCleanup(self.network.stop)
        self.post_network = patch.object(app.requests, 'post', side_effect=AssertionError('Unexpected HTTP POST'))
        self.post_network.start()
        self.addCleanup(self.post_network.stop)
        self.addCleanup(self.wb.close)
        self.addCleanup(setattr, app, 'VERIFY_TLS', app.VERIFY_TLS)

    def obj(self, obj_id):
        return app.process_object(obj_id, 'https://test', 'user', 'pass', 'cmdb', 'nat')

    def svc(self, service_id):
        return app.process_service(service_id, 'https://test', 'user', 'pass')

    def test_netmasks(self):
        for mask, expected in [('255.255.255.0', '24'), ('0.0.0.0', '0'), ('32', '32'),
                               ('255.0.255.0', None), ('999.255.255.0', None),
                               ('0.0.0.255', None), ('broken', None), ('33', None)]:
            with self.subTest(mask=mask):
                self.assertEqual(app.netmask_to_prefix(mask), expected)

    def test_invalid_subnet_is_not_exported_as_host(self):
        obj = ET.fromstring('<network_object><type>subnet</type><ip>10.0.0.0</ip><netmask>255.0.255.0</netmask></network_object>')
        with self.assertRaisesRegex(ValueError, 'maska'):
            app.resolve_network_object_address(obj)

    def test_xml_root_namespace_timeout(self):
        reply = Mock(content=b'<network_object xmlns="urn:test"><name>host</name></network_object>')
        with patch.object(app.requests, 'get', return_value=reply) as get:
            obj = app.get_network_object_by_id('7', 'https://test/', 'user', 'pass')
        self.assertEqual(obj.findtext('name'), 'host')
        self.assertEqual(get.call_args.args[0], 'https://test/network_objects/7')
        self.assertEqual(get.call_args.kwargs['timeout'], (10, 90))
        reply.raise_for_status.assert_called_once()
        reply.close.assert_called_once()

    def test_application_name_regex_and_fallback(self):
        for title, expected in [
            ('section Line_12 description', 'Line_12'),
            ('Line_123 service', 'Line_123'), ('[Line_1234]', 'Line_1234'),
            ('Line_01 / Line_234', 'Line_01'),
            ('Line_1', 'Line_1'), ('Line_12345', 'Line_12345'),
            ('Line_ 12', 'Line_ 12'), ('Line_12\nLine_34', 'Line_12'),
            ('no matching pattern', 'no matching pattern'),
            ('  Original title  ', '  Original title  '), ('', ''), (None, ''),
            ('line_123', 'line_123'), ('Line_١٢', 'Line_١٢'),
        ]:
            with self.subTest(title=title):
                self.assertEqual(app.application_name_from_section_title(title), expected)
        with self.assertRaises(ValueError):
            app.application_name_from_section_title(123)

    def test_bad_xml_closes_response_and_reports_url(self):
        reply = Mock(content=b'<unclosed>')
        with patch.object(app.requests, 'get', return_value=reply):
            with self.assertRaisesRegex(ET.ParseError, 'https://test'):
                app.get_xml('https://test', 'u', 'p')
        reply.close.assert_called_once()

    def test_http_failure_closes_response(self):
        reply = Mock()
        reply.raise_for_status.side_effect = requests.HTTPError('HTTP 503')
        with patch.object(app.requests, 'get', return_value=reply):
            with self.assertRaises(requests.HTTPError):
                app.get_xml('https://test', 'u', 'p')
        reply.close.assert_called_once()

    def test_session_cleanup_on_export_error(self):
        previous = app.HTTP_SESSION
        with patch.object(app.requests, 'Session') as session_factory:
            with patch.object(app, 'run_export', side_effect=ValueError('export failed')):
                with self.assertRaisesRegex(ValueError, 'export failed'):
                    app.main()
        session_factory.return_value.__exit__.assert_called_once()
        self.assertIs(app.HTTP_SESSION, previous)

    def test_service_as_document_root(self):
        with patch.object(app.requests, 'get', return_value=Mock(content=ET.tostring(service()))):
            self.assertEqual(app.get_service_by_id('7', 'https://test', 'u', 'p').tag, 'service')

    def test_missing_xml_entity_raises(self):
        with patch.object(app.requests, 'get', return_value=Mock(content=b'<response/>')):
            with self.assertRaisesRegex(ValueError, 'network_object'):
                app.get_network_object_by_id('7', 'https://test', 'u', 'p')

    def test_distinct_service_groups_and_cached_fetch(self):
        data = {'g1': group('service', 'same-name', 'a'), 'g2': group('service', 'same-name', 'b'),
                'a': service(80), 'b': service(443)}
        with patch.object(app, 'get_service_by_id', side_effect=lambda i, *args: data[i]) as fetch:
            first, second = self.svc('g1'), self.svc('g2')
            self.assertNotEqual(first, second)
            self.assertEqual(self.svc('g1'), first)
            self.assertEqual(fetch.call_count, 4)
        groups = [row for row in app.services_sheet.iter_rows(min_row=2, values_only=True) if row[2] == 'group']
        self.assertNotEqual(groups[0][4], groups[1][4])

    def test_same_service_name_different_ports(self):
        with patch.object(app, 'get_service_by_id', side_effect=[service(80), service(443), service(80, 'alias')]):
            first, second, alias = self.svc('a'), self.svc('b'), self.svc('c')
        self.assertNotEqual(first, second)
        self.assertEqual(first, alias)

    def test_service_cycle(self):
        data = {'a': group('service', 'a', 'b'), 'b': group('service', 'b', 'a')}
        with patch.object(app, 'get_service_by_id', side_effect=lambda i, *args: data[i]):
            with self.assertRaisesRegex(ValueError, 'Cykliczna'):
                self.svc('a')
        self.assertFalse(app.processing_services)

    def test_network_cycle(self):
        with patch.object(app, 'get_network_object_by_id', return_value=group('network_object', 'g', 'a')):
            with self.assertRaisesRegex(ValueError, 'Cykliczna'):
                self.obj('a')
        self.assertFalse(app.processing_objects)

    def test_distinct_network_groups_same_name(self):
        data = {'a': group('network_object', 'same', 'h1'), 'b': group('network_object', 'same', 'h2'),
                'h1': host(), 'h2': host('10.0.0.2')}
        with patch.object(app, 'get_network_object_by_id', side_effect=lambda i, *args: data[i]):
            self.assertNotEqual(self.obj('a'), self.obj('b'))

    def test_network_cache_and_deduplication_by_address(self):
        with patch.object(app, 'get_network_object_by_id', side_effect=[host(), host('10.0.0.2'), host()]) as fetch:
            first, second = self.obj('a'), self.obj('b')
            self.assertEqual(self.obj('a'), first)
            self.assertEqual(self.obj('c'), first)
            self.assertNotEqual(first, second)
            self.assertEqual(fetch.call_count, 3)

    def test_any_object_is_not_skipped(self):
        with patch.object(app, 'get_network_object_by_id', return_value=ET.fromstring('<network_object><name>Any</name><type>any</type></network_object>')):
            self.assertIsInstance(self.obj('any'), int)
        self.assertEqual(app.servers_sheet.cell(2, 3).value, 'ANY')

    def test_empty_unsupported_group_is_skipped(self):
        data = {'g': group('network_object', 'g', 'u'),
                'u': ET.fromstring('<network_object><type>identity_role</type></network_object>')}
        with patch.object(app, 'get_network_object_by_id', side_effect=lambda i, *args: data[i]):
            self.assertEqual(self.obj('g'), 'SKIP_OBJECT')
        self.assertEqual(app.servers_sheet.max_row, 1)

    def test_template_rows_ids_and_cache_are_preserved(self):
        self.wb['servers'].append([20, 'existing', '10.0.0.1'])
        self.wb['services'].cell(300, 1, 20000)
        self.wb['services'].cell(300, 2, 'https')
        self.wb['services'].cell(300, 3, 'tcp:443')
        self.wb['connections'].append([40, 'existing'])
        app.initialize_workbook(self.wb)
        self.assertEqual((app.current_row, app.servers_added_id), (3, 21))
        self.assertEqual((app.current_row_services, app.services_added_id), (301, 20001))
        self.assertEqual((app.current_row_connections, app.connections_id_counter), (3, 41))
        with patch.object(app, 'get_network_object_by_id', return_value=host()):
            self.assertEqual(self.obj('new-api-id'), 20)
        with patch.object(app, 'get_service_by_id', return_value=service(80)):
            self.assertEqual(self.svc('http'), 20001)
        self.assertEqual(self.wb['services'].cell(300, 3).value, 'tcp:443')
        app.initialize_workbook(self.wb)
        self.assertFalse(app.server_id_by_obj)

    def test_external_ids_reserved_and_collisions_detected(self):
        app.external_servers[('details', '10.1.1.1')] = '500'
        app.reserve_external_ids()
        self.assertEqual(app.servers_added_id, 501)
        self.wb['servers'].append([500, 'local', '10.2.2.2'])
        with self.assertRaisesRegex(ValueError, 'kolidują'):
            app.reserve_external_ids()

    def test_external_subnet_uses_mask_and_failed_download_aborts(self):
        xml = '<network_objects><network_object><id>88</id><name>subnet</name><type>subnet</type><ip>10.0.0.0</ip><netmask>255.255.255.0</netmask></network_object></network_objects>'
        with patch.object(app, 'get_xml', return_value=ET.fromstring(xml)):
            app.load_external_servers('cmdb', 'nat', 'u', 'p')
        self.assertEqual(app.get_cached_external_id('10.0.0.0/24', 'subnet'), '88')
        self.assertIsNone(app.get_cached_external_id('10.0.0.0/16', 'subnet'))
        with patch.object(app, 'get_xml', side_effect=requests.Timeout('timeout')):
            with self.assertRaises(requests.Timeout):
                app.load_external_servers('cmdb', 'nat', 'u', 'p')

    def test_bad_ports_and_unknown_services_fail(self):
        with patch.object(app, 'get_service_by_id', return_value=service(70000)):
            with self.assertRaisesRegex(ValueError, 'portów'):
                self.svc('bad')
        with patch.object(app, 'get_service_by_id', return_value=ET.fromstring('<service><type>unknown</type><name>other</name></service>')):
            with self.assertRaisesRegex(ValueError, 'Nieobsługiwana'):
                self.svc('unknown')

    def test_unknown_service_can_use_template_definition(self):
        self.wb['services'].append([1, 'icmp', 'icmp:8'])
        with patch.object(app, 'get_service_by_id', return_value=ET.fromstring('<service><type>icmp_service</type><name>icmp</name></service>')):
            self.assertEqual(self.svc('icmp'), 1)

    def test_service_without_type_uses_named_template_definition(self):
        self.wb['services'].append([2, 'Any', 'ANY'])
        with patch.object(app, 'get_service_by_id', return_value=ET.fromstring('<service><name>Any</name></service>')):
            self.assertEqual(self.svc('any'), 2)

    def test_empty_template_service_is_not_a_definition(self):
        self.wb['services'].append([2, 'other', None])
        with patch.object(app, 'get_service_by_id', return_value=ET.fromstring('<service><name>other</name></service>')):
            with self.assertRaisesRegex(ValueError, 'Nieobsługiwana'):
                self.svc('other')

    def test_rule_without_services_fails(self):
        with self.assertRaisesRegex(ValueError, 'dst_service'):
            app.process_rule_services(ET.fromstring('<rule/>'), 'base', 'u', 'p')

    def test_graphql_tokens_reused_tls_preserved_and_gui_url_normalized(self):
        client = app.GraphQLClient({'securetrack_graphql_url': 'https://test/v2/api/sync/graphiql/'},
                                   'https://test/securetrack/api', 'u', 'p')
        self.assertEqual(client.url, 'https://test/v2/api/sync/graphql')
        app.VERIFY_TLS = False
        replies = [json_reply({'access_token': 'test-token'}),
                   json_reply({'data': {'rules': {'count': 0, 'values': []}}}),
                   json_reply({'data': {'rules': {'count': 0, 'values': []}}})]
        with patch.object(app.requests, 'post', side_effect=replies) as post:
            for offset in (0, 500):
                client.query(app.SECTION_TITLES_QUERY, {'offset': offset})
        self.assertEqual(post.call_count, 3)
        self.assertEqual(post.call_args_list[0].kwargs['data']['username'], 'u')
        self.assertEqual(post.call_args_list[1].kwargs['headers']['Authorization'], 'Bearer test-token')
        self.assertEqual(post.call_args_list[2].kwargs['json']['variables'], {'offset': 500})
        for call in post.call_args_list:
            self.assertIs(call.kwargs['verify'], False)
            self.assertEqual(call.kwargs['timeout'], app.REQUEST_TIMEOUT)
        for reply in replies:
            reply.close.assert_called_once()

    def test_graphql_token_renewed_once_on_401(self):
        client = app.GraphQLClient({}, 'https://test', 'u', 'p')
        replies = [json_reply({'access_token': 'expired'}), json_reply({}, status=401),
                   json_reply({'access_token': 'fresh'}), json_reply({'data': {'ok': True}})]
        with patch.object(app.requests, 'post', side_effect=replies) as post:
            self.assertEqual(client.query('query { rules { count } }', {}), {'ok': True})
        self.assertEqual(post.call_count, 4)
        self.assertEqual(post.call_args.kwargs['headers']['Authorization'], 'Bearer fresh')
        for reply in replies:
            reply.close.assert_called_once()

    def test_graphql_does_not_loop_on_401_or_retry_403(self):
        for status, expected_calls in [(401, 3), (403, 1)]:
            with self.subTest(status=status):
                client = app.GraphQLClient({}, 'https://test', 'u', 'p')
                client.token = 'token'
                replies = [json_reply({}, status=status)]
                if status == 401:
                    replies += [json_reply({'access_token': 'new'}), json_reply({}, status=401)]
                with patch.object(app.requests, 'post', side_effect=replies) as post:
                    with self.assertRaises(requests.HTTPError):
                        client.query(app.SECTION_TITLES_QUERY, {})
                self.assertEqual(post.call_count, expected_calls)

    def test_graphql_errors_reject_partial_data(self):
        client = app.GraphQLClient({}, 'https://test', 'u', 'p')
        client.token = 'token'
        reply = json_reply({'data': {'rules': {'values': []}}, 'errors': [{'message': 'Invalid field sectionTitle'}]})
        with patch.object(app.requests, 'post', return_value=reply):
            with self.assertRaisesRegex(ValueError, 'Invalid field sectionTitle'):
                client.query(app.SECTION_TITLES_QUERY, {})
        reply.close.assert_called_once()

    def test_graphql_invalid_json_and_missing_token(self):
        reply = json_reply({})
        reply.json.side_effect = ValueError('HTML response')
        with self.assertRaisesRegex(ValueError, 'JSON'):
            app.response_json(reply, 'GraphQL')
        reply.close.assert_called_once()
        client = app.GraphQLClient({}, 'https://test', 'u', 'p')
        with patch.object(app.requests, 'post', return_value=json_reply({})):
            with self.assertRaisesRegex(ValueError, 'access_token'):
                client.query(app.SECTION_TITLES_QUERY, {})

    def test_graphql_invalid_configuration_and_error_shape(self):
        for key in ['securetrack_graphql_url', 'securetrack_token_url']:
            for value in [None, 42, '  ']:
                with self.assertRaisesRegex(ValueError, key):
                    app.GraphQLClient({key: value}, 'https://test', 'u', 'p')
        with self.assertRaises(ValueError):
            app.SectionTitleLookup(Mock(), 'base', 'u', 'p', page_size=0)
        client = app.GraphQLClient({}, 'https://test', 'u', 'p')
        client.token = 'token'
        with patch.object(app.requests, 'post', return_value=json_reply({'errors': True})):
            with self.assertRaisesRegex(ValueError, 'errors'):
                client.query(app.SECTION_TITLES_QUERY, {})

    def test_section_titles_paginated_and_cached_per_policy(self):
        client = Mock()
        client.query.side_effect = [
            {'rules': {'count': 2, 'values': [gql_rule()]}},
            {'rules': {'count': 2, 'values': [gql_rule('g2', 'second', '2', 'Entire section title')]}},
        ]
        lookup = app.SectionTitleLookup(client, 'base', 'u', 'p', page_size=1)
        self.assertEqual(lookup.title_for_rule(rest_rule()), 'section Line_123 title')
        self.assertEqual(lookup.title_for_rule(rest_rule('second', '2')), 'Entire section title')
        self.assertEqual(lookup.title_for_rule(rest_rule()), 'section Line_123 title')
        self.assertEqual(client.query.call_count, 2)
        self.assertEqual([call.args[1]['offset'] for call in client.query.call_args_list], [0, 1])
        self.assertIn('device.name = "firewall"', client.query.call_args.args[1]['filter'])

    def test_capped_page_size_does_not_truncate_results(self):
        client = Mock()
        client.query.side_effect = [
            {'rules': {'count': 2, 'values': [gql_rule()]}},
            {'rules': {'count': 2, 'values': [gql_rule('g2', 'second', '2')]}},
        ]
        lookup = app.SectionTitleLookup(client, 'base', 'u', 'p', page_size=500)
        lookup.title_for_rule(rest_rule('second', '2'))
        self.assertEqual(client.query.call_count, 2)
        self.assertEqual(client.query.call_args.args[1]['offset'], 1)

    def test_invalid_or_inconsistent_pagination_is_rejected(self):
        cases = [
            [{'rules': {'count': 2, 'values': []}}],
            [{'rules': {'count': 2, 'values': [gql_rule()]}}, {'rules': {'count': 2, 'values': [gql_rule()]}}],
            [{'rules': {'count': 2, 'values': [gql_rule()]}}, {'rules': {'count': 3, 'values': []}}],
            [{'rules': {'count': '2', 'values': []}}],
            [{'rules': {'count': 0, 'values': [gql_rule()]}}],
            [{'rules': None}],
        ]
        for replies in cases:
            with self.subTest(replies=replies):
                client = Mock()
                client.query.side_effect = replies
                lookup = app.SectionTitleLookup(client, 'base', 'u', 'p', page_size=1)
                with self.assertRaises(ValueError):
                    lookup.title_for_rule(rest_rule())
                self.assertFalse(lookup.rules_by_scope)

    def test_ambiguous_names_and_wrong_number_are_rejected(self):
        client = Mock()
        client.query.return_value = {'rules': {'count': 2, 'values': [gql_rule(), gql_rule('g2', number='2')]}}
        lookup = app.SectionTitleLookup(client, 'base', 'u', 'p')
        with self.assertRaisesRegex(ValueError, 'dopasować'):
            lookup.title_for_rule(rest_rule(number=None))
        with self.assertRaisesRegex(ValueError, 'dopasować'):
            lookup.title_for_rule(rest_rule(number='99'))
        self.assertEqual(lookup.title_for_rule(rest_rule(number='2')), 'section Line_123 title')

    def test_unique_name_supported_when_number_is_missing(self):
        client = Mock()
        client.query.return_value = {'rules': {'count': 1, 'values': [gql_rule(number=None)]}}
        lookup = app.SectionTitleLookup(client, 'base', 'u', 'p')
        self.assertEqual(lookup.title_for_rule(rest_rule(number=None)), 'section Line_123 title')

    def test_missing_title_is_not_confused_with_null(self):
        for remove_title in [False, True]:
            record = gql_rule(title=None)
            if remove_title:
                del record['sectionTitle']
            client = Mock()
            client.query.return_value = {'rules': {'count': 1, 'values': [record]}}
            lookup = app.SectionTitleLookup(client, 'base', 'u', 'p')
            if remove_title:
                with self.assertRaisesRegex(ValueError, 'sectionTitle'):
                    lookup.title_for_rule(rest_rule())
            else:
                self.assertIsNone(lookup.title_for_rule(rest_rule()))

    def test_cross_device_and_cross_policy_records_are_rejected(self):
        for field in ['device', 'policy']:
            record = gql_rule()
            record[field]['name'] = 'another'
            client = Mock()
            client.query.return_value = {'rules': {'count': 1, 'values': [record]}}
            lookup = app.SectionTitleLookup(client, 'base', 'u', 'p')
            with self.assertRaisesRegex(ValueError, 'spoza'):
                lookup.title_for_rule(rest_rule())

    def test_duplicate_device_names_are_rejected(self):
        record = gql_rule('g2', 'second', '2')
        record['device']['id'] = 'another-device'
        client = Mock()
        client.query.return_value = {'rules': {'count': 2, 'values': [gql_rule(), record]}}
        lookup = app.SectionTitleLookup(client, 'base', 'u', 'p')
        with self.assertRaisesRegex(ValueError, 'Niejednoznaczna'):
            lookup.title_for_rule(rest_rule())

    def test_rest_device_name_fetched_once_or_taken_from_config(self):
        rule = rest_rule()
        device = rule.find('binding/device')
        device.remove(device.find('name'))
        ET.SubElement(device, 'id').text = '715'
        lookup = app.SectionTitleLookup(Mock(), 'https://test/securetrack/api', 'u', 'p')
        with patch.object(app, 'get_xml', return_value=ET.fromstring('<device><name>firewall</name></device>')) as fetch:
            self.assertEqual(lookup.device_name(rule), 'firewall')
            self.assertEqual(lookup.device_name(rule), 'firewall')
        fetch.assert_called_once_with('https://test/securetrack/api/devices/715', 'u', 'p')
        rule.find('binding').remove(device)
        with self.assertRaisesRegex(ValueError, 'securetrack_device_name'):
            lookup.device_name(rule)
        lookup.default_device_name = 'configured-device'
        self.assertEqual(lookup.device_name(rule), 'configured-device')

    def test_connection_column_d_uses_full_title_or_empty_title(self):
        for title in ['Description without a match', 'Line_12345', '=literal section title', None]:
            with self.subTest(title=title):
                app.initialize_workbook(self.wb)
                lookup = Mock()
                lookup.title_for_rule.return_value = title
                with patch.object(app, 'process_rule_networks', side_effect=['3', '4']):
                    with patch.object(app, 'process_rule_services', return_value='16430'):
                        app.process_connection(rest_rule(), 'base', 'u', 'p', 'cmdb', 'nat', lookup)
                row = app.current_row_connections - 1
                self.assertEqual(self.wb['connections'].cell(row, 4).value, title or '')
                self.assertEqual(self.wb['connections'].cell(row, 4).data_type, 's')
                self.assertEqual(self.wb['connections'].cell(row, 5).value, '3')
                self.assertEqual(self.wb['connections'].cell(row, 7).value, '4')

    def test_skipped_connection_does_not_query_graphql(self):
        lookup = Mock()
        with patch.object(app, 'process_rule_networks', side_effect=['SKIP_RULE', '4']):
            app.process_connection(rest_rule(), 'base', 'u', 'p', 'cmdb', 'nat', lookup)
        lookup.title_for_rule.assert_not_called()
        self.assertEqual(self.wb['connections'].max_row, 1)

    def test_fallback_title_is_literal_text_after_xlsx_roundtrip(self):
        title = '=literal title without a matching pattern'
        app.write_connection_record({'id': 1, 'application name': title})
        with BytesIO() as buffer:
            self.wb.save(buffer)
            buffer.seek(0)
            result = openpyxl.load_workbook(buffer)
            try:
                self.assertEqual(result['connections']['D2'].value, title)
                self.assertEqual(result['connections']['D2'].data_type, 's')
            finally:
                result.close()

    def test_workbook_closed_without_save_on_api_error(self):
        config = {'tufin': {'securetrack_test_s2-d-sv-prod-sms': 'https://test',
                            'username': 'u', 'password': 'p', 'verify_tls': True,
                            'secureapp_CMDB': 'cmdb', 'secureapp_NAT': 'nat'}}
        with patch('builtins.open', mock_open(read_data=json.dumps(config))):
            with patch.object(app.openpyxl, 'load_workbook', return_value=self.wb):
                with patch.object(self.wb, 'close') as close, patch.object(self.wb, 'save') as save:
                    with patch.object(app, 'get_xml', side_effect=requests.Timeout('test')):
                        with self.assertRaises(requests.Timeout):
                            app.run_export()
        close.assert_called_once()
        save.assert_not_called()

    def test_full_export_and_xlsx_roundtrip(self):
        rule = ('<rule><name>connection</name><uid>uid-1</uid><rule_number>1</rule_number>'
                '<binding><policy><name>sf-d-fw-prod-app_policy</name></policy><device><name>firewall</name></device></binding>'
                '<src_network><id>h</id></src_network><dst_network><id>h</id></dst_network>'
                '<dst_service><id>s</id></dst_service></rule>')
        responses = {
            'https://test/cmdb': b'<network_objects/>',
            'https://test/nat': b'<network_objects/>',
            'https://test/rules': f'<response><rules>{rule}<rule><name>filtered</name></rule></rules></response>'.encode(),
            'https://test/network_objects/h': ET.tostring(host()),
            'https://test/services/s': ET.tostring(service()),
        }
        config = {'tufin': {'securetrack_test_s2-d-sv-prod-sms': 'https://test/',
                            'username': 'u', 'password': 'p', 'verify_tls': True,
                            'secureapp_CMDB': 'https://test/cmdb', 'secureapp_NAT': 'https://test/nat'}}
        with tempfile.TemporaryDirectory() as directory:
            old_cwd = os.getcwd()
            try:
                os.chdir(directory)
                Path('config.json').write_text(json.dumps(config), encoding='utf-8-sig')
                self.wb.save('import_applications_template.xlsx')
                with patch.object(app.requests, 'Session') as session_factory:
                    session = session_factory.return_value.__enter__.return_value
                    fetch = session.get
                    fetch.side_effect = lambda url, **kw: Mock(content=responses[url])
                    session.post.side_effect = [json_reply({'access_token': 'test-token'}),
                                               json_reply({'data': {'rules': {'count': 1, 'values': [gql_rule()]}}})]
                    app.main()
                self.assertEqual(fetch.call_count, 5)
                self.assertEqual(session.post.call_count, 2)
                self.assertTrue(all(call.kwargs['verify'] is True for call in session.post.call_args_list))
                result = openpyxl.load_workbook('import_applications_template_modified.xlsx')
                try:
                    self.assertEqual(result['connections'].max_row, 2)
                    self.assertEqual(list(result['connections'].values)[1],
                                     (1, 'connection', None, 'Line_123', '3', '16430', '3'))
                    self.assertEqual(result['servers'].max_row, 2)
                    self.assertEqual(result['services'].cell(2, 3).value, 'tcp:443')
                finally:
                    result.close()
            finally:
                os.chdir(old_cwd)


if __name__ == '__main__':
    unittest.main()
