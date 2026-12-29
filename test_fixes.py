"""End-to-end checks of the buyer, admin and app flows. No network is used."""

import hashlib
import hmac
import json
import os
import shutil
import tempfile
import threading
import time
import unittest
from unittest import mock
from urllib.parse import urlencode

import flask_app as f
import run_local

ADMIN, BUYER, OTHER = 1, 77, 88
STORES = ('USERS_FILE', 'VOUCHERS_FILE', 'ENTITLEMENTS_FILE',
          'PACKAGES_FILE', 'ACCESS_TOKENS_FILE', 'AUTH_TOKENS_FILE', 'PROCESSED_UPDATES_FILE')


def read_file(path):
    with open(path, encoding='utf-8') as fh:
        return fh.read()


def write_file(path, text):
    with open(path, 'w', encoding='utf-8') as fh:
        fh.write(text)


def cbe_sms(txid='FT26222QKMBG'):
    return ('Dear Abebe your Account 1*****1234 has been debited with ETB 300.00. Your Current Balance is ETB 1,250.40. '
            'Ref No %s\nThank you for Banking with CBE!\nhttps://apps.cbe.com.et:100/?id=%s12345678' % (txid, txid))


CBE_TRANSFER_SMS = ('Dear Abebe Kebede Alemu You have successfully transferred ETB 1,300.50 from account 1********1111 to account 1********2222 '
                    '(Sara Tesfaye Bekele). Service charge of ETB 0.50 and VAT(15%) of ETB 0.08 with total of ETB 1,301.08. Your current '
                    'balance is ETB 3.43. Thanks for Banking with CBE. https://mbreciept.cbe.com.et/v2-abCDefGH1234  for feedback: '
                    'https://forms.gle/abcDEF123')
TELEBIRR_SMS = ('Dear Abebe \nYou have transferred ETB 300.00 to Sara Tesfaye (2519****6773) on 26/12/2026 10:15:00. Your transaction number is '
                'DG12AB34CD. The service fee is  ETB 0.87 and  15% VAT on the service fee is ETB 0.13. Your current E-Money Account  balance is '
                'ETB 12.95. To download your payment information please click this link: '
                'https://transactioninfo.ethiotelecom.et/receipt/DG12AB34CD.\n\nThank you for using telebirr\nEthio telecom')


class BotTestCase(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.dir)
        self.sent = []
        self.member_reply = {'ok': True, 'result': {'status': 'member'}}
        values = {name: os.path.join(self.dir, name.lower() + '.json') for name in STORES}
        values.update(ADMIN_CHAT_ID=str(ADMIN), SUPPORT_CHAT_ID='', TELEGRAM_BOT_TOKEN='1:FAKE',
                      EXPORTS_DIR=os.path.join(self.dir, 'exports'), tg_call=self.fake_telegram)
        for name, value in values.items():
            patcher = mock.patch.object(f, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)
        f.RATE_LIMIT.clear()
        f.MEMBER_SEEN.clear()
        self.client = f.app.test_client()

    def fake_telegram(self, method, timeout=30, **kwargs):
        self.sent.append((method, kwargs.get('json') or kwargs.get('data')))
        return self.member_reply if method == 'getChatMember' else {'ok': True, 'result': {}}

    def texts(self, chat_id=None):
        return [p['text'] for m, p in self.sent if m in ('sendMessage', 'editMessageText')
                and (chat_id is None or str(p['chat_id']) == str(chat_id))]

    def dispatch(self, update):
        return f.handle_callback(update) or f.handle_message(update) or f.handle_contact(update)

    def say(self, text, uid=BUYER):
        self.sent.clear()
        return self.dispatch({'message': {'chat': {'id': uid}, 'from': {'id': uid, 'first_name': 'B', 'username': 'some_user'}, 'text': text}})

    def tap(self, data, uid=BUYER):
        self.sent.clear()
        return self.dispatch({'callback_query': {'id': 'c', 'data': data, 'from': {'id': uid, 'first_name': 'B', 'username': 'some_user'},
                                                 'message': {'chat': {'id': uid}, 'message_id': 1}}})

    def share(self, number, owner=BUYER, uid=BUYER):
        self.sent.clear()
        return self.dispatch({'message': {'chat': {'id': uid}, 'from': {'id': uid}, 'contact': {'phone_number': number, 'user_id': owner}}})

    def pay(self, txid='FT26222QKMBG', uid=BUYER):
        """From the phone step to a submitted request; returns the request."""
        self.share('+251911111111', owner=uid, uid=uid)
        self.say('Abebe K', uid)
        self.say(cbe_sms(txid), uid)
        reqs = json.loads(read_file(f.USERS_FILE))['requests'].values()
        mine = [r for r in reqs if r['userId'] == str(uid)]
        return max(mine, key=lambda r: r['createdAt']) if mine else None

    def buy(self, package='exit-exam', uid=BUYER, **kw):
        self.tap('package:' + package, uid)
        return self.pay(uid=uid, **kw)

    def activate(self, phone, code, **kw):
        return self.client.post('/api/v1/android/activate', json={'phone': phone, 'code': code}, **kw)

    def code_for(self, req):
        return f.get_request_by_id(req['requestId'])['voucher']['phrase']


class Security(BotTestCase):
    def test_forged_webhook_cannot_approve(self):
        req = self.buy()
        update = {'update_id': 5, 'callback_query': {'id': 'x', 'data': 'approve:' + req['requestId'], 'from': {'id': ADMIN},
                                                     'message': {'chat': {'id': ADMIN}, 'message_id': 1}}}
        for headers in ({}, {'X-Telegram-Bot-Api-Secret-Token': 'guess'}):
            self.assertEqual(self.client.post('/telegram-webhook', json=update, headers=headers).status_code, 403)
        self.assertEqual(f.get_request_by_id(req['requestId'])['status'], 'pending')
        good = {'X-Telegram-Bot-Api-Secret-Token': f.webhook_secret()}
        self.assertEqual(self.client.post('/telegram-webhook', json=update, headers=good).status_code, 200)
        self.assertEqual(f.get_request_by_id(req['requestId'])['status'], 'delivered')

    def test_diag_is_admin_only(self):
        self.say('/diag')
        self.assertFalse(any('ADMIN_CHAT_ID' in t for t in self.texts()))
        self.say('/diag', ADMIN)
        self.assertTrue(any('ADMIN_CHAT_ID' in t for t in self.texts()))

    def test_codes_do_not_come_from_the_repository(self):
        public = set()
        for root, _, names in os.walk(os.path.join(f.BASE_DIR, 'phrases')):
            for name in names:
                public.update(line.strip() for line in read_file(os.path.join(root, name)).splitlines())
        for package in ('uat_all', 'euee_social', 'exit-exam'):
            uid = 100 + len(package)
            req = self.buy(package, uid=uid, txid='FT26222XY' + package[:3].upper().replace('-', 'X'))
            self.tap('approve:' + req['requestId'], ADMIN)
            code = self.code_for(req)
            self.assertRegex(code, r'^[A-Z2-9]{12}$')
            self.assertNotIn(code, public)

    def test_token_is_not_logged(self):
        with mock.patch.object(f.requests.Session, 'post', side_effect=f.requests.ConnectionError('/bot1:FAKE/sendMessage failed')), \
                self.assertLogs(f.logger) as logs:
            REAL_TG_CALL('sendMessage')
        self.assertNotIn('1:FAKE', ' '.join(logs.output))


class Storage(BotTestCase):
    def test_damaged_file_is_restored(self):
        req = self.buy()
        write_file(f.USERS_FILE, '{"requests": {tru')
        self.say('/myaccess')
        self.assertIn(req['requestId'], json.loads(read_file(f.USERS_FILE))['requests'])

    def test_damaged_file_without_backup_is_never_overwritten(self):
        write_file(f.USERS_FILE, '{"requests": {tru')
        with self.assertRaises(f.CorruptStoreError):
            f.set_user_lang(5, 'en')
        self.assertEqual(read_file(f.USERS_FILE), '{"requests": {tru')

    def test_approving_while_activating_does_not_freeze(self):
        first = self.buy()
        self.tap('approve:' + first['requestId'], ADMIN)
        second = self.buy('uat_all', txid='FT26222SECND')
        f.finalize_request(second['requestId'], 'approved', {'id': ADMIN})
        issue, read = f.issue_voucher, f.read_json

        def slow_issue(*a):
            time.sleep(0.6)
            return issue(*a)

        def slow_read(path, default):
            if path == f.USERS_FILE:
                time.sleep(0.3)
            return read(path, default)

        with mock.patch.object(f, 'issue_voucher', slow_issue), mock.patch.object(f, 'read_json', slow_read):
            threads = [threading.Thread(target=f.assign_voucher, args=(second['requestId'], {'id': ADMIN}), daemon=True),
                       threading.Thread(target=f.activate_voucher, args=('0911111111', self.code_for(first)), daemon=True)]
            threads[0].start()
            time.sleep(0.1)
            threads[1].start()
            for t in threads:
                t.join(6)
        self.assertFalse(any(t.is_alive() for t in threads))
        self.assertEqual(f.get_request_by_id(second['requestId'])['status'], 'delivered')

    def test_restart_keeps_waiting_messages(self):
        run_local.clear_webhook()
        self.assertEqual(self.sent, [('deleteWebhook', {'drop_pending_updates': False})])


class Buying(BotTestCase):
    def buttons(self):
        markup = [p.get('reply_markup') for m, p in self.sent if p.get('reply_markup')][-1]
        return [b['callback_data'] for row in markup['inline_keyboard'] for b in row if 'callback_data' in b]

    def test_coc_cannot_be_bought_but_old_codes_still_work(self):
        with mock.patch.object(f, 'COC_ON_SALE', True):
            req = self.buy('coc_law')
        self.tap('approve:' + req['requestId'], ADMIN)
        self.assertEqual(self.activate('0911111111', self.code_for(req)).status_code, 200)

        with mock.patch.object(f, 'COC_ON_SALE', False):
            for data in ('package:coc', 'cat:coc', 'package:coc_law'):
                self.tap(data, OTHER)
                self.assertIn('not on sale', self.texts(OTHER)[0])
                self.assertFalse([b for b in self.buttons() if 'coc' in b])
                self.assertNotEqual((f._get_draft(OTHER) or {}).get('step'), 'phone')
            self.say('/start coc_law-en', OTHER)
            self.assertIn('not on sale', self.texts(OTHER)[0])

    @mock.patch.object(f, 'COC_ON_SALE', True)
    def test_every_menu_button_leads_somewhere(self):
        seen, queue, products = set(), ['cat:main', 'cat:other'], set()
        while queue:
            data = queue.pop()
            self.assertLessEqual(len(data.encode()), 64)
            # Every course by itself is enough here; the mixes have a test of their own
            if data in seen or (data.startswith(('cs:', 'cy:', 'cbuy:')) and len(data.rpartition(':')[2]) > 3):
                continue
            seen.add(data)
            self.assertTrue(self.tap(data), data)
            draft = f._get_draft(BUYER) or {}
            if draft.get('step') == 'phone':
                products.add(draft['package'])
                f._save_draft(BUYER, f._new_draft(BUYER))
            else:
                queue.extend(self.buttons())
        self.assertEqual({p for p in products if p.startswith('university_')},
                         {'university_%s_course_%s' % (dept, course) for dept, courses in f.UNIVERSITY_COURSES.items() for course in courses if course not in f.EMPTY_COURSES})
        self.assertEqual(len([p for p in products if p.startswith('freshman_')]), 6)
        self.assertEqual({p for p in products if p.startswith('coc_')},
                         {'coc_medicine', 'coc_dentistry', 'coc_pharmacy', 'coc_anaesthesia', 'coc_law'})
        self.assertTrue({'euee-prep', 'remedial_natural', 'remedial_social', 'exit-exam', 'aau_uat', 'uat_aastu_astu', 'uat_all'} <= products)

    def test_courses_of_a_department_are_picked_one_by_one(self):
        self.tap('package:university-department')
        self.assertIn('ud:bais', self.buttons())
        self.tap('ud:bais')
        self.assertEqual([b for b in self.buttons() if b.startswith('cs:')], ['cs:bais:%d%d:' % (y, s) for y in (2, 3, 4) for s in (1, 2)])
        self.tap('cs:bais:21:')
        self.assertIn('1 = 150 ETB, 2 = 285 ETB', self.texts()[0])
        first, second = [b for b in self.buttons() if b.startswith('cs:')][:2]
        self.assertFalse([b for b in self.buttons() if b.startswith('cbuy:')])
        self.tap(first)
        self.assertIn('Introduction to Management', self.texts()[0])
        self.assertIn('cs:bais:21:', self.buttons())  # a second tap takes the course back
        # A course of another semester goes into the same order
        picked = first.rpartition(':')[2]
        self.tap('cy:bais:' + picked)
        self.tap('cs:bais:42:' + picked)
        other = next(b for b in self.buttons() if b.startswith('cs:') and len(b.rpartition(':')[2]) == 6)
        self.tap(other)
        order = next(b for b in self.buttons() if b.startswith('cbuy:'))
        self.tap(order)
        draft = f._get_draft(BUYER)
        self.assertRegex(draft['package'], r'^university_bais_set_[0-9a-z]{6}$')
        self.assertEqual(f.get_product_price(draft['package']), 28500)
        self.assertEqual(len(f._base_product_config(draft['package'])['entitlements']), 2)

        # Seven at most, and signs of no course or of another department are left out
        signs = sorted(f.course_sign(c) for c in f.UNIVERSITY_COURSES['bais'])[:8]
        self.tap('cs:bais:21:' + ''.join(signs))
        self.assertEqual(self.texts(), [])
        longest = max(('cs:%s:21:%s' % (d, 'abc' * f.MAX_COURSES) for d in f.UNIVERSITY_COURSES), key=len)
        self.assertLessEqual(len(longest), 64)
        f._save_draft(BUYER, f._new_draft(BUYER))
        for data in ('cbuy:bais:', 'cbuy:bais:zzzzzz', 'cbuy:nothing:abc', 'cs:bais:99:', 'cs:bais::', 'ex:nothing', 'ebuy:', 'ud:'):
            self.assertTrue(self.tap(data), data)
            self.assertIsNone(f._get_draft(BUYER)['package'], data)

    def test_the_exit_exam_asks_for_the_department_and_shows_its_courses(self):
        self.assertEqual(set(f.EXIT_COURSES), set(f.UNIVERSITY_COURSES))
        self.tap('cat:main')
        self.assertIn('cat:exit', self.buttons())
        self.tap('cat:exit')
        self.assertEqual(len([b for b in self.buttons() if b.startswith('ex:')]), 15)
        self.tap('ex:bais')
        self.assertEqual(self.texts()[0].count('•'), 17)
        self.assertNotIn('Compiler Design', self.texts()[0])
        self.tap('ebuy:bais')
        self.assertEqual(f._get_draft(BUYER)['package'], 'exit-exam')
        req = self.pay(uid=BUYER)
        self.assertEqual((req['packageKey'], req['examDepartment']), ('exit-exam', 'bais'))
        self.assertIn('BAIS', f.build_request_message(req))

    def test_remedial_and_esslce_are_two_packages(self):
        for esslce in ('euee-prep', 'euee_natural', 'euee_social'):
            for remedial in ('remedial_natural', 'remedial_social'):
                self.assertNotEqual(f.app_package_id(esslce), f.app_package_id(remedial))
                self.assertFalse(set(f.get_product_entitlements(esslce)) & set(f.get_product_entitlements(remedial)))
        labels = [row[0]['text'] for row in f.build_package_keyboard()['inline_keyboard']]
        self.assertTrue(labels[0].startswith('ESSLCE Prep (EUEE): '), labels)
        self.assertTrue(labels[1].startswith('Remedial: '), labels)

    def test_a_list_saved_under_the_old_name_shows_the_new_one(self):
        saved = [{'key': 'euee-prep', 'label': 'EUEE Prep', 'priceCents': 25000}]
        self.assertEqual([(p['label'], p['priceCents']) for p in f._clean_packages(saved)], [('ESSLCE Prep (EUEE)', 25000)])

    def test_full_purchase_and_activation_for_every_format_of_phone(self):
        for n, phone in enumerate(['0911111111', '911111111', '+251911111111', '251911111111']):
            req = self.buy(txid='FT26222AAAA%d' % n)
            self.tap('approve:' + req['requestId'], ADMIN)
            res = self.activate(phone, self.code_for(req).lower())
            self.assertEqual(res.status_code, 200, res.get_json())
            f.RATE_LIMIT.clear()

    def test_lost_reply_can_be_retried_but_a_used_code_stays_used(self):
        req = self.buy(txid='FT26222RRRR1')
        self.tap('approve:' + req['requestId'], ADMIN)
        code = self.code_for(req)
        first = self.activate('0911111111', code).get_json()
        again = self.activate('0911111111', code)
        self.assertEqual(again.status_code, 200)
        self.assertEqual(again.get_json()['package'], first['package'])
        self.assertEqual(len(f.read_json(f.ENTITLEMENTS_FILE, {})['entitlements']), 1)
        self.assertEqual(self.activate('0922222222', code).get_json()['error'], 'ALREADY_REDEEMED')

        def _age(data):
            data['issued'][code]['redeemedAt'] = f.utcnow(offset_seconds=-f.ACTIVATION_RETRY_SECONDS - 1)
        f.mutate_json(f.VOUCHERS_FILE, f.default_vouchers(), _age)
        self.assertEqual(self.activate('0911111111', code).get_json()['error'], 'ALREADY_REDEEMED')

    def test_errors_are_always_json(self):
        res = self.client.get('/api/v1/android/nothing-here')
        self.assertEqual((res.status_code, res.get_json()['error']), (404, 'NOT_FOUND'))

    def test_app_gets_its_own_package_names(self):
        expected = {'euee-prep': 'euee_natural', 'euee_social': 'euee_social', 'remedial_natural': 'remedial_natural', 'exit-exam': 'exit_exam', 'uat_all': 'aau_uat',
                    'uat_aastu_astu': 'uat_aastu_astu', 'university_economics_y3_sem2': 'department',
                    'freshman_social_science_y1_sem1': 'freshman_social_science_y1_sem1'}
        for n, (product, app_id) in enumerate(expected.items()):
            f.RATE_LIMIT.clear()
            req = self.buy(product, txid='FT26222BBB%02d' % n)
            self.tap('approve:' + req['requestId'], ADMIN)
            body = self.activate('0911111111', self.code_for(req)).get_json()
            self.assertEqual((body['package']['id'], body['package']['productId']), (app_id, product))
            again = self.client.get('/api/v1/android/entitlement', headers={'Authorization': 'Bearer ' + body['accessToken']}).get_json()
            self.assertEqual((again['package']['id'], again['package']['productId']), (app_id, product))

    def test_the_app_link_opens_the_chosen_package(self):
        self.say('/start exit_exam_full-am')
        self.assertEqual(self.texts(), [f.MESSAGES['am']['order_summary'] % ('Exit Exam', '300 ETB')])
        self.assertEqual(f.get_user_lang(BUYER), 'am')
        self.tap('lang:en')
        self.assertEqual(self.texts(), [f.MESSAGES['en']['order_summary'] % ('Exit Exam', '300 ETB')])
        self.tap('confirm_order')
        self.assertIn('Exit Exam', self.texts()[0])
        req = self.pay()
        self.assertEqual((req['packageKey'], req['priceCents']), ('exit-exam', 30000))
        # The language chosen in the bot stays
        self.say('/start uat_all-so')
        self.assertEqual(f.get_user_lang(BUYER), 'en')
        self.tap('cancel_order')
        self.assertEqual(f._get_draft(BUYER)['step'], 'package')

    def test_every_app_link_fits_in_telegram(self):
        with mock.patch.object(f, 'COC_ON_SALE', True):
            for product in [*f.CANONICAL_PRODUCTS, *f.PRODUCT_ALIASES,
                            *('university_%s_course_%s' % (key, course) for key, courses in f.UNIVERSITY_COURSES.items() for course in courses)]:
                link = product.replace('university_', 'u_', 1) + '-en'
                self.assertRegex(link, r'^[A-Za-z0-9_-]{1,64}$')
                self.assertEqual(f.read_app_order(link)[0]['key'], f.get_package_by_key(product)['key'], product)

    def test_the_app_gets_the_price_the_bot_asks_for(self):
        price = lambda product: self.client.get('/api/v1/android/price', query_string={'productId': product})
        self.assertEqual(price('exit_exam_full').get_json(), {'success': True, 'amount': 300})
        f.set_product_price('exit-exam', 45000)
        self.assertEqual(price('exit_exam_full').get_json()['amount'], 450)
        self.assertEqual(price('nothing').status_code, 400)

    def test_a_request_for_a_missing_course_goes_to_the_admin(self):
        wish = {'department': 'Law', 'university': 'Hawassa University', 'year': '3', 'semester': '2', 'courseName': 'Tax\nLaw', 'courseCode': 'LAWS 3042'}
        ask = lambda **changed: self.client.post('/api/v1/android/course-request', json={**wish, **changed})
        self.sent.clear()
        self.assertEqual(ask().get_json(), {'success': True})
        text = self.texts(ADMIN)[0]
        for word in ('Law', 'Hawassa University', 'Year: 3', 'Semester: 2', 'Course: Tax Law', 'LAWS 3042'):
            self.assertIn(word, text)
        self.assertEqual(ask(courseCode='').status_code, 200)
        self.assertEqual(ask(courseName=' ').status_code, 400)
        self.assertEqual(self.client.post('/api/v1/android/course-request', json=['x']).status_code, 400)
        with mock.patch.object(f, 'tg_call', return_value=None):
            self.assertEqual(ask().get_json()['error'], 'NOT_SENT')
        self.assertIn(429, [ask().status_code for _ in range(10)])

    def test_every_product_the_app_sells_is_known(self):
        for product in ('euee_natural', 'euee_social', 'euee_full', 'remedial_natural', 'remedial_social', 'aau_uat', 'uat_aastu_astu', 'uat_all', 'aau_uat_full',
                        'exit_exam', 'exit_exam_full', 'department', 'department_full', 'coc_anaesthesia',
                        'freshman_natural_science_y1_full_year', 'university_psir_y5_full_year'):
            self.assertIsNotNone(f.get_product_config(product), product)
        self.assertEqual(f.get_product_price('uat_all'), 40000)
        self.assertEqual(f.get_product_price('remedial_social'), f.get_product_price('euee_social'))
        self.assertIsNone(f.get_product_config('university_nonsense_y9_sem7'))
        # COC fields without lessons in the app are not products at all
        for product in ('coc_engineering', 'coc_architecture', 'coc_cs_is', 'coc_medical'):
            self.assertIsNone(f.get_product_config(product), product)
            with mock.patch.object(f, 'COC_ON_SALE', True):
                self.assertFalse(f.is_on_sale(product), product)

    def test_a_semester_without_courses_is_not_sold(self):
        # No year 5, Psychology has no year 4, Information Sciences year 4 has only semester 1
        for product in ('university_psir_y5_sem1', 'university_psir_y5_full_year',
                        'university_psychology_y4_sem1', 'university_psychology_y4_full_year',
                        'university_information_sciences_y4_sem2',
                        'university_information_sciences_y4_full_year'):
            self.assertIsNotNone(f.get_product_config(product), product)  # old codes still resolve
            self.assertFalse(f.is_on_sale(product), product)
        for product in ('university_information_sciences_y4_sem1', 'university_psychology_y3_full_year',
                        'university_bais_y4_full_year'):
            self.assertTrue(f.is_on_sale(product), product)

    def test_a_single_university_course_can_be_bought(self):
        product = 'university_bais_course_bais_y2_s1_mgmt'
        cfg = f.get_product_config(product)
        self.assertEqual((cfg['label'], cfg['priceCents'], cfg['entitlements']), ('Introduction to Management (Bais)', 15000, [product]))
        self.assertEqual(f.app_package_id(product), 'department')
        for unknown in ('university_bais_course_nothing', 'university_economics_course_bais_y2_s1_mgmt', 'university_nonsense_course_bais_y2_s1_mgmt'):
            self.assertIsNone(f.get_product_config(unknown), unknown)

    def test_several_courses_are_one_order(self):
        two = 'university_bais_set_6lpfmu'  # The same words as in the test of the app
        cfg = f.get_product_config(two)
        self.assertIn('Introduction to Management', cfg['label'])
        self.assertEqual(cfg['priceCents'], 28500)
        self.assertEqual(set(cfg['entitlements']), {'university_bais_course_bais_y2_s1_mgmt', 'university_bais_course_bais_y2_s1_is'})
        self.assertEqual(f.app_package_id(two), 'department')
        for wrong in ('', 'zz', two[-3:], two[-3:] + two[-6:-3], two[-3:] * 2, 'zzzzzz'):
            self.assertIsNone(f.get_product_config('university_bais_set_' + wrong), wrong)

        for key, courses in f.UNIVERSITY_COURSES.items():
            signs = sorted(map(f.course_sign, courses))
            self.assertEqual(len(set(signs)), len(courses), key)
            product = 'university_%s_set_%s' % (key, ''.join(signs[:7]))
            link = product.replace('university_', 'u_', 1) + '-en'
            self.assertRegex(link, r'^[A-Za-z0-9_-]{1,64}$')
            self.assertEqual(f.read_app_order(link)[0]['key'], product)
            self.assertIsNone(f.get_product_config('university_%s_set_%s' % (key, ''.join(signs[:8]))))

        # From the link of the app to the code
        self.say('/start %s-en' % two.replace('university_', 'u_', 1))
        self.assertIn('285 ETB', self.texts()[0])
        req = self.buy(two)
        self.tap('approve:' + req['requestId'], ADMIN)
        body = self.activate('0911111111', self.code_for(req)).get_json()
        self.assertEqual((body['package']['id'], body['package']['productId']), ('department', two))

    def test_a_course_without_lessons_is_not_sold_but_a_code_for_it_still_works(self):
        known = {course for courses in f.UNIVERSITY_COURSES.values() for course in courses}
        self.assertLessEqual(f.EMPTY_COURSES, known)
        dept, course = next((d, c) for d, courses in f.UNIVERSITY_COURSES.items() for c in courses if c in f.EMPTY_COURSES)
        product = 'university_%s_course_%s' % (dept, course)
        self.assertFalse(f.is_on_sale(product))
        ready = next(c for c in f.UNIVERSITY_COURSES[dept] if c not in f.EMPTY_COURSES)
        both = 'university_%s_set_%s' % (dept, ''.join(sorted((f.course_sign(course), f.course_sign(ready)))))
        self.assertFalse(f.is_on_sale(both))
        self.assertTrue(f.is_on_sale('university_%s_course_%s' % (dept, ready)))
        # An older app can still ask for it
        self.say('/start %s-en' % product.replace('university_', 'u_', 1))
        self.assertIsNone(f._get_draft(BUYER)['package'])
        self.assertEqual(f._picked_courses(dept, f.course_sign(course)), [])
        self.assertEqual(f.get_product_config(product)['entitlements'], [product])

    def test_more_courses_get_cheaper(self):
        # The same prices as in the test of the app
        self.assertEqual([f.courses_price(n) // 100 for n in range(1, 8)], [150, 285, 405, 510, 600, 675, 735])
        with mock.patch.object(f, 'COURSE_PRICE_CENTS', 40000), mock.patch.object(f, 'COURSE_DISCOUNT_PERCENT', {3: 10, 5: 20}):
            self.assertEqual([f.courses_price(n) // 100 for n in range(1, 8)], [400, 800, 1080, 1440, 1600, 1920, 2240])

    def test_unknown_links_and_small_talk_get_an_answer(self):
        self.tap('lang:en')
        for text in ('/start nothing-en', '/start TH-7F92K', '/start exit_exam_full', 'TH-7F92K', 'hello'):
            self.say(text)
            self.assertEqual(self.texts(), [f.get_start_message(BUYER)], text)

    def test_only_the_buyers_own_shared_phone_counts(self):
        self.tap('package:exit-exam')
        self.say('hello')
        self.assertEqual(f._get_draft(BUYER)['step'], 'phone')
        self.share('251900000000', owner=999)
        self.assertEqual(f._get_draft(BUYER)['step'], 'phone')
        self.assertEqual(self.texts(), [f.get_msg(BUYER, 'not_your_phone')])
        self.share('+251911111111')
        self.assertEqual(f._get_draft(BUYER)['phone'], {'number': '251911111111', 'verified': True})

    def test_earlier_buyer_with_typed_phone_can_still_activate(self):
        req = self.buy()
        f.mutate_json(f.USERS_FILE, {}, lambda d: d['requests'][req['requestId']].update(phone={'number': 'hello', 'verified': False}))
        self.tap('approve:' + req['requestId'], ADMIN)
        self.assertEqual(self.activate('0911111111', self.code_for(req)).status_code, 400)
        self.share('+251911111111')
        self.assertEqual(self.activate('0911111111', self.code_for(req)).status_code, 200)

    def test_what_counts_as_proof_and_what_is_read_from_it(self):
        read = f.read_payment_proof
        self.assertEqual({k: read(cbe_sms())[k] for k in ('method', 'txid')}, {'method': 'cbe', 'txid': 'FT26222QKMBG'})
        self.assertEqual({k: read(TELEBIRR_SMS)[k] for k in ('method', 'txid')}, {'method': 'telebirr', 'txid': 'DG12AB34CD'})
        self.assertEqual(read(TELEBIRR_SMS.split('https')[0])['txid'], 'DG12AB34CD')
        self.assertEqual(read(cbe_sms().rsplit('\n', 1)[0])['txid'], 'FT26222QKMBG')
        # Links alone; one kind of bank link holds no ID
        self.assertEqual(read('http://transactioninfo.ethiotelecom.et/receipt/dg12ab34cd'),
                         {'method': 'telebirr', 'link': 'https://transactioninfo.ethiotelecom.et/receipt/dg12ab34cd', 'txid': 'DG12AB34CD', 'sms': None})
        self.assertEqual(read('https://mbreciept.cbe.com.et/abc_d'),
                         {'method': 'cbe', 'link': 'https://mbreciept.cbe.com.et/abc_d', 'txid': None, 'sms': None})
        # A message in another form still reaches the admin, without a guessed ID
        other = read('You have paid ETB1000000 to Temhiro on 26 December, thank you')
        self.assertEqual((other['method'], other['txid']), (None, None))
        self.assertIsNone(read('Codes AB12345678 and CD12345678 are both in this message')['txid'])
        for bad in ('', 'hello', 'I have paid', 'FT26222QKMBG', '0911111111', 'I have paid you, please send me my code now',
                    'https://apps.cbe.com.et:100/', 'https://evil.com/receipt/DG12AB34CD0000000000000000',
                    'https://apps.cbe.com.et.evil.com/?id=FT26222QKMBG12345678'):
            self.assertIsNone(read(bad), bad)

    def test_same_payment_cannot_be_used_twice(self):
        first = self.buy()
        rival = self.buy(uid=OTHER, txid='ft26222qkmbg')
        self.assertIn('WARNING', self.texts(ADMIN)[0])
        self.tap('approve:' + first['requestId'], ADMIN)
        self.tap('approve:' + rival['requestId'], ADMIN)
        self.assertEqual(f.get_request_by_id(rival['requestId'])['status'], 'pending')
        self.assertIsNone(self.buy(uid=99))
        self.assertEqual(self.texts(), [f.get_msg(99, 'duplicate_payment')])

    def test_channel_check(self):
        req = self.buy()
        self.tap('approve:' + req['requestId'], ADMIN)
        self.member_reply = {'ok': True, 'result': {'status': 'left'}}
        self.assertTrue(self.tap('claim_voucher:' + req['requestId']))
        self.assertTrue([p for m, p in self.sent if m == 'answerCallbackQuery'][0]['show_alert'])
        self.assertFalse(self.texts())
        self.member_reply = {'ok': False, 'description': 'Bad Request: member list is inaccessible'}
        self.tap('claim_voucher:' + req['requestId'])
        self.assertTrue(self.texts(ADMIN))
        self.member_reply = {'ok': True, 'result': {'status': 'member'}}
        self.tap('claim_voucher:' + req['requestId'])
        self.assertEqual(len(self.texts()), 1)

    def test_phone_and_code_are_hidden_then_shown_then_copied(self):
        req = self.buy()
        self.tap('approve:' + req['requestId'], ADMIN)
        code, phone = self.code_for(req), req['phone']['number']

        def buttons():
            message = [p for m, p in self.sent if m in ('sendMessage', 'editMessageText')][0]
            self.assertTrue(all(len(b.get('callback_data', '').encode()) <= 64 for row in message['reply_markup']['inline_keyboard'] for b in row))
            return [row[0] for row in message['reply_markup']['inline_keyboard']]

        for first, second in ((0, 1), (1, 0)):
            self.tap('claim_voucher:' + req['requestId'])
            self.assertNotIn(code, str(self.sent))
            self.assertNotIn(phone, str(self.sent))
            values = (phone, code)
            self.tap(buttons()[first]['callback_data'])
            self.assertIn('`%s`' % values[first], self.texts()[0])
            self.assertNotIn(values[second], str(self.sent))
            self.assertEqual(buttons()[first]['copy_text'], {'text': values[first]})
            self.tap(buttons()[second]['callback_data'])
            self.assertEqual([b['copy_text']['text'] for b in buttons()], list(values))
        self.tap('show_pc:' + req['requestId'], OTHER)
        self.assertNotIn(code, str(self.sent))
        self.member_reply = {'ok': True, 'result': {'status': 'left'}}
        self.tap('show_pc:' + req['requestId'])
        self.assertNotIn(code, str(self.sent))

    def test_mini_app_login(self):
        fields = {'auth_date': str(int(time.time())), 'query_id': 'q', 'user': json.dumps({'id': 77, 'first_name': 'አበበ & B'})}
        key = hmac.new(b'WebAppData', b'1:FAKE', hashlib.sha256).digest()
        fields['hash'] = hmac.new(key, '\n'.join('%s=%s' % (k, fields[k]) for k in sorted(fields)).encode(), hashlib.sha256).hexdigest()
        self.assertEqual(f.verify_init_data(urlencode(fields))['id'], 77)
        self.assertIsNone(f.verify_init_data(urlencode(dict(fields, user='{"id": 1}'))))

    def test_language_is_remembered_and_messages_are_complete(self):
        self.tap('lang:am')
        self.say('/myaccess')
        self.assertEqual(f.get_user_lang(BUYER), 'am')
        for lang, messages in f.MESSAGES.items():
            self.assertEqual(set(messages), set(f.MESSAGES['en']), lang)
            for key, text in messages.items():
                self.assertEqual(text.count('%s'), f.MESSAGES['en'][key].count('%s'), (lang, key))


class Admin(BotTestCase):
    def test_added_vouchers_are_used_first(self):
        self.say('/addvouchers exit-exam AAA BBB AAA', ADMIN)
        self.assertIn('Added 2', self.texts()[0])
        codes = []
        for n in range(3):
            req = self.buy(txid='FT26222CCCC%d' % n)
            self.tap('approve:' + req['requestId'], ADMIN)
            codes.append(self.code_for(req))
        self.assertEqual(codes[:2], ['AAA', 'BBB'])
        self.assertEqual(len(codes[2]), 12)

    def test_price_change_is_what_buyers_pay(self):
        for product in ('exit-exam', 'freshman_natural_science_y1_sem1'):
            self.say('/editprice %s 450' % product, ADMIN)
        self.assertEqual(self.buy()['priceCents'], 45000)
        self.tap('freshman:nat')
        self.assertIn('450 ETB', json.dumps(self.sent))
        self.say('/editprice exit-exam -5', ADMIN)
        self.assertEqual(f.get_product_price('exit-exam'), 45000)

    def test_price_change_works_with_packages_json(self):
        with mock.patch.dict(os.environ, PACKAGES_JSON=json.dumps([{'key': 'uat', 'label': 'UAT', 'priceCents': 30000}])):
            self.say('/editprice uat 999', ADMIN)
            self.assertEqual([p['priceCents'] for p in f.load_packages()], [99900])

    def test_added_package_can_be_bought_and_survives_deletion(self):
        self.say('/addpackage custom | My_Pack | 100', ADMIN)
        req = self.buy('custom')
        self.tap('approve:' + req['requestId'], ADMIN)
        self.say('/deletepackage custom', ADMIN)
        self.assertEqual(self.activate('0911111111', self.code_for(req)).status_code, 200)

    def test_alert_is_escaped_and_falls_back_to_plain_text(self):
        self.buy()
        self.assertIn('some\\_user', self.texts(ADMIN)[0])
        replies = iter([{'ok': False, 'description': "Bad Request: can't parse entities"}, {'ok': True}])
        with mock.patch.object(f, 'tg_call', lambda m, **k: self.sent.append((m, k['json'])) or next(replies)):
            f.send_message(ADMIN, 'a_b', parse_mode='Markdown')
        self.assertNotIn('parse_mode', self.sent[-1][1])

    def test_decisions_are_final_and_missed_alerts_can_be_reopened(self):
        req = self.buy()
        self.say('/pending', ADMIN)
        self.assertTrue(any(req['requestId'] in t for t in self.texts(ADMIN)))
        self.tap('approve:' + req['requestId'], ADMIN)
        code = self.code_for(req)
        self.tap('reject:' + req['requestId'], ADMIN)
        self.tap('approve:' + req['requestId'], ADMIN)
        self.assertEqual((f.get_request_by_id(req['requestId'])['status'], self.code_for(req)), ('delivered', code))

    def test_export_counts_what_was_paid(self):
        req = self.buy()
        self.tap('approve:' + req['requestId'], ADMIN)
        self.say('/editprice exit-exam 999', ADMIN)
        from openpyxl import load_workbook
        requests = list(json.loads(read_file(f.USERS_FILE))['requests'].values())
        paths = f.write_exports({'exit-exam': requests})
        book = load_workbook(paths[-1])
        self.assertEqual([c.value for c in book['Summary'][2]], ['Exit Exam', 1, 1, 0, 0])
        self.assertEqual([c.value for c in book['Total Sales'][3]][-1], 300)


class BuyerExperience(BotTestCase):
    def to_name_step(self):
        self.tap('package:exit-exam')
        self.share('+251911111111')

    def step(self):
        return f._get_draft(BUYER).get('step')

    def requests(self):
        return list(f.read_json(f.USERS_FILE, {}).get('requests', {}).values())

    def test_only_a_name_and_the_sms_are_asked(self):
        self.to_name_step()
        self.assertEqual(self.texts(), [f.get_msg(BUYER, 'ask_name', '300 ETB')])
        for secret in ('1000721803477', '932176773', 'method:'):
            self.assertNotIn(secret, str(self.sent))
        self.say(TELEBIRR_SMS)
        self.assertEqual(self.step(), 'name')
        self.say('Abebe Kebede')
        self.assertEqual(self.texts(), [f.get_msg(BUYER, 'ask_proof')])
        self.say('I have paid')
        self.assertEqual((self.texts(), self.step()), ([f.get_msg(BUYER, 'invalid_proof')], 'proof'))
        self.say(TELEBIRR_SMS)
        req, = self.requests()
        self.assertEqual((req['name'], req['transactionId'], req['status'], req['paymentSms']),
                         ('Abebe Kebede', 'DG12AB34CD', 'pending', TELEBIRR_SMS))
        self.assertEqual(self.texts(BUYER), [f.get_msg(BUYER, 'submitted_pending', req['requestId'])])
        question = self.texts(ADMIN)[0]
        for part in ('Did you get this payment', '*Name they typed:* Abebe Kebede', ', 300 ETB', '*Sender in the SMS:* Abebe',
                     '*Amount sent:* 300.00 ETB', '*Sent to:* Sara Tesfaye (2519…6773)', '*Receipt:* https://transactioninfo.ethiotelecom.et/receipt/DG12AB34CD'):
            self.assertIn(part, question)
        self.assertNotIn('WARNING', question)

    def test_admin_sees_sender_amount_and_receipt_of_a_bank_sms(self):
        self.to_name_step()
        self.say('Sara T')
        self.say(CBE_TRANSFER_SMS)
        question, = self.texts(ADMIN)
        for part in ('*Name they typed:* Sara T', '*Sender in the SMS:* Abebe Kebede Alemu', '*Amount sent:* 1,300.50 ETB',
                     '*Receipt:* https://mbreciept.cbe.com.et/v2-abCDefGH1234', '*Sent to:* 1…2222 (Sara Tesfaye Bekele)', 'CBE'):
            self.assertIn(part, question)
        self.assertNotRegex(question, r'\*[^*\n]*\\[^*\n]*\*')
        for part in ('WARNING', 'forms.gle', 'current balance', 'Payment SMS'):
            self.assertNotIn(part, question)
        self.assertEqual(f.read_sms_details(cbe_sms()), {'sender': 'Abebe', 'amount': '300.00', 'receiver': None})
        self.assertEqual(f.read_sms_details('hello'), {'sender': None, 'amount': None, 'receiver': None})

    def test_the_admins_answer_decides(self):
        yes = self.buy()
        self.tap('approve:' + yes['requestId'], ADMIN)
        self.assertIn('show_c:' + yes['requestId'], str(self.sent))
        self.assertNotIn(self.code_for(yes), str(self.sent))
        no = self.buy(uid=OTHER, txid='FT26222NOPAY')
        self.tap('reject:' + no['requestId'], ADMIN)
        self.assertIsNone(f.get_request_by_id(no['requestId'])['voucher'])
        for data in ('claim_voucher:', 'show_pc:'):
            self.tap(data + no['requestId'], OTHER)
            self.assertNotIn('copy_text', str(self.sent))

    def test_the_same_payment_cannot_be_sent_twice(self):
        for number, (first, again) in enumerate((
                (TELEBIRR_SMS, 'https://transactioninfo.ethiotelecom.et/receipt/dg12ab34cd'),
                ('https://mbreciept.cbe.com.et/abc_d', 'https://mbreciept.cbe.com.et/abc_d'),
                ('You have paid ETB 300 to Temhiro on 26 December', 'You have paid  ETB 300 to temhiro\non 26 December')), 1):
            self.to_name_step()
            self.say('Abebe Kebede')
            self.say(first)
            self.to_name_step()
            self.say('Abebe Kebede')
            self.say(again)
            self.assertEqual((self.texts(), self.step()), ([f.get_msg(BUYER, 'duplicate_payment')], 'proof'))
            self.assertEqual(len(self.requests()), number)

    def test_only_members_of_the_channel_can_use_the_bot(self):
        self.member_reply = {'ok': True, 'result': {'status': 'left'}}
        for first in (lambda: self.say('/start'), lambda: self.say('hello'), lambda: self.tap('package:exit-exam')):
            first()
            self.assertEqual(self.texts(), [f.MESSAGES['en']['lang_select']])
        self.tap('lang:om')
        wall = [f.MESSAGES['om']['join_first']]
        self.assertEqual(self.texts(), wall)
        for text in ('/start', '/myaccess', '/help', 'hello'):
            self.say(text)
            self.assertEqual(self.texts(), wall, text)
        for data in ('package:exit-exam', 'cat:main', 'method:cbe', 'confirm_order'):
            self.tap(data)
            self.assertEqual(self.texts(), wall, data)
        self.share('+251911111111')
        self.assertEqual(self.texts(), wall)
        self.dispatch({'message': {'chat': {'id': BUYER}, 'from': {'id': BUYER}, 'photo': [{'file_id': 'x'}]}})
        self.assertEqual(self.texts()[-1:], wall)
        # What was chosen in the app is still there after joining
        self.say('/start exit_exam_full-am')
        self.assertEqual(self.texts(), wall)
        self.tap('lang:am')
        self.tap('joined')
        self.assertFalse(self.texts())
        self.assertTrue([p for m, p in self.sent if m == 'answerCallbackQuery'][0]['show_alert'])
        self.member_reply = {'ok': True, 'result': {'status': 'member'}}
        self.tap('joined')
        self.assertEqual(self.texts(), [f.MESSAGES['am']['order_summary'] % ('Exit Exam', '300 ETB')])
        self.assertEqual(f._get_draft(BUYER)['package'], 'exit-exam')
        self.member_reply = {'ok': True, 'result': {'status': 'left'}}
        self.say('/packages', ADMIN)
        self.assertNotIn('join_first', str(self.sent))
        self.assertIn('Admin Package Management', self.texts()[0])

    def test_sales_go_on_when_the_channel_cannot_be_checked(self):
        self.member_reply = {'ok': False, 'description': 'member list is inaccessible'}
        with mock.patch.object(f, '_last_member_warning', 0):
            self.tap('lang:en')
            self.assertEqual(len(self.texts(ADMIN)), 1)
            self.assertEqual(self.texts(BUYER), [f.MESSAGES['en']['start']])
            req = self.buy()
            self.assertEqual(len(self.texts(ADMIN)), 1)  # the payment question only, no second warning
        self.tap('approve:' + req['requestId'], ADMIN)
        self.tap('show_c:' + req['requestId'])
        self.assertNotIn(self.code_for(req), str(self.sent))

    def test_admin_is_warned_about_a_strange_link(self):
        self.to_name_step()
        self.say('Abebe Kebede')
        self.say('You have paid ETB 300.00 to Temhiro, see https://evil.com/receipt for 26/12/2026')
        self.assertIn('Do not open it', self.texts(ADMIN)[0])
        self.assertIn('You have paid ETB 300.00 to Temhiro', self.texts(ADMIN)[0])  # not all could be read, so all is shown

    def test_buyers_in_the_older_steps_can_go_on(self):
        for old, new in (('method', 'name'), ('name', 'name'), ('link', 'proof'), ('txid', 'proof')):
            draft = dict(f._new_draft(BUYER), package='exit-exam', step=old, name='Abebe', phone={'number': '251911111111', 'verified': True})
            f._save_draft(BUYER, draft)
            for button in ('method:cbe', 'change_method'):
                self.tap(button)
                self.assertEqual(self.texts(), [f.get_msg(BUYER, 'ask_name', '300 ETB') if new == 'name' else f.get_msg(BUYER, 'ask_proof')])

    def test_status_is_always_answered(self):
        self.say('/myaccess')
        self.assertEqual(self.texts(), [f.MESSAGES['en']['no_voucher']])
        req = self.buy()
        for text in ('/myaccess', 'hello?'):
            self.say(text)
            self.assertIn(req['requestId'], self.texts()[0])
        self.tap('approve:' + req['requestId'], ADMIN)
        self.say('hello?')
        self.assertIn('show_c:' + req['requestId'], str(self.sent))

    def test_rejected_buyer_sees_it_in_myaccess(self):
        req = self.buy()
        self.tap('reject:' + req['requestId'], ADMIN)
        self.say('/myaccess')
        self.assertEqual(self.texts(), [f.build_rejected_message(req)])

    def test_no_message_is_left_without_an_answer(self):
        for text in ('/help', '/cancel', '/language', '/nonsense', 'hi'):
            self.say(text)
            self.assertTrue(self.texts(), text)
        self.to_name_step()
        self.say('Abebe Kebede')
        self.sent.clear()
        self.dispatch({'message': {'chat': {'id': BUYER}, 'from': {'id': BUYER}, 'photo': [{'file_id': 'x'}]}})
        self.assertIn('receipt', self.texts()[0])

    def test_language_is_asked_once_and_changing_it_keeps_the_order(self):
        self.say('/start')
        self.tap('lang:am')
        self.say('/start')
        self.assertEqual(self.texts(), [f.MESSAGES['am']['start']])
        self.to_name_step()
        self.tap('lang:en')
        self.assertEqual(self.step(), 'name')
        self.assertEqual(self.texts(), [f.MESSAGES['en']['ask_name'] % '300 ETB'])


class Api(BotTestCase):
    def test_shared_network_is_not_blocked_but_guessing_is(self):
        for n in range(20):
            self.assertEqual(self.activate('09111111%02d' % n, 'CODE%d' % n).status_code, 400)
        statuses = [self.activate('0922222222', 'X%d' % n, headers={'X-Forwarded-For': '9.9.9.%d, 1.1.1.1' % n}).status_code for n in range(6)]
        self.assertEqual(statuses[-1], 429)


class Reliability(BotTestCase):
    def test_reopening_from_the_app_does_not_ask_for_money_again(self):
        link = '/start exit_exam-en'
        self.say(link)
        self.tap('confirm_order')
        req = self.pay()
        self.say(link)
        self.assertEqual(self.texts(), [f.build_status_pending_message(req)])
        self.say(link, OTHER)
        self.assertIn('Exit Exam', self.texts()[0])
        self.assertIn('confirm_order', str(self.sent))
        self.tap('approve:' + req['requestId'], ADMIN)
        self.say(link)
        self.assertIn('show_c:' + req['requestId'], str(self.sent))
        self.activate('0911111111', self.code_for(req))
        self.say(link)
        self.assertIn('confirm_order', str(self.sent))

    def test_myaccess_shows_every_code_but_only_to_channel_members(self):
        codes = []
        for number, package in enumerate(('exit-exam', 'aau_uat')):
            req = self.buy(package, txid='FT26222QKMB%d' % number)
            self.tap('approve:' + req['requestId'], ADMIN)
            codes.append(self.code_for(req))
        self.say('/myaccess')
        self.assertEqual(str(self.sent).count('show_c:'), 2)
        self.assertFalse(any(code in str(self.sent) for code in codes))
        for reply in ({'ok': True, 'result': {'status': 'left'}}, {'ok': False, 'description': 'x'}):
            self.member_reply = reply
            self.say('/myaccess')
            self.assertEqual(len(self.texts()), 2)
            self.assertFalse(any(code in str(self.sent) for code in codes))
            self.assertIn('claim_voucher:', str(self.sent))

    def test_code_from_support_also_waits_for_the_channel(self):
        req = self.buy()
        f.finalize_request(req['requestId'], 'approved', {'id': ADMIN})
        self.tap('assign:' + req['requestId'], ADMIN)
        self.assertNotIn(self.code_for(req), str(self.sent))
        self.tap('show_c:' + req['requestId'])
        self.assertIn(self.code_for(req), self.texts()[0])

    def test_the_price_the_buyer_saw_is_the_price_recorded(self):
        self.tap('package:exit-exam')
        self.share('+251911111111')
        self.assertIn('300 ETB', self.texts()[0])
        f.set_product_price('exit-exam', 45000)
        for text in ('Abebe Kebede', cbe_sms()):
            self.say(text)
        req, = f.read_json(f.USERS_FILE, {})['requests'].values()
        self.assertEqual(req['priceCents'], 30000)

    def test_admin_mistakes_do_not_break_the_menu(self):
        for text in ('/addpackage %s | Long | 100' % ('x' * 60), '/addpackage a:b | Odd | 100', '/editprice exit-exam inf',
                     '/editprice exit-exam nan'):
            self.assertTrue(self.say(text, ADMIN))
        self.assertEqual(len(f.load_packages()), len(f.DEFAULT_PACKAGES))
        self.assertEqual(f.get_product_price('exit-exam'), 30000)
        self.say('/addpackage mystery | Mystery | 100', ADMIN)
        self.assertIn('does not know', self.texts()[0])
        self.say('/addpackage euee_social | EUEE Social | 300', ADMIN)
        self.assertNotIn('does not know', self.texts()[0])

    def test_admin_hears_when_the_buyer_cannot_be_reached(self):
        req = self.buy()
        reply = self.fake_telegram
        with mock.patch.object(f, 'tg_call', lambda m, **k: reply(m, **k) and
                               {'ok': str((k.get('json') or {}).get('chat_id')) != str(BUYER)}):
            self.tap('approve:' + req['requestId'], ADMIN)
        self.assertIn('could not send', self.texts(ADMIN)[-1])

    def test_reopened_alert_still_warns_about_a_reused_payment(self):
        self.buy()
        self.buy(uid=OTHER)
        self.say('/pending', ADMIN)
        self.assertEqual(sum('WARNING' in text for text in self.texts(ADMIN)), 2)

    def test_long_messages_are_split(self):
        text = '\n'.join('line %d' % n for n in range(1500)) + '\n' + 'y' * 9000
        f.send_message(ADMIN, text, reply_markup={'inline_keyboard': []})
        self.assertTrue(all(len(part) <= 4000 for part in self.texts()))
        self.assertEqual(''.join(self.texts()).replace('\n', ''), text.replace('\n', ''))
        self.assertEqual([m for m, p in self.sent if 'reply_markup' in p], ['sendMessage'])
        self.assertIn('reply_markup', self.sent[-1][1])


class Speed(BotTestCase):
    def test_a_saved_change_is_seen_at_once_and_reads_do_not_leak(self):
        f.set_user_lang(5, 'am')
        self.assertEqual(f.get_user_lang(5), 'am')
        with mock.patch.object(f, '_load_store', side_effect=AssertionError('read again')):
            self.assertEqual(f.get_user_lang(5), 'am')
        f.set_user_lang(5, 'om')
        self.assertEqual(f.get_user_lang(5), 'om')
        f._save_draft(5, f._new_draft(5))
        f._get_draft(5)['step'] = 'changed'
        self.assertEqual(f._get_draft(5)['step'], 'package')

    def test_a_failed_change_is_not_remembered(self):
        f.set_user_lang(5, 'am')

        def broken(data):
            data['users'].clear()
            raise ValueError
        with self.assertRaises(ValueError):
            f.mutate_json(f.USERS_FILE, {}, broken)
        self.assertEqual(f.get_user_lang(5), 'am')

    def test_people_are_served_together_and_each_one_in_order(self):
        together = threading.Barrier(3, timeout=10)
        seen = []

        def slow(update):
            uid, number = update['message']['from']['id'], update['update_id']
            if number < 3:
                together.wait()  # passes only when three people are served at once
            seen.append((uid, number))
        updates = [{'update_id': n, 'message': {'from': {'id': n % 3 + 1}}} for n in range(9)]
        with mock.patch.object(run_local, 'process_update', slow), run_local.ThreadPoolExecutor(8) as pool:
            run_local.process_updates(updates, pool)
        for uid in range(3):
            self.assertEqual([n for who, n in seen if who == uid + 1], [uid, uid + 3, uid + 6])

    def test_many_buyers_at_once_lose_nothing(self):
        def buy(uid):
            for text in ('/start', '/start'):
                f.handle_message({'message': {'chat': {'id': uid}, 'from': {'id': uid, 'first_name': 'N%d' % uid}, 'text': text}})
        with run_local.ThreadPoolExecutor(8) as pool:
            list(pool.map(buy, range(100, 140)))
        data = f.read_json(f.USERS_FILE, {})
        self.assertEqual({u: data['users'][u]['firstName'] for u in data['users']}, {str(u): 'N%d' % u for u in range(100, 140)})
        self.assertEqual(len(data['drafts']), 40)

    def test_telegram_is_asked_again_after_a_closed_connection_or_a_limit(self):
        def reply(payload):
            return mock.Mock(json=lambda: payload)
        fine = {'ok': True, 'result': {}}
        for first in (f.requests.ConnectionError('closed'), reply({'ok': False, 'error_code': 429, 'parameters': {'retry_after': 1}})):
            with mock.patch.object(f.requests.Session, 'post', side_effect=[first, reply(fine)]), mock.patch.object(f.time, 'sleep'):
                self.assertEqual(REAL_TG_CALL('sendMessage', json={}), fine)
        # Telegram may have received this one already, so it is not sent twice
        with mock.patch.object(f.requests.Session, 'post', side_effect=f.requests.ReadTimeout('slow')) as post:
            self.assertIsNone(REAL_TG_CALL('sendMessage', json={}))
        self.assertEqual(post.call_count, 1)

    def test_a_short_telegram_outage_does_not_stop_the_server(self):
        replies = iter([None, None, {'ok': True, 'result': {'username': 'x'}}])
        with mock.patch.object(f, 'tg_call', lambda *a, **k: next(replies)), mock.patch.object(run_local.time, 'sleep'):
            self.assertTrue(run_local.verify_bot_token())


REAL_TG_CALL = f.tg_call

if __name__ == '__main__':
    unittest.main()
