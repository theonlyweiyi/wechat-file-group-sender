#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
界面重置与成功清单测试
======================
覆盖用户提出的四个问题：
  1. 上传映射表后无法删除 / 修改后无法刷新
  2. 清除配置只能清除一次
  3. 清除配置不能清掉步骤2 的文件
  4. 发送汇总需要成功清单（文件名 + 收件人）
  5. 全部清除按钮恢复初始状态

直接运行： python test_reset.py
"""

import json
import os
import sys
import tempfile
import types
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
os.environ['WFS_CONFIG_DIR'] = tempfile.mkdtemp(prefix='wfs_reset_test_')

# stub 微信依赖
pg = types.ModuleType('pyautogui')
pg.FAILSAFE = False
for _fn in ('press', 'hotkey', 'write', 'click'):
    setattr(pg, _fn, lambda *a, **k: None)
sys.modules['pyautogui'] = pg

wc = types.ModuleType('win32clipboard')
wc.CF_UNICODETEXT = 13
wc.CF_HDROP = 15
for _fn in ('OpenClipboard', 'CloseClipboard', 'EmptyClipboard', 'SetClipboardData'):
    setattr(wc, _fn, lambda *a, **k: None)
sys.modules['win32clipboard'] = wc

pc = types.ModuleType('pythoncom')
pc.CoInitialize = lambda: None
pc.CoUninitialize = lambda: None
sys.modules['pythoncom'] = pc

import web_app  # noqa: E402
from web_app import state, config_store, INITIAL_STATE_SNAPSHOT  # noqa: E402
from send_outcome import SendResult, Stage  # noqa: E402


def reset_state():
    """把 state 恢复到初始（与 INITIAL_STATE_SNAPSHOT 一致）"""
    for k, v in INITIAL_STATE_SNAPSHOT.items():
        state[k] = list(v) if isinstance(v, list) else (
            dict(v) if isinstance(v, dict) else v)


def make_excel(rows=None, path=None):
    """造一个映射表 xlsx，返回路径"""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(['文件名关键词', '微信备注名/昵称', '备注（可选）'])
    for r in (rows or [['工资单', '张三'], ['合同', '李四']]):
        ws.append(list(r))
    path = path or os.path.join(tempfile.mkdtemp(), '映射表.xlsx')
    wb.save(path)
    return path


class TestStateStoreSilent(unittest.TestCase):
    """StateStore 的静默模式——清除操作的关键"""

    def test_silent_suppresses_hook(self):
        seen = []
        s = web_app.StateStore({'a': 1}, on_change=lambda k, v: seen.append(k))
        with s.silent():
            s['a'] = 2
            s['b'] = 3
        self.assertEqual(seen, [], '静默期间不应触发钩子')
        self.assertEqual(s['a'], 2, '静默只抑制通知，不影响赋值')

    def test_silent_restores_after_exit(self):
        seen = []
        s = web_app.StateStore({}, on_change=lambda k, v: seen.append(k))
        with s.silent():
            pass
        s['x'] = 1
        self.assertEqual(seen, ['x'], '退出后钩子应恢复')

    def test_silent_restores_on_exception(self):
        seen = []
        s = web_app.StateStore({}, on_change=lambda k, v: seen.append(k))
        try:
            with s.silent():
                raise ValueError('boom')
        except ValueError:
            pass
        s['x'] = 1
        self.assertEqual(seen, ['x'], '异常也要恢复静默状态')

    def test_silent_suppresses_update(self):
        seen = []
        s = web_app.StateStore({}, on_change=lambda k, v: seen.append(k))
        with s.silent():
            s.update({'a': 1, 'b': 2})
        self.assertEqual(seen, [])

    def test_silent_suppresses_replace(self):
        seen = []
        s = web_app.StateStore({}, on_change=lambda k, v: seen.append(k))
        with s.silent():
            s.replace({'a': 1})
        self.assertEqual(seen, [])


class TestClearConfig(unittest.TestCase):
    """清除配置"""

    def setUp(self):
        self.client = web_app.app.test_client()
        reset_state()
        # 造一份配置
        state['folder_path'] = tempfile.mkdtemp()
        state['mappings'] = [('工资单', '张三')]
        state['excel_uploaded'] = ('手动输入', None)
        state['max_retries'] = 4
        config_store.flush()

    def test_clear_resets_state(self):
        data = self.client.delete('/api/settings').get_json()
        self.assertTrue(data['ok'])
        self.assertEqual(state['folder_path'], '')
        self.assertEqual(state['mappings'], [])
        self.assertEqual(state['max_retries'], 2)

    def test_clear_clears_mappings(self):
        """清除配置必须清掉步骤2 的映射表"""
        self.client.delete('/api/settings')
        self.assertEqual(state['mappings'], [], '映射表应被清空')
        self.assertIsNone(state['excel_uploaded'])

    def test_clear_deletes_config_file(self):
        self.assertTrue(os.path.isfile(config_store.path))
        self.client.delete('/api/settings')
        self.assertFalse(os.path.isfile(config_store.path),
                         '磁盘配置应被删除')

    def test_clear_not_written_back_by_debounce(self):
        """
        回归测试：清除后防抖定时器不能把重置后的状态写回磁盘。
        根因：state[k]=v 触发 on_change → mark_dirty → 排定时器，
        2 秒后 flush 把刚清空的状态又存回去，用户点了清除却没清掉。
        """
        self.client.delete('/api/settings')
        # 等过防抖窗口（默认 2s，这里等 3s）
        import time
        time.sleep(3.0)
        self.assertFalse(os.path.isfile(config_store.path),
                         '清除后不应被防抖定时器写回')
        self.assertEqual(state['folder_path'], '', '内存状态应保持为空')

    def test_clear_twice_works(self):
        """清除配置可以反复点，第二次也要有响应"""
        d1 = self.client.delete('/api/settings').get_json()
        d2 = self.client.delete('/api/settings').get_json()
        self.assertTrue(d1['ok'])
        self.assertTrue(d2['ok'], '第二次清除也应成功')
        self.assertNotIn('error', d2)

    def test_clear_blocked_while_sending(self):
        state['sending'] = True
        data = self.client.delete('/api/settings').get_json()
        self.assertIn('error', data)
        state['sending'] = False


class TestResetAll(unittest.TestCase):
    """全部清除——恢复初始状态"""

    def setUp(self):
        self.client = web_app.app.test_client()
        reset_state()
        state['folder_path'] = tempfile.mkdtemp()
        state['mappings'] = [('a', 'b')]
        state['matched'] = [{'keyword': 'a', 'name': 'b', 'files': ['x']}]
        state['grouped'] = [{'name': 'b', 'keywords': ['a'], 'files': ['x']}]
        state['unmatched_files'] = ['y']
        state['logs'] = [{'time': '00:00', 'msg': 'test'}]
        state['stats'] = {'succeeded': 3, 'total_files': 3}
        state['success_list'] = [{'file': 'x', 'name': 'b', 'attempts': 1}]
        state['needs_review'] = [{'name': 'c'}]
        state['progress'] = {'current': 2, 'total': 5}
        state['result'] = 'completed'

    def test_reset_all_returns_ok(self):
        data = self.client.post('/api/reset_all').get_json()
        self.assertTrue(data['ok'])

    def test_reset_all_clears_everything(self):
        self.client.post('/api/reset_all')
        self.assertEqual(state['folder_path'], '')
        self.assertEqual(state['mappings'], [])
        self.assertEqual(state['matched'], [])
        self.assertEqual(state['grouped'], [])
        self.assertEqual(state['unmatched_files'], [])
        self.assertEqual(state['logs'], [], '全部清除应连日志一起清')
        self.assertIsNone(state['stats'])
        self.assertEqual(state['success_list'], [])
        self.assertEqual(state['needs_review'], [])
        self.assertEqual(state['progress'], {'current': 0, 'total': 0})
        self.assertIsNone(state['result'])

    def test_reset_all_deletes_config_file(self):
        config_store.flush()
        self.assertTrue(os.path.isfile(config_store.path))
        self.client.post('/api/reset_all')
        self.assertFalse(os.path.isfile(config_store.path))

    def test_reset_all_not_written_back(self):
        import time
        self.client.post('/api/reset_all')
        time.sleep(3.0)
        self.assertFalse(os.path.isfile(config_store.path),
                         '全部清除后不应被防抖写回')

    def test_reset_all_blocked_while_sending(self):
        state['sending'] = True
        data = self.client.post('/api/reset_all').get_json()
        self.assertIn('error', data)
        state['sending'] = False

    def test_reset_all_twice_works(self):
        d1 = self.client.post('/api/reset_all').get_json()
        d2 = self.client.post('/api/reset_all').get_json()
        self.assertTrue(d1['ok'])
        self.assertTrue(d2['ok'])


class TestUploadedMappingRemoval(unittest.TestCase):
    """上传映射表的删除与重选"""

    def setUp(self):
        self.client = web_app.app.test_client()
        reset_state()

    def test_upload_then_remove(self):
        path = make_excel()
        with open(path, 'rb') as f:
            data = {'file': (f, '映射表.xlsx')}
            res = self.client.post('/api/upload_excel', data=data,
                                   content_type='multipart/form-data')
        body = res.get_json()
        self.assertEqual(body['count'], 2)
        self.assertEqual(len(state['mappings']), 2)

        # 删除
        r = self.client.post('/api/upload_excel/remove').get_json()
        self.assertTrue(r['ok'])
        self.assertEqual(state['mappings'], [], '移除后映射应清空')
        self.assertIsNone(state['excel_uploaded'])

    def test_remove_deletes_file_from_disk(self):
        path = make_excel()
        with open(path, 'rb') as f:
            self.client.post('/api/upload_excel',
                             data={'file': (f, '映射表.xlsx')},
                             content_type='multipart/form-data')
        saved = state['excel_uploaded'][1]
        self.assertTrue(os.path.isfile(saved))
        self.client.post('/api/upload_excel/remove')
        self.assertFalse(os.path.isfile(saved), '上传的文件副本应被删除')

    def test_remove_without_upload_is_safe(self):
        """没上传过就点移除，不应报错"""
        r = self.client.post('/api/upload_excel/remove').get_json()
        self.assertTrue(r['ok'])

    def test_remove_cleans_all_historical_copies(self):
        """
        回归测试：清空 _uploads 目录下的所有副本。
        用户可能传过好几次（改文件重传），只删当前那个会留下垃圾。
        """
        for i in range(3):
            p = make_excel([[f'kw{i}', 'nm']])
            with open(p, 'rb') as f:
                self.client.post('/api/upload_excel',
                                 data={'file': (f, f'a{i}.xlsx')},
                                 content_type='multipart/form-data')
        up_dir = web_app.UPLOAD_FOLDER
        self.assertGreaterEqual(len(os.listdir(up_dir)), 3)
        self.client.post('/api/upload_excel/remove')
        leftover = os.listdir(up_dir) if os.path.isdir(up_dir) else []
        self.assertEqual(leftover, [], f'上传副本应全部清掉，残留={leftover}')

    def test_reupload_replaces_previous(self):
        """重新上传应覆盖旧的映射"""
        p1 = make_excel([['a', 'x']])
        p2 = make_excel([['b', 'y'], ['c', 'z']])
        with open(p1, 'rb') as f:
            self.client.post('/api/upload_excel', data={'file': (f, 'a.xlsx')},
                             content_type='multipart/form-data')
        first_path = state['excel_uploaded'][1]
        with open(p2, 'rb') as f:
            self.client.post('/api/upload_excel', data={'file': (f, 'b.xlsx')},
                             content_type='multipart/form-data')
        self.assertEqual(len(state['mappings']), 2)
        self.assertEqual(state['mappings'][0][0], 'b')
        self.assertNotEqual(state['excel_uploaded'][1], first_path)


class ScriptedSender:
    def __init__(self, outcomes=None):
        self.outcomes = outcomes or {}
        self.calls = []

    def connect(self):
        return True

    def send(self, name, message=None, file_paths=None):
        self.calls.append(name)
        seq = self.outcomes.get(name)
        if not seq:
            return SendResult.success(Stage.FILES)
        i = self.calls.count(name) - 1
        return seq[min(i, len(seq) - 1)]


class TestSuccessList(unittest.TestCase):
    """发送成功清单"""

    def setUp(self):
        self.client = web_app.app.test_client()
        reset_state()
        self.original_sender = web_app.WeChatSender

    def tearDown(self):
        web_app.WeChatSender = self.original_sender

    def _run(self, send_list, outcomes=None):
        d = tempfile.mkdtemp()
        for fn in ['f1.txt', 'f2.txt', 'f3.txt']:
            open(os.path.join(d, fn), 'wb').write(b'x')
        state['folder_path'] = d
        web_app.WeChatSender = lambda: ScriptedSender(outcomes)
        web_app._send_worker(send_list, False, '', 2)

    def test_success_list_records_file_and_name(self):
        """成功清单要记录「文件名 + 收件人」"""
        self._run([
            {'name': '张三', 'files': ['f1.txt', 'f2.txt'], 'keywords': ['工资']},
            {'name': '李四', 'files': ['f3.txt'], 'keywords': ['合同']},
        ])
        items = state['success_list']
        self.assertEqual(len(items), 3, '应记录 3 个文件')
        by_file = {i['file']: i['name'] for i in items}
        self.assertEqual(by_file['f1.txt'], '张三')
        self.assertEqual(by_file['f2.txt'], '张三')
        self.assertEqual(by_file['f3.txt'], '李四')

    def test_success_list_api(self):
        self._run([{'name': '张三', 'files': ['f1.txt'], 'keywords': []}])
        data = self.client.get('/api/success_list').get_json()
        self.assertEqual(data['count'], 1)
        self.assertEqual(data['items'][0]['file'], 'f1.txt')
        self.assertEqual(data['items'][0]['name'], '张三')

    def test_failed_files_not_in_success_list(self):
        """失败的文件不应出现在成功清单里"""
        self._run(
            [{'name': '张三', 'files': ['f1.txt'], 'keywords': []}],
            {'张三': [SendResult.permanent_fail(Stage.FILES, '失败')]})
        self.assertEqual(state['success_list'], [])

    def test_uncertain_not_in_success_list(self):
        self._run(
            [{'name': '张三', 'files': ['f1.txt'], 'keywords': []}],
            {'张三': [SendResult.uncertain(Stage.FILES, '不明')]})
        self.assertEqual(state['success_list'], [])

    def test_stats_has_success_count(self):
        self._run([{'name': '张三', 'files': ['f1.txt', 'f2.txt'], 'keywords': []}])
        self.assertEqual(state['stats']['success_count'], 2)

    def test_success_list_not_in_status_payload(self):
        """明细不塞进 status（每 800ms 轮询，太浪费）"""
        self._run([{'name': '张三', 'files': ['f1.txt'], 'keywords': []}])
        data = self.client.get('/api/status').get_json()
        self.assertNotIn('success_list', data.get('stats', {}),
                         '明细不应在 status 里，只传计数')
        self.assertIn('success_count', data.get('stats', {}))

    def test_retry_success_records_attempts(self):
        """重试后成功要记录尝试次数"""
        self._run(
            [{'name': '张三', 'files': ['f1.txt'], 'keywords': []}],
            {'张三': [SendResult.safe_retry(Stage.SEARCH, '失败'),
                      SendResult.success(Stage.FILES)]})
        self.assertEqual(len(state['success_list']), 1)
        self.assertEqual(state['success_list'][0]['attempts'], 2)


class TestFrontendResetUi(unittest.TestCase):
    """前端重置相关元素的静态检查"""

    @classmethod
    def setUpClass(cls):
        with web_app.app.test_client() as c:
            cls.html = c.get('/').get_data(as_text=True)

    def test_reset_all_button_exists(self):
        self.assertIn('onclick="resetAll()"', self.html)
        self.assertIn('全部清除', self.html)

    def test_clear_config_button_exists(self):
        self.assertIn('onclick="clearConfig()"', self.html)

    def test_remove_mapping_button_function(self):
        self.assertIn('function removeUploadedMapping()', self.html)
        self.assertIn('onclick="removeUploadedMapping()"', self.html)

    def test_success_list_ui_exists(self):
        for eid in ('successListBox', 'successListCount', 'successListBody',
                    'successListRows'):
            self.assertIn(f'id="{eid}"', self.html, f'缺少 {eid}')

    def test_success_list_functions(self):
        for fn in ('loadSuccessList', 'toggleSuccessList', 'resetUi'):
            self.assertIn(f'function {fn}(', self.html, f'缺少函数 {fn}')

    def test_file_input_value_reset(self):
        """关键：读完文件要清 input.value，否则重选同一文件不触发 change"""
        js = self.html.split('<script>')[1].split('</script>')[0]
        fn = js.split('async function handleExcelUpload(event)')[1].split('\n}')[0]
        self.assertIn("input.value = ''", fn,
                      '必须重置 input.value，否则同文件无法重新上传')

    def test_upload_excel_file_uses_shared_function(self):
        """拖拽上传走同一个函数，避免伪造 target"""
        js = self.html.split('<script>')[1].split('</script>')[0]
        fn = js.split("async function uploadExcelFile(file)")[1].split('\nasync ')[0]
        self.assertIn('fetch(\'/api/upload_excel\'', fn)

    def test_reset_ui_clears_step2(self):
        """resetUi 必须清掉步骤2 的两处来源"""
        js = self.html.split('<script>')[1].split('</script>')[0]
        fn = js.split('function resetUi(opts)')[1].split('\n}')[0]
        for target in ("getElementById('excelFile')",
                       "getElementById('excelStatus')",
                       "getElementById('mappingBody')"):
            self.assertIn(target, fn, f'resetUi 应处理 {target}')

    def test_success_list_css(self):
        for cls in ('.success-list-box', '.sl-table', '.sl-head'):
            self.assertIn(cls, self.html, f'缺少样式 {cls}')

    def test_previewdata_declared_early(self):
        """
        previewData 必须在 resetAll 之前声明，
        否则 let 的暂时性死区会让 resetAll 报错。
        """
        js = self.html.split('<script>')[1].split('</script>')[0]
        decl = js.find('let previewData')
        use = js.find('function resetAll')
        self.assertTrue(decl >= 0 and use >= 0, '两者都应存在')
        self.assertLess(decl, use, 'previewData 声明应早于 resetAll')


if __name__ == '__main__':
    unittest.main(verbosity=2)
