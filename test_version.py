#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
版本信息与「关于」界面测试
=========================
直接运行： python test_version.py
"""

import os
import sys
import tempfile
import types
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
os.environ['WFS_CONFIG_DIR'] = tempfile.mkdtemp(prefix='wfs_ver_test_')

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
import version  # noqa: E402


class TestVersionModule(unittest.TestCase):
    """version.py 的数据完整性"""

    def test_version_format(self):
        self.assertRegex(version.VERSION, r'^\d+\.\d+\.\d+$',
                         '版本号应为 x.y.z 格式')

    def test_release_date_format(self):
        self.assertRegex(version.RELEASE_DATE, r'^\d{4}-\d{2}-\d{2}$',
                         '发布日期应为 YYYY-MM-DD')

    def test_changelog_not_empty(self):
        self.assertTrue(version.CHANGELOG, '更新日志不应为空')

    def test_changelog_order_is_descending(self):
        """最新版本应在最前面"""
        versions = [c['version'] for c in version.CHANGELOG]
        parsed = [tuple(int(x) for x in v.split('.')) for v in versions]
        self.assertEqual(parsed, sorted(parsed, reverse=True),
                         f'更新日志应按版本号倒序: {versions}')

    def test_latest_matches_version(self):
        """CHANGELOG 第一条应与 VERSION 一致"""
        self.assertEqual(version.CHANGELOG[0]['version'], version.VERSION,
                         '最新一条更新日志应与当前版本号一致')

    def test_latest_date_matches_release_date(self):
        self.assertEqual(version.CHANGELOG[0]['date'], version.RELEASE_DATE,
                         '最新一条的日期应与发布日期一致')

    def test_all_items_have_type_and_text(self):
        for c in version.CHANGELOG:
            self.assertIn('version', c)
            self.assertIn('date', c)
            self.assertIn('items', c)
            for it in c['items']:
                self.assertIn('type', it, f'{c["version"]} 的条目缺 type')
                self.assertIn('text', it, f'{c["version"]} 的条目缺 text')
                self.assertTrue(it['text'].strip(), '条目文本不应为空')

    def test_item_types_are_known(self):
        """type 必须在 TYPE_LABELS 里有对应标签，否则前端显示成「其他」"""
        for c in version.CHANGELOG:
            for it in c['items']:
                self.assertIn(it['type'], version.TYPE_LABELS,
                              f'未知类型 {it["type"]}（v{c["version"]}）')

    def test_type_labels_cover_all_types(self):
        used = {it['type'] for c in version.CHANGELOG for it in c['items']}
        self.assertTrue(used.issubset(set(version.TYPE_LABELS)))

    def test_about_info_shape(self):
        info = version.about_info()
        for k in ('app_name', 'description', 'version', 'release_date',
                  'author', 'homepage', 'license', 'changelog',
                  'type_labels', 'latest'):
            self.assertIn(k, info, f'about_info 应返回 {k}')

    def test_about_info_latest(self):
        info = version.about_info()
        self.assertEqual(info['latest']['version'], version.VERSION)

    def test_app_name_matches(self):
        """页头标题与 version.APP_NAME 应一致"""
        with web_app.app.test_client() as c:
            html = c.get('/').get_data(as_text=True)
        self.assertIn(version.APP_NAME, html)


class TestAboutApi(unittest.TestCase):
    """关于接口"""

    @classmethod
    def setUpClass(cls):
        cls.client = web_app.app.test_client()

    def test_about_endpoint(self):
        data = self.client.get('/api/about').get_json()
        self.assertEqual(data['version'], version.VERSION)
        self.assertEqual(data['app_name'], version.APP_NAME)
        self.assertTrue(data['changelog'])

    def test_about_has_runtime(self):
        """运行环境信息对用户报障有用"""
        data = self.client.get('/api/about').get_json()
        self.assertIn('runtime', data)
        self.assertIn('python', data['runtime'])
        self.assertIn('frozen', data['runtime'])

    def test_about_latest_present(self):
        data = self.client.get('/api/about').get_json()
        self.assertIsNotNone(data['latest'])
        self.assertTrue(data['latest']['items'])


class TestAboutUi(unittest.TestCase):
    """关于界面的前端元素"""

    @classmethod
    def setUpClass(cls):
        with web_app.app.test_client() as c:
            cls.html = c.get('/').get_data(as_text=True)

    def test_button_exists(self):
        self.assertIn('onclick="showAbout()"', self.html)

    def test_modal_exists(self):
        for eid in ('aboutModal', 'aboutAppName', 'aboutVersion', 'aboutDate',
                    'aboutDesc', 'aboutLatest', 'aboutHistory', 'aboutAuthor',
                    'aboutLicense', 'aboutRuntime', 'aboutHome',
                    'histToggle'):
            self.assertIn(f'id="{eid}"', self.html, f'缺少 {eid}')

    def test_functions_defined(self):
        for fn in ('showAbout', 'hideAbout', 'renderAbout', 'renderClItems',
                   'toggleHistory', 'maskClose'):
            self.assertIn(f'function {fn}(', self.html, f'缺少函数 {fn}')

    def test_css_present(self):
        for cls in ('.modal-mask', '.modal-box', '.modal-head', '.modal-body',
                    '.modal-foot', '.cl-item', '.cl-tag', '.about-meta',
                    '.app-badge'):
            self.assertIn(cls, self.html, f'缺少样式 {cls}')

    def test_escape_html_used(self):
        """更新内容要转义，防止注入"""
        js = self.html.split('<script>')[1].split('</script>')[0]
        fn = js.split('function renderClItems(')[1].split('\n}')[0]
        self.assertIn('escapeHtml(it.text)', fn,
                      '更新文本必须走 escapeHtml')

    def test_esc_key_closes_modal(self):
        self.assertIn("e.key === 'Escape'", self.html)

    def test_mask_click_closes(self):
        self.assertIn('function maskClose(', self.html)

    def test_body_scroll_locked_when_modal_open(self):
        """
        模态框打开时必须锁住背景滚动，否则滚轮会带着外层界面一起滚。
        """
        self.assertIn('body.modal-locked', self.html, '缺少 modal-locked 样式')
        js = self.html.split('<script>')[1].split('</script>')[0]
        show = js.split('async function showAbout()')[1].split('\n}')[0]
        self.assertIn("classList.add('modal-locked')", show,
                      '打开时应加 modal-locked 类')
        hide = js.split('function hideAbout()')[1].split('\n}')[0]
        self.assertIn("classList.remove('modal-locked')", hide,
                      '关闭时应移除 modal-locked 类')

    def test_scroll_position_preserved(self):
        """
        锁滚动不能把背景弹回顶部。
        用 position:fixed + top:-scrollY 实现，而不是 overflow:hidden。
        """
        js = self.html.split('<script>')[1].split('</script>')[0]
        show = js.split('async function showAbout()')[1].split('\n}')[0]
        self.assertIn('savedScroll', show, '应保存当前滚动位置')
        self.assertIn('--modal-lock-top', show,
                      '应用 position:fixed 锁定方案（overflow:hidden 会重置滚动位置）')

    def test_overscroll_behavior(self):
        """CSS overscroll-behavior: contain 阻断滚动链"""
        self.assertIn('overscroll-behavior: contain', self.html)

    def test_history_expanded_by_default(self):
        """历史版本默认展开：内容够长，滚轮有东西可滚"""
        self.assertIn('id="aboutHistory" style="display:block;"', self.html)
        self.assertIn('id="histToggle">收起 ▴', self.html)

    def test_wheel_guard_present(self):
        """滚到边界时用 JS 兜底拦住（旧版 WebView2 不支持 overscroll-behavior）"""
        js = self.html.split('<script>')[1].split('</script>')[0]
        self.assertIn("addEventListener('wheel'", js)
        self.assertIn('passive: false', js)


if __name__ == '__main__':
    unittest.main(verbosity=2)
