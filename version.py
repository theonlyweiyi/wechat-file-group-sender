# -*- coding: utf-8 -*-
"""
版本信息与更新日志
==================
单独成模块的原因：
  1. 版本号只应有一处定义，界面、接口、打包脚本都从这里读
  2. 更新日志是结构化数据，界面要按版本分组渲染，
     写在 web_app.py 里会让那个文件继续膨胀
  3. 零依赖，方便单测

新增版本时的步骤：
  1. VERSION 改成新版本号
  2. RELEASE_DATE 改成发布日期
  3. 在 CHANGELOG 最前面加一条
"""

VERSION = '1.4.0'
RELEASE_DATE = '2026-12-02'
APP_NAME = '微信文件群发工具'
APP_DESC = '按关键词匹配文件，自动发送给对应的微信联系人'
AUTHOR = 'theonlyweiyi'
HOMEPAGE = 'https://github.com/theonlyweiyi/wechat-file-group-sender'
LICENSE = 'MIT'

# 更新日志：最新的在最前面
# type 为分类标记，前端按不同颜色渲染
CHANGELOG = [
    {
        'version': '1.4.0',
        'date': '2026-12-02',
        'items': [
            {'type': 'feat', 'text': '发送汇总新增「成功清单」：逐条列出哪个文件发给了谁，含尝试次数'},
            {'type': 'feat', 'text': '新增「全部清除」按钮，一键恢复到初始状态'},
            {'type': 'feat', 'text': '新增「关于本软件」界面：版本号、发布日期与完整更新日志'},
            {'type': 'fix', 'text': '修复清除配置只能生效一次（防抖定时器会把重置后的配置写回磁盘）'},
            {'type': 'fix', 'text': '修复清除配置不清步骤2 的映射表与上传文件'},
            {'type': 'fix', 'text': '修复上传映射表后无法删除、修改文件后界面不刷新'},
            {'type': 'fix', 'text': '修复同一秒内重复上传会因文件名撞名而覆盖'},
            {'type': 'fix', 'text': '修复「关于」弹窗打开时外层页面会滚动/弹回顶部'},
        ],
    },
    {
        'version': '1.3.0',
        'date': '2026-11-03',
        'items': [
            {'type': 'feat', 'text': '失败自动重试：按 1s→3s→9s 退避重试'},
            {'type': 'feat', 'text': '状态不明时绝不自动重发，改由人工确认，避免对方收到两份文件'},
            {'type': 'feat', 'text': '设置自动保存到 %APPDATA%，下次启动直接恢复'},
            {'type': 'feat', 'text': '预览区新增文件分配统计与覆盖率，未匹配文件默认展开列出'},
            {'type': 'feat', 'text': '发送日志改为按文件计数，汇总给出「全部成功」明确结论'},
            {'type': 'refactor', 'text': '状态容器改为线程安全版本，消除后台线程与界面轮询的竞态'},
        ],
    },
    {
        'version': '1.2.0',
        'date': '2026-09-01',
        'items': [
            {'type': 'feat', 'text': '失败重试队列与人工复核机制'},
            {'type': 'feat', 'text': '配置持久化：文件夹、映射、附言、重试次数自动保存'},
            {'type': 'feat', 'text': '「待人工确认」面板，可标记已发送/未发送'},
            {'type': 'fix', 'text': '修复点击「下载模板」无反应（改用原生另存为对话框）'},
        ],
    },
    {
        'version': '1.1.1',
        'date': '2026-08-20',
        'items': [
            {'type': 'fix', 'text': '修复界面在部分分辨率下按钮换行错位'},
            {'type': 'fix', 'text': '模板 xlsx 编译进 exe 资源，无需附带文件'},
        ],
    },
    {
        'version': '1.0.0',
        'date': '2026-08-05',
        'items': [
            {'type': 'feat', 'text': '首个正式版：关键词映射、文件分发、进度可视化'},
        ],
    },
]

# 类型 → 前端样式类的映射（CSS 里定义对应颜色）
TYPE_LABELS = {
    'feat': '新增',
    'fix': '修复',
    'refactor': '重构',
    'perf': '优化',
    'other': '其他',
}


def about_info() -> dict:
    """给 /api/about 用的完整信息。"""
    return {
        'app_name': APP_NAME,
        'description': APP_DESC,
        'version': VERSION,
        'release_date': RELEASE_DATE,
        'author': AUTHOR,
        'homepage': HOMEPAGE,
        'license': LICENSE,
        'changelog': CHANGELOG,
        'type_labels': TYPE_LABELS,
        # 最新版本的更新条目，界面可以单独高亮
        'latest': CHANGELOG[0] if CHANGELOG else None,
    }
