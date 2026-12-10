# -*- coding: utf-8 -*-
"""
dsh-jobhunt 一键运行入口（方案A：独立脚本版）。

用法:
    python runner.py [config.json]

职责:
  - 修复 Windows 控制台编码（默认 GBK 会让中文 print 报错）
  - 把 vendored 依赖目录 _libs（xlrd 等）加入 sys.path
  - 调用 core.run() 抓取 -> 解析 -> 匹配 -> 输出 Excel
  - 把运行结果写一份 latest.json 与日志，便于定时任务与人工查看

此脚本不改动任何 harness / 插件，只做纯数据抓取，零启动风险。
"""
import os
import sys
import json
import time
import traceback
from datetime import datetime

# --- 强制 UTF-8 控制台，避免 Windows GBK 编码崩溃 ---
try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, 'src')
DATA = os.path.join(HERE, 'data')
# vendored 依赖（xlrd）位于工作区 _libs
LIBS = os.path.join(os.path.dirname(HERE), '_libs')
for p in (SRC, LIBS):
    if os.path.isdir(p) and p not in sys.path:
        sys.path.insert(0, p)

import core  # noqa: E402


def main():
    # 默认增量模式（只推新增）；加 --full 走全量
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    incremental = '--full' not in sys.argv
    cfg_path = argv[0] if argv else os.path.join(DATA, 'config.json')
    if not os.path.isfile(cfg_path):
        print(f'[runner] 找不到配置文件: {cfg_path}')
        return 2
    with open(cfg_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)

    # 信息源清单以 data/sources.json 为准（存在则覆盖 config 内的 sources）
    src_path = os.path.join(DATA, 'sources.json')
    if os.path.isfile(src_path):
        with open(src_path, 'r', encoding='utf-8') as f:
            sj = json.load(f)
        if sj.get('sources'):
            cfg['sources'] = sj['sources']
            print(f'[runner] 已从 sources.json 加载 {len(sj["sources"])} 个信息源')

    started = datetime.now()
    mode = '增量(只推新增)' if incremental else '全量'
    print(f'[runner] {started:%Y-%m-%d %H:%M:%S} 开始运行考公岗位抓取 [{mode}]')

    try:
        res = core.run_incremental(cfg, log=print) if incremental else core.run(cfg, log=print)
    except Exception as e:  # noqa: BLE001
        tb = traceback.format_exc()
        print('[runner] 运行失败:\n' + tb)
        _write_status({
            'ok': False,
            'error': str(e),
            'traceback': tb,
            'startedAt': started.isoformat(timespec='seconds'),
            'finishedAt': datetime.now().isoformat(timespec='seconds'),
        })
        return 1

    res['startedAt'] = started.isoformat(timespec='seconds')
    res['finishedAt'] = datetime.now().isoformat(timespec='seconds')
    _write_status(res)

    if incremental:
        n = res.get('newCount', 0)
        if n == 0:
            print('[runner] 无新增可报岗位，不推送。')
        else:
            print(f'[runner] 新增可报岗位 {n} 个：研究生 {res["counts"].get("newGraduate")} / '
                  f'本科 {res["counts"].get("newUndergrad")}')
            print(f'[runner] 新增Excel: {res.get("outputPath")}')
            print(f'[runner] 简报: {res.get("briefingPath")}')
    else:
        c = res.get('counts', {})
        print(f'[runner] 完成: 原始 {c.get("raw")} / 去重 {c.get("deduped")} / '
              f'研究生 {c.get("graduate")} / 本科 {c.get("undergrad")} / 排除 {c.get("excluded")}')
        print(f'[runner] Excel: {res.get("outputPath")}')
    return 0


def _write_status(res):
    """把最近一次运行结果写到 data/run_status.json，供面板/agent 读取。"""
    try:
        os.makedirs(DATA, exist_ok=True)
        with open(os.path.join(DATA, 'run_status.json'), 'w', encoding='utf-8') as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


if __name__ == '__main__':
    sys.exit(main())
