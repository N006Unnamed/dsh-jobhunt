# -*- coding: utf-8 -*-
"""
dsh-jobhunt 插件安装器（被 _install_jobhunt.ps1 调用）。
把工作区的插件源码装进 desktop profile 的 node_modules，并改好 package.json。
- 要求 DeepSeek Harness 已退出（否则文件被锁）
- 所有 JSON 用无 BOM UTF-8 写入
- 每一步有日志、出错即退出非0
"""
import json, os, sys, shutil, io, time

try:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')
except Exception:
    pass

SRC = r'D:\deepseek harness workspace\dsh-jobhunt'
DSH_HOME = os.environ.get('DSH_HOME') or os.path.join(os.path.expanduser('~'), '.dsh')
PROFILE = os.path.join(DSH_HOME, 'profiles', 'desktop')
NMDST = os.path.join(PROFILE, 'node_modules', 'dsh-jobhunt')
MANIFEST = os.path.join(PROFILE, 'package.json')
PLUGIN_ID = 'dsh-jobhunt'

def log(msg): print(msg, flush=True)
def die(msg): log('[X] ' + msg); sys.exit(1)

# ---- 0. 前置检查 ----
if not os.path.isdir(SRC): die(f'找不到源目录 {SRC}')
if not os.path.isfile(MANIFEST): die(f'找不到 profile manifest {MANIFEST}')
for need in ['lib', 'src', 'package.json', 'cordis.patch.yml']:
    if not os.path.exists(os.path.join(SRC, need)): die(f'插件缺少 {need}')

# ---- 1. 写干净 UTF-8 的源 package.json ----
pkgp = os.path.join(SRC, 'package.json')
pkg = json.load(open(pkgp, encoding='utf-8'))
pkg['description'] = '考公考编岗位采集（DSH 插件）：从人事考试/人社局公告抓岗位表，按双身份画像过滤，输出分地区 Excel；设置面板可设学历/专业/城市范围。'
pkg['keywords'] = ['dsh-plugin', 'dsh', 'deepseek-harness', 'jobhunt', 'civil-service', '考公', '岗位']
with open(pkgp, 'w', encoding='utf-8', newline='\n') as f:
    json.dump(pkg, f, ensure_ascii=False, indent=2)
log('[1/5] 源 package.json 已规范为无BOM UTF-8')

# ---- 2. 备份 manifest ----
bakdir = os.path.join(SRC, 'data', '_manifest_backup')
os.makedirs(bakdir, exist_ok=True)
stamp = time.strftime('%Y%m%d_%H%M%S')
bak = os.path.join(bakdir, f'package.json.{stamp}.bak')
shutil.copy2(MANIFEST, bak)
log(f'[2/5] 已备份 manifest -> {bak}')

# ---- 3. 同步插件源码到 node_modules（清空后拷，保留 data） ----
if os.path.isdir(NMDST):
    for name in os.listdir(NMDST):
        if name == 'data':
            continue
        full = os.path.join(NMDST, name)
        try:
            if os.path.isdir(full): shutil.rmtree(full)
            else: os.remove(full)
        except PermissionError:
            die(f'文件被占用：{full}。请确认 DeepSeek Harness 已完全退出后重试。')
else:
    os.makedirs(NMDST, exist_ok=True)

for name in ['lib', 'src', 'package.json', 'cordis.patch.yml', 'README.md']:
    s = os.path.join(SRC, name); d = os.path.join(NMDST, name)
    if not os.path.exists(s): continue
    if os.path.isdir(s): shutil.copytree(s, d, dirs_exist_ok=True)
    else: shutil.copy2(s, d)
log('[3/5] 插件源码已同步到 node_modules')

# 运行时数据目录：只补 sources.json，不动用户历史(seen/config)
os.makedirs(os.path.join(NMDST, 'data', 'output'), exist_ok=True)
src_sj = os.path.join(SRC, 'data', 'sources.json')
if os.path.isfile(src_sj):
    shutil.copy2(src_sj, os.path.join(NMDST, 'data', 'sources.json'))
    log('      data/sources.json 已更新')
# 插件配置存 $DSH_HOME/dsh-jobhunt/config.json —— 若不存在，给个初始默认
cfg_dir = os.path.join(DSH_HOME, PLUGIN_ID)
cfg_path = os.path.join(cfg_dir, 'config.json')
os.makedirs(cfg_dir, exist_ok=True)
if not os.path.isfile(cfg_path):
    init = {
        'scheduleEnabled': True, 'scheduleTime': '08:00', 'maxAnnouncements': 40,
        'expandMajors': False, 'cities': [], 'degrees': [],
        'profile': {
            'graduate': {'major_include': ['人工智能', 'A084010']},
            'undergrad': {'major_include': ['计算机科学与技术', 'A0812']},
            'exclude': {'exclude_fresh_graduate': True, 'exclude_party_required': True},
        },
    }
    with open(cfg_path, 'w', encoding='utf-8', newline='\n') as f:
        json.dump(init, f, ensure_ascii=False, indent=2)
    log(f'      已写入初始配置 {cfg_path}')
else:
    log(f'      保留已有配置 {cfg_path}')
    # 自愈：若历史配置里残留被误配成残缺的 sources（例如只剩 1 个直连源），清掉它，
    # 让插件回退到自带的完整源清单 data/sources.json（否则只会抓那一两个源，
    # 且直连源没有公告详情页 -> 报名截止/发布日期永远为空）。
    try:
        cj = json.load(open(cfg_path, encoding='utf-8-sig'))
        changed = False
        srcs = cj.get('sources')
        if srcs is not None and (not isinstance(srcs, list) or len(srcs) < 3):
            cj.pop('sources', None); changed = True
            log('      已清除残缺的 sources 覆盖，改用插件全量源')
        if cj.get('degrees') is None:
            cj['degrees'] = []; changed = True
        if cj.get('dateFrom') is None:
            cj['dateFrom'] = ''; changed = True
        if cj.get('dateTo') is None:
            cj['dateTo'] = ''; changed = True
        if cj.get('cities') is None:
            cj['cities'] = []; changed = True
        if changed:
            with open(cfg_path, 'w', encoding='utf-8', newline='\n') as f:
                json.dump(cj, f, ensure_ascii=False, indent=2)
            log('      配置已修复（移除残缺sources / 修正空字段）')
    except Exception as e:  # noqa: BLE001
        log(f'      配置自愈跳过: {e}')

# ---- 4. 改 manifest：加 deps + bundles ----
m = json.load(open(MANIFEST, encoding='utf-8'))
if m.get('dependencies') is None: m['dependencies'] = {}
m['dependencies'][PLUGIN_ID] = '0.1.0'
dsh = m.setdefault('dsh', {})
prof = dsh.setdefault('profile', {})
bundles = prof.setdefault('bundles', [])
if PLUGIN_ID not in bundles:
    bundles.append(PLUGIN_ID)
with open(MANIFEST, 'w', encoding='utf-8', newline='\n') as f:
    json.dump(m, f, ensure_ascii=False, indent=2)
log('[4/5] manifest 已更新（dependencies + dsh.profile.bundles）')

# ---- 5. 校验 ----
raw = open(MANIFEST, 'rb').read()
if raw[:3] == b'\xef\xbb\xbf': die('manifest 写入后带BOM了（不应发生）')
m2 = json.load(open(MANIFEST, encoding='utf-8'))
assert PLUGIN_ID in m2['dependencies'], 'deps 未写入'
assert PLUGIN_ID in m2['dsh']['profile']['bundles'], 'bundles 未写入'
# 抽查拷贝的 client.js 有新代码
cj = os.path.join(NMDST, 'lib', 'client.js')
if 'CITY_PRESETS' not in open(cj, encoding='utf-8').read():
    die('拷贝后的 client.js 不含新代码（CITY_PRESETS），拷贝可能不完整')
log(f'[5/5] 校验通过：无BOM / deps+bundles 含 {PLUGIN_ID} / client.js 为新版')
log(f'      bundles 共 {len(m2["dsh"]["profile"]["bundles"])} 项：{m2["dsh"]["profile"]["bundles"]}')
log('')
log('[√] 安装成功。现在打开 DeepSeek Harness 即可。')
sys.exit(0)
