# 信息源清单（sources_doc）

> 这份文档记录「每天按顺序去抓」的**所有信息源**。`sources.json` 是脚本真正读取的文件，本 Markdown 是给人看的说明。
> 每个源标注**实测状态**：✅已验证 / ⚠️需人工核对 / ❌不可达 / 🧩需JS渲染。
> 更新日期：2026-12-09（本轮实测）

## 抓取策略
1. 按本文档顺序遍历每个 `enabled: true` 的源；
2. 列表页(`kind: list`)：拉列表 → 用标题关键词/排除词过滤出「招聘类公告」→ 逐个进详情页找附件；JSON 接口(`kind: json`)：直接读接口返回的公告数组；
3. 直连(`kind: direct`)：已知附件地址直接下载；
4. 下载附件(xlsx/xls/docx/zip) → 解析岗位表 → 双身份匹配（研究生：人工智能/A084010；本科：计算机科学与技术/A0812）；
5. 与 `seen.json` 比对，**只保留新公告里的新岗位**；
6. 有新增 → 生成「今日新增」Excel + HTML 简报（`data/output/`），更新 `seen.json`；无新增 → 不产出、不推送。

## 字段说明（sources.json 每条）
| 字段 | 含义 |
|---|---|
| id | 唯一标识 |
| name | 显示名 |
| region | 省/市（广东/广西/湖南…） |
| type | 公务员 / 事业单位 / 合同工 |
| kind | `list`(HTML列表页) / `direct`(直连附件) / `json`(JSON接口) |
| url | kind=list/json 时的列表页或接口地址 |
| url_pattern | 只抓链接里匹配此正则的条目（限定公告详情页） |
| title_keywords | 标题**全部**包含才保留（如 ["招聘","公告"]） |
| title_exclude | 标题含任一即排除（如 ["报考须知","成绩","准考证"]） |
| pages / page_pattern | 翻页：页数 + 第n页URL模板（`{n}`占位） |
| page_param / page_size | kind=json 时页码参数名与每页条数 |
| encoding | 强制编码（utf-8/gbk），不填自动探测 |
| attachments | kind=direct 时的附件 [{url,name}] |
| enabled | 是否启用 |

---

## 一、广东省（省级）✅
| id | 名称 | 类型 | 实测 |
|---|---|---|---|
| gd-gwy | 广东公务员考试录用公告（rsks.gd.gov.cn/kswj/bkwj/） | 公务员 | ✅ 首页命中1条（2027省考）；列表22条多为资格考试须知，靠 title_keywords 过滤 |

> 说明：广东省考岗位表以 zip 内多个 .xls 发布（8211 行，6 sheet：县以上机关/公安/法院/检察院/监狱戒毒/乡镇机关），表头在第2行。事业单位集中招聘为直连 xlsx（9169 行）。

## 二、广东各市（事业单位/合同工为主）✅
统一特征：均为政务站（NFCMS/gkmlpt），UTF-8，详情页 `content/post_N.html`，翻页 `index_{n}.html`。
| id | 名称 | 实测 |
|---|---|---|
| gz-sydw | 广州人社局 sydwgkzp | ✅ 2页命中5条（聚合多子站，含拟聘噪音，已用 title_exclude 过滤） |
| fs-sydw | 佛山人社局 jgsydwzl | ✅ 2页命中40条，岗位表质量好 |
| dg-sydw | 东莞人社局 gkzp | ✅ 2页命中4条 |
| zh-sydw | 珠海人社局 gzzk | ✅ 2页命中34条（教师/医院岗多） |
| zj-sydw | 湛江人社局 gkzl | ✅ 2页命中13条 |
| zq-sydw | 肇庆人社局（JSON接口 分类id=21206） | ✅ JSON 2页命中40条，page 从1开始，每页100 |
| gd-hz-sydw | 惠州人社局 事业单位公开招聘（rsj.huizhou.gov.cn/ywzt/sydwrsgl/） | ✅ 实测45条；翻页 index_{n}.html 共7页；附件有 .pdf/.xls/.docx |

6市+惠州共7个广东地市源。其余广东省考统一走 gd-gwy。
仍未探：深圳(无独立专栏/JS异步)、汕头、江门、中山、茂名。

## 三、广西（南宁+6地市）✅
| id | 名称 | 实测 |
|---|---|---|
| gx-sydw | 广西人事考试网 事业单位招聘（gxpta.com.cn/ksxm/sydwzpks/） | ✅ 3页命中19条；岗位表多为 .xls，专业为单列"专业" |
| gx-gwy | 广西公务员招录2026专题（/ksxm/gwyzlks/gx2026ndkslygwyxdszt/） | ✅ 1页命中31条（面试/成绩环节已过滤） |
| gx-nanning | 南宁人社局 tzgg | ✅ 7条（噪音较多，已加排除词） |
| gx-liuzhou | 柳州人社局 sydwzp/zpjz | ✅ 76条（TRS站，单引号href） |
| gx-guilin | 桂林人社局 xwzx/tzgg | ✅ 82条 |
| gx-wuzhou | 梧州人社局 sydwzp | ✅ 2条 |
| gx-yulin | 玉林人社局 sydwzK | ✅ 119条 |
| gx-beihai | 北海（门户 www.beihai.gov.cn 人社局） | ✅ 1条（rsj子域失效，改门户） |
| gx-qinzhou | 钦州（门户 www.qinzhou.gov.cn 事业单位开考招聘） | ✅ 35条（rsj子域失效，改门户） |

> 广西岗位表特点：表头常在 r3（前面有"附件1"标题行），专业单列，`_col_index_map` 已加"专业"兜底映射到本科+研究生两端。
> 未接入：百色(仅镜像4条)、贵港(全域DNS不可达)。

## 四、湖南（省人社厅+5地市）✅
| id | 名称 | 实测 |
|---|---|---|
| hn-sydw | 湖南人社厅 事业单位招聘（rst.hunan.gov.cn/rst/xxgk/zpzl/sydwzp/） | ✅ 3页命中30条 |
| hn-prov-rsksw | 湖南省级人事考试网栏目（rst.hunan.gov.cn/rst/hnrsksw/，**必须http，https有BAD_ECPOINT**） | ✅ 23条 |
| hn-changsha-sydw | 长沙人社局 事业单位招考 | ✅ 5条 |
| hn-changsha-gwy | 长沙人社局 公务员考试 | ✅ 9条 |
| hn-zhuzhou-sydw | 株洲人社局 c935 | ✅ 12条（翻页 pages/{n}.html，page_start=2） |
| hn-yueyang-rsks | 岳阳人社局人事考试（**GBK**，index_{n}.htm） | ✅ 24条 |
| hn-shaoyang-sydw | 邵阳人社局事业单位公开招聘（rlist_{n}.shtml） | ✅ 26条 |

> 未接入：衡阳/湘潭/常德/郴州（rsj 子域 DNS 失败或被 WAF/412 拦截）。湖南独立人事考试网 hunanpta.com 域名解析失败。

## 五、国考 ❌（待攻克）
| id | 名称 | 实测 |
|---|---|---|
| gk-scs | 国家公务员局 scs.gov.cn | ❌ 腾讯 EdgeOne JS 挑战 + 专题页 JS 异步渲染，静态抓取拿不到公告列表。enabled:false，暂靠省级站转载兜底 |

---

## 报名截止时间说明
- 每个公告详情页会用正则从正文提取「报名时间/报名截止」，写入 Excel 的「报名截止」列。
- **实测覆盖率：95%（664/697 岗位有截止时间）**。
  - 省考/事业单位集中招聘：100%；广西地市：约 82%；湖南地市：约 68%。
- 剩余约 5% 无截止的（湖南28+广西5），报名时间写在「附件 PDF/图片」或正文未明确（环境无 PDF 解析库），留空需人工点开公告链接核对。
- 已修复：①HTML 标签把数字切碎（`202<span>6</span>`）；②`应聘人员请于X至Y`、`报名时间为X至Y`（无冒号/带空格）等非标准句式漏识别。


---

## 已知局限
- **不走公众号**（微信反爬强，用户已同意暂不做）。
- 部分公告岗位表是图片/扫描件或 doc 格式表格（非表格），当前解析不出结构化行。
- "部分岗位修改报名条件一览表/取消岗位一览表"等补充公告会被解析出少量行；靠 seen 去重缓解。
- 报名截止时间：事业单位地市公告约 30–65% 可提取，其余写在附件 PDF/图片里，静态提取不到 → 留空需人工核对。
- 国考、部分市(深圳/衡阳等)尚未接入。
