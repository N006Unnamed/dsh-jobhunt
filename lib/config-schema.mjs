/**
 * config-schema.mjs — dsh-jobhunt Config 的 schemastery 定义。
 * 仅供 cordis.yml 默认值 / 存储 / 校验。真正的设置面板在 lib/client.js。
 */
export function jobhuntConfigSchema(z) {
  return z.object({
    scheduleEnabled: z.boolean().default(true).description('是否启用每日定时抓取'),
    scheduleTime: z.string().default('08:00').description('每日抓取时间 HH:MM'),
    maxAnnouncements: z.number().default(40).description('每次最多抓取公告数'),
    expandMajors: z.boolean().default(false).description('是否扩大专业范围（把电子信息/软件/智能等相近专业也纳入）'),
    cities: z.array(z.string()).default([]).description('城市范围（空=全部；可填 广东 / 广州 / 南宁 等）'),
    degrees: z.array(z.string()).default([]).description('学历范围（空=研究生+本科都要；可只留 研究生 / 本科）'),
    dateFrom: z.string().default('').description('只抓此日期之后发布的公告（YYYY-MM-DD，空=不限）'),
    dateTo: z.string().default('').description('只抓此日期之前发布的公告（YYYY-MM-DD，空=不限）'),
    outputDir: z.string().default('').description('Excel 输出目录（空=插件 data/output）'),
  });
}
