# 人事数据核对工作台

基于 Electron 的 Windows 桌面工具，用于 HR 日常数据核对与拆分：

- **考勤差异核对**：考勤机导出月报 vs 人工统计表，按人+日期输出迟到/早退/未打卡/请假差异，可导出差异报告与标注版人工表
- **表格差异比对**：逐字段对比（主键对齐）、工作簿逐格对比、文字摘要对比、站点综合对比（名称/地址/站长/单价/补贴/政策/首月）
- **薪资拆分**：工资表 + 明细表按专员拆成一人一份；支持纯明细表（骑手达标明细、前端核对、结算提成等）、空行清理、异常留档、完整性校验
- **入职漏斗**：截图 OCR 取数、粘贴文本解析、快照留存与入职率对比

## 目录结构

```
main.js / preload.js      Electron 主进程与预加载脚本
src/                      主窗口界面（Apple HIG 风格）
funnel-web/               入职漏斗网页版（本地桥接服务托管）
core/                     核心引擎
  excelload.js            统一工作簿读取（xlsx/xls/csv/编码/加密/损坏识别/WPS 清洗/缓存）
  citydict.js             城市词典与政策城市/站点名/文件名城市解析
  attendance.js           考勤差异核对
  tablediff.js            逐字段对比
  workbookdiff.js         工作簿逐格对比
  sitediff.js             站点综合对比
  salarysplit.js          薪资拆分
  ocr.js / funnel.js / funnel-bridge.js   OCR、漏斗统计与本地服务
  updater.js / cloudsync.js              在线更新、云文档缓存同步
  task-worker.js          后台工作线程入口（耗时任务不阻塞界面）
scripts/                  发布、回归测试与回归基线
build/                    安装器脚本与打包钩子
assets/ tessdata/         图标与 OCR 语言包（仓库只含 .gz；本地开发解压：`gzip -dk tessdata/*.gz`）
```

## 开发

```bash
npm install
npm start                # 启动开发版
npm test                 # 全量回归：136 项断言 + 5 组真实站点表基线（样本不存在时自动跳过）
npm run build            # 打包 64 位安装包到 dist/
```

## 发布

```bash
# 需要环境变量 GITEE_TOKEN；GitHub 令牌可放 scripts/.github-token 或环境变量 GITHUB_TOKEN
node scripts/release.js --version 1.0.58 --notes "【修复】xxx|【优化】yyy"
```

一次发布同时完成：Gitee Release（分卷附件，保留最近 3 个版本）→ GitHub Release（完整安装包 `Setup-<版本>.exe` + `version.json`，保留最近 3 个版本）→ 清理本地旧安装包（只留 `dist/` 最新版）。

## 说明

- `scripts/.github-token`、`dist/`、`node_modules/`、`cache/`、`data/` 等运行数据已在 `.gitignore` 中排除，不入库。
- 应用内更新默认读取 Gitee 的 `version.json`；GitHub 作为镜像发布渠道。
