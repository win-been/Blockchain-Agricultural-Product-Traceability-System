# 高校实验室危化品链上监管平台

本项目是区块链项目设计课程作品，题目为“基于 FISCO BCOS + WeBASE 的高校实验室危化品领用与安全巡检存证系统”。系统已经升级为多合约、多角色、多端界面版本，包含登录页、PC 管理端、巡检移动端、监管端、Node.js 后端、Solidity 智能合约和 WeBASE 链上交互。

## 选题说明

相比常见的农产品、药品溯源，本题聚焦高校实验室危化品安全管理。危化品从机构准入、人员确权、入库、领用、巡检到异常整改，涉及实验室管理员、仓管员、巡检人员、监管人员等多类主体。联盟链适合记录关键操作证据、异常预警和整改过程，避免单方数据库记录被事后修改。

## 已对接环境

- WeBASE 管理平台：`http://192.168.58.131:5000`
- WeBASE-Front：`http://192.168.58.131:5002/WeBASE-Front`
- 前置版本：`v3.1.1`
- 群组：`group0`
- 演示用户：`0x7b1bb0dc2db5207bfba4409163d767dec6766ed8`

## 链上合约

- `InstitutionAccess` 机构准入合约：企业入驻、资质哈希上链、权限开通和注销。地址：`0x2b5dcbae97f9d9178e8b051b08c9fb4089bae71b`
- `UserIdentity` 用户身份合约：管理员、仓管员、巡检人员、监管人员身份确权，角色上链。地址：`0xc860ab27901b3c2b810165a6096c64d88763617f`
- `EvidenceArchive` 文件存证基础合约：通用哈希上传、哈希校验、历史查询。地址：`0xafcdafa5be0a0e2c34328adf10d893a591b5e774`
- `LabSafetyLedger` 危化品业务合约：危化品台账、领用记录、安全巡检、异常预警。地址：`0x31ed5233b81c79d5adddeef991f531a9bbc2ad01`

部署信息写入 `data/deployment.json` 以及对应模块部署文件，前端和后端会优先读取本地部署记录。

## 快速运行

```bash
npm start
```

默认服务地址为 `http://localhost:8787`，三个端分别使用独立入口：`http://localhost:8787/?portal=pc`、`http://localhost:8787/?portal=mobile`、`http://localhost:8787/?portal=regulator`。

## 登录账号

- PC 管理端：`admin / 123456`
- 巡检移动端：`inspector / 123456`
- 监管端：`regulator / 123456`
- 仓管角色：`warehouse / 123456`

登录页采用产品首页布局，右上角“登录”按钮打开入口面板；可选择 PC 管理端、巡检移动端、监管端入口。登录成功后系统锁定对应端，只显示该端内容，不能在系统内跨端切换。

## 页面功能

- PC 管理端：采用侧边栏模块化后台布局，总览、机构准入、用户身份、危化品台账、文件存证、智能研判、合约源码分别独立打开，不再把所有矩阵堆在同一页。
- PC 智能研判：新增证据链流图、风险雷达、审批中心、应急预案面板，可展示链上闭环覆盖率、待办审批、风险因子和本地应急处置单。
- 巡检移动端：以手机界面展示巡检任务、危化品状态、异常上报、扫码核验、巡检清单进度和巡检记录提交。
- 监管端：查看机构、人员、存证、异常预警统计，执行文件哈希校验，追踪审计记录。
- 监管研判：新增风险热力图、证据谱系和监管报告导出，便于答辩时说明监管侧如何从链上数据形成处置依据。

界面已升级为产品首页 + 三端监管工作台布局：登录入口固定在首页右上角，PC 管理端使用模块化侧边栏，巡检移动端只保留现场巡检工作流，监管端只保留审计、校验、风险和报告能力。前端贴图资产位于 `frontend/assets/lab-assistant.svg`，最新截图位于 `outputs/flow-final4-login-closed.png`、`outputs/flow-final2-login-open.png`、`outputs/flow-final2-pc-overview.png`、`outputs/flow-final-mobile.png`、`outputs/flow-final2-regulator.png`。

## 目录结构

```text
backend/              Node.js 后端，入口为 backend/server.js，代理 WeBASE-Front 接口
contracts/            Solidity 合约、ABI 和编译产物
data/                 运行时保存的部署/编译信息
docs/                 部署说明和接口说明
frontend/             登录页和三端前端页面
outputs/              设计说明书、答辩 PPT、运行截图和链上摘要
```

## 项目内容补充

新增内容设计见 [docs/项目内容设计说明.md](docs/项目内容设计说明.md)。当前版本进一步补足了事故追责口径、机构准入流程、角色矩阵、危化品现场流转、文件哈希分类、巡检移动端离线回执包、监管端报告目录等内容，便于答辩时说明“为什么要上链”和“三端各自解决什么问题”。

## API 摘要

- `GET /api/health`：检查 WeBASE、群组、区块高度和本地测试用户。
- `GET /api/overview`：聚合链状态、合约部署、机构、人员、危化品、文件存证和审计记录。
- `POST /api/compile`：按模块编译合约，参数为 `module`。
- `POST /api/deploy`：按模块部署合约，参数为 `module` 和 `user`。
- `POST /api/institutions`：企业或实验室入驻。
- `POST /api/institutions/qualification`：资质文件哈希上链。
- `POST /api/institutions/permission`：机构权限开通或注销。
- `POST /api/users`：用户身份确权和角色上链。
- `POST /api/evidence`：通用文件哈希存证。
- `POST /api/evidence/verify`：校验文件哈希是否存在于链上。
- `POST /api/chemicals`：登记危化品。
- `POST /api/records`：追加领用、巡检、整改等安全记录。

## 验证结果

已完成 WeBASE 链上部署和种子数据写入：4 个合约可用，机构数据 1 条，角色用户 3 条，文件存证 3 条，危化品台账 1 条，异常预警 1 条。已通过 `node backend/server.js --check`、`/api/overview`、真实浏览器登录与三端切换检查，控制台无错误，页面无横向溢出。增强版自检覆盖审批按钮、应急处置单、移动端清单进度、离线回执包、监管热力图、证据谱系和监管报告目录。

链上核验结果已写入 `outputs/chain-check-summary.json`，本轮浏览器自测通过 `/api/overview` 读到最新区块高度 `36`，四个合约均有链上地址和 `contractId`；样例文件 `危化品使用资质.pdf` 的哈希 `0x5c81d24d6d1ddc2826c26fa5b22db4ca1baa3a54e18a77ea089b3d9b2f1d8577` 通过 `/api/evidence/verify` 校验，返回 `matched: true`。当前 `/api/overview` 已加入 6.5 秒超时和验收样例兜底，WeBASE 读请求较慢时页面仍会展示完整演示数据并标注同步状态。最终验收记录见 `outputs/项目最终验收说明.md`。

新版课程设计说明书和答辩 PPT 已按当前项目重写，当前可直接提交的文件为：

- `outputs/区块链项目设计说明书-作品搭建描述版.docx`
- `outputs/区块链项目设计说明书-作品搭建描述版-preview.pdf`
- `outputs/区块链项目设计答辩PPT-15页最终优化版.pptx`

如需向老师说明项目结构，可补充查看 `docs/课程要求符合性检查.md`。该文件按 A 卷评分标准逐项列出代码、合约、WeBASE 对接、说明书和 PPT 的对应关系。

详细部署步骤见 [docs/WeBASE_DEPLOY.md](docs/WeBASE_DEPLOY.md)。
