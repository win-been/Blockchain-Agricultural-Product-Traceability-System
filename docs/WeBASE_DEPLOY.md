# WeBASE 部署与演示说明

## 环境

- WeBASE Web：`http://192.168.58.131:5000`
- WeBASE-Front：`http://192.168.58.131:5002/WeBASE-Front`
- 前置版本：`v3.1.1`
- 群组编号：`group0`
- Solidity 编译器：WeBASE-Front 内置 `0.8.11`

## 后台接口流程

1. 创建本地测试用户

   ```http
   GET /WeBASE-Front/privateKey?type=0&userName=lab_safety_demo&groupId=group0
   ```

2. 编译合约

   ```http
   POST /WeBASE-Front/contract/contractCompile
   Content-Type: application/json

   {
     "contractName": "LabSafetyLedger",
     "groupId": "group0",
     "solidityBase64": "<Base64 encoded LabSafetyLedger.sol>"
   }
   ```

3. 部署合约

   WeBASE-Front v3.1.1 需要先保存合约，获取 `contractId`。

   ```http
   POST /WeBASE-Front/contract/save
   Content-Type: application/json

   {
     "groupId": "group0",
     "contractName": "LabSafetyLedger",
     "contractPath": "/",
     "contractSource": "<Base64 encoded LabSafetyLedger.sol>",
     "contractAbi": "<compiled abi json string>",
     "bytecodeBin": "<compiled bytecode>",
     "version": "v1.0.0",
     "isWasm": false
   }
   ```

   ```http
   POST /WeBASE-Front/contract/deploy
   Content-Type: application/json

   {
     "groupId": "group0",
     "user": "<local test user address>",
     "contractName": "LabSafetyLedger",
     "contractPath": "/",
     "version": "v1.0.0",
     "abiInfo": [],
     "bytecodeBin": "<compiled bytecode>",
     "contractId": "<contract/save returned id>",
     "funcParam": [],
     "useAes": false,
     "isWasm": false
   }
   ```

4. 发送交易

   ```http
   POST /WeBASE-Front/trans/handle
   Content-Type: application/json

   {
     "groupId": "group0",
     "user": "<local test user address>",
     "contractName": "LabSafetyLedger",
     "contractPath": "/",
     "funcName": "registerChemical",
     "funcParam": [
       "CHEM-20260618-001",
       "无水乙醇",
       "易燃液体",
       "区块链安全实验室 A203",
       "陈老师"
     ],
     "contractAddress": "<deployed contract address>",
     "contractAbi": [],
     "useAes": false,
     "useCns": false,
     "cnsName": ""
   }
   ```

## 运行系统

```bash
npm start
```

浏览器访问 `http://localhost:8787`。

## 本次已部署信息

- 合约地址：`0x31ed5233b81c79d5adddeef991f531a9bbc2ad01`
- 合约仓库 ID：`1163`
- 本地测试用户：`0x7b1bb0dc2db5207bfba4409163d767dec6766ed8`
- 示例危化品编号：`CHEM-20260618-001`
- 登记危化品交易：`0x3edf092711026b70bc07a09cd14a0951ca4d8f6741e79c533574411685a45c2c`
- 异常巡检交易：`0x2050348e9b288310521bde706dba5fc3424ec26b71a7f90955bb80c45f037591`
