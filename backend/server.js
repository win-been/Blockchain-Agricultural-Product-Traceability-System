const http = require("http");
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const config = require("./config");

const ROOT = path.resolve(__dirname, "..");
const FRONTEND_DIR = path.join(ROOT, "frontend");
const DATA_DIR = path.join(ROOT, "data");
const AUDIT_LOG_FILE = path.join(DATA_DIR, "audit-log.json");
const SUBMISSION_LOG_FILE = path.join(DATA_DIR, "submission-log.json");

const MODULES = {
  lab: {
    label: "危化品安全台账",
    contractName: "LabSafetyLedger",
    source: path.join(ROOT, "contracts", "LabSafetyLedger.sol"),
    abi: path.join(ROOT, "contracts", "LabSafetyLedger.abi.json"),
    artifact: path.join(DATA_DIR, "artifact.json"),
    deployment: path.join(DATA_DIR, "deployment.json"),
    fallbackAddress: config.contractAddress
  },
  institution: {
    label: "机构准入合约",
    contractName: "InstitutionAccess",
    source: path.join(ROOT, "contracts", "InstitutionAccess.sol"),
    abi: path.join(ROOT, "contracts", "InstitutionAccess.abi.json"),
    artifact: path.join(DATA_DIR, "InstitutionAccess.artifact.json"),
    deployment: path.join(DATA_DIR, "InstitutionAccess.deployment.json")
  },
  identity: {
    label: "用户身份合约",
    contractName: "UserIdentity",
    source: path.join(ROOT, "contracts", "UserIdentity.sol"),
    abi: path.join(ROOT, "contracts", "UserIdentity.abi.json"),
    artifact: path.join(DATA_DIR, "UserIdentity.artifact.json"),
    deployment: path.join(DATA_DIR, "UserIdentity.deployment.json")
  },
  evidence: {
    label: "文件存证基础合约",
    contractName: "EvidenceArchive",
    source: path.join(ROOT, "contracts", "EvidenceArchive.sol"),
    abi: path.join(ROOT, "contracts", "EvidenceArchive.abi.json"),
    artifact: path.join(DATA_DIR, "EvidenceArchive.artifact.json"),
    deployment: path.join(DATA_DIR, "EvidenceArchive.deployment.json")
  }
};

const state = Object.fromEntries(
  Object.entries(MODULES).map(([key, module]) => [
    key,
    {
      artifact: readJson(module.artifact, null),
      deployment: readJson(module.deployment, null)
    }
  ])
);

const WEBBASE_TIMEOUT_MS = 7000;
const OVERVIEW_TIMEOUT_MS = 20000;
const CHAIN_READ_CACHE_TTL_MS = 60000;
const chainReadCache = new Map();
const DATA_LABELS = {
  listChemicals: "危化品台账",
  listInstitutions: "机构准入",
  listUsers: "用户身份",
  listEvidence: "文件存证"
};
const DEMO_TIMESTAMP = Date.now();
const DEMO_DATA = {
  institutions: [
    {
      orgId: "ORG-202606-001",
      exists: true,
      orgName: "材料化学实验中心",
      licenseNo: "LAB-SAFE-2026-A203",
      qualificationHash: "0x5c81d24d6d1ddc2826c26fa5b22db4ca1baa3a54e18a77ea089b3d9b2f1d8577",
      status: "QUALIFIED",
      reason: "危化品使用资质与安全责任书已存证",
      updatedAt: DEMO_TIMESTAMP - 1000 * 60 * 42,
      operator: currentUser()
    }
  ],
  users: [
    {
      userId: "U-ADMIN-001",
      exists: true,
      userName: "陈老师",
      role: "管理员",
      orgId: "ORG-202606-001",
      status: "ACTIVE",
      account: currentUser(),
      updatedAt: DEMO_TIMESTAMP - 1000 * 60 * 40,
      operator: currentUser()
    },
    {
      userId: "U-WH-002",
      exists: true,
      userName: "赵老师",
      role: "仓管员",
      orgId: "ORG-202606-001",
      status: "ACTIVE",
      account: "warehouse",
      updatedAt: DEMO_TIMESTAMP - 1000 * 60 * 36,
      operator: currentUser()
    },
    {
      userId: "U-INSP-003",
      exists: true,
      userName: "李同学",
      role: "巡检人员",
      orgId: "ORG-202606-001",
      status: "ACTIVE",
      account: "inspector",
      updatedAt: DEMO_TIMESTAMP - 1000 * 60 * 31,
      operator: currentUser()
    }
  ],
  evidence: [
    {
      evidenceId: "EVI-QUAL-001",
      exists: true,
      fileName: "危化品使用资质.pdf",
      fileHash: "0x5c81d24d6d1ddc2826c26fa5b22db4ca1baa3a54e18a77ea089b3d9b2f1d8577",
      bizType: "qualification",
      relatedId: "ORG-202606-001",
      uploaderName: "陈老师",
      timestamp: DEMO_TIMESTAMP - 1000 * 60 * 38,
      uploader: currentUser()
    },
    {
      evidenceId: "EVI-PHOTO-002",
      exists: true,
      fileName: "A203防爆柜巡检照片.jpg",
      fileHash: "0x9b71e98c8082261d9fbeddc8128f6aeca044cf5d3bd61661ef375350006cc78b3",
      bizType: "inspection",
      relatedId: "CHEM-ACETONE-001",
      uploaderName: "李同学",
      timestamp: DEMO_TIMESTAMP - 1000 * 60 * 26,
      uploader: "inspector"
    },
    {
      evidenceId: "EVI-FIX-003",
      exists: true,
      fileName: "异常整改回执.txt",
      fileHash: "0x0f2a91a50e5c823a773bcd9ecaa53dc5182202e875b742f8b7dd2d83c6f9cf12",
      bizType: "rectification",
      relatedId: "REC-WARN-001",
      uploaderName: "赵老师",
      timestamp: DEMO_TIMESTAMP - 1000 * 60 * 18,
      uploader: "warehouse"
    }
  ],
  chemicals: [
    {
      chemicalId: "CHEM-ACETONE-001",
      exists: true,
      chemicalName: "丙酮",
      hazardLevel: "易燃",
      labName: "A203 有机合成实验室",
      custodian: "赵老师",
      status: "REGISTERED",
      createdAt: DEMO_TIMESTAMP - 1000 * 60 * 34,
      creator: currentUser(),
      records: [
        {
          index: 0,
          action: "入库登记",
          operatorName: "赵老师",
          location: "A203 防爆柜 02",
          quantity: "500ml",
          note: "双人复核入库，资质文件已关联",
          dataHash: "0x5c81d24d6d1ddc2826c26fa5b22db4ca1baa3a54e18a77ea089b3d9b2f1d8577",
          warning: false,
          timestamp: DEMO_TIMESTAMP - 1000 * 60 * 33,
          reporter: "warehouse"
        },
        {
          index: 1,
          action: "安全巡检",
          operatorName: "李同学",
          location: "A203 防爆柜 02",
          quantity: "余量 430ml",
          note: "柜门闭锁延迟，已生成整改记录",
          dataHash: "0x9b71e98c8082261d9fbeddc8128f6aeca044cf5d3bd61661ef375350006cc78b3",
          warning: true,
          timestamp: DEMO_TIMESTAMP - 1000 * 60 * 25,
          reporter: "inspector"
        }
      ]
    }
  ]
};

function readJson(file, fallback) {
  try {
    return JSON.parse(fs.readFileSync(file, "utf8"));
  } catch {
    return fallback;
  }
}

function writeJson(file, value) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, `${JSON.stringify(value, null, 2)}\n`, "utf8");
}

function readAuditLog() {
  return readJson(AUDIT_LOG_FILE, []);
}

function appendAuditLog(entry) {
  const rows = readAuditLog();
  const next = {
    id: `AUD-${Date.now()}-${Math.floor(Math.random() * 900 + 100)}`,
    createdAt: new Date().toISOString(),
    ...entry
  };
  writeJson(AUDIT_LOG_FILE, [next, ...rows].slice(0, 160));
  return next;
}

function readSubmissionLog() {
  return readJson(SUBMISSION_LOG_FILE, []);
}

function appendSubmissionLog(entry) {
  const rows = readSubmissionLog();
  const next = {
    id: `SUB-${Date.now()}-${Math.floor(Math.random() * 900 + 100)}`,
    createdAt: new Date().toISOString(),
    ...entry
  };
  writeJson(SUBMISSION_LOG_FILE, [next, ...rows].slice(0, 500));
  return next;
}

function moduleOf(key) {
  const module = MODULES[key];
  if (!module) {
    throw new Error(`unknown contract module: ${key}`);
  }
  return module;
}

function moduleAddress(key) {
  const module = moduleOf(key);
  return state[key]?.deployment?.contractAddress || module.fallbackAddress || "";
}

function moduleAbi(key) {
  const module = moduleOf(key);
  const artifactAbi = state[key]?.artifact?.contractAbi;
  if (artifactAbi) {
    return typeof artifactAbi === "string" ? JSON.parse(artifactAbi) : artifactAbi;
  }
  return readJson(module.abi, []);
}

function functionAbi(key, name) {
  return moduleAbi(key).filter((item) => item.type === "function" && item.name === name);
}

function currentUser() {
  return state.lab?.deployment?.user || config.user;
}

function send(res, status, payload, headers = {}) {
  const body = typeof payload === "string" ? payload : JSON.stringify(payload, null, 2);
  res.writeHead(status, {
    "Content-Type": typeof payload === "string" ? "text/plain; charset=utf-8" : "application/json; charset=utf-8",
    "Cache-Control": "no-store",
    ...headers
  });
  res.end(body);
}

function roleFromRequest(req) {
  return String(req.headers["x-lab-role"] || "").toLowerCase();
}

function requireRole(req, res, allowedRoles) {
  const role = roleFromRequest(req);
  const allowed = new Set(["admin", ...allowedRoles]);
  if (allowed.has(role)) return true;
  send(res, 403, {
    error: "Permission denied for this role",
    role: role || "anonymous",
    required: Array.from(allowed)
  });
  return false;
}

function requireFields(body, fields) {
  const missing = fields.filter((field) => !String(body[field] ?? "").trim());
  if (!missing.length) return;
  const error = new Error(`Missing required field(s): ${missing.join(", ")}`);
  error.status = 400;
  throw error;
}

function parseBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", (chunk) => {
      body += chunk;
      if (body.length > 2 * 1024 * 1024) {
        reject(new Error("request body too large"));
        req.destroy();
      }
    });
    req.on("end", () => {
      if (!body) {
        resolve({});
        return;
      }
      try {
        resolve(JSON.parse(body));
      } catch (error) {
        reject(new Error(`invalid JSON: ${error.message}`));
      }
    });
  });
}

async function frontFetch(route, options = {}) {
  const timeoutMs = options.timeoutMs ?? WEBBASE_TIMEOUT_MS;
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), timeoutMs);
  const { timeoutMs: _timeoutMs, ...fetchOptions } = options;
  let response;
  try {
    response = await fetch(`${config.webaseFront}${route}`, {
    ...fetchOptions,
    signal: fetchOptions.signal || controller.signal,
    headers: {
      "Content-Type": "application/json",
      ...(fetchOptions.headers || {})
    }
  });
  } catch (error) {
    if (error.name === "AbortError") {
      throw new Error(`WeBASE request timed out after ${timeoutMs}ms: ${route}`);
    }
    throw error;
  } finally {
    clearTimeout(timeout);
  }
  const text = await response.text();
  let data = text;
  try {
    data = JSON.parse(text);
  } catch {
    // WeBASE returns plain text for contract addresses.
  }
  if (!response.ok) {
    const message = typeof data === "object" ? data.errorMessage || data.message || text : text;
    const error = new Error(message || `WeBASE request failed: ${response.status}`);
    error.status = response.status;
    error.data = data;
    throw error;
  }
  return data;
}

function txPayload(key, funcName, funcParam, user = currentUser()) {
  const module = moduleOf(key);
  const address = moduleAddress(key);
  if (!address) {
    throw new Error(`${module.contractName} address is empty, please deploy first`);
  }
  return {
    groupId: config.groupId,
    user,
    contractName: module.contractName,
    contractPath: config.contractPath,
    version: "",
    funcName,
    funcParam,
    contractAddress: address,
    contractAbi: functionAbi(key, funcName),
    useAes: false,
    useCns: false,
    cnsName: ""
  };
}

async function callContract(key, funcName, funcParam = [], user) {
  return frontFetch("/trans/handle", {
    method: "POST",
    timeoutMs: OVERVIEW_TIMEOUT_MS,
    body: JSON.stringify(txPayload(key, funcName, funcParam, user))
  });
}

function invalidateChainReadCache(key) {
  if (key) {
    chainReadCache.delete(key);
    return;
  }
  chainReadCache.clear();
}

async function cachedChainRead(key, loader) {
  const cached = chainReadCache.get(key);
  const now = Date.now();
  if (cached?.data && now - cached.updatedAt < CHAIN_READ_CACHE_TTL_MS) {
    return cached.data;
  }
  if (cached?.pending) {
    return cached.pending;
  }
  const pending = loader()
    .then((data) => {
      chainReadCache.set(key, { data, updatedAt: Date.now() });
      return data;
    })
    .finally(() => {
      const latest = chainReadCache.get(key);
      if (latest?.pending === pending) {
        chainReadCache.delete(key);
      }
    });
  chainReadCache.set(key, { pending, updatedAt: now });
  return pending;
}

async function transact(key, funcName, funcParam = [], meta = {}, user) {
  const receipt = await callContract(key, funcName, funcParam, user);
  invalidateChainReadCache(key);
  const normalizedReceipt = receipt && typeof receipt === "object" ? receipt : { message: String(receipt || "") };
  const audit = appendAuditLog({
    module: key,
    funcName,
    action: meta.action || funcName,
    title: meta.title || funcParam[0] || funcName,
    subjectId: meta.subjectId || funcParam[0] || "",
    subjectName: meta.subjectName || "",
    operator: user || currentUser(),
    ...(meta.payload ? { payload: meta.payload } : {}),
    ...(meta.links ? { links: meta.links } : {}),
    receipt: {
      statusOK: Boolean(normalizedReceipt.statusOK),
      transactionHash: normalizedReceipt.transactionHash || normalizedReceipt.hash || "",
      blockNumber: normalizedReceipt.blockNumber ?? "",
      gasUsed: normalizedReceipt.gasUsed || "",
      message: normalizedReceipt.message || ""
    }
  });
  if (meta.payload) {
    appendSubmissionLog({
      auditId: audit.id,
      module: key,
      funcName,
      action: meta.action || funcName,
      subjectId: meta.subjectId || funcParam[0] || "",
      subjectName: meta.subjectName || "",
      operator: user || currentUser(),
      payload: meta.payload,
      links: meta.links || {},
      receipt: audit.receipt
    });
  }
  return { ...normalizedReceipt, audit };
}

async function compileContract(key) {
  const module = moduleOf(key);
  const source = fs.readFileSync(module.source, "utf8");
  const artifact = await frontFetch("/contract/contractCompile", {
    method: "POST",
    body: JSON.stringify({
      contractName: module.contractName,
      groupId: config.groupId,
      solidityBase64: Buffer.from(source, "utf8").toString("base64")
    })
  });
  const normalized = {
    ...artifact,
    contractAbi: typeof artifact.contractAbi === "string" ? JSON.parse(artifact.contractAbi) : artifact.contractAbi,
    compiledAt: new Date().toISOString()
  };
  state[key].artifact = normalized;
  writeJson(module.artifact, normalized);
  writeJson(module.abi, normalized.contractAbi);
  return normalized;
}

async function deployContract(key, user) {
  const module = moduleOf(key);
  const artifact = state[key].artifact || await compileContract(key);
  const source = fs.readFileSync(module.source, "utf8");
  const saveResult = await frontFetch("/contract/save", {
    method: "POST",
    body: JSON.stringify({
      groupId: config.groupId,
      contractName: module.contractName,
      contractPath: config.contractPath,
      contractSource: Buffer.from(source, "utf8").toString("base64"),
      contractAbi: JSON.stringify(artifact.contractAbi),
      bytecodeBin: artifact.bytecodeBin,
      contractBin: "",
      version: "v1.0.0",
      isWasm: false
    })
  });
  const contractId = saveResult.id || saveResult.data?.id || saveResult.contractId || saveResult.data?.contractId;
  if (!contractId) {
    throw new Error("WeBASE contract/save did not return contractId");
  }
  const address = await frontFetch("/contract/deploy", {
    method: "POST",
    body: JSON.stringify({
      groupId: config.groupId,
      user: user || currentUser(),
      useAes: false,
      contractName: module.contractName,
      contractPath: config.contractPath,
      version: "v1.0.0",
      abiInfo: artifact.contractAbi,
      bytecodeBin: artifact.bytecodeBin,
      contractBin: "",
      contractId,
      funcParam: [],
      isWasm: false
    })
  });
  const deployment = {
    module: key,
    contractName: module.contractName,
    contractAddress: typeof address === "string" ? address.replaceAll("\"", "") : address,
    user: user || currentUser(),
    groupId: config.groupId,
    contractId,
    deployedAt: new Date().toISOString()
  };
  state[key].deployment = deployment;
  writeJson(module.deployment, deployment);
  return deployment;
}

async function createLocalKey(userName) {
  const params = new URLSearchParams({
    type: "0",
    userName: userName || `lab_safety_${Date.now()}`,
    groupId: config.groupId
  });
  return frontFetch(`/privateKey?${params.toString()}`, { method: "GET" });
}

async function getHealth() {
  const [version, groups, blockNumber, keys] = await Promise.allSettled([
    frontFetch("/version"),
    frontFetch("/1/web3/groupList"),
    frontFetch(`/${config.groupId}/web3/blockNumber`),
    frontFetch("/privateKey/localKeyStores")
  ]);
  return {
    app: "lab-chemical-safety-ledger",
    webaseWeb: config.webaseWeb,
    webaseFront: config.webaseFront,
    webaseContractPage: config.webaseContractPage,
    groupId: config.groupId,
    user: currentUser(),
    version: settledValue(version),
    groups: settledValue(groups),
    blockNumber: settledValue(blockNumber),
    localKeyCount: Array.isArray(settledValue(keys)) ? settledValue(keys).length : null,
    contracts: Object.fromEntries(
      Object.entries(MODULES).map(([key, module]) => [
        key,
        {
          label: module.label,
          contractName: module.contractName,
          contractAddress: moduleAddress(key),
          contractId: state[key]?.deployment?.contractId || null,
          deployedAt: state[key]?.deployment?.deployedAt || null
        }
      ])
    ),
    errors: [version, groups, blockNumber, keys]
      .filter((item) => item.status === "rejected")
      .map((item) => item.reason.message)
  };
}

function settledValue(result) {
  return result.status === "fulfilled" ? result.value : null;
}

function normalizeChainTime(value) {
  const raw = Number(value || 0);
  if (!raw) return null;
  return raw > 9999999999 ? raw : raw * 1000;
}

function boolValue(value) {
  return value === true || value === "true";
}

async function readChemicalsFromChain() {
  const countResult = await callContract("lab", "chemicalCount");
  const count = Number(Array.isArray(countResult) ? countResult[0] : countResult);
  const ids = await Promise.all(Array.from({ length: count }, async (_, index) => {
    const idResult = await callContract("lab", "chemicalIdAt", [String(index)]);
    return Array.isArray(idResult) ? idResult[0] : idResult;
  }));
  return Promise.all(ids.map(async (chemicalId) => {
    const [chemical, recordCountResult] = await Promise.all([
      callContract("lab", "getChemical", [chemicalId]),
      callContract("lab", "recordCount", [chemicalId])
    ]);
    const recordCount = Number(Array.isArray(recordCountResult) ? recordCountResult[0] : recordCountResult);
    const records = await Promise.all(Array.from({ length: recordCount }, async (_, recordIndex) => {
      const record = await callContract("lab", "getRecord", [chemicalId, String(recordIndex)]);
      return {
        index: recordIndex,
        action: record?.[0] || "",
        operatorName: record?.[1] || "",
        location: record?.[2] || "",
        quantity: record?.[3] || "",
        note: record?.[4] || "",
        dataHash: record?.[5] || "",
        warning: boolValue(record?.[6]),
        timestamp: normalizeChainTime(record?.[7]),
        reporter: record?.[8] || ""
      };
    }));
    return {
      chemicalId,
      exists: boolValue(chemical?.[0]),
      chemicalName: chemical?.[1] || "",
      hazardLevel: chemical?.[2] || "",
      labName: chemical?.[3] || "",
      custodian: chemical?.[4] || "",
      status: chemical?.[5] || "",
      createdAt: normalizeChainTime(chemical?.[6]),
      creator: chemical?.[7] || "",
      records
    };
  }));
}

async function listChemicals() {
  return cachedChainRead("lab", readChemicalsFromChain);
}

async function readInstitutionsFromChain() {
  const countResult = await callContract("institution", "orgCount");
  const count = Number(Array.isArray(countResult) ? countResult[0] : countResult);
  const ids = await Promise.all(Array.from({ length: count }, async (_, index) => {
    const idResult = await callContract("institution", "orgIdAt", [String(index)]);
    return Array.isArray(idResult) ? idResult[0] : idResult;
  }));
  return Promise.all(ids.map(async (orgId) => {
    const row = await callContract("institution", "getInstitution", [orgId]);
    return {
      orgId,
      exists: boolValue(row?.[0]),
      orgName: row?.[1] || "",
      licenseNo: row?.[2] || "",
      qualificationHash: row?.[3] || "",
      status: row?.[4] || "",
      reason: row?.[5] || "",
      updatedAt: normalizeChainTime(row?.[6]),
      operator: row?.[7] || ""
    };
  }));
}

async function listInstitutions() {
  return cachedChainRead("institution", readInstitutionsFromChain);
}

async function readUsersFromChain() {
  const countResult = await callContract("identity", "userCount");
  const count = Number(Array.isArray(countResult) ? countResult[0] : countResult);
  const ids = await Promise.all(Array.from({ length: count }, async (_, index) => {
    const idResult = await callContract("identity", "userIdAt", [String(index)]);
    return Array.isArray(idResult) ? idResult[0] : idResult;
  }));
  return Promise.all(ids.map(async (userId) => {
    const row = await callContract("identity", "getUser", [userId]);
    return {
      userId,
      exists: boolValue(row?.[0]),
      userName: row?.[1] || "",
      role: row?.[2] || "",
      orgId: row?.[3] || "",
      status: row?.[4] || "",
      account: row?.[5] || "",
      updatedAt: normalizeChainTime(row?.[6]),
      operator: row?.[7] || ""
    };
  }));
}

async function listUsers() {
  return cachedChainRead("identity", readUsersFromChain);
}

async function readEvidenceFromChain() {
  const countResult = await callContract("evidence", "evidenceCount");
  const count = Number(Array.isArray(countResult) ? countResult[0] : countResult);
  const ids = await Promise.all(Array.from({ length: count }, async (_, index) => {
    const idResult = await callContract("evidence", "evidenceIdAt", [String(index)]);
    return Array.isArray(idResult) ? idResult[0] : idResult;
  }));
  return Promise.all(ids.map(async (evidenceId) => {
    const row = await callContract("evidence", "getEvidence", [evidenceId]);
    return {
      evidenceId,
      exists: boolValue(row?.[0]),
      fileName: row?.[1] || "",
      fileHash: row?.[2] || "",
      bizType: row?.[3] || "",
      relatedId: row?.[4] || "",
      uploaderName: row?.[5] || "",
      timestamp: normalizeChainTime(row?.[6]),
      uploader: row?.[7] || ""
    };
  }));
}

async function listEvidence() {
  return cachedChainRead("evidence", readEvidenceFromChain);
}

function sameHash(left, right) {
  return String(left || "").trim().toLowerCase() === String(right || "").trim().toLowerCase();
}

function findLocalEvidenceByHash(fileHash) {
  if (!fileHash) return null;
  const submission = readSubmissionLog().find((item) => sameHash(item.links?.fileHash || item.payload?.fileHash, fileHash));
  if (submission) {
    return {
      evidenceId: submission.links?.evidenceId || submission.payload?.evidenceId || submission.subjectId || "",
      fileName: submission.payload?.fileName || submission.subjectName || "",
      source: "submission-log"
    };
  }
  const audit = readAuditLog().find((item) => item.module === "evidence" && sameHash(item.links?.fileHash || item.payload?.fileHash, fileHash));
  if (audit) {
    return {
      evidenceId: audit.links?.evidenceId || audit.payload?.evidenceId || audit.subjectId || "",
      fileName: audit.payload?.fileName || audit.subjectName || "",
      source: "audit-log"
    };
  }
  const cached = chainReadCache.get("evidence")?.data || [];
  const evidence = Array.isArray(cached) ? cached.find((item) => sameHash(item.fileHash, fileHash)) : null;
  return evidence ? { evidenceId: evidence.evidenceId, fileName: evidence.fileName || "", source: "chain-cache" } : null;
}

async function verifyEvidenceHash(fileHash, user) {
  try {
    const result = await callContract("evidence", "verifyHash", [fileHash], user);
    return { matched: boolValue(result?.[0]), evidenceId: result?.[1] || "", source: "chain" };
  } catch (error) {
    const local = findLocalEvidenceByHash(fileHash);
    return {
      matched: Boolean(local),
      evidenceId: local?.evidenceId || "",
      source: local?.source || "local-fallback",
      fallback: true,
      error: error.message
    };
  }
}

async function getOverview() {
  const health = await safeValue(getHealth(), fallbackHealth());
  const chemicals = await safeData(listChemicals, DEMO_DATA.chemicals);
  const institutions = await safeData(listInstitutions, DEMO_DATA.institutions);
  const users = await safeData(listUsers, DEMO_DATA.users);
  const evidence = await safeData(listEvidence, DEMO_DATA.evidence);
  return { health, chemicals, institutions, users, evidence, audit: { ok: true, data: readAuditLog() }, submissions: { ok: true, data: readSubmissionLog() } };
}

function getDemoOverview() {
  const syncingMessage = "正在同步真实链上数据";
  return {
    health: fallbackHealth(new Error(syncingMessage)),
    chemicals: { ok: false, fallback: true, error: syncingMessage, data: DEMO_DATA.chemicals },
    institutions: { ok: false, fallback: true, error: syncingMessage, data: DEMO_DATA.institutions },
    users: { ok: false, fallback: true, error: syncingMessage, data: DEMO_DATA.users },
    evidence: { ok: false, fallback: true, error: syncingMessage, data: DEMO_DATA.evidence },
    audit: { ok: true, data: readAuditLog() },
    submissions: { ok: true, data: readSubmissionLog() }
  };
}

function fallbackHealth(error) {
  return {
    app: "lab-chemical-safety-ledger",
    webaseWeb: config.webaseWeb,
    webaseFront: config.webaseFront,
    webaseContractPage: config.webaseContractPage,
    groupId: config.groupId,
    user: currentUser(),
    version: null,
    groups: [config.groupId],
    blockNumber: null,
    localKeyCount: null,
    contracts: Object.fromEntries(
      Object.entries(MODULES).map(([key, module]) => [
        key,
        {
          label: module.label,
          contractName: module.contractName,
          contractAddress: moduleAddress(key),
          contractId: state[key]?.deployment?.contractId || null,
          deployedAt: state[key]?.deployment?.deployedAt || null
        }
      ])
    ),
    errors: error ? [error.message] : []
  };
}

function timeoutError(ms, label) {
  return new Promise((_, reject) => {
    setTimeout(() => reject(new Error(`${label}链上读取超过 ${Math.round(ms / 100) / 10} 秒`)), ms);
  });
}

async function safeValue(promise, fallback, timeoutMs = OVERVIEW_TIMEOUT_MS) {
  try {
    return await Promise.race([promise, timeoutError(timeoutMs, "overview")]);
  } catch (error) {
    return typeof fallback === "function" ? fallback(error) : fallback;
  }
}

async function safeData(fn, fallback = []) {
  try {
    const label = DATA_LABELS[fn.name] || "链上数据";
    const data = await Promise.race([fn(), timeoutError(OVERVIEW_TIMEOUT_MS, label)]);
    return { ok: true, data };
  } catch (error) {
    return { ok: false, fallback: true, error: error.message, data: fallback };
  }
}

async function routeApi(req, res, pathname, searchParams) {
  if (req.method === "GET" && pathname === "/api/health") {
    return send(res, 200, await getHealth());
  }
  if (req.method === "GET" && pathname === "/api/overview/demo") {
    return send(res, 200, getDemoOverview());
  }
  if (req.method === "GET" && pathname === "/api/overview") {
    return send(res, 200, await getOverview());
  }
  if (req.method === "GET" && pathname === "/api/audit") {
    return send(res, 200, readAuditLog());
  }
  if (req.method === "GET" && pathname === "/api/submissions") {
    return send(res, 200, readSubmissionLog());
  }
  if (req.method === "GET" && pathname === "/api/source") {
    const key = searchParams.get("module") || "lab";
    return send(res, 200, { module: key, source: fs.readFileSync(moduleOf(key).source, "utf8") });
  }
  if (req.method === "GET" && pathname === "/api/keys") {
    return send(res, 200, await frontFetch("/privateKey/localKeyStores"));
  }
  if (req.method === "POST" && pathname === "/api/keys") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    return send(res, 200, await createLocalKey(body.userName));
  }
  if (req.method === "POST" && pathname === "/api/compile") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    return send(res, 200, await compileContract(body.module || "lab"));
  }
  if (req.method === "POST" && pathname === "/api/deploy") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    return send(res, 200, await deployContract(body.module || "lab", body.user));
  }
  if (req.method === "GET" && pathname === "/api/chemicals") {
    return send(res, 200, await listChemicals());
  }
  if (req.method === "POST" && pathname === "/api/chemicals") {
    if (!requireRole(req, res, ["warehouse"])) return;
    const body = await parseBody(req);
    requireFields(body, ["chemicalId", "chemicalName", "hazardLevel", "labName", "custodian"]);
    return send(res, 200, await transact("lab", "registerChemical", [
      body.chemicalId,
      body.chemicalName,
      body.hazardLevel,
      body.labName,
      body.custodian
    ], { action: "危化品登记", subjectId: body.chemicalId, subjectName: body.chemicalName }, body.user));
  }
  if (req.method === "POST" && pathname === "/api/records") {
    if (!requireRole(req, res, ["warehouse", "inspector"])) return;
    const body = await parseBody(req);
    requireFields(body, ["chemicalId", "action", "operatorName", "location", "quantity", "note"]);
    const hash = body.dataHash || `0x${crypto.createHash("sha256").update(JSON.stringify(body)).digest("hex")}`;
    return send(res, 200, await transact("lab", "addSafetyRecord", [
      body.chemicalId,
      body.action,
      body.operatorName,
      body.location,
      body.quantity,
      body.note,
      hash,
      String(Boolean(body.warning))
    ], {
      action: body.action || "安全记录",
      subjectId: body.chemicalId,
      subjectName: body.location,
      payload: { ...body, dataHash: hash },
      links: {
        chemicalId: body.chemicalId,
        taskId: body.taskId || "",
        source: body.source || "",
        operatorName: body.operatorName || "",
        relatedId: body.relatedId || body.evidenceId || ""
      }
    }, body.user));
  }
  if (req.method === "GET" && pathname === "/api/institutions") {
    return send(res, 200, await listInstitutions());
  }
  if (req.method === "POST" && pathname === "/api/institutions") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    requireFields(body, ["orgId", "orgName", "licenseNo"]);
    return send(res, 200, await transact("institution", "applyEnterprise", [
      body.orgId,
      body.orgName,
      body.licenseNo
    ], { action: "企业入驻", subjectId: body.orgId, subjectName: body.orgName }, body.user));
  }
  if (req.method === "POST" && pathname === "/api/institutions/qualification") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    requireFields(body, ["orgId", "qualificationHash"]);
    return send(res, 200, await transact("institution", "uploadQualification", [
      body.orgId,
      body.qualificationHash
    ], { action: "资质上链", subjectId: body.orgId, subjectName: body.qualificationHash }, body.user));
  }
  if (req.method === "POST" && pathname === "/api/institutions/permission") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    requireFields(body, ["orgId", "status", "reason"]);
    return send(res, 200, await transact("institution", "changePermission", [
      body.orgId,
      body.status,
      body.reason
    ], { action: "权限变更", subjectId: body.orgId, subjectName: `${body.status} / ${body.reason}` }, body.user));
  }
  if (req.method === "GET" && pathname === "/api/users") {
    return send(res, 200, await listUsers());
  }
  if (req.method === "POST" && pathname === "/api/users") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    requireFields(body, ["userId", "userName", "role", "orgId"]);
    return send(res, 200, await transact("identity", "registerUser", [
      body.userId,
      body.userName,
      body.role,
      body.orgId,
      body.account || currentUser()
    ], { action: "身份确权", subjectId: body.userId, subjectName: `${body.userName} / ${body.role}` }, body.user));
  }
  if (req.method === "POST" && pathname === "/api/users/role") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    requireFields(body, ["userId", "role", "status"]);
    return send(res, 200, await transact("identity", "updateRole", [
      body.userId,
      body.role,
      body.status
    ], { action: "角色变更", subjectId: body.userId, subjectName: `${body.role} / ${body.status}` }, body.user));
  }
  if (req.method === "POST" && pathname === "/api/users/deactivate") {
    if (!requireRole(req, res, ["admin"])) return;
    const body = await parseBody(req);
    requireFields(body, ["userId", "reason"]);
    return send(res, 200, await transact("identity", "deactivateUser", [
      body.userId,
      body.reason
    ], { action: "身份注销", subjectId: body.userId, subjectName: body.reason }, body.user));
  }
  if (req.method === "GET" && pathname === "/api/evidence") {
    return send(res, 200, await listEvidence());
  }
  if (req.method === "POST" && pathname === "/api/evidence") {
    if (!requireRole(req, res, ["warehouse", "inspector"])) return;
    const body = await parseBody(req);
    requireFields(body, ["evidenceId", "fileName", "fileHash", "bizType", "relatedId", "uploaderName"]);
    const fileHash = body.fileHash;
    return send(res, 200, await transact("evidence", "uploadEvidence", [
      body.evidenceId,
      body.fileName,
      fileHash,
      body.bizType,
      body.relatedId,
      body.uploaderName
    ], {
      action: "文件存证",
      subjectId: body.evidenceId,
      subjectName: body.fileName,
      payload: { ...body, fileHash },
      links: {
        evidenceId: body.evidenceId,
        relatedId: body.relatedId || "",
        fileHash,
        bizType: body.bizType || "",
        source: body.source || ""
      }
    }, body.user));
  }
  if (req.method === "POST" && pathname === "/api/evidence/verify") {
    if (!requireRole(req, res, ["regulator"])) return;
    const body = await parseBody(req);
    requireFields(body, ["fileHash"]);
    return send(res, 200, await verifyEvidenceHash(body.fileHash, body.user));
  }
  return send(res, 404, { error: "API route not found" });
}

function serveStatic(res, pathname) {
  const safePath = pathname === "/" ? "/index.html" : pathname;
  const filePath = path.normalize(path.join(FRONTEND_DIR, safePath));
  if (!filePath.startsWith(FRONTEND_DIR)) {
    return send(res, 403, "Forbidden");
  }
  if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
    return send(res, 404, "Not found");
  }
  const ext = path.extname(filePath).toLowerCase();
  const type = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".ico": "image/x-icon"
  }[ext] || "application/octet-stream";
  res.writeHead(200, { "Content-Type": type, "Cache-Control": "no-store" });
  fs.createReadStream(filePath).pipe(res);
}

async function handle(req, res) {
  try {
    const url = new URL(req.url, `http://${req.headers.host}`);
    if (url.pathname.startsWith("/api/")) {
      await routeApi(req, res, url.pathname, url.searchParams);
      return;
    }
    serveStatic(res, url.pathname);
  } catch (error) {
    send(res, error.status || 500, {
      error: error.message,
      details: error.data || null
    });
  }
}

if (process.argv.includes("--check")) {
  getOverview()
    .then((overview) => {
      console.log(JSON.stringify({
        health: overview.health,
        counts: {
          chemicals: overview.chemicals.data.length,
          institutions: overview.institutions.data.length,
          users: overview.users.data.length,
          evidence: overview.evidence.data.length
        },
        moduleErrors: {
          chemicals: overview.chemicals.error || null,
          institutions: overview.institutions.error || null,
          users: overview.users.error || null,
          evidence: overview.evidence.error || null
        }
      }, null, 2));
    })
    .catch((error) => {
      console.error(error);
      process.exitCode = 1;
    });
} else {
  http.createServer(handle).listen(config.port, () => {
    console.log(`LabSafety suite running at http://localhost:${config.port}`);
  });
}
