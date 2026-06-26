const BASE_URL = process.env.BASE_URL || "http://localhost:8787";
const HASH = `0x${"e2e".padEnd(64, "a")}`;
const runId = Date.now();

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

async function request(path, { method = "GET", role, body, timeoutMs = 45000, expectedStatus = 200 } = {}) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetch(`${BASE_URL}${path}`, {
      method,
      signal: controller.signal,
      headers: {
        ...(body ? { "Content-Type": "application/json" } : {}),
        ...(role ? { "X-Lab-Role": role, "X-Lab-User": role } : {})
      },
      body: body ? JSON.stringify(body) : undefined
    });
    const text = await response.text();
    let data = text;
    try {
      data = JSON.parse(text);
    } catch {
      // Keep plain text for HTML and static responses.
    }
    assert(response.status === expectedStatus, `${method} ${path} expected ${expectedStatus}, got ${response.status}: ${text}`);
    return data;
  } finally {
    clearTimeout(timer);
  }
}

async function main() {
  const checks = [];
  const check = async (name, fn) => {
    const started = Date.now();
    const result = await fn();
    checks.push({ name, ms: Date.now() - started, result });
  };

  await check("login page exposes warehouse option", async () => {
    const html = await request("/?portal=pc");
    assert(String(html).includes('value="warehouse"'), "warehouse login option is missing");
    assert(String(html).includes("data-complete-task"), "today task completion button is missing");
    assert(String(html).includes('id="mobile-submit-form"'), "mobile submit chain form is missing");
    return "ok";
  });

  await check("demo overview returns immediately", async () => {
    const overview = await request("/api/overview/demo", { timeoutMs: 3000 });
    assert(overview.chemicals?.fallback, "demo overview should be marked as fallback");
    return "fallback-ready";
  });

  await check("role guard rejects anonymous write", async () => {
    await request("/api/users", {
      method: "POST",
      expectedStatus: 403,
      body: { userId: `U-DENY-${runId}`, userName: "Blocked", role: "ADMIN", orgId: "ORG-DENY" }
    });
    return "blocked";
  });

  await check("role guard rejects inspector admin action", async () => {
    await request("/api/users", {
      method: "POST",
      role: "inspector",
      expectedStatus: 403,
      body: { userId: `U-DENY-INSP-${runId}`, userName: "Blocked", role: "ADMIN", orgId: "ORG-DENY" }
    });
    return "blocked";
  });

  const orgId = `ORG-E2E-${runId}`;
  const chemicalId = `CHEM-E2E-${runId}`;
  const taskId = `task-e2e-${runId}`;
  await check("admin can submit institution access", async () => {
    const receipt = await request("/api/institutions", {
      method: "POST",
      role: "admin",
      body: { orgId, orgName: "E2E安全实验中心", licenseNo: `LAB-E2E-${runId}` }
    });
    assert("audit" in receipt, "institution write did not return audit");
    assert(receipt.statusOK === true, `institution write failed: ${receipt.message || "unknown"}`);
    return receipt.audit?.subjectId || orgId;
  });

  const evidenceId = `EVI-E2E-${runId}`;
  await check("admin can store evidence hash", async () => {
    const receipt = await request("/api/evidence", {
      method: "POST",
      role: "admin",
      body: {
        evidenceId,
        fileName: "e2e-qualification.txt",
        fileHash: HASH,
        bizType: "e2e",
        relatedId: orgId,
        uploaderName: "E2E"
      }
    });
    assert("audit" in receipt, "evidence write did not return audit");
    assert(receipt.statusOK === true, `evidence write failed: ${receipt.message || "unknown"}`);
    return receipt.audit?.subjectId || evidenceId;
  });

  await check("regulator can verify evidence hash", async () => {
    const result = await request("/api/evidence/verify", {
      method: "POST",
      role: "regulator",
      body: { fileHash: HASH }
    });
    assert(result.matched === true, "expected evidence hash to match");
    assert(result.evidenceId === evidenceId, `expected ${evidenceId}, got ${result.evidenceId}`);
    return result.evidenceId;
  });

  await check("warehouse can register e2e chemical", async () => {
    const receipt = await request("/api/chemicals", {
      method: "POST",
      role: "warehouse",
      body: {
        chemicalId,
        chemicalName: "E2E测试试剂",
        hazardLevel: "测试",
        labName: "E2E验收实验室",
        custodian: "E2E仓管员"
      }
    });
    assert("audit" in receipt, "chemical write did not return audit");
    assert(receipt.statusOK === true, `chemical write failed: ${receipt.message || "unknown"}`);
    return receipt.audit?.subjectId || chemicalId;
  });

  await check("inspector can submit warning record", async () => {
    const receipt = await request("/api/records", {
      method: "POST",
      role: "inspector",
      body: {
        chemicalId,
        source: "mobile-submit",
        action: "安全巡检",
        operatorName: "E2E巡检员",
        location: "A203 防爆柜 02",
        quantity: "余量复核",
        note: `E2E异常记录 ${runId}`,
        dataHash: `0x${String(runId).padEnd(64, "b")}`,
        warning: true
      }
    });
    assert("audit" in receipt, "warning record did not return audit");
    assert(receipt.statusOK === true, `warning record failed: ${receipt.message || "unknown"}`);
    return receipt.audit?.action || "warning";
  });

  await check("inspector can complete today task", async () => {
    const receipt = await request("/api/records", {
      method: "POST",
      role: "inspector",
      body: {
        chemicalId,
        taskId,
        source: "mobile-task",
        action: "今日任务完成",
        operatorName: "E2E巡检员",
        location: "A203 防爆柜 02",
        quantity: "已完成",
        note: `E2E今日任务完成 ${runId}`,
        dataHash: `0x${String(runId).padEnd(64, "d")}`,
        warning: false
      }
    });
    assert("audit" in receipt, "task completion did not return audit");
    assert(receipt.statusOK === true, `task completion failed: ${receipt.message || "unknown"}`);
    assert(receipt.audit?.payload?.taskId === taskId, "task completion audit missing taskId payload");
    assert(receipt.audit?.links?.chemicalId === chemicalId, "task completion audit missing chemical link");
    return receipt.audit?.payload?.taskId || taskId;
  });

  await check("warehouse can submit review record", async () => {
    const receipt = await request("/api/records", {
      method: "POST",
      role: "warehouse",
      body: {
        chemicalId,
        source: "warehouse-record",
        action: "异常复核",
        operatorName: "E2E仓管员",
        location: "A203 防爆柜 02",
        quantity: "已复核",
        note: `E2E复核记录 ${runId}`,
        dataHash: `0x${String(runId).padEnd(64, "c")}`,
        warning: false
      }
    });
    assert("audit" in receipt, "review record did not return audit");
    assert(receipt.statusOK === true, `review record failed: ${receipt.message || "unknown"}`);
    return receipt.audit?.action || "review";
  });

  await check("submission log persists linked records", async () => {
    const submissions = await request("/api/submissions");
    const taskSubmission = submissions.find((item) => item.payload?.taskId === taskId);
    assert(taskSubmission, "submission log missing task completion");
    assert(taskSubmission.links?.chemicalId === chemicalId, "submission log missing chemical link");
    assert(taskSubmission.links?.source === "mobile-task", "submission log missing source link");
    assert(taskSubmission.receipt?.statusOK === true, "submission log did not persist successful receipt");
    return taskSubmission.id;
  });

  await check("audit trail contains e2e records", async () => {
    const audit = await request("/api/audit");
    const text = JSON.stringify(audit);
    assert(text.includes(orgId), "audit trail missing institution record");
    assert(text.includes(evidenceId), "audit trail missing evidence record");
    assert(text.includes("E2E"), "audit trail missing E2E record marker");
    return audit.length;
  });

  console.log(JSON.stringify({ ok: true, baseUrl: BASE_URL, checks }, null, 2));
}

main().catch((error) => {
  console.error(error.stack || error.message);
  process.exitCode = 1;
});
