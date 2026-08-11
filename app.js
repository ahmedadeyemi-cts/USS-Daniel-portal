(function () {
  const CFG = window.INTAKE_CONFIG;
  const API = `https://api.github.com/repos/${CFG.owner}/${CFG.repo}`;
  const CHUNK_SIZE = 36000; // raw bytes per chunk (~48KB once base64-encoded)

  function headers() {
    return {
      Authorization: `Bearer ${CFG.token}`,
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28",
    };
  }

  function uuid() {
    return crypto.randomUUID();
  }

  async function dispatch(inputs) {
    const res = await fetch(
      `${API}/actions/workflows/${CFG.workflowFile}/dispatches`,
      {
        method: "POST",
        headers: { ...headers(), "Content-Type": "application/json" },
        body: JSON.stringify({ ref: CFG.ref || "master", inputs }),
      }
    );
    if (!res.ok) {
      throw new Error(`Request failed (${res.status}). Check the access code and try again.`);
    }
  }

  async function findRun(correlationId, sinceIso) {
    const qs = new URLSearchParams({
      event: "workflow_dispatch",
      created: `>=${sinceIso}`,
      per_page: "30",
    });
    const res = await fetch(`${API}/actions/runs?${qs.toString()}`, {
      headers: headers(),
    });
    if (!res.ok) throw new Error(`Could not check request status (${res.status}).`);
    const data = await res.json();
    return (data.workflow_runs || []).find(
      (r) => r.name && r.name.includes(correlationId)
    );
  }

  async function waitForRun(correlationId, sinceIso, opts = {}) {
    const timeoutMs = opts.timeoutMs || 120000;
    const intervalMs = opts.intervalMs || 3000;
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
      const run = await findRun(correlationId, sinceIso);
      if (run && run.status === "completed") return run;
      await new Promise((r) => setTimeout(r, intervalMs));
    }
    throw new Error("Timed out waiting for a response. Please try again.");
  }

  async function runIntakeAction(inputs) {
    const correlationId = uuid();
    const sinceIso = new Date(Date.now() - 60000).toISOString();
    await dispatch({ ...inputs, correlation_id: correlationId });
    const run = await waitForRun(correlationId, sinceIso);
    if (run.conclusion !== "success") {
      throw new Error("Request was rejected. Check your access code and organization name.");
    }
    return run;
  }

  function toBase64(bytes) {
    let binary = "";
    for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i]);
    return btoa(binary);
  }

  window.Intake = {
    async register(code, org, individual) {
      return runIntakeAction({ action: "register", code, org, individual });
    },

    async uploadFile(code, org, file, onProgress) {
      const buf = new Uint8Array(await file.arrayBuffer());
      const uploadId = uuid();
      const total = Math.max(1, Math.ceil(buf.length / CHUNK_SIZE));
      for (let i = 0; i < total; i++) {
        const chunk = buf.slice(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
        await runIntakeAction({
          action: "upload_chunk",
          code,
          org,
          upload_id: uploadId,
          chunk_data: toBase64(chunk),
        });
        if (onProgress) onProgress(i + 1, total);
      }
      await runIntakeAction({
        action: "finalize_upload",
        code,
        org,
        upload_id: uploadId,
        filename: file.name,
      });
    },
  };
})();
