// Manual batch collection. No triggers. Keep Data unchanged during collection.
function collectEvidenceBatch() {
  const CONFIG = {
    spreadsheetId: "YOUR_SPREADSHEET_ID",
    folderId: "YOUR_DESTINATION_FOLDER_ID",
    serviceAccount: "YOUR_SERVICE_ACCOUNT_EMAIL",
    range: "A2:AK242", batchSize: 10, delayBetweenEmailsMs: 2000,
    maxRuntimeMs: 240000, maxRetries: 3
  };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error("Another collection is running");
  try {
    const deadline = Date.now() + CONFIG.maxRuntimeMs;
    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const range = ss.getSheetByName("Data").getRange(CONFIG.range);
    const rows = range.getDisplayValues();
    const root = DriveApp.getFolderById(CONFIG.folderId);
    const log = ss.getSheetByName("PrintLog");
    const columns = ["UTC", "Row", "Evidence ID", "Status", "Mailbox", "Message ID", "Folder", "PDF", "Original SHA256", "Details"];
    if (!log.getLastRow()) log.appendRow(columns);
    else if (JSON.stringify(log.getRange(1,1,1,columns.length).getDisplayValues()[0]) !== JSON.stringify(columns)) throw new Error("PrintLog has different headers; preserve existing log and review before proceeding");
    const history = log.getDataRange().getDisplayValues().slice(1);
    const done = new Map();
    const key = (mailbox,id) => mailbox.trim().toLowerCase()+"|"+id.trim().replace(/[<>]/g, "");
    history.forEach(r => {if (/^(COLLECTED|EXISTING VERIFIED)/.test(r[3])) done.set(key(r[4],r[5]),r);});
    const tokens = Object.create(null);
    let attempted = 0;
    function record(n,id,status,row,folder,pdf,hash,details) {
      // Prevent spreadsheet formula interpretation of external text.
      const safe = x => /^[=+@-]/.test(String(x)) ? "'"+x : x;
      const entry = [new Date().toISOString(),n,id,status,row[7],row[1],folder||"",pdf||"",hash||"",details||""];
      log.appendRow(entry.map(safe)); SpreadsheetApp.flush();
      if (/^(COLLECTED|EXISTING VERIFIED)/.test(status)) done.set(key(row[7],row[1]),entry);
    }
    for (let i=0;i<rows.length;i++) {
      if (attempted >= CONFIG.batchSize || Date.now() > deadline-30000) break;
      const row=rows[i], n=range.getRow()+i;
      const id="EMAIL-"+String(n-1).padStart(4,"0");
      if (!row[1] || !row[7]) continue;
      const k=key(row[7],row[1]);
      const prior=done.get(k);
      if (prior && String(prior[1])===String(n)) continue;
      if (prior) {
        if (!history.some(r=>String(r[1])===String(n)&&r[3]==="DUPLICATE"&&key(r[4],r[5])===k)) record(n,id,"DUPLICATE",row,prior[6],prior[7],prior[8],"Same mailbox and Message-ID; see "+prior[2]);
        continue;
      }
      // Existing folders are never overwritten. Verify metadata and every manifest entry.
      const existing=root.getFoldersByName(id);
      if (existing.hasNext()) {
        const f=existing.next();
        try {
          if(existing.hasNext()) throw new Error("Multiple folders");
          const get=(folder,name)=>{const it=folder.getFilesByName(name);if(!it.hasNext())throw new Error("Missing "+name);const file=it.next();if(it.hasNext())throw new Error("Duplicate file "+name);return file;};
          const m=JSON.parse(get(f,"Metadata.json").getBlob().getDataAsString());
          if(key(m.source.mailbox,m.source.messageId)!==k) throw new Error("Source identity mismatch");
          const digest=file=>Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,file.getBlob().getBytes()).map(b=>("0"+(b&255).toString(16)).slice(-2)).join("");
          const entries=get(f,"SHA256.txt").getBlob().getDataAsString().trim().split(/\r?\n/);
          const verified=new Set();
          for(const line of entries){const match=line.match(/^([a-f0-9]{64})  (.+)$/);if(!match)throw new Error("Invalid manifest");let target=f,name=match[2];if(name.startsWith("Attachments/")){target=f.getFoldersByName("Attachments").next();name=name.slice(12);}if(digest(get(target,name))!==match[1])throw new Error("Hash mismatch: "+name);verified.add(match[2]);}
          for(const name of ["Original.eml","Readable.pdf","Metadata.json","CollectionLog.txt"])if(!verified.has(name))throw new Error("Manifest missing "+name);
          for(const a of m.attachments||[])if(!verified.has("Attachments/"+a.savedName))throw new Error("Manifest missing attachment");
          if(digest(get(f,"Original.eml"))!==m.originalSHA256)throw new Error("Original hash mismatch");
          record(n,id,"EXISTING VERIFIED",row,f.getUrl(),get(f,"Readable.pdf").getUrl(),m.originalSHA256,"Existing collection retained; PDF review still required");
        } catch(e) {if(!history.some(r=>String(r[1])===String(n)&&r[3]==="REVIEW EXISTING"))record(n,id,"REVIEW EXISTING",row,f.getUrl(),"","",e.message);}
        continue;
      }
      // Failed rows require explicit review before retry; later rows can proceed.
      if(history.some(r=>String(r[1])===String(n)&&r[3]==="FAILED"&&key(r[4],r[5])===k)) continue;
      attempted++;
      try {
        const result=collectOneEvidence_({...CONFIG,evidenceId:id,sourceRange:"Data!A"+n+":AK"+n},row,root,tokens,deadline);
        record(n,id,result.status,row,result.folder,result.pdf,result.originalSHA256,result.attachmentStatus);
      } catch(e) {
        record(n,id,"FAILED",row,"","",e.message);
        if(/BATCH_|quota|too many|limit exceeded/i.test(e.message)) break;
      }
      Utilities.sleep(CONFIG.delayBetweenEmailsMs);
    }
    console.log("Batch finished. New collection attempts: "+attempted+". See PrintLog; rerun manually to continue.");
  } finally {lock.releaseLock();}
}

function collectOneEvidence_(CONFIG, row, root, tokens, deadline) {
  const source = {
    date: row[0],
    messageId: row[1],
    subject: row[2],
    sender: row[4],
    recipient: row[6],
    mailbox: row[7],
    attachmentHashes: row[13],
    attachmentNames: row[14]
  };

  const started = new Date().toISOString();
  const operator = Session.getEffectiveUser().getEmail();

  if (!source.messageId || !source.mailbox) {
    throw new Error("Missing source identifiers");
  }



  if (root.getFoldersByName(CONFIG.evidenceId).hasNext()) {
    throw new Error("Evidence folder already exists. No overwrite permitted.");
  }

  // ---------- AUTHENTICATION ----------

  function request(url, options) {
    for (let attempt = 0; ; attempt++) {
      if (Date.now() > deadline) throw new Error("BATCH_TIME_LIMIT");
      const response = UrlFetchApp.fetch(url, {...options, muteHttpExceptions: true});
      const code = response.getResponseCode();
      if (code === 200) return JSON.parse(response.getContentText());
      const retryable = code === 429 || code >= 500 ||
        (code === 403 && /rateLimitExceeded|userRateLimitExceeded|quotaExceeded/i.test(response.getContentText()));
      if (!retryable) throw new Error("API HTTP " + code);
      if (attempt >= CONFIG.maxRetries) throw new Error("BATCH_RATE_LIMIT HTTP " + code);
      Utilities.sleep(2000 * Math.pow(2, attempt));
    }
  }

  let token = tokens[source.mailbox.toLowerCase()];
  if (!token) {
  const now = Math.floor(Date.now() / 1000);

  const claims = {
    iss: CONFIG.serviceAccount,
    sub: source.mailbox,
    scope: "https://www.googleapis.com/auth/gmail.readonly",
    aud: "https://oauth2.googleapis.com/token",
    iat: now,
    exp: now + 600
  };

  const signed = request(
    "https://iamcredentials.googleapis.com/v1/projects/-/serviceAccounts/" +
    encodeURIComponent(CONFIG.serviceAccount) + ":signJwt",
    {
      method: "post",
      contentType: "application/json",
      headers: {
        Authorization: "Bearer " + ScriptApp.getOAuthToken()
      },
      payload: JSON.stringify({
        payload: JSON.stringify(claims)
      })
    }
  );

  token = request(
    "https://oauth2.googleapis.com/token",
    {
      method: "post",
      payload: {
        grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
        assertion: signed.signedJwt
      }
    }
  ).access_token;
  tokens[source.mailbox.toLowerCase()] = token;
  }

  const base = "https://gmail.googleapis.com/gmail/v1/users/me";

  function gmail(path) {
    return request(base + path, {
      headers: {
        Authorization: "Bearer " + token
      }
    });
  }

  const profile = gmail("/profile");

  if (profile.emailAddress.toLowerCase() !==
      source.mailbox.toLowerCase()) {
    throw new Error("Mailbox identity mismatch");
  }

  console.log("Authentication: PASS");

  // ---------- EXACT MESSAGE LOOKUP ----------

  const query = "rfc822msgid:" +
    source.messageId.replace(/[<>]/g, "");

  const search = gmail(
    "/messages?includeSpamTrash=true&maxResults=2&q=" +
    encodeURIComponent(query)
  );

  const matches = search.messages || [];

  if (matches.length !== 1 || search.nextPageToken) {
    throw new Error("Expected exactly one matching message");
  }

  const gmailId = matches[0].id;

  const raw = gmail(
    "/messages/" + gmailId + "?format=raw"
  );

  const full = gmail(
    "/messages/" + gmailId + "?format=full"
  );

  const headers = full.payload.headers || [];

  function header(name) {
    const h = headers.find(x =>
      x.name.toLowerCase() === name.toLowerCase()
    );
    return h ? h.value : "";
  }

  function normalizeId(value) {
    return value.trim().replace(/[<>]/g, "");
  }

  if (normalizeId(header("Message-ID")) !==
      normalizeId(source.messageId)) {
    throw new Error("Message-ID mismatch");
  }

  if (header("Subject") !== source.subject) {
    throw new Error("Subject mismatch; manual review required");
  }

  const fromHeader = header("From");
  const fromMatch = fromHeader.match(/<([^<>]+)>/);
  const fromAddress = (fromMatch
    ? fromMatch[1] : fromHeader).trim().toLowerCase();

  if (fromAddress !== source.sender.trim().toLowerCase()) {
    throw new Error("Sender mismatch");
  }

  console.log("Message identity: PASS");

  // ---------- HASHING AND STORAGE ----------

  function sha256(bytes) {
    return Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      bytes
    ).map(b =>
      ("0" + (b & 255).toString(16)).slice(-2)
    ).join("");
  }

  const folder = root.createFolder(CONFIG.evidenceId);
  const attachmentFolder = folder.createFolder("Attachments");

  const manifest = [];

  function saveFile(destination, blob, name, path) {
    blob.setName(name);

    const bytes = blob.getBytes();
    const hash = sha256(bytes);
    const file = destination.createFile(blob);

    const storedHash = sha256(file.getBlob().getBytes());

    if (hash !== storedHash) {
      throw new Error("Stored file hash mismatch: " + name);
    }

    manifest.push({
      filename: path || name,
      sha256: hash,
      size: bytes.length,
      driveId: file.getId()
    });

    return file;
  }

  function saveText(name, content, mime) {
    return saveFile(
      folder,
      Utilities.newBlob(content, mime || "text/plain"),
      name
    );
  }

  const rawBytes = Utilities.base64DecodeWebSafe(raw.raw);

  const original = saveFile(
    folder,
    Utilities.newBlob(rawBytes, "message/rfc822"),
    "Original.eml"
  );

  console.log("Original EML preserved");

  // ---------- BODY AND ATTACHMENTS ----------

  const plainBodies = [];
  const htmlBodies = [];
  const attachments = [];

  const expectedHashes = source.attachmentHashes
    .split(",")
    .map(x => x.trim().toLowerCase())
    .filter(Boolean);

  function getPartBytes(part) {
    const body = part.body || {};

    if (body.attachmentId) {
      const result = gmail(
        "/messages/" + gmailId +
        "/attachments/" + body.attachmentId
      );

      return Utilities.base64DecodeWebSafe(result.data);
    }

    return body.data
      ? Utilities.base64DecodeWebSafe(body.data)
      : [];
  }

  function walk(part) {
    const mime = part.mimeType || "";
    const filename = part.filename || "";

    const disposition = (part.headers || [])
      .find(h => h.name.toLowerCase() ===
        "content-disposition");

    const isAttachment = filename ||
      (disposition && /^attachment/i.test(disposition.value));

    if (isAttachment) {
      const bytes = getPartBytes(part);
      const hash = sha256(bytes);

      const originalName = filename || "unnamed";
      const safeName = originalName.replace(
        /[\\/:*?"<>|\x00-\x1f]/g, "_"
      );

      const savedName = String(attachments.length + 1)
        .padStart(3, "0") + "_" + safeName;

      saveFile(
        attachmentFolder,
        Utilities.newBlob(bytes, mime || "application/octet-stream"),
        savedName,
        "Attachments/" + savedName
      );

      attachments.push({
        originalName: originalName,
        savedName: savedName,
        mimeType: mime,
        size: bytes.length,
        sha256: hash,
        auditHashMatch: expectedHashes.includes(hash)
      });

      return;
    }

    if (mime === "text/plain" || mime === "text/html") {
      const bytes = getPartBytes(part);

      const contentType = (part.headers || [])
        .find(h => h.name.toLowerCase() === "content-type");

      const charsetMatch = contentType &&
        contentType.value.match(/charset\s*=\s*"?([^";\s]+)/i);

      const charset = charsetMatch ? charsetMatch[1] : "UTF-8";

      const text = Utilities.newBlob(bytes)
        .getDataAsString(charset);

      if (mime === "text/plain") plainBodies.push(text);
      else htmlBodies.push(text);
    }

    (part.parts || []).forEach(walk);
  }

  walk(full.payload);

  // ---------- READABLE PDF ----------

  function escapeHtml(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // Never execute or render active email HTML.
  // Prefer the original plain-text MIME body.

  let bodyText = plainBodies.join("\n\n");
  let renderingMethod = "Plain-text MIME body";

  if (!bodyText && htmlBodies.length) {
    bodyText = htmlBodies.join("\n\n")
      .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, "")
      .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/(?:p|div|tr|li)>/gi, "\n")
      .replace(/<[^>]*>/g, "")
      .replace(/&nbsp;/gi, " ")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/&quot;/gi, '"')
      .replace(/&#39;/gi, "'")
      .replace(/&amp;/gi, "&");

    renderingMethod = "HTML-to-text fallback; review required";
  }

  const attachmentList = attachments.map(a =>
    "<li>" + escapeHtml(a.originalName) +
    " (" + a.size + " bytes)</li>"
  ).join("");

  const html = `
    <html>
    <head>
      <meta charset="UTF-8">
      <style>
        body {
          font-family: Arial, sans-serif;
          font-size: 11pt;
          color: #222;
          margin: 32px;
        }
        h1 { font-size: 19pt; }
        table {
          width: 100%;
          border-collapse: collapse;
        }
        td {
          padding: 7px;
          border-bottom: 1px solid #ddd;
          vertical-align: top;
          word-wrap: break-word;
        }
        td:first-child {
          width: 100px;
          font-weight: bold;
        }
        .body {
          white-space: pre-wrap;
          word-wrap: break-word;
          line-height: 1.5;
        }
        .note {
          font-size: 9pt;
          color: #555;
        }
      </style>
    </head>
    <body>
      <h1>Email Evidence — ${CONFIG.evidenceId}</h1>
      <p class="note">Derived review copy — Original.eml is the preserved source.</p>
      <table>
        <tr><td>From</td><td>${escapeHtml(header("From"))}</td></tr>
        <tr><td>To</td><td>${escapeHtml(header("To"))}</td></tr>
        <tr><td>CC</td><td>${escapeHtml(header("Cc"))}</td></tr>
        <tr><td>Date</td><td>${escapeHtml(header("Date"))}</td></tr>
        <tr><td>Subject</td><td>${escapeHtml(header("Subject"))}</td></tr>
        <tr><td>Message-ID</td><td>${escapeHtml(header("Message-ID"))}</td></tr>
      </table>

      <h3>Message body</h3>
      <div class="body">${escapeHtml(bodyText)}</div>

      <h3>Attachments</h3>
      <ul>${attachmentList || "<li>None identified</li>"}</ul>

      <hr>
      <p class="note">
        Source mailbox: ${escapeHtml(source.mailbox)}<br>
        Collected by: ${escapeHtml(operator)}<br>
        Collection time UTC: ${started}<br>
        Rendering: ${escapeHtml(renderingMethod)}<br>
        Original SHA-256: ${sha256(rawBytes)}
      </p>
    </body>
    </html>`;

  const pdf = saveFile(
    folder,
    Utilities.newBlob(html, "text/html", "review.html")
      .getAs("application/pdf"),
    "Readable.pdf"
  );

  // ---------- METADATA AND AUDIT ----------

  const missingHashes = expectedHashes.filter(hash =>
    !attachments.some(a => a.sha256 === hash)
  );

  const unexpectedAttachments = attachments.filter(a =>
    !a.auditHashMatch
  );

  const attachmentStatus =
    missingHashes.length === 0 &&
    unexpectedAttachments.length === 0
      ? "MATCH"
      : "REVIEW REQUIRED";

  const metadata = {
    evidenceId: CONFIG.evidenceId,
    sourceRange: CONFIG.sourceRange,
    sourceAuditRow: row,
    source: source,
    operator: operator,
    serviceAccount: CONFIG.serviceAccount,
    collectionStartedUTC: started,
    gmailMessageId: gmailId,
    gmailThreadId: full.threadId,
    gmailInternalDate: full.internalDate,
    gmailLabelIds: full.labelIds,
    originalHeaders: headers,
    originalSHA256: sha256(rawBytes),
    renderingMethod: renderingMethod,
    attachmentStatus: attachmentStatus,
    attachments: attachments,
    unmatchedAuditHashes: missingHashes,
    unexpectedAttachments: unexpectedAttachments
  };

  saveText(
    "Metadata.json",
    JSON.stringify(metadata, null, 2),
    "application/json"
  );

  const status = attachmentStatus === "MATCH" &&
    renderingMethod === "Plain-text MIME body"
      ? "COLLECTED - PDF REVIEW PENDING"
      : "COLLECTED - REVIEW REQUIRED";

  saveText(
    "CollectionLog.txt",
    [
      "Evidence ID: " + CONFIG.evidenceId,
      "Operator: " + operator,
      "Started UTC: " + started,
      "Completed UTC: " + new Date().toISOString(),
      "Source: Gmail API format=raw",
      "Source mailbox: " + source.mailbox,
      "Source range: " + CONFIG.sourceRange,
      "Gmail message ID: " + gmailId,
      "Message identity: VERIFIED",
      "Attachment verification: " + attachmentStatus,
      "Mailbox modification: NONE",
      "Status: " + status
    ].join("\n")
  );

  const hashManifest = manifest.map(f =>
    f.sha256 + "  " + f.filename
  ).join("\n");

  const hashFile = folder.createFile(
    Utilities.newBlob(
      hashManifest + "\n",
      "text/plain",
      "SHA256.txt"
    )
  );

  const result = {
    evidenceId: CONFIG.evidenceId,
    status: status,
    mailbox: source.mailbox,
    gmailMessageId: gmailId,
    attachmentsExtracted: attachments.length,
    attachmentStatus: attachmentStatus,
    unmatchedAuditHashes: missingHashes,
    originalSHA256: sha256(rawBytes),
    manifestSHA256: sha256(hashFile.getBlob().getBytes()),
    folder: folder.getUrl(),
    original: original.getUrl(),
    pdf: pdf.getUrl()
  };

  console.log(JSON.stringify(result, null, 2));
  return result;
}
