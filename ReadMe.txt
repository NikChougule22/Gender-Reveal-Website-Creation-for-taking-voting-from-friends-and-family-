Gender Reveal Webapp Creation and sharing -->

1. First create a Google Sheet (similar to Excel Sheet) on your personal account.

2. Name first sheet as Vote and add second one as Log. In A1 and B1 write he and she and A2 and B2 as 0 and 0

3. Now go to Extensions in googlesheet --> Apps script.

4. Copy paste this code in apps script.

Copy this entire code below (do not copy this line in code)-->

const SHEET_NAME = "Votes";
const LOG_SHEET_NAME = "Log";
const HE_CELL = "A2";
const SHE_CELL = "B2";

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  return sh;
}

function ensureLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let log = ss.getSheetByName(LOG_SHEET_NAME);
  if (!log) {
    log = ss.insertSheet(LOG_SHEET_NAME);
    log.getRange("A1:C1").setValues([["timestamp", "name", "vote"]]);
  }
  return log;
}

function cleanName_(nameRaw) {
  // Basic cleanup/safety
  let name = String(nameRaw || "").trim();
  name = name.replace(/\s+/g, " ");        // collapse multiple spaces
  name = name.replace(/[<>"]/g, "");       // remove a few problematic chars
  if (name.length > 40) name = name.slice(0, 40);
  return name;
}

function doGet(e) {
  try {
    const votesSheet = getSheet_(SHEET_NAME);
    if (!votesSheet) throw new Error(`Sheet tab "${SHEET_NAME}" not found`);

    const team = (e?.parameter?.team || "").toLowerCase();
    const name = cleanName_(e?.parameter?.name || "");

    // If voting request
    if (team === "he" || team === "she") {
      if (!name) {
        return json_({ ok: false, error: "Name is required." });
      }

      // lock prevents race conditions
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);

      let he = Number(votesSheet.getRange(HE_CELL).getValue() || 0);
      let she = Number(votesSheet.getRange(SHE_CELL).getValue() || 0);

      if (team === "he") he++;
      else she++;

      votesSheet.getRange(HE_CELL).setValue(he);
      votesSheet.getRange(SHE_CELL).setValue(she);

      // append vote log
      const log = ensureLogSheet_();
      log.appendRow([new Date().toISOString(), name, team]);

      lock.releaseLock();

      return json_({ ok: true, he, she, voted: team, name, ts: new Date().toISOString() });
    }

    // Otherwise just return counts
    const he = Number(votesSheet.getRange(HE_CELL).getValue() || 0);
    const she = Number(votesSheet.getRange(SHE_CELL).getValue() || 0);
    return json_({ ok: true, he, she, ts: new Date().toISOString() });

  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}



5. Next click on Deploy → New deployment, Select type: Web app, Execute as: Me, Who has access: Anyone, Click Deploy.

6. Copy the Web app URL (it looks like https://script.google.com/macros/s/.../exec) 

7. Now make a folder anywhere on your PC. And make two files in it as follows. Right click -->create new test file-->rename it as index.html. Now for second file copy paste the image in the folder which you want as background for your gender reveal app. 
Rename the image as gender-reveal.png. Example image is given in folder for gender reveal.

8. Now right click to open the index.html file in notepad. Copy the code below as is to the index.html file.

<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Baby Gender Guess</title>

  <style>
    body {
      margin: 0;
      font-family: "Georgia", serif;
      background:
        linear-gradient(rgba(255,255,255,0.65), rgba(255,255,255,0.65)),
        url("gender-reveal.png");
      background-size: cover;
      background-position: center;
      background-repeat: no-repeat;

      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
    }

    .card {
      background: rgba(255,255,255,0.94);
      padding: 40px 30px;
      border-radius: 22px;
      text-align: center;
      width: 100%;
      max-width: 420px;
      box-shadow: 0 15px 40px rgba(0,0,0,0.18);
    }

    h1 {
      margin: 0 0 6px;
      font-weight: normal;
      color: #5c7480;
      font-size: 32px;
    }

    h2 {
      margin: 0 0 18px;
      color: #7a8f99;
      font-weight: normal;
      font-size: 20px;
    }

    .nameWrap {
      margin: 0 auto 14px;
      max-width: 260px;
      text-align: left;
    }

    label {
      display: block;
      font-size: 14px;
      color: #5c7480;
      margin-bottom: 6px;
    }

    input[type="text"] {
      width: 100%;
      font-size: 16px;
      padding: 12px 14px;
      border-radius: 14px;
      border: 1px solid rgba(0,0,0,0.12);
      outline: none;
      box-sizing: border-box;
    }

    input[type="text"]:focus {
      border-color: rgba(92,116,128,0.5);
    }

    button {
      font-size: 20px;
      padding: 14px 30px;
      margin: 12px 0;
      width: 100%;
      max-width: 260px;
      border-radius: 40px;
      border: none;
      cursor: pointer;
      transition: 0.2s;
    }

    .he { background: #b7d9ea; }
    .she { background: #f3c6d6; }

    button:hover { transform: scale(1.03); }

    button:disabled {
      cursor: not-allowed;
      opacity: 0.55;
      transform: none;
    }

    .results {
      margin-top: 18px;
      font-size: 20px;
      color: #444;
    }

    .status {
      margin-top: 14px;
      font-size: 15px;
      color: #5c7480;
      min-height: 22px;
    }

    @media (max-width: 480px) {
      h1 { font-size: 26px; }
      h2 { font-size: 18px; }
      .card { padding: 30px 20px; }
      button { font-size: 18px; }
      .results { font-size: 18px; }
    }
  </style>
</head>

<body>
  <div class="card">
    <h1>Gender Reveal Guess</h1>
    <h2>He or She?</h2>

    <div class="nameWrap">
      <label for="nameInput">Your name</label>
      <input id="nameInput" type="text" placeholder="e.g., Aditi, John, Mama..." maxlength="40" />
    </div>

    <button id="heBtn" class="he">💙 Team He</button>
    <button id="sheBtn" class="she">🎀 Team She</button>

    <div class="results">
      <p>💙 He: <span id="heCount">0</span></p>
      <p>🎀 She: <span id="sheCount">0</span></p>
    </div>

    <div class="status" id="statusMsg">Loading…</div>
  </div>

  <script>
    // ✅ Your Apps Script Web App URL:
    const API_URL = "https://script.google.com/macros/s/AKfycbxzjtwnwCGVEa-GopIJ7i8YI3tdJu5l9zmApp9iTEPMLZQ62E_E1aKweX8uvPzHoO1D/exec";

    const nameInput = document.getElementById("nameInput");
    const heBtn = document.getElementById("heBtn");
    const sheBtn = document.getElementById("sheBtn");
    const heCountEl = document.getElementById("heCount");
    const sheCountEl = document.getElementById("sheCount");
    const statusMsg = document.getElementById("statusMsg");

    function setCounts(he, she) {
      heCountEl.textContent = he ?? 0;
      sheCountEl.textContent = she ?? 0;
    }

    function lockUI(vote, name) {
      // keep input visible but disable voting
      heBtn.disabled = true;
      sheBtn.disabled = true;

      const t = vote === "he" ? "💙 Team He" : "🎀 Team She";
      const who = name ? `${name} — ` : "";
      statusMsg.textContent = `Thanks! ${who}you already voted: ${t}`;
    }

    function updateButtonState() {
      const already = localStorage.getItem("myGenderVote");
      if (already) return; // keep locked via lockUI()

      const name = nameInput.value.trim();
      const ok = name.length > 0;

      heBtn.disabled = !ok;
      sheBtn.disabled = !ok;

      statusMsg.textContent = ok
        ? "Pick a team and cast your vote!"
        : "Please enter your name to vote.";
    }

    async function fetchCounts() {
      try {
        const res = await fetch(API_URL);
        const data = await res.json();
        if (!data.ok) throw new Error(data.error || "Failed to read counts");
        setCounts(data.he, data.she);
      } catch (err) {
        statusMsg.textContent = "Could not load votes.";
        console.error(err);
      }
    }

    async function castVote(team) {
      const already = localStorage.getItem("myGenderVote");
      if (already) {
        lockUI(already, localStorage.getItem("myVoterName") || "");
        return;
      }

      const name = nameInput.value.trim();
      if (!name) {
        updateButtonState();
        return;
      }

      try {
        statusMsg.textContent = "Submitting your vote…";

        const voteUrl =
          `${API_URL}?team=${encodeURIComponent(team)}&name=${encodeURIComponent(name)}&_=${Date.now()}`;

        const res = await fetch(voteUrl);
        const data = await res.json();

        if (!data.ok) throw new Error(data.error || "Vote failed");

        // One vote per device
        localStorage.setItem("myGenderVote", team);
        localStorage.setItem("myVoterName", name);

        setCounts(data.he, data.she);
        lockUI(team, name);

      } catch (err) {
        statusMsg.textContent = "Vote failed: " + err.message;
        console.error(err);
        updateButtonState();
      }
    }

    heBtn.addEventListener("click", () => castVote("he"));
    sheBtn.addEventListener("click", () => castVote("she"));
    nameInput.addEventListener("input", updateButtonState);

    // initial load
    fetchCounts();
    setInterval(fetchCounts, 5000);

    // If already voted on this device, lock UI and show name
    const myVote = localStorage.getItem("myGenderVote");
    const myName = localStorage.getItem("myVoterName") || "";
    if (myName) nameInput.value = myName;

    if (myVote === "he" || myVote === "she") {
      lockUI(myVote, myName);
    } else {
      updateButtonState();
    }
  </script>
</body>
</html>


9. In the html file where it says, paste the Web App URL you copied from deploy window. 
// ✅ Your Apps Script Web App URL:
    const API_URL = " Paste Web App URL here";

10. Save the index.html file and close it.

11. You still need to host the HTML somewhere so it becomes a normal https:// link.
So go to Netlify.com. Drag your folder containing:

index.html
gender-reveal.png

12. It instantly gives you an https://xxxxx.netlify.app link

13. This is the link you can now share with your friends with beautiful msg. If the xxxxx.netlify.app link does not have https:// before the link you need to manually add it https://xxxxx.netlify.app and then share.




