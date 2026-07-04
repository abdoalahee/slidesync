/* global Office, JSZip, firebase, document, window */

let db = null;
let sessionCode = null;
let slideTexts = []; // index 0-based -> { title, body, notes }
let currentIndex = 0;
let commandRef = null;

Office.onReady(() => {
  document.getElementById("connect-btn").addEventListener("click", connectFirebase);
  document.getElementById("new-code-btn").addEventListener("click", startNewSession);
  document.getElementById("load-slides-btn").addEventListener("click", loadAllSlideText);

  // Restore a previously saved Firebase config so the user doesn't repaste every time.
  const saved = window.localStorage.getItem("slidesync_firebase_config");
  if (saved) {
    document.getElementById("firebase-config").value = saved;
  }
});

function setStatus(msg) {
  const el = document.getElementById("status");
  if (el) el.textContent = msg;
}

function connectFirebase() {
  const raw = document.getElementById("firebase-config").value.trim();
  if (!raw) {
    alert("Paste your Firebase config JSON first (see README).");
    return;
  }
  let config;
  try {
    config = JSON.parse(raw);
  } catch (e) {
    alert("That doesn't look like valid JSON. Copy the config object from your Firebase console.");
    return;
  }

  try {
    firebase.initializeApp(config);
    db = firebase.database();
  } catch (e) {
    // initializeApp throws if called twice; ignore if already initialized.
    db = firebase.database();
  }

  window.localStorage.setItem("slidesync_firebase_config", raw);

  document.getElementById("setup-panel").style.display = "none";
  document.getElementById("session-panel").style.display = "block";

  startNewSession();

  // Watch for slide changes so the phone always shows the current slide's text.
  Office.context.document.addHandlerAsync(
    Office.EventType.DocumentSelectionChanged,
    onSelectionChanged
  );
}

function generateCode() {
  return String(Math.floor(100000 + Math.random() * 900000));
}

function startNewSession() {
  sessionCode = generateCode();
  document.getElementById("session-code").textContent = sessionCode;
  setStatus("Waiting for slide text to load. Click 'Load slide text'.");

  // Stop listening to the previous session's commands, if any.
  if (commandRef) commandRef.off();

  commandRef = db.ref(`sessions/${sessionCode}/command`);
  commandRef.on("value", (snap) => {
    const cmd = snap.val();
    if (!cmd) return;
    handleCommand(cmd);
    // clear it so the same command doesn't fire twice
    commandRef.set(null);
  });

  db.ref(`sessions/${sessionCode}/meta`).set({ createdAt: Date.now() });
}

function handleCommand(cmd) {
  if (cmd === "next") {
    goToIndex(currentIndex + 1);
  } else if (cmd === "prev") {
    goToIndex(currentIndex - 1);
  } else if (typeof cmd === "string" && cmd.startsWith("goto:")) {
    const idx = parseInt(cmd.split(":")[1], 10);
    if (!isNaN(idx)) goToIndex(idx);
  }
}

function goToIndex(idx) {
  if (idx < 0 || idx >= slideTexts.length) return;
  Office.context.document.goToByIdAsync(idx + 1, Office.GoToType.Index, (result) => {
    if (result.status === Office.AsyncResultStatus.Failed) {
      setStatus("Could not navigate: " + result.error.message);
    }
  });
}

function onSelectionChanged() {
  Office.context.document.getSelectedDataAsync(Office.CoercionType.SlideRange, (result) => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) return;
    const slides = result.value.slides;
    if (!slides || slides.length === 0) return;
    const idx = slides[0].index; // 0-based
    currentIndex = idx;
    pushCurrentSlide();
  });
}

function pushCurrentSlide() {
  if (!db || !sessionCode) return;
  const data = slideTexts[currentIndex] || { title: "", body: "", notes: "" };
  const displayText = data.notes && data.notes.trim().length > 0 ? data.notes : (data.title + "\n\n" + data.body);
  db.ref(`sessions/${sessionCode}/current`).set({
    index: currentIndex,
    total: slideTexts.length,
    text: displayText,
    updatedAt: Date.now(),
  });
  document.getElementById("current-slide-preview").textContent =
    `Slide ${currentIndex + 1}/${slideTexts.length}: ${displayText.slice(0, 200)}`;
}

// Pulls the whole .pptx package once, so we have every slide's title/body/notes
// available locally without re-reading the file on every slide change.
function loadAllSlideText() {
  setStatus("Reading presentation…");
  Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, (result) => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) {
      setStatus("Failed to read file: " + result.error.message);
      return;
    }
    const file = result.value;
    const slices = [];
    let received = 0;

    const getSlice = (i) => {
      file.getSliceAsync(i, (sliceResult) => {
        if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
          setStatus("Failed to read slice: " + sliceResult.error.message);
          file.closeAsync();
          return;
        }
        slices[i] = sliceResult.value.data;
        received++;
        if (received === file.sliceCount) {
          assembleAndParse(slices);
          file.closeAsync();
        } else {
          getSlice(received);
        }
      });
    };
    getSlice(0);
  });
}

async function assembleAndParse(slices) {
  let totalLength = 0;
  slices.forEach((s) => (totalLength += s.length));
  const combined = new Uint8Array(totalLength);
  let offset = 0;
  slices.forEach((s) => {
    combined.set(s, offset);
    offset += s.length;
  });

  try {
    const zip = await JSZip.loadAsync(combined);
    const slideFiles = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
      .sort((a, b) => slideNum(a) - slideNum(b));

    const results = [];
    for (const name of slideFiles) {
      const xml = await zip.files[name].async("text");
      const num = slideNum(name);
      const notesName = `ppt/notesSlides/notesSlide${num}.xml`;
      let notesXml = "";
      if (zip.files[notesName]) {
        notesXml = await zip.files[notesName].async("text");
      }
      const allText = extractText(xml);
      const notesText = stripNotesBoilerplate(extractText(notesXml));
      results.push({
        title: allText[0] || "",
        body: allText.slice(1).join("\n"),
        notes: notesText,
      });
    }
    slideTexts = results;
    setStatus(`Loaded text for ${slideTexts.length} slides.`);
    currentIndex = 0;
    pushCurrentSlide();
  } catch (e) {
    setStatus("Could not parse presentation: " + e.message);
  }
}

function slideNum(path) {
  const m = path.match(/slide(\d+)\.xml$/) || path.match(/notesSlide(\d+)\.xml$/);
  return m ? parseInt(m[1], 10) : 0;
}

function extractText(xml) {
  const matches = [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)];
  return matches.map((m) => m[1]);
}

// Notes slides include the slide-number placeholder text as the last run; drop it if present.
function stripNotesBoilerplate(lines) {
  return lines.join("\n").trim();
}
