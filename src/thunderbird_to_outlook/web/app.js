import {
  $, api, checkList, el, followJob, onClick, setupFolderPicker, setupQuit, showProblems, showStep,
} from "./ui.js";

let start = {};
let selectedMailboxes = () => [];
let importCameFrom = "find";

function size(bytes) {
  const units = ["bytes", "kB", "MB", "GB"];
  let n = 0;
  while (bytes >= 1000 && n < 3) {
    bytes /= 1000;
    n += 1;
  }
  return `${bytes.toFixed(n > 1 && bytes < 10 ? 1 : 0)} ${units[n]}`;
}

async function run(kind) {
  const importing = kind === "import";
  showStep("progress");
  if (importing) {
    document.querySelectorAll(".steps li").forEach((li) => {
      li.classList.toggle("past", li.dataset.n !== "4");
      li.toggleAttribute("aria-current", li.dataset.n === "4");
    });
  }
  $("progress-title").textContent = importing ? "Importing in Outlook" : "Converting your mail";
  $("n-saved-label").textContent = importing ? "Imported" : "Converted";
  for (const node of document.querySelectorAll("[data-convert]")) node.hidden = importing;
  for (const id of ["open-folder", "to-import", "again", "problems"]) $(id).hidden = true;
  $("stop").hidden = false;
  $("stop").disabled = false;
  const error = $("progress").querySelector(".error");
  error.textContent = "";

  let job;
  try {
    job = await followJob((j) => {
      $("progress-current").textContent = j.current || "";
      if (j.total) {
        $("bar").max = j.total;
        $("bar").value = j.done;
      } else {
        $("bar").removeAttribute("value");
      }
      for (const n of ["saved", "skipped", "duplicates", "deleted"]) $(`n-${n}`).textContent = j[n] ?? 0;
    });
  } catch (e) {
    error.textContent = e.message;
    return;
  }

  const problems = job.problems ?? [];
  showProblems(problems);
  if (!job.total) $("bar").value = 0;
  $("stop").hidden = true;
  $("again").hidden = false;
  $("open-folder").hidden = importing;
  $("to-import").hidden = false;
  $("to-import").textContent = importing ? "Import more" : "Continue to Outlook";
  $("progress-current").textContent = "";
  if (job.state === "failed") {
    $("progress-title").textContent = "This did not work";
    error.textContent = job.error;
  } else if (job.state === "cancelled") {
    $("progress-title").textContent = "Stopped";
    $("progress-current").textContent = "What is already done is safe. Start again to continue.";
  } else {
    $("progress-title").textContent = problems.length ? "Finished, with some gaps" : "Finished";
    if (importing) {
      $("progress-current").textContent =
        "Look in Outlook: check the sender, recipients, date and attachments of a few mails.";
    }
  }
  $("progress-title").focus();
}

function showImport(from) {
  importCameFrom = from;
  if (from !== "find") $("eml").value = $("folder").value;
  $("blocked").hidden = !start.import_blocked;
  $("import-form").hidden = Boolean(start.import_blocked);
  $("import-go").hidden = Boolean(start.import_blocked);
  $("blocked-reason").textContent = start.import_blocked ?? "";
  $("blocked-folder").textContent = $("folder").value;
  showStep("import");
}

onClick("scan-go", async () => {
  const { mailboxes } = await api("scan", { source: $("source").value });
  selectedMailboxes = checkList({
    list: "mailbox-list", filter: "filter", all: "select-all", count: "mailbox-count", noun: "folders",
    items: mailboxes.map((m, i) => ({ value: i, name: m.name, side: size(m.size) })),
  });
  showStep("choose");
}, "Looking…");

onClick("convert-go", async () => {
  await api("convert", {
    folder: $("folder").value,
    mailboxes: selectedMailboxes(),
    include_deleted: $("include-deleted").checked,
  });
  run("convert");
});

onClick("import-go", async () => {
  await api("import", { folder: $("eml").value, pst: $("pst").value, test: $("amount-test").checked });
  run("import");
});

onClick("open-folder", () => api("open", { folder: $("folder").value }));
$("have-eml").addEventListener("click", () => showImport("find"));
$("to-import").addEventListener("click", () => {
  if ($("to-import").textContent === "Import more") showStep("import");
  else showImport("progress");
});
$("stop").addEventListener("click", () => {
  $("stop").disabled = true;
  $("progress-current").textContent = "Stopping…";
  api("cancel").catch(() => {});
});
$("again").addEventListener("click", () => showStep("find"));
$("choose-back").addEventListener("click", () => showStep("find"));
$("import-back").addEventListener("click", () => showStep(importCameFrom));
$("source").addEventListener("keydown", (e) => e.key === "Enter" && $("scan-go").click());

setupFolderPicker();
setupQuit();
try {
  start = await api("start");
  $("version").textContent = `Version ${start.version}`;
  $("folder").value = start.folder;
  $("eml").value = start.folder;
  $("pst").value = start.pst;
  $("test-size").textContent = start.test_size;
  if (start.found.length) {
    $("found").hidden = false;
    $("source").value = start.found[0].path;
    $("found-list").replaceChildren(
      ...start.found.map((f, i) => {
        const radio = el("input", { type: "radio", name: "found", checked: i === 0 });
        radio.addEventListener("change", () => {
          $("source").value = f.path;
        });
        return el(
          "label",
          { className: "choice" },
          radio,
          el("span", {}, f.name, " ", el("span", { className: "hint", textContent: f.profile })),
        );
      }),
    );
  }
  const job = await api("job");
  if (job.state === "running") run(job.kind); // the page was reloaded during a job
} catch (e) {
  $("find").querySelector(".error").textContent = e.message;
}
