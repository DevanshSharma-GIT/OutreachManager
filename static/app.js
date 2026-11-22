document.addEventListener("DOMContentLoaded", () => {
  const form = document.getElementById("campaign-form");
  const body = document.getElementById("body");
  const subject = document.getElementById("subject");
  const start = document.getElementById("start-button");
  const dialog = document.getElementById("confirm-dialog");
  const count = document.getElementById("summary-count");
  const subjectSummary = document.getElementById("summary-subject");
  const charCount = document.getElementById("char-count");
  const previewBody = document.getElementById("preview-body");
  const previewSubject = document.getElementById("preview-subject");
  const templateSelect = document.getElementById("template-select");
  const recipientSearch = document.getElementById("recipient-search");

  function updatePreview() {
    charCount.textContent = `${body.value.length} characters`;
    previewBody.textContent = body.value || "Your email body will appear here.";
    previewSubject.textContent = subject.value || "—";
  }
  body.addEventListener("input", updatePreview);
  subject.addEventListener("input", updatePreview);
  templateSelect.addEventListener("change", () => {
    const option = templateSelect.selectedOptions[0];
    if (option.dataset.subject) subject.value = option.dataset.subject;
    if (option.dataset.body) body.value = option.dataset.body;
    updatePreview();

    recipientSearch?.addEventListener("input", () => {
      const query = recipientSearch.value.trim().toLowerCase();
      document.querySelectorAll(".recipient-list-table tbody tr").forEach((row) => {
        row.hidden = query !== "" && !row.textContent.toLowerCase().includes(query);
      });
    });
  });
  updatePreview();

  const visibleResume = document.getElementById("resume-input");
  visibleResume?.addEventListener("change", () => {
    const file = visibleResume.files[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".pdf")) {
      alert("Choose a PDF file.");
      visibleResume.value = "";
      return;
    }
    const hidden = document.getElementById("resume-hidden");
    const transfer = new DataTransfer();
    transfer.items.add(file);
    hidden.files = transfer.files;
    document.getElementById("resume-form").requestSubmit();
  });

  start?.addEventListener("click", () => {
    if (!form.reportValidity()) return;
    const recipientCount = Number(document.body.dataset.recipients || "0");
    count.textContent = `${recipientCount} recipients`;
    subjectSummary.textContent = subject.value;
    dialog.showModal();
  });
  document.getElementById("cancel-start")?.addEventListener("click", () => dialog.close());
  document.getElementById("confirm-start")?.addEventListener("click", () => {
    const confirmation = document.createElement("input");
    confirmation.type = "hidden";
    confirmation.name = "confirm";
    confirmation.value = "yes";
    form.appendChild(confirmation);
    dialog.close();
    form.requestSubmit();
  });
});
