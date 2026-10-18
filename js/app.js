import { CONVERT_MODE, PasswordRequiredError, convertPdfToDocx } from './convert.js';

const MAX_FILE_BYTES = 150 * 1024 * 1024;
const PDF_SIGNATURE = '%PDF-';
const SIGNATURE_SCAN_BYTES = 1024;
const MODE_STORAGE_KEY = 'xuong-chu:mode';
const SWALLOW_ANIMATION_MS = 560;
const LEAVE_ANIMATION_MS = 160;
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const STATUS = Object.freeze({
  CHECKING: 'checking',
  QUEUED: 'queued',
  READING: 'reading',
  CONVERTING: 'converting',
  DONE: 'done',
  ERROR: 'error',
  PASSWORD: 'password',
});

const MODE_LABEL = {
  [CONVERT_MODE.EDITABLE]: 'sửa được chữ',
  [CONVERT_MODE.LAYOUT]: 'giữ bố cục',
};

const numberFormat = new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 1 });

const dom = {
  dropzone: document.getElementById('dropzone'),
  dropzoneTitle: document.querySelector('.dropzone__title'),
  fileInput: document.getElementById('file-input'),
  modeInputs: [...document.querySelectorAll('input[name="mode"]')],
  queueList: document.getElementById('queue-list'),
  queueEmpty: document.getElementById('queue-empty'),
  queueSummary: document.getElementById('queue-summary'),
  clearFinished: document.getElementById('clear-finished'),
  jobTemplate: document.getElementById('job-template'),
};

const jobs = [];
let nextJobNumber = 1;
let isQueueRunning = false;

/* ---------- Helpers ---------- */

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${numberFormat.format(bytes / 1024)} KB`;
  return `${numberFormat.format(bytes / (1024 * 1024))} MB`;
}

function formatSeconds(milliseconds) {
  return `${numberFormat.format(milliseconds / 1000)} giây`;
}

function toDocxName(pdfName) {
  return `${pdfName.replace(/\.pdf$/i, '') || 'tai-lieu'}.docx`;
}

function readSelectedMode() {
  return dom.modeInputs.find((input) => input.checked)?.value ?? CONVERT_MODE.EDITABLE;
}

function restoreSavedMode() {
  try {
    const savedMode = localStorage.getItem(MODE_STORAGE_KEY);
    const matchingInput = dom.modeInputs.find((input) => input.value === savedMode);
    if (matchingInput) matchingInput.checked = true;
  } catch (error) {
    // Storage blocked (private mode, sandbox): the default mode is fine.
  }
}

function saveMode(mode) {
  try {
    localStorage.setItem(MODE_STORAGE_KEY, mode);
  } catch (error) {
    // Storage blocked: the choice just won't survive a reload.
  }
}

async function hasPdfSignature(file) {
  const head = await file.slice(0, SIGNATURE_SCAN_BYTES).text();
  return head.includes(PDF_SIGNATURE);
}

function describeError(error) {
  if (error?.name === 'InvalidPDFException') {
    return 'PDF bị hỏng hoặc sai cấu trúc. Mở bằng trình xem PDF, lưu lại một bản mới rồi thả vào lần nữa.';
  }
  if (error?.name === 'QuotaExceededError' || error instanceof RangeError) {
    return 'Trình duyệt hết bộ nhớ với file này. Thử tách PDF thành nhiều phần nhỏ hơn.';
  }
  return `Không chuyển được: ${error?.message || 'lỗi không rõ'}.`;
}

/* ---------- Job rendering ---------- */

function createJobView(job) {
  const row = dom.jobTemplate.content.firstElementChild.cloneNode(true);
  const view = {
    row,
    index: row.querySelector('.job__index'),
    name: row.querySelector('.job__name'),
    meta: row.querySelector('.job__meta'),
    status: row.querySelector('.job__status'),
    passwordForm: row.querySelector('.job__password'),
    passwordInput: row.querySelector('.job__password-input'),
    download: row.querySelector('.job__download'),
    retry: row.querySelector('.job__retry'),
    remove: row.querySelector('.job__remove'),
    progress: row.querySelector('.job__progress-fill'),
  };
  view.index.textContent = String(job.number).padStart(2, '0');
  view.name.textContent = job.file.name;
  view.remove.addEventListener('click', () => removeJob(job));
  view.retry.addEventListener('click', () => requeueJob(job));
  view.passwordForm.addEventListener('submit', (event) => {
    event.preventDefault();
    const password = view.passwordInput.value;
    if (!password) return;
    requeueJob(job, password);
  });
  return view;
}

function statusText(job) {
  switch (job.status) {
    case STATUS.CHECKING: return 'Đang kiểm tra file…';
    case STATUS.QUEUED: return `Đang chờ · ${MODE_LABEL[job.mode]}`;
    case STATUS.READING: return 'Đang mở file…';
    case STATUS.CONVERTING: return `Trang ${job.page}/${job.pageCount} · ${MODE_LABEL[job.mode]}`;
    case STATUS.DONE: return `Xong trong ${formatSeconds(job.finishedAt - job.startedAt)} · ${MODE_LABEL[job.mode]}`;
    case STATUS.PASSWORD: return job.isPasswordWrong ? 'Mật khẩu chưa đúng, nhập lại.' : 'File có mật khẩu. Nhập để mở khóa.';
    default: return job.errorMessage;
  }
}

function metaText(job) {
  const pdfPart = `${formatBytes(job.file.size)} PDF`;
  const pagesPart = job.pageCount ? ` · ${job.pageCount} trang` : '';
  const docxPart = job.result ? ` → ${formatBytes(job.result.size)} DOCX` : '';
  return pdfPart + pagesPart + docxPart;
}

function renderJob(job) {
  const { view } = job;
  view.row.dataset.status = job.status;
  view.meta.textContent = metaText(job);
  view.status.textContent = statusText(job);
  const progress = job.pageCount ? job.page / job.pageCount : 0;
  view.progress.style.setProperty('--progress', String(progress));

  const isPassword = job.status === STATUS.PASSWORD;
  const wasPasswordHidden = view.passwordForm.hidden;
  view.passwordForm.hidden = !isPassword;
  if (isPassword && (wasPasswordHidden || job.isPasswordWrong)) {
    view.passwordInput.value = '';
    view.passwordInput.focus({ preventScroll: true });
  }
  view.retry.hidden = job.status !== STATUS.ERROR || !job.isRetryable;
  view.download.hidden = job.status !== STATUS.DONE;
  view.remove.setAttribute('aria-label', job.status === STATUS.CONVERTING || job.status === STATUS.READING
    ? `Hủy chuyển ${job.file.name}` : `Bỏ ${job.file.name}`);
}

function renderSummary() {
  const doneCount = jobs.filter((job) => job.status === STATUS.DONE).length;
  const failedCount = jobs.filter((job) => job.status === STATUS.ERROR).length;
  dom.queueEmpty.hidden = jobs.length > 0;
  dom.clearFinished.hidden = doneCount + failedCount === 0;
  if (jobs.length === 0) {
    dom.queueSummary.textContent = 'Trống';
    return;
  }
  const parts = [`${jobs.length} file`, `${doneCount} xong`];
  if (failedCount) parts.push(`${failedCount} lỗi`);
  dom.queueSummary.textContent = parts.join(' · ');
}

function updateJob(job, changes) {
  Object.assign(job, changes);
  renderJob(job);
  renderSummary();
}

/* ---------- Queue ---------- */

async function enqueueFiles(fileList) {
  const files = [...fileList];
  if (files.length === 0) return;
  const mode = readSelectedMode();
  for (const file of files) {
    const job = {
      number: nextJobNumber,
      file,
      mode,
      status: STATUS.CHECKING,
      page: 0,
      pageCount: 0,
      password: undefined,
      result: null,
      downloadUrl: null,
      abortController: null,
    };
    nextJobNumber += 1;
    job.view = createJobView(job);
    jobs.push(job);
    dom.queueList.append(job.view.row);
    renderJob(job);
    await validateJob(job);
  }
  renderSummary();
  runQueue();
}

async function validateJob(job) {
  const { file } = job;
  if (file.size > MAX_FILE_BYTES) {
    updateJob(job, { status: STATUS.ERROR, isRetryable: false, errorMessage: `File nặng ${formatBytes(file.size)}, vượt mức 150 MB mà trình duyệt xử lý ổn định.` });
    return;
  }
  let isPdf = false;
  try {
    isPdf = file.size > 0 && await hasPdfSignature(file);
  } catch (error) {
    updateJob(job, { status: STATUS.ERROR, isRetryable: false, errorMessage: `Không đọc được file: ${error.message}.` });
    return;
  }
  if (!isPdf) {
    updateJob(job, { status: STATUS.ERROR, isRetryable: false, errorMessage: 'Đây không phải file PDF (phần đầu file thiếu chữ ký %PDF).' });
    return;
  }
  // A job only becomes visible to the running queue after it passed validation.
  if (job.status === STATUS.CHECKING) updateJob(job, { status: STATUS.QUEUED });
}

// Fire-and-forget on purpose: callers only need to kick the loop; it guards re-entry itself.
async function runQueue() {
  if (isQueueRunning) return;
  isQueueRunning = true;
  try {
    let job = jobs.find((candidate) => candidate.status === STATUS.QUEUED);
    while (job) {
      await convertJob(job);
      job = jobs.find((candidate) => candidate.status === STATUS.QUEUED);
    }
  } finally {
    isQueueRunning = false;
  }
}

async function convertJob(job) {
  const abortController = new AbortController();
  updateJob(job, { status: STATUS.READING, startedAt: performance.now(), abortController, page: 0, pageCount: 0 });
  try {
    const pdfBytes = await job.file.arrayBuffer();
    const { blob } = await convertPdfToDocx(pdfBytes, {
      mode: job.mode,
      password: job.password,
      signal: abortController.signal,
      onProgress: ({ page, total }) => updateJob(job, { status: STATUS.CONVERTING, page, pageCount: total }),
    });
    const result = new Blob([blob], { type: DOCX_MIME });
    const downloadUrl = URL.createObjectURL(result);
    job.view.download.href = downloadUrl;
    job.view.download.download = toDocxName(job.file.name);
    updateJob(job, { status: STATUS.DONE, result, downloadUrl, finishedAt: performance.now() });
  } catch (error) {
    if (error?.name === 'AbortError') return;
    if (error instanceof PasswordRequiredError) {
      updateJob(job, { status: STATUS.PASSWORD, isPasswordWrong: error.isIncorrect });
      return;
    }
    updateJob(job, { status: STATUS.ERROR, isRetryable: true, errorMessage: describeError(error) });
  } finally {
    job.abortController = null;
  }
}

function requeueJob(job, password = job.password) {
  updateJob(job, { status: STATUS.QUEUED, password, errorMessage: '', isPasswordWrong: false });
  runQueue();
}

function removeJob(job) {
  job.abortController?.abort();
  if (job.downloadUrl) URL.revokeObjectURL(job.downloadUrl);
  const position = jobs.indexOf(job);
  if (position !== -1) jobs.splice(position, 1);
  job.status = 'removed';
  job.view.row.classList.add('is-leaving');
  setTimeout(() => job.view.row.remove(), LEAVE_ANIMATION_MS);
  renderSummary();
}

function clearFinishedJobs() {
  jobs.filter((job) => job.status === STATUS.DONE || job.status === STATUS.ERROR).forEach(removeJob);
}

/* ---------- Drag & drop ---------- */

function setDragging(isDragging) {
  dom.dropzone.classList.toggle('is-dragging', isDragging);
  const { idle, active } = dom.dropzoneTitle.dataset;
  dom.dropzoneTitle.textContent = isDragging ? active : idle;
}

function playSwallow() {
  dom.dropzone.classList.remove('is-swallowing');
  // Force reflow so the animation restarts on back-to-back drops.
  void dom.dropzone.offsetWidth;
  dom.dropzone.classList.add('is-swallowing');
  setTimeout(() => dom.dropzone.classList.remove('is-swallowing'), SWALLOW_ANIMATION_MS);
}

function isFileDrag(event) {
  return [...(event.dataTransfer?.types ?? [])].includes('Files');
}

let dragDepth = 0;

function handleDragEnter(event) {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  dragDepth += 1;
  setDragging(true);
}

function handleDragLeave(event) {
  if (!isFileDrag(event)) return;
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) setDragging(false);
}

function handleDragOver(event) {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = 'copy';
}

function handleDrop(event) {
  if (!isFileDrag(event)) return;
  event.preventDefault();
  dragDepth = 0;
  setDragging(false);
  playSwallow();
  enqueueFiles(event.dataTransfer.files);
}

function handleFileInputChange() {
  const { files } = dom.fileInput;
  if (files.length) playSwallow();
  enqueueFiles(files);
  dom.fileInput.value = '';
}

function handleModeChange(event) {
  saveMode(event.target.value);
}

/* ---------- Boot ---------- */

function bindEvents() {
  // The whole window accepts drops so a near-miss never makes the browser open the PDF itself.
  window.addEventListener('dragenter', handleDragEnter);
  window.addEventListener('dragleave', handleDragLeave);
  window.addEventListener('dragover', handleDragOver);
  window.addEventListener('drop', handleDrop);
  dom.fileInput.addEventListener('change', handleFileInputChange);
  dom.clearFinished.addEventListener('click', clearFinishedJobs);
  dom.modeInputs.forEach((input) => input.addEventListener('change', handleModeChange));
}

restoreSavedMode();
bindEvents();
renderSummary();
