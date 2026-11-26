/**
 * Hangul (HWP) Editor for Microsoft Word (Office.js Add-in)
 * 100% Native Round-Trip Integration
 */

let selectedHwpFile = null;
let batchFiles = [];
let originalFilename = "한글문서";

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    console.log("Office.js is ready for Microsoft Word.");
    initUI();
  }
});

function initUI() {
  // Tab switching
  const tabs = document.querySelectorAll('.nav-tab');
  tabs.forEach(tab => {
    tab.addEventListener('click', () => {
      tabs.forEach(t => t.classList.remove('active'));
      document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
      
      tab.classList.add('active');
      const targetPanel = document.getElementById(tab.getAttribute('data-tab'));
      if (targetPanel) targetPanel.classList.add('active');
    });
  });

  // File Drag & Drop
  const dropZone = document.getElementById('drop-zone');
  const fileInput = document.getElementById('file-input');
  const importBtn = document.getElementById('btn-do-import');
  const fileInfo = document.getElementById('selected-file-info');

  ['dragenter', 'dragover'].forEach(eventName => {
    dropZone.addEventListener(eventName, (e) => {
      e.preventDefault();
      dropZone.classList.add('dragover');
    });
  });

  ['dragleave', 'drop'].forEach(eventName => {
    dropZone.addEventListener(eventName, (e) => {
      e.preventDefault();
      dropZone.classList.remove('dragover');
    });
  });

  dropZone.addEventListener('drop', (e) => {
    const files = e.dataTransfer.files;
    if (files.length > 0) handleFileSelected(files[0]);
  });

  fileInput.addEventListener('change', (e) => {
    if (e.target.files.length > 0) handleFileSelected(e.target.files[0]);
  });

  function handleFileSelected(file) {
    if (!file.name.toLowerCase().endsWith('.hwp')) {
      showToast("HWP 파일만 선택 가능합니다.", "ErrorBadge");
      return;
    }
    selectedHwpFile = file;
    fileInfo.textContent = `선택됨: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
    importBtn.removeAttribute('disabled');

    // Auto set save filename
    const baseName = file.name.replace(/\.hwp(\.hwp)?$/i, '');
    originalFilename = baseName;
    document.getElementById('save-filename').value = baseName + '_수정본';
  }

  // Import Action
  importBtn.addEventListener('click', async () => {
    if (!selectedHwpFile) return;

    showLoading("HWP 문서를 분석 및 Word 서식으로 변환 중...");
    const formData = new FormData();
    formData.append('file', selectedHwpFile);

    try {
      const response = await fetch('/api/hwp-to-docx', {
        method: 'POST',
        body: formData
      });

      const result = await response.json();
      if (!result.success) {
        throw new Error(result.error || "변환 실패");
      }

      showLoading("Microsoft Word 문서에 서식 및 표를 삽입하는 중...");
      
      const insertMode = document.querySelector('input[name="import-mode"]:checked').value;

      await Word.run(async (context) => {
        const body = context.document.body;
        if (insertMode === 'replace') {
          body.insertFileFromBase64(result.base64, Word.InsertLocation.replace);
        } else {
          body.insertFileFromBase64(result.base64, Word.InsertLocation.end);
        }
        await context.sync();
      });

      hideLoading();
      showToast("HWP 문서를 Word로 성공적으로 가져왔습니다!");
    } catch (err) {
      hideLoading();
      console.error(err);
      showToast("가져오기 오류: " + err.message, "ErrorBadge");
    }
  });

  // Save as HWP Action
  const saveBtn = document.getElementById('btn-do-save');
  saveBtn.addEventListener('click', async () => {
    const filenameInput = document.getElementById('save-filename').value.trim() || "문서";
    const targetFilename = filenameInput.endsWith('.hwp') ? filenameInput : filenameInput + '.hwp';

    showLoading("Word 문서를 읽고 정식 HWP 파일로 컴파일하는 중...");

    try {
      // 1. Extract complete active document as base64 DOCX using Office.js
      let base64Docx = null;
      try {
        base64Docx = await getDocumentAsBase64();
      } catch (docErr) {
        console.warn("getFileAsync fallback, trying OOXML...", docErr);
      }

      let payload = {
        filename: targetFilename
      };

      if (base64Docx) {
        payload.base64 = base64Docx;
      } else {
        // Fallback to OOXML
        await Word.run(async (context) => {
          const body = context.document.body;
          const ooxml = body.getOoxml();
          await context.sync();
          payload.ooxml = ooxml.value;
        });
      }

      const response = await fetch('/api/docx-to-hwp', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      });

      if (!response.ok) {
        const errJson = await response.json();
        throw new Error(errJson.error || "HWP 저장 실패");
      }

      const blob = await response.blob();
      const downloadUrl = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = downloadUrl;
      a.download = targetFilename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      window.URL.revokeObjectURL(downloadUrl);

      hideLoading();
      showToast("한컴 100% 호환 HWP 파일이 다운로드되었습니다!");
    } catch (err) {
      hideLoading();
      console.error(err);
      showToast("HWP 저장 오류: " + err.message, "ErrorBadge");
    }
  });

function getDocumentAsBase64() {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 65536 }, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const file = result.value;
        const sliceCount = file.sliceCount;
        let slicesReceived = 0;
        let docBytes = [];

        function getSlice(sliceIndex) {
          file.getSliceAsync(sliceIndex, (sliceResult) => {
            if (sliceResult.status === Office.AsyncResultStatus.Succeeded) {
              const data = sliceResult.value.data;
              docBytes = docBytes.concat(Array.from(new Uint8Array(data)));
              slicesReceived++;
              if (slicesReceived === sliceCount) {
                file.closeAsync();
                let binary = '';
                const bytes = new Uint8Array(docBytes);
                const chunk = 8192;
                for (let i = 0; i < bytes.length; i += chunk) {
                  binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
                }
                resolve(window.btoa(binary));
              } else {
                getSlice(sliceIndex + 1);
              }
            } else {
              file.closeAsync();
              reject(new Error(sliceResult.error.message));
            }
          });
        }
        getSlice(0);
      } else {
        reject(new Error(result.error.message));
      }
    });
  });
}

  // Batch convert logic
  const batchInput = document.getElementById('batch-file-input');
  const batchList = document.getElementById('batch-file-list');
  const batchBtn = document.getElementById('btn-do-batch');

  batchInput.addEventListener('change', (e) => {
    batchFiles = Array.from(e.target.files).filter(f => f.name.toLowerCase().endsWith('.hwp'));
    batchList.innerHTML = '';
    batchFiles.forEach(f => {
      const item = document.createElement('div');
      item.className = 'batch-item';
      item.innerHTML = `<span>${f.name}</span><span>${(f.size/1024).toFixed(0)} KB</span>`;
      batchList.appendChild(item);
    });

    if (batchFiles.length > 0) {
      batchBtn.removeAttribute('disabled');
    } else {
      batchBtn.setAttribute('disabled', 'true');
    }
  });

  batchBtn.addEventListener('click', async () => {
    if (batchFiles.length === 0) return;
    showLoading(`총 ${batchFiles.length}개 HWP 파일 일괄 변환 중...`);
    
    let successCount = 0;
    for (const f of batchFiles) {
      const formData = new FormData();
      formData.append('file', f);
      try {
        const resp = await fetch('/api/hwp-to-docx?download=1', {
          method: 'POST',
          body: formData
        });
        if (resp.ok) {
          const blob = await resp.blob();
          const url = window.URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = f.name.replace(/\.hwp(\.hwp)?$/i, '') + '.docx';
          document.body.appendChild(a);
          a.click();
          document.body.removeChild(a);
          window.URL.revokeObjectURL(url);
          successCount++;
        }
      } catch (e) {
        console.error(e);
      }
    }
    hideLoading();
    showToast(`${successCount}/${batchFiles.length}개 파일 변환 완료`);
  });
}

function showLoading(msg) {
  document.getElementById('loading-text').textContent = msg;
  document.getElementById('loading-overlay').style.display = 'flex';
}

function hideLoading() {
  document.getElementById('loading-overlay').style.display = 'none';
}

function showToast(msg, iconName = "Completed") {
  const toast = document.getElementById('toast');
  const toastMsg = document.getElementById('toast-msg');
  const toastIcon = document.getElementById('toast-icon');

  toastMsg.textContent = msg;
  toastIcon.className = `ms-Icon ms-Icon--${iconName}`;
  toast.classList.add('show');

  setTimeout(() => {
    toast.classList.remove('show');
  }, 4000);
}
