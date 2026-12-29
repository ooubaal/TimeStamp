import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { jsPDF } from 'jspdf';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const MAX_IMAGE_DIM = 1280;
const IMAGE_JPEG_QUALITY = 0.72;
const PDF_JPEG_QUALITY = 0.7;
const PDF_SKIP_THRESHOLD_BYTES = 500 * 1024; // 500 KB
const MAX_UPLOAD_BYTES = 5 * 1024 * 1024; // 5 MB

export function formatBytes(bytes) {
  if (!bytes || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function dataUrlToBase64(dataUrl) {
  const idx = dataUrl.indexOf(',');
  return idx >= 0 ? dataUrl.slice(idx + 1) : dataUrl;
}

function estimateBase64Bytes(b64) {
  return Math.floor((b64.length * 3) / 4);
}

function readFileAsArrayBuffer(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error('ไม่สามารถอ่านไฟล์ได้'));
    reader.readAsArrayBuffer(file);
  });
}

function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error('ไม่สามารถอ่านไฟล์รูปภาพได้'));
    reader.readAsDataURL(file);
  });
}

function loadImage(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('ไม่สามารถถอดรหัสรูปภาพได้ (หากเป็นไฟล์ .heic จาก iPhone กรุณาแปลงเป็น JPG/PNG ก่อน)'));
    img.src = src;
  });
}

async function compressImageFile(file) {
  const dataUrl = await readFileAsDataUrl(file);
  const img = await loadImage(dataUrl);

  let width = img.naturalWidth || img.width;
  let height = img.naturalHeight || img.height;

  if (width > MAX_IMAGE_DIM || height > MAX_IMAGE_DIM) {
    if (width >= height) {
      height = Math.round((height * MAX_IMAGE_DIM) / width);
      width = MAX_IMAGE_DIM;
    } else {
      width = Math.round((width * MAX_IMAGE_DIM) / height);
      height = MAX_IMAGE_DIM;
    }
  }

  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, width, height);
  ctx.drawImage(img, 0, 0, width, height);

  const compressedDataUrl = canvas.toDataURL('image/jpeg', IMAGE_JPEG_QUALITY);
  const compressedB64 = dataUrlToBase64(compressedDataUrl);
  const compressedSize = estimateBase64Bytes(compressedB64);

  // If compression didn't reduce size (rare for tiny images), keep original
  if (compressedSize >= file.size && file.size <= MAX_UPLOAD_BYTES) {
    const origBuf = await readFileAsArrayBuffer(file);
    return {
      fileName: file.name,
      mimeType: file.type || 'image/jpeg',
      base64Data: arrayBufferToBase64(origBuf),
      originalSize: file.size,
      compressedSize: file.size,
      skippedReason: 'ไฟล์ต้นฉบับมีขนาดเล็กกว่าอยู่แล้ว (ใช้ไฟล์เดิม)',
      previewDataUrl: dataUrl,
    };
  }

  const baseName = file.name.replace(/\.[^.]+$/, '');
  return {
    fileName: `${baseName}.jpg`,
    mimeType: 'image/jpeg',
    base64Data: compressedB64,
    originalSize: file.size,
    compressedSize,
    skippedReason: '',
    previewDataUrl: compressedDataUrl,
  };
}

async function compressPdfFile(file, { skipPdfCompression = false, onProgress } = {}) {
  const origBuf = await readFileAsArrayBuffer(file);

  if (skipPdfCompression) {
    if (file.size > MAX_UPLOAD_BYTES) {
      throw new Error(`ไฟล์ PDF ต้นฉบับใหญ่เกิน 5 MB (${formatBytes(file.size)}) กรุณายกเลิกติ๊ก "ไม่บีบอัด PDF"`);
    }
    return {
      fileName: file.name,
      mimeType: 'application/pdf',
      base64Data: arrayBufferToBase64(origBuf),
      originalSize: file.size,
      compressedSize: file.size,
      skippedReason: 'ผู้ใช้เลือกไม่บีบอัด PDF (รักษาไฟล์ต้นฉบับ)',
      previewDataUrl: '',
    };
  }

  if (file.size < PDF_SKIP_THRESHOLD_BYTES) {
    return {
      fileName: file.name,
      mimeType: 'application/pdf',
      base64Data: arrayBufferToBase64(origBuf),
      originalSize: file.size,
      compressedSize: file.size,
      skippedReason: 'ไฟล์ PDF เล็กกว่า 500 KB อยู่แล้ว (ใช้ไฟล์เดิม)',
      previewDataUrl: '',
    };
  }

  const loadingTask = pdfjsLib.getDocument({ data: new Uint8Array(origBuf.slice(0)) });
  const pdfDoc = await loadingTask.promise;
  const numPages = pdfDoc.numPages;

  let outPdf = null;
  let firstPagePreview = '';

  for (let pageNum = 1; pageNum <= numPages; pageNum++) {
    if (onProgress) {
      onProgress(`กำลังบีบอัด PDF หน้า ${pageNum}/${numPages}...`);
    }
    const page = await pdfDoc.getPage(pageNum);
    const baseViewport = page.getViewport({ scale: 1 });
    const targetScale = Math.min(2.0, MAX_IMAGE_DIM / Math.max(baseViewport.width, baseViewport.height));
    const viewport = page.getViewport({ scale: Math.max(1.0, targetScale) });

    const canvas = document.createElement('canvas');
    canvas.width = Math.round(viewport.width);
    canvas.height = Math.round(viewport.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport }).promise;
    const imgDataUrl = canvas.toDataURL('image/jpeg', PDF_JPEG_QUALITY);
    if (pageNum === 1) firstPagePreview = imgDataUrl;

    const orientation = baseViewport.width > baseViewport.height ? 'l' : 'p';
    const pageWidthPt = baseViewport.width;
    const pageHeightPt = baseViewport.height;

    if (pageNum === 1) {
      outPdf = new jsPDF({
        orientation,
        unit: 'pt',
        format: [pageWidthPt, pageHeightPt],
        compress: true,
      });
    } else {
      outPdf.addPage([pageWidthPt, pageHeightPt], orientation);
    }

    outPdf.addImage(imgDataUrl, 'JPEG', 0, 0, pageWidthPt, pageHeightPt, undefined, 'FAST');
  }

  const outArrayBuffer = outPdf.output('arraybuffer');
  const compressedSize = outArrayBuffer.byteLength;

  // Safeguard: if compressed PDF is larger than original, keep original
  if (compressedSize >= file.size && file.size <= MAX_UPLOAD_BYTES) {
    return {
      fileName: file.name,
      mimeType: 'application/pdf',
      base64Data: arrayBufferToBase64(origBuf),
      originalSize: file.size,
      compressedSize: file.size,
      skippedReason: 'ไฟล์ PDF ต้นฉบับถูกบีบอัดมาดีอยู่แล้ว (ใช้ไฟล์เดิม)',
      previewDataUrl: firstPagePreview,
    };
  }

  if (compressedSize > MAX_UPLOAD_BYTES) {
    throw new Error(`หลังบีบอัดแล้วไฟล์ยังใหญ่เกิน 5 MB (${formatBytes(compressedSize)}) กรุณาแบ่งไฟล์หรือถ่ายรูปความละเอียดต่ำลง`);
  }

  return {
    fileName: file.name,
    mimeType: 'application/pdf',
    base64Data: arrayBufferToBase64(outArrayBuffer),
    originalSize: file.size,
    compressedSize,
    skippedReason: '',
    previewDataUrl: firstPagePreview,
  };
}

/**
 * Main entry point: compresses an image or PDF file client-side (Chrome & Edge).
 */
export async function compressAttachment(file, options = {}) {
  if (!file) throw new Error('ไม่ได้เลือกไฟล์');

  const lowerName = file.name.toLowerCase();
  if (lowerName.endsWith('.heic') || lowerName.endsWith('.heif')) {
    throw new Error('เบราว์เซอร์ Chrome/Edge ไม่รองรับไฟล์ .heic จาก iPhone โดยตรง กรุณาเลือกไฟล์ .jpg, .png หรือ .pdf');
  }

  if (file.type === 'application/pdf' || lowerName.endsWith('.pdf')) {
    return compressPdfFile(file, options);
  }

  if (file.type.startsWith('image/') || /\.(jpe?g|png|webp|bmp)$/i.test(lowerName)) {
    return compressImageFile(file);
  }

  throw new Error('รองรับเฉพาะไฟล์รูปภาพ (.jpg, .png, .webp) และไฟล์ .pdf เท่านั้น');
}
