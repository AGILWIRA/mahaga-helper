import React, { useState, useEffect } from 'react';
import PizZip from 'pizzip';
import PizZipUtils from 'pizzip/utils';
import Docxtemplater from 'docxtemplater';
import ImageModule from 'docxtemplater-image-module-free';
import { saveAs } from 'file-saver';
import { jsPDF } from 'jspdf';
import mammoth from 'mammoth';
import html2canvas from 'html2canvas';

// Ensure html2canvas is available globally for jsPDF.html
if (typeof window !== 'undefined' && !window.html2canvas) {
  window.html2canvas = html2canvas;
}

function base64ToArrayBuffer(dataURL) {
  if (!dataURL || typeof dataURL !== 'string') return null;
  // If dataURL includes a comma (data:<mime>;base64,XXXXX) take the part after comma
  const commaIndex = dataURL.indexOf(',');
  const base64 = commaIndex >= 0 ? dataURL.slice(commaIndex + 1) : dataURL;
  // remove whitespace/newlines
  const cleaned = base64.replace(/\s+/g, '');
  try {
    const binary = atob(cleaned);
    const len = binary.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes.buffer;
  } catch (err) {
    console.warn('base64ToArrayBuffer: invalid base64 data', err, { sample: cleaned.slice(0, 40) });
    return null;
  }
}

function loadFile(url) {
  return new Promise((resolve, reject) => {
    PizZipUtils.getBinaryContent(url, (err, content) => {
      if (err) return reject(err);
      resolve(content);
    });
  });
}

function fileToDataUrl(file) {
  return new Promise((resolve, reject) => {
    if (!file) return resolve(null);
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = (e) => reject(e);
    reader.readAsDataURL(file);
  });
}

export default function GenerateDocx() {
  const [siteId, setSiteId] = useState('');
  const [siteName, setSiteName] = useState('');
  const [reportNumber, setReportNumber] = useState('');
  const [dateHandover, setDateHandover] = useState('');
  const [zabbixFile, setZabbixFile] = useState(null);
  const [config1, setConfig1] = useState(null);
  const [config2, setConfig2] = useState(null);
  const [config3, setConfig3] = useState(null);
  const [controllerAp, setControllerAp] = useState(null);
  const [loading, setLoading] = useState(false);
  const [generatedBlob, setGeneratedBlob] = useState(null);
  const [generatedUrl, setGeneratedUrl] = useState(null);
  const [generatedName, setGeneratedName] = useState('Laporan-Generated.docx');
  const [lastDataUrls, setLastDataUrls] = useState(null);

  async function generate(e) {
    e.preventDefault();
    setLoading(true);
    try {
      const templateUrl = '/template-laporan.docx';
      const content = await loadFile(templateUrl);

      // convert all file inputs (they are images) to data URLs
      const zabbixDataUrl = await fileToDataUrl(zabbixFile);
      const config1DataUrl = await fileToDataUrl(config1);
      const config2DataUrl = await fileToDataUrl(config2);
      const config3DataUrl = await fileToDataUrl(config3);
      const controllerDataUrl = await fileToDataUrl(controllerAp);
      // store for PDF generation
      setLastDataUrls({ zabbix: zabbixDataUrl, config1: config1DataUrl, config2: config2DataUrl, config3: config3DataUrl, controller: controllerDataUrl });

      // compute image sizes so image module can use them
      const imageSizes = {};
      const computeSize = (key, dataUrl) => {
        return new Promise((res) => {
          if (!dataUrl) return res();
          const img = new Image();
          img.onload = () => {
            imageSizes[key] = [img.naturalWidth, img.naturalHeight];
            res();
          };
          img.onerror = () => {
            imageSizes[key] = [600, 400];
            res();
          };
          img.src = dataUrl;
        });
      };

      await Promise.all([
        computeSize('zabbix', zabbixDataUrl),
        computeSize('config1', config1DataUrl),
        computeSize('config2', config2DataUrl),
        computeSize('config3', config3DataUrl),
        computeSize('image', controllerDataUrl),
      ]);

      const zip = new PizZip(content);

      const MAX_PAGE_WIDTH_PX = 500; // conservative width to fit safely within A4 page margins
      const MAX_PAGE_HEIGHT_PX = 600; // max height to prevent footer/margin overflow
      const imageModule = new ImageModule({
        getImage: function (tagValue /*, tagName*/) {
          try {
            if (!tagValue) return null;
            // If already an ArrayBuffer/Uint8Array/Buffer, return it directly
            if (tagValue instanceof ArrayBuffer) return tagValue;
            if (typeof Uint8Array !== 'undefined' && tagValue instanceof Uint8Array) return tagValue.buffer;
            // Otherwise try to convert presumed base64/data-url string to ArrayBuffer
            const arr = base64ToArrayBuffer(tagValue);
            if (!arr) return null;
            return arr;
          } catch (err) {
            console.warn('ImageModule.getImage: failed to get image for tag', err);
            return null;
          }
        },
        getSize: function (img, tagValue, tagName) {
          // compute output size that fits page width/height while preserving aspect ratio
          try {
            const natural = (imageSizes && imageSizes[tagName]) || null;
            if (natural && natural[0] && natural[1]) {
              const [w, h] = natural;
              let newW = w;
              let newH = h;
              // scale down if width exceeds max
              if (w > MAX_PAGE_WIDTH_PX) {
                const scaleW = MAX_PAGE_WIDTH_PX / w;
                newW = Math.round(w * scaleW);
                newH = Math.round(h * scaleW);
              }
              // scale down further if height exceeds max
              if (newH > MAX_PAGE_HEIGHT_PX) {
                const scaleH = MAX_PAGE_HEIGHT_PX / newH;
                newW = Math.round(newW * scaleH);
                newH = Math.round(newH * scaleH);
              }
              return [newW, newH];
            }
          } catch (e) {
            // ignore and fall through
          }
          return [Math.min(400, MAX_PAGE_WIDTH_PX), 300];
        },
      });

      const doc = new Docxtemplater(zip, { paragraphLoop: true, linebreaks: true, modules: [imageModule] });

      // quick diagnostic: list tags present in template so we can detect mismatches
      let templateTags = {};
      try {
        templateTags = doc.getTags() || {};
      } catch (err) {
        console.warn('Could not get template tags', err);
      }

      // Format date as DD MONTH YYYY (Indonesian month names)
      const formatDateIndo = (d) => {
        if (!d) d = new Date();
        const dateObj = typeof d === 'string' ? new Date(d) : d;
        if (isNaN(dateObj)) return '';
        const day = String(dateObj.getDate()).padStart(2, '0');
        const monthNames = [
          'JANUARY',
          'FEBRUARY',
          'MARCH',
          'APRIL',
          'MAY',
          'JUNE',
          'JULY',
          'AUGUST',
          'SEPTEMBER',
          'OCTOBER',
          'NOVEMBER',
          'DECEMBER',
        ];
        const month = monthNames[dateObj.getMonth()] || '';
        const year = dateObj.getFullYear();
        return `${day} ${month} ${year}`;
      };

      const formattedDate = dateHandover ? formatDateIndo(dateHandover) : formatDateIndo(new Date());

      // Prepare data for template (include all image data URLs)
      const data = {
        title: 'HANDOVER RTGS SEWA LAYANAN TAHUN 2025 BATCH 1',
        date: formattedDate,
        report_number: reportNumber || '',
        site_id: siteId || '',
        site_name: siteName || '',
        // the image tag in the template can reference any of these names
        zabbix: zabbixDataUrl || '',
        config1: config1DataUrl || '',
        config2: config2DataUrl || '',
        config3: config3DataUrl || '',
        image: controllerDataUrl || '',
      };

      // Add common alias keys so templates using different placeholder names still work
      const addAlias = (obj, key, value) => {
        if (value === undefined) value = '';
        obj[key] = value;
      };

      // Text aliases for site id / name
      addAlias(data, 'no', data.report_number);
      addAlias(data, 'nomor', data.report_number);
      addAlias(data, 'number', data.report_number);
      addAlias(data, 'site-id', data.site_id);
      addAlias(data, 'siteId', data.site_id);
      addAlias(data, 'site id', data.site_id);
      addAlias(data, 'site name', data.site_name);
      addAlias(data, 'site-name', data.site_name);
      addAlias(data, 'siteName', data.site_name);

      // Image aliases
      addAlias(data, 'zabbix-file', data.zabbix);
      addAlias(data, 'zabbix_file', data.zabbix);
      addAlias(data, 'zabbixFile', data.zabbix);

      addAlias(data, 'config-1', data.config1);
      addAlias(data, 'config_1', data.config1);
      addAlias(data, 'config1', data.config1);

      addAlias(data, 'config-2', data.config2);
      addAlias(data, 'config_2', data.config2);
      addAlias(data, 'config2', data.config2);

      addAlias(data, 'config-3', data.config3);
      addAlias(data, 'config_3', data.config3);
      addAlias(data, 'config3', data.config3);

      addAlias(data, 'controller-ap', data.image);
      addAlias(data, 'controller_ap', data.image);
      addAlias(data, 'controllerAP', data.image);
      addAlias(data, 'controller', data.image);

      // Ensure image tags without prefix are also available
      addAlias(data, 'image1', data.image);
      addAlias(data, 'image_1', data.image);

      // Diagnostic: check if image placeholders exist in template tags
      // doc.getTags() can return a nested object (headers, footers, document).
      // Flatten it recursively to collect all tag names that appear anywhere.
      const collectTags = (obj) => {
        const tags = [];
        if (!obj || typeof obj !== 'object') return tags;
        const visit = (o) => {
          for (const k in o) {
            if (!Object.prototype.hasOwnProperty.call(o, k)) continue;
            tags.push(k);
            const v = o[k];
            if (v && typeof v === 'object') visit(v);
          }
        };
        visit(obj);
        return Array.from(new Set(tags));
      };

      const presentTags = collectTags(templateTags);
      const imageKeys = {
        zabbix: ['zabbix', 'zabbix-file', 'zabbixFile', 'zabbix_file'],
        config1: ['config1', 'config-1', 'config_1'],
        config2: ['config2', 'config-2', 'config_2'],
        config3: ['config3', 'config-3', 'config_3'],
        image: ['image', 'controller-ap', 'controller_ap', 'controllerAP', 'controller'],
      };

      const missing = [];
      Object.entries(imageKeys).forEach(([key, aliases]) => {
        const has = aliases.some((a) => presentTags.includes(a));
        if (!has && (data[key] || '').length > 0) missing.push({ key, aliases });
      });

      if (missing.length > 0) {
        const names = missing.map((m) => m.aliases[0]).join(', ');
        // collect which data keys actually have image data
        const providedImages = ['zabbix', 'config1', 'config2', 'config3', 'image'].filter((k) => (data[k] || '').length > 0);
        console.warn('Template tags present (flattened):', presentTags);
        console.warn('Full template tags object:', templateTags);
        console.warn('Image data provided for:', providedImages);
        // alert user so they can adjust template placeholders to image tags; include diagnostic info
        alert(
          `Beberapa placeholder gambar tidak ditemukan di template: ${names}.\n\n` +
            `Tags di template: ${presentTags.join(', ') || '(tidak terdeteksi)'}\n` +
            `Gambar yang dilampirkan: ${providedImages.join(', ') || '(tidak ada)'}\n\n` +
            `Pastikan template menggunakan image tags seperti {%zabbix} atau {%config1} (bukan {{config1}}) untuk memasukkan gambar.`
        );
      }

      // Sanitize file name and set generatedName
      const sanitize = (s) => (s || '').toString().trim().replace(/\s+/g, '_').replace(/[^a-zA-Z0-9_-]/g, '');
      const fileSiteId = sanitize(siteId) || 'unknown';
      const fileSiteName = sanitize(siteName) || 'unknown';
      // filename format: reportNumber.siteID_siteName.docx
      const prefix = (reportNumber || '').toString().trim() || 'no';
      const filename = `${prefix}.${fileSiteId}_${fileSiteName}.docx`;
      setGeneratedName(filename);

      doc.render(data);

      const out = doc.getZip().generate({ type: 'blob' });
      // keep blob and create an object URL to show preview and allow download
      setGeneratedBlob(out);
      if (generatedUrl) {
        try {
          URL.revokeObjectURL(generatedUrl);
        } catch (e) {
          // ignore
        }
      }
      const url = URL.createObjectURL(out);
      setGeneratedUrl(url);
    } catch (err) {
      console.error('Generate error', err);
      alert('Gagal generate dokumen. Periksa console untuk detail.');
    } finally {
      setLoading(false);
    }
  }

  // Generate PDF by converting the generated DOCX to HTML (via mammoth) and rendering with jsPDF
  async function downloadPdfFromDocx() {
    if (!generatedBlob) {
      alert('Silakan generate DOCX terlebih dahulu sebelum mengunduh PDF.');
      return;
    }
    setLoading(true);
    try {
      const arrayBuffer = await generatedBlob.arrayBuffer();
      const result = await mammoth.convertToHtml({ arrayBuffer });
      const html = result && result.value ? result.value : '<p>(Kosong)</p>';

      // Create a hidden container to render HTML
      const container = document.createElement('div');
      container.style.position = 'fixed';
      container.style.left = '-9999px';
      container.style.width = '210mm';
      container.style.background = '#fff';
      container.innerHTML = html;
      document.body.appendChild(container);

      const doc = new jsPDF({ unit: 'mm', format: 'a4' });
      await doc.html(container, {
        callback: function (docInstance) {
          const sanitize = (s) => (s || '').toString().trim().replace(/\s+/g, '_').replace(/[^a-zA-Z0-9_-]/g, '');
          const base = `${(reportNumber || 'no')}.${sanitize(siteId) || 'unknown'}_${sanitize(siteName) || 'unknown'}`;
          docInstance.save(`${base}.pdf`);
        },
        x: 10,
        y: 10,
        html2canvas: { scale: 1.0 },
        width: 190,
      });

      document.body.removeChild(container);
    } catch (err) {
      console.error('downloadPdfFromDocx error', err);
      alert('Gagal membuat PDF dari Word. Periksa console untuk detail.');
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    return () => {
      if (generatedUrl) URL.revokeObjectURL(generatedUrl);
    };
  }, [generatedUrl]);

  return (
    <div className="form-wrapper">
      <div className="form-container">
        {/* Header */}
        <div className="form-header">
          <h1>Generate Laporan Handover</h1>
          <p>Dibuat untuk warga yang malas buat laporan satu-satu</p>
        </div>

        {/* Form */}
        <div className="form-content">
          <form onSubmit={generate}>
            <div className="judul-section">
              <label className="section-label">Judul Laporan</label>
              <input
                type="text"
                value="HANDOVER RTGS SEWA LAYANAN TAHUN 2025 BATCH 1"
                disabled
              />
            </div>

            {/* Info Section */}
            <div className="info-grid">
                <div>
                  <label className="section-label">Nomor</label>
                  <input
                    type="number"
                    placeholder="Masukkan nomor laporan"
                    value={reportNumber}
                    onChange={(e) => setReportNumber(e.target.value)}
                    min="0"
                    step="1"
                  />
                </div>
                <div>
                  <label className="section-label">Site ID</label>
                  <input
                    type="text"
                    placeholder="Masukkan Site ID"
                    value={siteId}
                    onChange={(e) => setSiteId(e.target.value)}
                  />
                </div>
              <div>
                <label className="section-label">Nama Site</label>
                <input
                  type="text"
                  placeholder="Masukkan nama site"
                  value={siteName}
                  onChange={(e) => setSiteName(e.target.value)}
                />
              </div>
              <div>
                <label className="section-label">Tanggal Handover</label>
                <input
                  type="date"
                  value={dateHandover}
                  onChange={(e) => setDateHandover(e.target.value)}
                />
              </div>
            </div>

            {/* Divider */}
            <div className="divider"></div>

            {/* Files Section */}
            <div className="files-section">
              <h3 className="section-title">Upload Gambar / File</h3>
              <div className="files-grid">
                <div className="file-upload-box">
                  <label className="file-upload-label">Zabbix</label>
                  <input
                    type="file"
                    accept="image/*"
                    onChange={(e) => setZabbixFile(e.target.files[0] || null)}
                  />
                </div>

                <div className="file-upload-box">
                  <label className="file-upload-label">Config 1-3</label>
                  <input
                    type="file"
                    accept="image/*"
                    onChange={(e) => setConfig1(e.target.files[0] || null)}
                  />
                </div>

                <div className="file-upload-box">
                  <label className="file-upload-label">Config 4-6</label>
                  <input
                    type="file"
                    accept="image/*"
                    onChange={(e) => setConfig2(e.target.files[0] || null)}
                  />
                </div>

                <div className="file-upload-box">
                  <label className="file-upload-label">Config 7-8</label>
                  <input
                    type="file"
                    accept="image/*"
                    onChange={(e) => setConfig3(e.target.files[0] || null)}
                  />
                </div>
              </div>

              {/* Controller AP */}
              <div className="file-upload-box">
                <label className="file-upload-label">Controller AP (Utama)</label>
                <input
                  type="file"
                  accept="image/*"
                  onChange={(e) => setControllerAp(e.target.files[0] || null)}
                />
              </div>
            </div>
            
            {/* Action Buttons */}
            <div className="button-container">
              <button
                type="submit"
                className="btn-generate"
                disabled={loading}
              >
                {loading ? (
                  <>
                    <span className="spinner">⟳</span>
                    Generating...
                  </>
                ) : (
                  '✓ Generate Laporan'
                )}
              </button>

              {generatedBlob && (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '12px', alignItems: 'center' }}>
                  <button
                    type="button"
                    className="btn-download"
                    onClick={() => saveAs(generatedBlob, generatedName)}
                  >
                    ⬇ Download {generatedName}
                  </button>
                  <div className="download-info">
                    {(generatedBlob.size / 1024).toFixed(1)} KB
                  </div>
                  {generatedBlob && (
                    <button
                      type="button"
                      className="btn-download"
                      onClick={downloadPdfFromDocx}
                      disabled
                    >
                      ⬇ Download PDF (from DOCX) MASIH ERROR JANCOK
                    </button>
                  )}
                </div>
              )}
            </div>
          </form>
        </div>
        <div className="form-footer">
            <p>
            &copy; 2025 AWP - Kalo erro bisa chat 087877147229
            </p>
        </div>
      </div>
    </div>
  );
}
