<template>
  <div>
    <Analytics />
    <SpeedInsights />
    <main class="app-shell">
      <header class="hero">
        <div class="hero-title">
          <img src="/icon.png" alt="Excel to JSON icon" class="hero-icon" />
          <h1>Excel to JSON</h1>
        </div>
        <p>Upload an Excel file, preview/copy JSON, and optionally export a Word table.</p>
      </header>

      <section class="card">
        <div id="dropZone" class="drop-zone" role="button" tabindex="0" aria-label="Upload Excel file">
          <input id="fileInput" type="file" accept=".xlsx,.xls,.csv" hidden />
          <p><strong>Drop your Excel file here</strong></p>
          <p>or click to browse</p>
        </div>

        <div class="controls">
          <label for="sheetSelect">Sheet</label>
          <select id="sheetSelect" disabled>
            <option>Select a file first</option>
          </select>

          <label for="fileName">Output name</label>
          <input id="fileName" type="text" placeholder="converted" disabled />

          <button id="downloadBtn" disabled>Download Word (.docx)</button>
        </div>
      </section>

      <section class="card preview-wrap">
        <div class="preview-header">
          <h2>Preview</h2>
          <small id="metaText">No file loaded</small>
        </div>
        <div id="preview" class="preview-empty">Preview will appear here.</div>

        <div class="json-header">
          <h3>JSON Preview</h3>
          <div class="json-actions">
            <small id="copyStatus"></small>
            <button id="copyJsonBtn" type="button" disabled>Copy JSON</button>
          </div>
        </div>
        <pre id="jsonPreview" class="json-preview json-empty">JSON preview will appear here.</pre>
      </section>
    </main>

    <div id="datePopup" class="date-popup hidden" role="dialog" aria-modal="true" aria-labelledby="datePopupTitle">
      <div class="date-popup-card">
        <h3 id="datePopupTitle">INV_DATE Format</h3>
        <label for="originDateFormat">Current format</label>
        <input id="originDateFormat" type="text" value="DD-MM-YYYY" />
        <label for="targetDateFormat">Desired format</label>
        <input id="targetDateFormat" type="text" value="YYYY-MM-DD" />
        <div class="date-popup-actions">
          <button id="applyDateFormatBtn" type="button">Apply</button>
          <button id="resetDateFormatBtn" type="button">Reset</button>
        </div>
        <small id="datePopupStatus"></small>
      </div>
    </div>
  </div>
</template>

<script setup>
import { Analytics } from '@vercel/analytics/nuxt'
import { SpeedInsights } from '@vercel/speed-insights/vue'

useHead({
  title: 'Excel to JSON Converter',
  meta: [
    { name: 'viewport', content: 'width=device-width, initial-scale=1.0' }
  ],
  link: [
    { rel: 'icon', type: 'image/png', href: '/icon.png' },
    { rel: 'stylesheet', href: '/style.css' }
  ],
  script: [
    { src: 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js', defer: true },
    { src: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.min.js', defer: true },
    { src: 'https://cdn.jsdelivr.net/npm/file-saver@2.0.5/dist/FileSaver.min.js', defer: true },
    { src: '/app.js', defer: true }
  ]
})
</script>
