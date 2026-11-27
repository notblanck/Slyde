const form = document.querySelector('#upload-form');
const statusMessage = document.querySelector('#status');
const submitButton = form.querySelector('button');
const results = document.querySelector('#results');
const download = document.querySelector('#download-report');
const maxUploadBytes = 3_900_000;
let reportUrl;

function setStatus(message, isError = false) {
  statusMessage.textContent = message;
  statusMessage.hidden = !message;
  statusMessage.classList.toggle('error', isError);
}

function showResults(data) {
  const timing = data.minutes ? ` · ${(data.slides.length / data.minutes).toFixed(2)} slides/min` : '';
  document.querySelector('#summary').textContent =
    `${data.filename} · ${data.slides.length} slides · ${data.presentation_type}${timing}`;

  const body = document.querySelector('#slide-rows');
  body.replaceChildren();
  for (const slide of data.slides) {
    const fontSizes = [...slide.font_sizes_pt];
    if (slide.unknown_font_runs) fontSizes.push(`${slide.unknown_font_runs} unknown`);
    const values = [
      slide.number, slide.title || '—', slide.title_type, slide.word_count, slide.bullet_count,
      fontSizes.join(', ') || '—', slide.images, slide.charts, slide.diagrams, slide.tables,
      slide.words_per_visual?.toFixed(1) ?? '—',
    ];
    const row = body.insertRow();
    for (const value of values) row.insertCell().textContent = value;
  }

  if (reportUrl) URL.revokeObjectURL(reportUrl);
  reportUrl = URL.createObjectURL(new Blob([data.report], { type: 'text/markdown;charset=utf-8' }));
  download.href = reportUrl;
  results.hidden = false;
  document.querySelector('#results-title').focus();
}

form.addEventListener('submit', async (event) => {
  event.preventDefault();
  results.hidden = true;
  const fields = new FormData(form);
  const file = fields.get('deck');
  if (!file.name.toLowerCase().endsWith('.pptx')) {
    setStatus('Choose a PowerPoint file ending in .pptx.', true);
    return;
  }
  if (file.size > maxUploadBytes) {
    setStatus('This file exceeds the 3.9 MB online limit. Try a smaller deck or use the command line.', true);
    return;
  }

  submitButton.disabled = true;
  setStatus('Reading your slides…');
  try {
    const response = await fetch('/api/analyze', { method: 'POST', body: fields });
    const data = await response.json().catch(() => ({}));
    if (!response.ok || !Array.isArray(data.slides)) {
      setStatus(data.error || 'The analysis could not finish. Try uploading the file again.', true);
      return;
    }
    showResults(data);
    setStatus('');
  } catch {
    setStatus('The upload did not reach Slyde. Check your connection and try again.', true);
  } finally {
    submitButton.disabled = false;
  }
});
