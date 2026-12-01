const q = new URLSearchParams(location.search);
const lib = q.get('lib'), file = q.get('file'), slide = Number(q.get('slide') || 0);
const out = document.getElementById('out'), status = document.getElementById('status');
const buf = await (await fetch('/s/' + file)).arrayBuffer();
const t0 = performance.now();
try {
  if (lib === 'aiden0z') {
    const { PptxViewer, RECOMMENDED_ZIP_LIMITS } = await import('@aiden0z/pptx-renderer');
    const v = await PptxViewer.open(buf, out, { zipLimits: RECOMMENDED_ZIP_LIMITS, renderMode: 'slide', externalMedia: 'block', fitMode: 'contain', width: 960 });
    await v.goToSlide(slide);
  } else if (lib === 'pptx-preview') {
    const { init } = await import('pptx-preview');
    const p = init(out, { width: 960, height: 540, mode: 'slide' });
    await p.preview(buf);
    for (let i = 0; i < slide; i++) p.renderNextSlide?.();
  } else if (lib === 'pptxviewjs') {
    const m = await import('pptxviewjs');
    const c = document.createElement('canvas'); c.width = 960; c.height = 540; out.appendChild(c);
    const v = new (m.PPTXViewer || m.default.PPTXViewer)({ canvas: c });
    await v.loadFile(new File([buf], file));
    await v.goToSlide(slide); await v.render?.();
  } else if (lib === 'docx-preview') {
    const { renderAsync } = await import('docx-preview');
    out.style.width = 'auto'; await renderAsync(buf, out, out, { inWrapper: true });
  } else if (lib === 'mammoth') {
    const mammoth = (await import('mammoth')).default;
    out.style.width = '816px'; out.style.padding = '40px';
    const r = await mammoth.convertToHtml({ arrayBuffer: buf });
    out.innerHTML = r.value; // research harness only, trusted local sample
  }
  status.textContent = `done ${lib} ${(performance.now() - t0).toFixed(0)}ms`;
} catch (e) { status.textContent = 'error ' + e; console.error(e); }
