// Loaded into an isolated blank page. Source arrives as a DevTools argument.
mermaid.initialize({ startOnLoad: false, securityLevel: 'strict', handDrawnSeed: 1 });
window.drawDiagram = async function (source, id) {
  const errors = [];
  const previous = console.error;
  console.error = (...args) => errors.push(args.join(' '));
  document.body.replaceChildren();
  try {
    try {
      await mermaid.parse(source);
    } catch (e) {
      const front = source.match(/^---[ \t]*\n[\s\S]*?\n---[ \t]*\n/);
      const line = e.hash?.loc?.first_line;
      return { error: String(e.message || e).replace(/ on line \d+/gi, ''),
               offset: line ? Number(line) + (front?.[0].split('\n').length - 1 || 0) : 0 };
    }
    const { svg } = await mermaid.render(id, source);
    if (errors.length) throw Error(errors.join('\n'));
    // HTML labels may contain named entities that are not legal in XML.
    const root = new DOMParser().parseFromString(svg, 'text/html').querySelector('svg');
    const w = Math.ceil(root.viewBox.baseVal.width), h = Math.ceil(root.viewBox.baseVal.height);
    if (!(w > 0 && h > 0)) throw Error('Invalid diagram dimensions.');
    const alt = root.querySelector('desc')?.textContent.trim() || root.querySelector('title')?.textContent.trim() || '';
    root.style.removeProperty('max-width');
    // Rasterize from vector source at print resolution, independent of Word's
    // initial CSS size. 4800 pixels give 300 ppi across a 16-inch drawing.
    const preferred = Math.max(2, 4800 / Math.max(w, h));
    for (const scale of new Set([preferred, 2, 1.5, 1])) {
      if (scale > preferred) continue;
      const width = Math.round(w * scale), height = Math.round(h * scale);
      if (Math.max(width, height) > 16000 || width * height > 64000000) continue;
      root.setAttribute('width', width);
      root.setAttribute('height', height);
      const image = new Image();
      image.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(root));
      await image.decode();
      const result = { w, h, alt, scale };
      const canvas = document.createElement('canvas');
      try {
        canvas.width = width;
        canvas.height = height;
        const g = canvas.getContext('2d');
        g.fillStyle = '#fff';
        g.fillRect(0, 0, width, height);
        g.drawImage(image, 0, 0, width, height);
        const data = canvas.toDataURL();
        if (data.startsWith('data:image/png;base64,') && data.length > 22)
          return { ...result, png: data.slice(22) };
      } catch {
        // A browser can disallow canvas export for SVG with HTML labels.
        document.body.style.cssText = 'margin:0;background:white';
        image.style.cssText = 'display:block;width:' + w + 'px;height:' + h + 'px';
        document.body.replaceChildren(image);
        return { ...result, screenshot: true };
      } finally {
        canvas.width = 0;
      }
    }
    throw Error('The diagram is too large to print legibly.');
  } catch (e) {
    return { error: String(e.message || e), offset: 0 };
  } finally {
    console.error = previous;
  }
};
