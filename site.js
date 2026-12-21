document.addEventListener('click', e => {
  const box = document.getElementById('lightbox');
  if (box) return box.remove();
  const img = e.target.closest('.zoomable, .zoom img');
  if (!img) return;
  const o = document.createElement('div');
  o.id = 'lightbox';
  o.append(Object.assign(new Image(), { src: img.src, alt: img.alt }));
  document.body.append(o);
});
document.addEventListener('keydown', e => e.key === 'Escape' && document.getElementById('lightbox')?.remove());
