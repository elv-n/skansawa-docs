/**
 * Lightweight Preview Overlay
 */
export function showPreviewOverlay(htmlPages, isLandscape) {
  // Clean up any existing
  const oldContainer = document.getElementById('preview-overlay');
  if (oldContainer) oldContainer.remove();

  // Hide main UI
  const appContainer = document.getElementById('app');
  if (appContainer) appContainer.style.display = 'none';

  if (isLandscape) {
    document.body.classList.add('print-landscape');
  } else {
    document.body.classList.remove('print-landscape');
  }

  // Create container
  const overlay = document.createElement('div');
  overlay.id = 'preview-overlay';
  overlay.className = 'preview-overlay';

  // Toolbar
  const toolbar = document.createElement('div');
  toolbar.className = 'preview-toolbar';

  const btnClose = document.createElement('button');
  btnClose.className = 'preview-back-btn';
  btnClose.innerHTML = '⬅ Kembali';
  
  btnClose.onclick = () => {
    overlay.remove();
    document.body.classList.remove('print-landscape');
    if (appContainer) appContainer.style.display = 'flex'; // Use flex since #app is a flex container
  };

  toolbar.appendChild(btnClose);
  document.body.appendChild(overlay);
  overlay.appendChild(toolbar);

  // Render pages
  htmlPages.forEach((pageHtml, idx) => {
    const paper = document.createElement('div');
    paper.className = isLandscape ? 'paper-page landscape-page' : 'paper-page';
    if (idx > 0) paper.style.marginTop = '24px';
    paper.innerHTML = pageHtml;
    overlay.appendChild(paper);
  });
}
