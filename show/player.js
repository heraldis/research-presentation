const get = id => document.getElementById(id);
const config = JSON.parse(get('configuration').textContent);
const google = 'https://docs.google.com/presentation/d/' + config.id;
const frame = get('live'), stage = get('stage'), controls = get('controls'), menu = get('options');
const stamp = new Date(config.snapshotAt).toLocaleString('ru-RU', {dateStyle:'short', timeStyle:'short'});
let offline = true, deckPromise, deck, pageNo = 1, generation = 0;
let resizeTimer, peekTimer, noticeTimer, loadTimer;
const media = JSON.parse(get('media').textContent);
const layer = document.createElement('div');
layer.style.cssText = 'position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);pointer-events:none;overflow:hidden';
stage.append(layer);
function clearMedia() {
  for (const video of layer.querySelectorAll('video')) { video.pause(); video.removeAttribute('src'); video.load(); }
  layer.replaceChildren();
  delete layer.dataset.page;
}
function showMedia(width, height) {
  layer.style.width = width + 'px'; layer.style.height = height + 'px';
  if (layer.dataset.page === String(pageNo)) return;
  clearMedia(); layer.dataset.page = String(pageNo);
  for (const placement of media.pages[pageNo - 1] || []) {
    const asset = media.assets[placement.asset];
    const clip = document.createElement(asset.mime === 'video/mp4' ? 'video' : 'img');
    if (clip.tagName === 'VIDEO') {
      clip.muted = true; clip.autoplay = true; clip.playsInline = true; clip.loop = true;
    }
    clip.style.cssText = 'position:absolute;pointer-events:none;background:#111;object-fit:contain';
    for (const prop of ['left','top','width','height']) clip.style[prop] = placement[prop] * 100 + '%';
    clip.style.transform = 'rotate(' + placement.rotation + 'deg)';
    clip.src = 'data:' + asset.mime + ';base64,' + asset.data;
    clip.onerror = () => notice('Этот медиафайл не воспроизводится в браузере.');
    layer.append(clip);
  }
}
get('googleShow').href = google + '/present';
get('sourceStatus').textContent = 'Встроенная копия сохранена ' + stamp + '.';

function peek() {
  controls.classList.add('peek');
  clearTimeout(peekTimer);
  peekTimer = setTimeout(() => controls.classList.remove('peek'), 2600);
}
function notice(message, permanent = false) {
  clearTimeout(noticeTimer);
  get('notice').textContent = message;
  get('notice').hidden = false;
  if (!permanent) noticeTimer = setTimeout(() => get('notice').hidden = true, 3000);
}
function unpack(id) {
  const binary = atob(get(id).textContent.trim());
  return Uint8Array.from(binary, char => char.charCodeAt(0));
}
async function embeddedModule(id) {
  const url = URL.createObjectURL(new Blob([unpack(id)], {type:'text/javascript'}));
  try { return await import(url); } finally { URL.revokeObjectURL(url); }
}
async function openSnapshot() {
  const pdfjs = await embeddedModule('pdfLibrary');
  globalThis.pdfjsWorker = await embeddedModule('pdfWorker');
  return pdfjs.getDocument({data:unpack('snapshot'), isEvalSupported:false, useSystemFonts:false}).promise;
}
function appearance(local) {
  clearMedia();
  offline = local;
  ++generation;
  clearTimeout(loadTimer);
  document.body.classList.toggle('live', !local);
  stage.hidden = !local;
  frame.hidden = local;
  if (menu.open) menu.close();
  peek();
}
function liveShow() {
  appearance(false);
  notice('Загружаем слайды из Google…');
  loadTimer = setTimeout(() => {
    notice('Если показ не открылся, выберите встроенную копию в меню.', true);
    peek();
  }, 12000);
  frame.onload = () => {
    if (offline) return;
    clearTimeout(loadTimer);
    get('notice').hidden = true;
    frame.focus();
  };
  // Request the deck from the beginning each time, using its existing sharing settings.
  frame.src = google + '/embed?start=false&loop=false&rm=minimal&t=' + Date.now();
}
async function paint() {
  if (!deck || !offline) return;
  const token = ++generation;
  try {
    const page = await deck.getPage(pageNo);
    if (token !== generation) return;
    const normal = page.getViewport({scale:1});
    const fit = Math.min(innerWidth / normal.width, innerHeight / normal.height);
    const density = Math.min(devicePixelRatio || 1, 2, 4096 / (fit * Math.max(normal.width, normal.height)));
    const viewport = page.getViewport({scale:fit * density});
    const next = document.createElement('canvas');
    next.width = Math.ceil(viewport.width); next.height = Math.ceil(viewport.height);
    next.style.width = (fit * normal.width) + 'px'; next.style.height = (fit * normal.height) + 'px';
    next.setAttribute('aria-describedby','slideText');
    await page.render({canvasContext:next.getContext('2d', {alpha:false}), viewport}).promise;
    if (token !== generation) return;
    stage.querySelector('canvas').replaceWith(next);
    showMedia(fit * normal.width, fit * normal.height);
    get('count').textContent = pageNo + ' / ' + deck.numPages;
    get('prev').disabled = pageNo === 1;
    get('next').disabled = pageNo === deck.numPages;
    stage.setAttribute('aria-label', 'Слайд ' + pageNo + ' из ' + deck.numPages);
    const content = await page.getTextContent();
    if (token === generation) get('slideText').textContent = content.items.map(item => item.str).join(' ');
  } catch {
    if (token === generation) notice('Не удалось показать страницу встроенной копии.', true);
  }
}
async function localShow() {
  appearance(true);
  frame.onload = null;
  frame.removeAttribute('src');
  notice('Открываем встроенную копию от ' + stamp);
  try {
    deckPromise ??= openSnapshot();
    deck = await deckPromise;
    if (media.pages.length && deck.numPages !== media.pages.length) {
      notice('Порядок страниц PDF и разметка не совпали. Повторите сборку после завершения правок.', true);
      return;
    }
    if (!offline) return;
    await paint();
    if (offline) stage.focus();
  } catch {
    deckPromise = null;
    notice('Для показа встроенной копии откройте HTML в актуальном Chrome, Edge или Firefox.', true);
  }
}
function go(number) {
  if (!deck || !offline) return;
  const index = Math.max(1, Math.min(deck.numPages, number));
  if (index !== pageNo) { clearMedia(); pageNo = index; void paint(); }
}
get('sync').onclick = liveShow;
get('offline').onclick = localShow;
get('menu').onclick = () => menu.showModal();
get('close').onclick = () => menu.close();
menu.addEventListener('close', () => (offline ? stage : frame).focus());
get('prev').onclick = () => go(pageNo - 1);
get('next').onclick = () => go(pageNo + 1);
get('screen').onclick = async () => {
  try {
    if (document.fullscreenElement) await document.exitFullscreen();
    else await document.documentElement.requestFullscreen();
  } catch { notice('Для полного экрана нажмите F11'); }
  (offline ? stage : frame).focus();
};
stage.onclick = event => go(pageNo + (event.clientX < innerWidth * .22 ? -1 : 1));
document.addEventListener('keydown', event => {
  if (menu.open || event.altKey || event.ctrlKey || event.metaKey) return;
  if (event.code === 'Space' && event.target.matches('button,a')) return;
  switch (event.code) {
    case 'ArrowRight': case 'PageDown': case 'Space': go(pageNo + 1); break;
    case 'ArrowLeft': case 'PageUp': go(pageNo - 1); break;
    case 'Home': go(1); break;
    case 'End': go(deck?.numPages || 1); break;
    case 'KeyM': menu.showModal(); break;
    case 'KeyF': get('screen').click(); break;
    default: return;
  }
  event.preventDefault();
});
window.addEventListener('offline', () => {
  if (!offline) { peek(); notice('Связь потеряна. В меню доступна встроенная копия.'); }
});
window.addEventListener('resize', () => {
  clearTimeout(resizeTimer); resizeTimer = setTimeout(paint, 80);
});
void localShow();
