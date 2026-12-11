function openModal(id){document.getElementById(id).classList.add('visible');if(id==='saleModal')updateSalePrice()}
function closeModal(id){document.getElementById(id).classList.remove('visible')}
function editCar(c){const f=document.getElementById('carForm');f.reset();for(const k of ['id','brand','model','year','body','engine','mileage','transmission','stock','buy','sell','demand']){const e=f.elements.namedItem(k);if(e)e.value=c[k]??''}f.elements.namedItem('id').readOnly=true;openModal('carModal')}
function editExpense(x){const f=document.getElementById('expenseForm');f.elements.namedItem('row').value=x.row;f.elements.namedItem('name').value=x.name;f.elements.namedItem('monthly').value=x.monthly;openModal('expenseModal')}
function updateSalePrice(){const e=document.getElementById('saleCar');if(e&&e.selectedOptions.length)document.getElementById('salePrice').value=e.selectedOptions[0].dataset.price}
document.addEventListener('click',e=>{if(e.target.classList.contains('modalback'))e.target.classList.remove('visible')});
document.addEventListener('keydown',e=>{if(e.key==='Escape')document.querySelectorAll('.modalback.visible').forEach(x=>x.classList.remove('visible'))});
// Local inline SVG icon set: works without an internet connection.
const iconPaths={
'dashboard':'<rect x="3" y="3" width="7" height="9" rx="1"/><rect x="14" y="3" width="7" height="5" rx="1"/><rect x="14" y="12" width="7" height="9" rx="1"/><rect x="3" y="16" width="7" height="5" rx="1"/>',
'car-front':'<path d="m5 17-1 2v2h2v-2h12v2h2v-2l-1-2M5 17H4V9l2-5h12l2 5v8h-1M4 9h16M7 14h.01M17 14h.01"/><path d="M7 17h10"/>',
'receipt':'<path d="M4 3v18l3-2 3 2 3-2 3 2 4-2V3l-3 2-3-2-3 2-3-2-3 2Z"/><path d="M8 10h8M8 14h6"/>',
'wallet':'<rect x="3" y="6" width="18" height="15" rx="2"/><path d="M3 10h18M6 6V4a1 1 0 0 1 1-1h12"/><path d="M16 15h2"/>',
'chart':'<path d="M3 3v18h18M7 16l4-5 4 2 5-7"/><path d="M17 6h3v3"/>',
'sheet':'<rect x="4" y="2" width="16" height="20" rx="2"/><path d="M4 8h16M4 14h16M10 8v14M15 8v14"/>',
'plus':'<path d="M12 5v14M5 12h14"/>',
'download':'<path d="M12 3v12m-5-5 5 5 5-5M4 17v4h16v-4"/>',
'trending':'<path d="m3 17 6-6 4 4 8-8M15 7h6v6"/>',
'garage':'<path d="M3 21V8l9-5 9 5v13M3 10h18M7 21v-8h10v8M7 17h10"/>',
'edit':'<path d="M12 20h9M16 4l4 4-11 11-5 1 1-5L16 4Z"/>',
'trash':'<path d="M3 6h18M8 6V4h8v2M6 6l1 15h10l1-15M10 10v7M14 10v7"/>'};
function renderIcons(){document.querySelectorAll('[data-icon]').forEach(el=>{const p=iconPaths[el.dataset.icon];if(p)el.innerHTML='<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'+p+'</svg>'})}
renderIcons();
// Opening a fresh form must clear stale edit IDs.
document.querySelectorAll('[onclick="openModal(\'carModal\')"]').forEach(b=>b.addEventListener('click',()=>{const f=document.getElementById('carForm');if(f){f.reset();f.elements.namedItem('id').readOnly=false}}));
document.querySelectorAll('[onclick="openModal(\'expenseModal\')"]').forEach(b=>b.addEventListener('click',()=>{const f=document.getElementById('expenseForm');if(f)f.reset()}));
