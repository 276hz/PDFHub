import './style.css';
import { PDFDocument, StandardFonts, rgb, degrees, pdfjsLib, JSZip, embedUnicodeFont, readPdf, savePdf, renderPageToCanvas, extractPdfText, canvasBlob, zipDownload, download } from './lib/pdf.js';
import { escapeHtml, formatBytes, safeName } from './lib/format.js';
import { parsePageRanges } from './lib/ranges.js';
import Sortable from 'sortablejs';
import { createWorker } from 'tesseract.js';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx';
import pptxgen from 'pptxgenjs';

const groups = [
  { name:'Tổ chức & sắp xếp', icon:'▦', tools:[
    ['merge','Hợp nhất PDF','Gộp nhiều tài liệu thành một PDF theo thứ tự bạn chọn.','layers','PDF'],
    ['split','Tách PDF','Chia tài liệu theo phạm vi trang hoặc từng trang riêng.','scissors','PDF'],
    ['organize','Sắp xếp trang','Kéo thả thumbnail để đổi thứ tự, xoay hoặc xóa trang.','layout-grid','PDF'],
    ['extract','Trích xuất trang','Tạo PDF mới từ những trang bạn chọn.','files','PDF'],
    ['delete','Xóa trang','Loại bỏ trang không cần thiết khỏi tài liệu.','file-minus','PDF'],
    ['rotate','Xoay PDF','Xoay toàn bộ hoặc các trang được chọn.','rotate-cw','PDF'],
    ['copy','Sao chép PDF','Tạo bản sao độc lập của tài liệu.','copy','PDF']
  ]},
  { name:'Chuyển đổi định dạng', icon:'⇄', tools:[
    ['images','Ảnh sang PDF','JPG, PNG, WebP thành một tài liệu PDF.','image','IMAGE'],
    ['toimages','PDF sang JPG / PNG','Xuất từng trang thành ảnh chất lượng tùy chọn.','images','PDF'],
    ['text','PDF sang văn bản','Trích xuất văn bản có thể chọn từ PDF.','file-text','PDF'],
    ['markdown','PDF sang Markdown','Trích xuất nội dung thành Markdown có phân trang.','file-code','PDF'],
    ['word','PDF sang Word','Tạo DOCX từ lớp văn bản có thể trích xuất.','file-ms-word','PDF'],
    ['excel','PDF sang Excel','Đưa văn bản PDF thành bảng tính XLSX.','file-spreadsheet','PDF'],
    ['slides','PDF sang PowerPoint','Tạo PPTX với nội dung văn bản theo trang.','presentation','PDF'],
    ['docxpdf','Word sang PDF','Chuyển DOCX thành PDF dạng văn bản.','file-ms-word','DOCX'],
    ['xlsxpdf','Excel sang PDF','Chuyển bảng tính XLSX thành PDF dạng bảng.','file-spreadsheet','XLSX'],
    ['pptxpdf','PowerPoint sang PDF','Trích xuất văn bản slide PPTX sang PDF.','presentation','PPTX'],
    ['webpdf','Trang web sang PDF','Mở trang web trong tab mới để in và lưu thành PDF.','globe','WEB']
  ]},
  { name:'Chỉnh sửa & tối ưu', icon:'✧', tools:[
    ['compress','Nén PDF','Giảm dung lượng bằng cách rasterize trang; có đánh đổi chất lượng.','minimize','PDF'],
    ['edit','Thêm nội dung vào PDF','Chèn chữ, hình chữ nhật, đường kẻ và hình elip.','edit-3','PDF'],
    ['number','Đánh số trang','Thêm số trang, tiền tố và vị trí tùy chỉnh.','list-ordered','PDF'],
    ['watermark','Watermark','Thêm dấu chìm văn bản có thể tùy chỉnh.','droplet','PDF'],
    ['crop','Cắt trang PDF','Điều chỉnh lề cắt theo phần trăm trang.','crop','PDF'],
    ['compare','So sánh PDF','So sánh lớp văn bản của hai phiên bản.','git-compare','PDF'],
    ['repair','Thử sửa PDF','Đọc và tái tạo các trang còn truy cập được.','wrench','PDF'],
    ['metadata','Metadata PDF','Xem, sửa tiêu đề, tác giả và thông tin tài liệu.','info','PDF']
  ]},
  { name:'Bảo mật, ký & biểu mẫu', icon:'◈', tools:[
    ['sign','Ký PDF','Vẽ chữ ký trực tiếp và chèn vào tài liệu.','pen-line','PDF'],
    ['forms','Điền biểu mẫu PDF','Đọc và điền các trường biểu mẫu AcroForm.','form-input','PDF'],
    ['formcreate','Tạo biểu mẫu PDF','Tạo PDF mới có trường nhập liệu và checkbox.','clipboard-plus','PDF'],
    ['redact','Che thông tin PDF','Che vùng chỉ định và rasterize trang để loại bỏ lớp văn bản gốc.','shield-check','PDF']
  ]},
  { name:'OCR & công cụ thông minh', icon:'◎', tools:[
    ['ocr','OCR tài liệu','Nhận dạng văn bản trong ảnh hoặc PDF scan.','scan-text','PDF / IMAGE'],
    ['summary','Tóm tắt tài liệu','Tạo tóm tắt trích xuất cục bộ, không dùng AI cloud.','sparkles','PDF'],
    ['scan','Quét tài liệu','Dùng camera để chụp trang và tạo PDF.','camera','CAMERA'],
    ['webcapture','Chụp nội dung web','Mở chế độ in của trang hiện tại.','monitor','WEB']
  ]}
];
const allTools = groups.flatMap(g=>g.tools);
const state = { files:[], active:null, busy:false, theme:localStorage.getItem('pdfhub-theme')||'dark', lang:localStorage.getItem('pdfhub-lang')||'vi', worker:null, signature:null, camera:null };
const $ = s=>document.querySelector(s), app=$('#app');
const icon = (name)=>`<span class="ico" aria-hidden="true">${({layers:'▱',scissors:'✂', 'layout-grid':'▦',files:'▤','file-minus':'⊟','rotate-cw':'↻',copy:'▣',image:'▧',images:'▧', 'file-text':'≡','file-code':'⌘','file-ms-word':'W','file-spreadsheet':'▦',presentation:'▥',globe:'◎',minimize:'⇣','edit-3':'✎', 'list-ordered':'☷',droplet:'◉',crop:'⌗','git-compare':'⇄',wrench:'⌘',info:'ⓘ','pen-line':'✍','form-input':'▤','clipboard-plus':'⊞','shield-check':'⬡','scan-text':'▤',sparkles:'✧',camera:'◉',monitor:'▣'})[name]||'✦'}</span>`;

function renderShell(){
 app.innerHTML=`<div class="ambient a1"></div><div class="ambient a2"></div><header class="topbar"><a class="brand" href="#home"><span class="brand-logo">P<span>✦</span></span><span>pdf<span>hub</span><small>DOCUMENT STUDIO</small></span></a><nav><a href="#tools">${state.lang==='vi'?'Công cụ':'Tools'}</a><a href="#workflow">Workflow</a><a href="#privacy">Privacy</a></nav><div class="top-actions"><button class="icon-btn" id="lang" title="Language">${state.lang==='vi'?'VI':'EN'}</button><button class="icon-btn" id="theme" title="Theme">${state.theme==='dark'?'☼':'☾'}</button><a class="github-link" href="https://github.com" target="_blank" rel="noreferrer">Personal edition ↗</a></div></header>
 <main id="home"><section class="hero"><div class="hero-copy"><div class="kicker"><span class="pulse"></span> PRIVATE DOCUMENT WORKSPACE <span class="kicker-line"></span> FREE FOREVER*</div><h1>Your documents.<br><em>Your rules.</em></h1><p class="hero-lead">Một không gian xử lý tài liệu toàn diện. Chuyển đổi, tổ chức, chỉnh sửa và bảo vệ PDF — ưu tiên xử lý ngay trên thiết bị của bạn.</p><div class="hero-cta"><button class="btn btn-primary" id="explore">Khám phá công cụ <span>↗</span></button><button class="btn btn-quiet" id="quick-open">＋ Mở tài liệu</button></div><div class="hero-proof"><span>◈ Local-first</span><span>✳ Không tài khoản</span><span>⌁ Open-source engines</span></div></div><div class="hero-art"><div class="orbit orbit-one"></div><div class="orbit orbit-two"></div><div class="float-card card-back"><div class="mini-lines"><i></i><i></i><i></i></div><b>DOCX</b><small>CONVERT</small></div><div class="pdf-sheet"><div class="sheet-top"><span class="sheet-dot"></span><span class="sheet-dot"></span><span class="sheet-dot"></span><span>DOCUMENT / 001</span></div><div class="sheet-mark">PDF<span>.</span></div><div class="sheet-title">The art of<br>getting things<br><em>done.</em></div><div class="sheet-lines"><i></i><i></i><i></i><i></i></div><div class="sheet-footer"><span>PDFHUB STUDIO</span><span>01 — 08</span></div></div><div class="float-card card-front"><span class="check-orb">✓</span><b>Ready</b><small>100% LOCAL</small></div><div class="art-caption">FIG. 01 — DOCUMENT FLOW</div></div></section>
 <section class="stats-strip"><div><strong>34<span>+</span></strong><small>TOOLS & WORKFLOWS</small></div><div><strong>0<span>₫</span></strong><small>MANDATORY API COST</small></div><div><strong>100<span>%</span></strong><small>LOCAL-FIRST DESIGN</small></div><div class="strip-note">Built for the way<br><em>you work.</em></div></section>
 <section class="workspace" id="tools"><div class="section-heading"><div><div class="eyebrow">THE TOOLKIT / 01</div><h2>One workspace.<br><em>Every document task.</em></h2></div><p>Chọn một công cụ để bắt đầu. Mọi thao tác đều được thiết kế với quy trình rõ ràng và khả năng kiểm soát file.</p></div><div class="tool-controls"><div class="search-wrap"><span>⌕</span><input id="search" placeholder="Tìm công cụ, ví dụ: merge, OCR, watermark…"><kbd>⌘ K</kbd></div><div class="filter-pills" id="filters"><button class="filter active" data-filter="all">Tất cả</button>${groups.map((g,i)=>`<button class="filter" data-filter="${i}">${g.name}</button>`).join('')}</div></div><div id="tool-sections"></div></section>
 <section class="workflow" id="workflow"><div class="workflow-head"><div><div class="eyebrow">A BETTER WORKFLOW / 02</div><h2>Less friction.<br><em>More flow.</em></h2></div><div class="workflow-note">Một quy trình tài liệu gọn gàng, từ file đầu vào đến kết quả cuối cùng.</div></div><div class="steps"><article><span>01</span><div class="step-icon">↥</div><h3>Bring it in</h3><p>Chọn tài liệu từ thiết bị hoặc kéo thả trực tiếp vào công cụ.</p></article><article><span>02</span><div class="step-icon">✳</div><h3>Make it yours</h3><p>Tùy chỉnh trang, định dạng, chất lượng và các tùy chọn xử lý.</p></article><article><span>03</span><div class="step-icon">↧</div><h3>Take it away</h3><p>Kiểm tra kết quả và tải file đã xử lý về thiết bị.</p></article></div></section>
 <section class="privacy-section" id="privacy"><div class="privacy-orb">◈</div><div><div class="eyebrow">PRIVACY BY DESIGN / 03</div><h2>Your files are<br><em>not our business.</em></h2><p>PDFHub ưu tiên xử lý cục bộ. Tệp được đọc trong bộ nhớ trình duyệt và không được gửi đến máy chủ PDFHub. Một số engine OCR hoặc font có thể cần tải tài nguyên mã nguồn mở khi sử dụng lần đầu.</p><div class="privacy-tags"><span>LOCAL PROCESSING</span><span>NO ACCOUNT</span><span>NO ANALYTICS</span></div></div></section>
 </main><footer><a class="brand" href="#home"><span class="brand-logo">P<span>✦</span></span><span>pdf<span>hub</span><small>DOCUMENT STUDIO</small></span></a><div>Independent project · Not affiliated with iLovePDF</div><div>Free tools, honest limitations. © 2026 PDFHub</div></footer><div id="modal-root"></div><div id="toast" role="status"></div>`;
 document.documentElement.dataset.theme=state.theme;
 $('#theme').onclick=()=>{state.theme=state.theme==='dark'?'light':'dark';localStorage.setItem('pdfhub-theme',state.theme);document.documentElement.dataset.theme=state.theme;$('#theme').textContent=state.theme==='dark'?'☼':'☾'};
 $('#lang').onclick=()=>{state.lang=state.lang==='vi'?'en':'vi';localStorage.setItem('pdfhub-lang',state.lang);toast('Language preference saved. Some tool labels remain Vietnamese in this build.');$('#lang').textContent=state.lang.toUpperCase()};
 $('#explore').onclick=()=>$('#tools').scrollIntoView({behavior:'smooth'});$('#quick-open').onclick=()=>openTool('merge');
 $('#search').oninput=renderToolSections;$('#filters').onclick=e=>{const b=e.target.closest('[data-filter]');if(!b)return;document.querySelectorAll('.filter').forEach(x=>x.classList.toggle('active',x===b));renderToolSections()};
 $('#search').addEventListener('keydown',e=>{if(e.key==='Escape'){e.target.value='';renderToolSections()}});
 renderToolSections();
}
function renderToolSections(){
 const q=$('#search').value.trim().toLowerCase(), filter=$('.filter.active')?.dataset.filter||'all';
 const html=groups.map((g,i)=>{if(filter!=='all'&&filter!==String(i))return '';const tools=g.tools.filter(t=>!q||(t[1]+' '+t[2]+' '+t[0]).toLowerCase().includes(q));if(!tools.length)return '';return `<section class="tool-group"><div class="group-head"><div><span class="group-index">0${i+1}</span><h3>${g.name}</h3></div><span>${String(tools.length).padStart(2,'0')} TOOLS</span></div><div class="tool-grid">${tools.map(t=>`<button class="tool-card" data-tool="${t[0]}"><div class="tool-card-top">${icon(t[3])}<span class="file-type">${t[4]}</span></div><strong>${t[1]}</strong><p>${t[2]}</p><span class="tool-arrow">↗</span></button>`).join('')}</div></section>`}).join('');
 $('#tool-sections').innerHTML=html||'<div class="no-results">Không tìm thấy công cụ. Thử từ khóa khác nhé.</div>';
 $('#tool-sections').querySelectorAll('[data-tool]').forEach(b=>b.onclick=()=>openTool(b.dataset.tool));
}
function toast(message,type='info'){const el=$('#toast');el.textContent=message;el.dataset.type=type;el.classList.add('show');clearTimeout(toast.timer);toast.timer=setTimeout(()=>el.classList.remove('show'),3500)}
function field(label,id,placeholder='',type='text',value=''){return `<label class="field-label" for="${id}">${label}</label><input class="field" id="${id}" type="${type}" placeholder="${placeholder}" value="${value}">`}
function selectField(label,id,options){return `<label class="field-label" for="${id}">${label}</label><select class="field" id="${id}">${options.map(o=>`<option value="${o[0]}">${o[1]}</option>`).join('')}</select>`}
function optionsFor(id){
 const ranges=field('Trang cần xử lý','pages','Ví dụ: 1-3, 5, 8-10');
 if(['split','extract','delete'].includes(id))return ranges+`<p class="hint">Đánh số từ 1. Hỗ trợ trang đơn và khoảng trang, ví dụ 1-3, 5, 8-10.</p>${id==='split'?`<label class="check-row"><input type="checkbox" id="each-page"> Xuất mỗi trang thành một PDF riêng trong ZIP</label>`:''}`;
 if(id==='rotate')return selectField('Góc xoay','angle',[['90','90° theo chiều kim đồng hồ'],['180','180°'],['270','270° ngược chiều kim đồng hồ']])+`<label class="check-row"><input type="checkbox" id="rotate-selected"> Chỉ xoay các trang trong phạm vi</label>${ranges}`;
 if(id==='watermark')return field('Nội dung watermark','watermarkText','CONFIDENTIAL','text','CONFIDENTIAL')+`<label class="field-label" for="opacity">Độ mờ</label><input class="field" id="opacity" type="range" min="0.1" max="0.8" step="0.05" value="0.22">`+selectField('Vị trí','wm-position',[['diagonal','Chéo giữa trang'],['center','Chính giữa'],['bottom','Phía dưới']]);
 if(id==='number')return field('Tiền tố','prefix','Ví dụ: Trang','text','')+selectField('Vị trí','position',[['bottom-center','Dưới chính giữa'],['bottom-right','Dưới bên phải'],['bottom-left','Dưới bên trái'],['top-right','Trên bên phải']])+field('Bắt đầu từ','start-number','1','number','1');
 if(id==='compress')return selectField('Mức tối ưu','quality',[['screen','Nhẹ — 110 DPI'],['balanced','Cân bằng — 150 DPI'],['high','Chất lượng — 200 DPI']])+`<p class="hint warning">Nén bằng raster hóa trang: file thường nhỏ hơn nhưng văn bản không còn chọn/copy được. Giữ file gốc trước khi dùng.</p>`;
 if(id==='toimages')return selectField('Định dạng ảnh','image-format',[['image/jpeg','JPG'],['image/png','PNG']])+field('Độ phân giải (DPI)','dpi','150','number','150');
 if(id==='crop')return field('Lề cắt mỗi cạnh (%)','crop-margin','5','number','5')+`<p class="hint">Giá trị 0–40%. Áp dụng đồng đều bốn cạnh.</p>`;
 if(id==='edit')return selectField('Loại nội dung','edit-type',[['text','Văn bản'],['rect','Hình chữ nhật'],['ellipse','Hình elip'],['line','Đường kẻ']])+field('Nội dung (nếu là văn bản)','edit-text','Nhập nội dung','text','')+field('Vị trí X (pt)','edit-x','50','number','50')+field('Vị trí Y từ đáy (pt)','edit-y','50','number','50')+field('Màu HEX','edit-color','#E84B3C','text','#E84B3C')+field('Cỡ chữ / độ dày','edit-size','18','number','18');
 if(id==='metadata')return field('Tiêu đề','meta-title','')+field('Tác giả','meta-author','')+field('Chủ đề','meta-subject','')+field('Từ khóa','meta-keywords','');
 if(id==='ocr')return selectField('Ngôn ngữ OCR','ocr-lang',[['eng','English'],['vie','Tiếng Việt'],['eng+vie','English + Vietnamese']])+`<p class="hint">Dữ liệu ngôn ngữ được tải khi chạy lần đầu. OCR có thể mất thời gian trên thiết bị di động.</p>`;
 if(id==='summary')return selectField('Độ dài','summary-length',[['short','Ngắn'],['medium','Trung bình'],['long','Chi tiết']])+`<p class="hint">Tóm tắt trích xuất bằng thuật toán cục bộ dựa trên câu và tần suất từ; không phải mô hình AI tạo sinh.</p>`;
 if(id==='redact')return field('Số trang (mặc định tất cả)','redact-pages','Ví dụ: 1, 3-4','text','')+field('X (từ trái, %)','redact-x','10','number','10')+field('Y (từ trên, %)','redact-y','20','number','20')+field('Chiều rộng (%)','redact-w','30','number','30')+field('Chiều cao (%)','redact-h','5','number','5')+`<p class="hint warning">Chỉ dùng khi bạn xác định chính xác vùng cần che. Toàn bộ trang được raster hóa để loại bỏ lớp văn bản gốc; nội dung ngoài vùng che vẫn nhìn thấy.</p>`;
 if(id==='sign')return `<div class="signature-wrap"><canvas id="signature-pad" width="700" height="180"></canvas><button class="btn btn-quiet btn-small" id="clear-sign">Xóa chữ ký</button></div><p class="hint">Vẽ chữ ký bằng chuột hoặc ngón tay trong khung.</p>`;
 if(id==='forms')return `<p class="hint">Công cụ đọc các trường AcroForm sẵn có và hỗ trợ điền trường văn bản và checkbox. Các loại trường phức tạp hơn có thể chưa được hỗ trợ.</p>`;
 if(id==='formcreate')return field('Tên trường văn bản','form-name','full_name','text','full_name')+field('Nhãn trường','form-label','Họ và tên','text','Họ và tên')+field('Số trang','form-page','1','number','1')+`<p class="hint">Tạo một PDF A4 mới có trường văn bản và checkbox mẫu.</p>`;
 if(id==='compare')return `<p class="hint">Chọn hai PDF để so sánh lớp văn bản trích xuất. Không phải so sánh pixel hoặc so sánh chữ ký số.</p>`;
 if(id==='scan')return `<div class="camera-box"><video id="camera-video" autoplay playsinline></video><canvas id="camera-canvas" hidden></canvas><button class="btn btn-quiet" id="camera-start">Bật camera</button><button class="btn btn-primary" id="camera-capture" disabled>Chụp trang</button><div id="camera-count">Chưa chụp trang nào</div></div>`;
 if(id==='webpdf'||id==='webcapture')return field('Địa chỉ trang web','web-url','https://example.com')+`<p class="hint">Mở trang web trong tab mới. Tại trang đó, dùng chức năng In / Print của trình duyệt và chọn Save as PDF. Website không thể tự động in nội dung của một domain khác do cơ chế bảo mật trình duyệt.</p>`;
 if(id==='docxpdf')return `<p class="hint">Chuyển DOCX sang PDF dạng văn bản cơ bản. Bố cục phức tạp, hình ảnh, biểu đồ và bảng có thể không được giữ nguyên.</p>`;
 if(id==='xlsxpdf')return `<p class="hint">Chuyển các sheet trong XLSX sang PDF dạng bảng. Định dạng ô và biểu đồ có thể không được giữ nguyên.</p>`;
 if(id==='pptxpdf')return `<p class="hint">Trích xuất văn bản từ slide và tạo PDF theo trang. Hình ảnh, animation và bố cục slide không được tái tạo đầy đủ.</p>`;
 if(id==='word'||id==='excel'||id==='slides')return `<p class="hint">Tạo tệp Office từ văn bản có thể trích xuất trong PDF. Bố cục trang gốc không được bảo toàn tuyệt đối.</p>`;
 if(id==='repair')return `<p class="hint">Thử đọc các trang có thể truy cập được và ghi lại PDF mới. Không thể khôi phục dữ liệu đã mất hoặc cấu trúc bị hỏng nặng.</p>`;
 if(id==='markdown'||id==='text')return `<p class="hint">Trích xuất lớp văn bản hiện có. PDF scan cần OCR trước khi có thể trích xuất nội dung.</p>`;
 if(id==='copy')return `<p class="hint">Tạo bản sao PDF không thay đổi nội dung.</p>`;
 return '';
}
function acceptedFor(id){if(id==='images')return 'image/jpeg,image/png,image/webp';if(id==='docxpdf')return '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document';if(id==='xlsxpdf')return '.xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel';if(id==='pptxpdf')return '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation';if(id==='ocr'||id==='scan')return 'application/pdf,image/*';if(id==='compare')return 'application/pdf';return 'application/pdf'}
function multiFor(id){return ['merge','images','compare'].includes(id)}
function openTool(id){
 const tool=allTools.find(t=>t[0]===id);if(!tool)return;
 state.active=id;state.files=[];state.busy=false;
 const accepts=acceptedFor(id),multi=multiFor(id);
 $('#modal-root').innerHTML=`<div class="modal-backdrop" id="backdrop"><section class="tool-modal"><header class="modal-head"><div><div class="modal-kicker">PDFHUB TOOL / ${String(allTools.findIndex(t=>t[0]===id)+1).padStart(2,'0')}</div><h2>${tool[1]}</h2><p>${tool[2]}</p></div><button class="close-btn" id="close-modal">×</button></header><div class="modal-content"><div class="dropzone" id="dropzone"><div class="drop-icon">↥</div><strong>Kéo thả ${multi?'các tệp':'tệp'} vào đây</strong><span>${id==='images'?'JPG, PNG, WebP':id==='docxpdf'?'DOCX':id==='xlsxpdf'?'XLSX / XLS':id==='pptxpdf'?'PPTX':id==='compare'?'Chọn hai tệp PDF':'PDF'} · ${multi?'Có thể chọn nhiều tệp':'Một tệp'}</span><button class="btn btn-secondary" id="choose-files">Chọn tệp từ thiết bị</button><input type="file" id="file-picker" ${multi?'multiple':''} accept="${accepts}" hidden></div><div class="selected-files" id="selected-files"></div><div class="options-area" id="options-area">${optionsFor(id)}</div><div id="preview-area"></div><div class="progress-wrap" id="progress-wrap"><div class="progress-label"><span id="progress-label">Đang xử lý…</span><span id="progress-value">0%</span></div><div class="progress-track"><i id="progress-bar"></i></div></div><div class="result-status" id="result-status" aria-live="polite"></div><div class="modal-actions"><button class="btn btn-quiet" id="cancel-tool">Hủy</button><button class="btn btn-primary" id="run-tool">${tool[1]} <span>↗</span></button></div></div></section></div>`;
 $('#close-modal').onclick=closeModal;$('#cancel-tool').onclick=closeModal;$('#backdrop').onclick=e=>{if(e.target.id==='backdrop')closeModal()};
 const picker=$('#file-picker');$('#choose-files').onclick=()=>picker.click();$('#dropzone').onclick=e=>{if(e.target.closest('button'))return;picker.click()};picker.onchange=()=>addFiles(picker.files);
 $('#dropzone').ondragover=e=>{e.preventDefault();$('#dropzone').classList.add('dragging')};$('#dropzone').ondragleave=()=>$('#dropzone').classList.remove('dragging');$('#dropzone').ondrop=e=>{e.preventDefault();$('#dropzone').classList.remove('dragging');addFiles(e.dataTransfer.files)};
 $('#run-tool').onclick=runTool;
 if(id==='sign')initSignature();if(id==='scan')initCamera();
}
function closeModal(){stopCamera();state.active=null;state.files=[];$('#modal-root').innerHTML=''}
function addFiles(fileList){const id=state.active;for(const f of fileList){const valid=id==='images'?f.type.startsWith('image/'):id==='docxpdf'?f.name.toLowerCase().endsWith('.docx'):id==='xlsxpdf'?/\.(xlsx|xls)$/i.test(f.name):id==='pptxpdf'?f.name.toLowerCase().endsWith('.pptx'):id==='ocr'?f.type==='application/pdf'||f.type.startsWith('image/'):f.type==='application/pdf'||f.name.toLowerCase().endsWith('.pdf');if(!valid){toast(`Không hỗ trợ định dạng: ${f.name}`,'error');continue}if(!state.files.some(x=>x.name===f.name&&x.size===f.size))state.files.push(f)}renderSelected()}
function renderSelected(){const el=$('#selected-files');el.innerHTML=state.files.map((f,i)=>`<div class="selected-file" data-index="${i}"><span class="file-chip">${f.type.startsWith('image/')?'▧':'PDF'}</span><div class="file-meta"><strong>${escapeHtml(f.name)}</strong><small>${formatBytes(f.size)}</small></div><button class="remove-file" data-remove="${i}" aria-label="Remove">×</button></div>`).join('');el.querySelectorAll('[data-remove]').forEach(b=>b.onclick=()=>{state.files.splice(+b.dataset.remove,1);renderSelected()});if(state.active==='organize'&&state.files.length)renderOrganizer();}
function progress(value,label){$('#progress-wrap').classList.add('visible');$('#progress-label').textContent=label;$('#progress-value').textContent=`${Math.round(value)}%` ;$('#progress-bar').style.width=`${value}%`}
function report(message,type='info'){const el=$('#result-status');el.textContent=message;el.className=`result-status visible ${type}`}
function initSignature(){const c=$('#signature-pad'),ctx=c.getContext('2d');ctx.strokeStyle='#111827';ctx.lineWidth=3;ctx.lineCap='round';let drawing=false,last=null;const point=e=>{const r=c.getBoundingClientRect();return {x:(e.clientX-r.left)*c.width/r.width,y:(e.clientY-r.top)*c.height/r.height}};c.onpointerdown=e=>{drawing=true;last=point(e);c.setPointerCapture(e.pointerId)};c.onpointermove=e=>{if(!drawing)return;const p=point(e);ctx.beginPath();ctx.moveTo(last.x,last.y);ctx.lineTo(p.x,p.y);ctx.stroke();last=p};c.onpointerup=c.onpointercancel=()=>drawing=false;$('#clear-sign').onclick=()=>ctx.clearRect(0,0,c.width,c.height);}
async function initCamera(){try{state.camera=await navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'}},audio:false});$('#camera-video').srcObject=state.camera;$('#camera-capture').disabled=false}catch(e){report('Không thể bật camera. Hãy kiểm tra quyền camera của trình duyệt.','error')}let shots=[];$('#camera-start').onclick=()=>initCamera();$('#camera-capture').onclick=async()=>{const v=$('#camera-video'),c=$('#camera-canvas');c.width=v.videoWidth;c.height=v.videoHeight;c.getContext('2d').drawImage(v,0,0);shots.push(await canvasBlob(c,'image/jpeg',.9));$('#camera-count').textContent=`Đã chụp ${shots.length} trang`;$('#run-tool').onclick=async()=>{if(!shots.length)return report('Hãy chụp ít nhất một trang.','error');const doc=await PDFDocument.create();for(const blob of shots){const img=await doc.embedJpg(await blob.arrayBuffer()),p=doc.addPage([img.width,img.height]);p.drawImage(img,{x:0,y:0,width:img.width,height:img.height})}await savePdf(doc,'scanned-document.pdf');report('Đã tạo PDF từ camera.','success')}}}
function stopCamera(){if(state.camera){state.camera.getTracks().forEach(t=>t.stop());state.camera=null}}
function hexColor(value){const m=(value||'#E84B3C').match(/^#?([0-9a-f]{6})$/i);if(!m)return rgb(.91,.29,.23);const n=parseInt(m[1],16);return rgb(((n>>16)&255)/255,((n>>8)&255)/255,(n&255)/255)}
async function runTool(){if(state.busy)return;const id=state.active;try{if(!state.files.length&&id!=='webpdf'&&id!=='webcapture'&&id!=='formcreate')throw new Error('Hãy chọn tệp trước khi tiếp tục.');if(id==='compare'&&state.files.length!==2)throw new Error('Hãy chọn chính xác hai tệp PDF.');state.busy=true;$('#run-tool').disabled=true;$('#run-tool').innerHTML='<span class="spinner"></span> Đang xử lý';progress(5,'Đang chuẩn bị…');await execute(id);progress(100,'Hoàn tất');report('Đã xử lý xong. Tệp đã được tạo trên thiết bị của bạn.','success');$('#run-tool').textContent='Hoàn tất ✓';}catch(e){console.error(e);report(e?.message||'Không thể xử lý tệp này.','error');$('#run-tool').disabled=false;$('#run-tool').textContent='Thử lại ↗';}finally{state.busy=false}}
async function execute(id){
 const files=state.files,base=safeName(files[0]?.name||'document');
 if(id==='webpdf'||id==='webcapture'){const url=new URL($('#web-url').value);if(!['http:','https:'].includes(url.protocol))throw Error('Chỉ hỗ trợ địa chỉ HTTP hoặc HTTPS.');window.open(url.href,'_blank','noopener,noreferrer');report('Đã mở trang web trong tab mới. Dùng Print → Save as PDF tại tab đó.');return}
 if(id==='scan'){if(!state.camera)throw Error('Hãy bật camera và chụp ít nhất một trang.');throw Error('Hãy dùng nút Chụp trang, sau đó chọn Tạo PDF.');}
 if(id==='images'){const doc=await PDFDocument.create();for(let i=0;i<files.length;i++){progress(15+i/files.length*75,`Đang thêm ảnh ${i+1}/${files.length}`);const f=files[i],bytes=await f.arrayBuffer();let img;if(f.type==='image/png')img=await doc.embedPng(bytes);else if(f.type==='image/jpeg')img=await doc.embedJpg(bytes);else{const bitmap=await createImageBitmap(f),c=document.createElement('canvas');c.width=bitmap.width;c.height=bitmap.height;c.getContext('2d').drawImage(bitmap,0,0);img=await doc.embedJpg(await (await canvasBlob(c,'image/jpeg')).arrayBuffer())}const p=doc.addPage([img.width,img.height]);p.drawImage(img,{x:0,y:0,width:img.width,height:img.height})}await savePdf(doc,'images-to-pdf.pdf');return}
 if(id==='docxpdf'){const f=files[0],res=await mammoth.extractRawText({arrayBuffer:await f.arrayBuffer()});await textToPdf(res.value,'docx-to-pdf.pdf');return}
 if(id==='xlsxpdf'){const wb=XLSX.read(await files[0].arrayBuffer()),doc=await PDFDocument.create(),font=await embedUnicodeFont(doc),bold=font;for(const sheetName of wb.SheetNames){const rows=XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{header:1,raw:false});let p=doc.addPage([595,842]),y=800;p.drawText(sheetName.slice(0,70),{x:40,y,size:16,font:bold});y-=32;for(const row of rows){const line=row.map(x=>String(x??'')).join('  |  ').slice(0,110);if(y<45){p=doc.addPage([595,842]);y=800}p.drawText(line,{x:40,y,size:8,font});y-=13}}await savePdf(doc,'excel-to-pdf.pdf');return}
 if(id==='pptxpdf'){const zip=await JSZip.loadAsync(await files[0].arrayBuffer()),names=Object.keys(zip.files).filter(n=>/^ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a,b)=>Number(a.match(/slide(\d+)/)[1])-Number(b.match(/slide(\d+)/)[1]));const doc=await PDFDocument.create(),font=await embedUnicodeFont(doc);for(const name of names){const xml=await zip.file(name).async('text'),texts=[...xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map(m=>m[1].replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>'));const p=doc.addPage([960,540]);let y=480;for(const line of texts){if(y<35)break;p.drawText(line.slice(0,110),{x:48,y,size:18,font});y-=28}}await savePdf(doc,'powerpoint-to-pdf.pdf');return}
 if(id==='formcreate'){const doc=await PDFDocument.create(),page=doc.addPage([595,842]),font=await embedUnicodeFont(doc),form=doc.getForm(),name=$('#form-name').value||'full_name',label=$('#form-label').value||'Name';page.drawText(label,{x:55,y:760,size:14,font});const field=form.createTextField(name);field.addToPage(page,{x:55,y:710,width:460,height:30,borderWidth:1});const cb=form.createCheckBox('consent');page.drawText('I agree',{x:80,y:665,size:12,font});cb.addToPage(page,{x:55,y:660,width:16,height:16});await savePdf(doc,'fillable-form.pdf');return}
 if(id==='compare'){const [a,b]=await Promise.all(files.map(extractPdfText));const max=Math.max(a.length,b.length),lines=['# PDF comparison','',`- A: ${files[0].name} (${a.length} pages)`,`- B: ${files[1].name} (${b.length} pages)`,''];for(let i=0;i<max;i++){if((a[i]||'')!==(b[i]||''))lines.push(`## Page ${i+1}`,`**Version A:** ${a[i]||'[missing page]'}`,`**Version B:** ${b[i]||'[missing page]'}`,'')}download(new Blob([lines.join('\n')],{type:'text/markdown'}),'pdf-comparison.md');return}
 if(id==='ocr'){
  const language=$('#ocr-lang').value,worker=await createWorker(language,1,{logger:m=>{if(m.status==='recognizing text')progress(25+m.progress*65,'Đang nhận dạng văn bản…')}});
  const out=await PDFDocument.create(),font=await embedUnicodeFont(out),textPages=[];
  try{
   for(let fileIndex=0;fileIndex<files.length;fileIndex++){
    const file=files[fileIndex],isPdf=file.type==='application/pdf'||file.name.toLowerCase().endsWith('.pdf');
    if(isPdf){
     const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise;
     for(let n=1;n<=pdf.numPages;n++){
      progress(10+(fileIndex+((n-1)/pdf.numPages))/files.length*80,`OCR ${file.name} · trang ${n}/${pdf.numPages}`);
      const page=await pdf.getPage(n),viewport=page.getViewport({scale:2}),canvas=document.createElement('canvas');canvas.width=Math.ceil(viewport.width);canvas.height=Math.ceil(viewport.height);
      await page.render({canvas,canvasContext:canvas.getContext('2d'),viewport}).promise;
      const result=await worker.recognize(canvas),original=page.getViewport({scale:1}),image=await out.embedJpg(await (await canvasBlob(canvas,'image/jpeg',.94)).arrayBuffer()),outPage=out.addPage([original.width,original.height]);
      outPage.drawImage(image,{x:0,y:0,width:original.width,height:original.height});
      for(const word of result.data.words||[]){const box=word.bbox;if(!word.text?.trim()||!box)continue;const size=Math.max(3,(box.y1-box.y0)/2);outPage.drawText(word.text,{x:box.x0/2,y:original.height-box.y1/2,size,font,opacity:0});}
      textPages.push(result.data.text);
     }
    } else {
     const bitmap=await createImageBitmap(file),canvas=document.createElement('canvas');canvas.width=bitmap.width;canvas.height=bitmap.height;canvas.getContext('2d').drawImage(bitmap,0,0);
     const result=await worker.recognize(canvas),image=await out.embedJpg(await (await canvasBlob(canvas,'image/jpeg',.94)).arrayBuffer()),outPage=out.addPage([canvas.width,canvas.height]);outPage.drawImage(image,{x:0,y:0,width:canvas.width,height:canvas.height});
     for(const word of result.data.words||[]){const box=word.bbox;if(!word.text?.trim()||!box)continue;const size=Math.max(3,box.y1-box.y0);outPage.drawText(word.text,{x:box.x0,y:canvas.height-box.y1,size,font,opacity:0});}
     textPages.push(result.data.text);bitmap.close();
    }
   }
  } finally { await worker.terminate(); }
  download(new Blob([textPages.join('\n\n')],{type:'text/plain;charset=utf-8'}),`${base}-ocr.txt`);
  await savePdf(out,`${base}-searchable-ocr.pdf`);
  return;
 }
 if(id==='summary'){const pages=await extractPdfText(files[0]),text=pages.join('\n').trim();if(!text)throw Error('Không tìm thấy lớp văn bản. Hãy chạy OCR trước với PDF scan.');const sentences=text.match(/[^.!?\n]+[.!?]?/g)||[],words=text.toLowerCase().match(/[\p{L}]{3,}/gu)||[],freq={};for(const w of words)freq[w]=(freq[w]||0)+1;const scored=sentences.map((s,i)=>({s:s.trim(),i,score:(s.toLowerCase().match(/[\p{L}]{3,}/gu)||[]).reduce((n,w)=>n+(freq[w]||0),0)/Math.max(8,s.length)})).filter(x=>x.s.length>35).sort((a,b)=>b.score-a.score);const count=$('#summary-length').value==='short'?5:$('#summary-length').value==='medium'?9:14;const chosen=scored.slice(0,count).sort((a,b)=>a.i-b.i).map(x=>'- '+x.s);download(new Blob([`# Tóm tắt trích xuất cục bộ\n\n${chosen.join('\n\n')}\n\n---\n*Đây là bản tóm tắt heuristic, không phải nội dung do mô hình AI xác minh.*`],{type:'text/markdown;charset=utf-8'}),`${base}-summary.md`);return}
 if(id==='organize'){await exportOrganizer();return}
 if(id==='sign'){await signPdf(files[0]);return}
 if(id==='forms'){await fillForm(files[0]);return}
 if(id==='redact'){await redactPdf(files[0]);return}
 if(id==='word'||id==='excel'||id==='slides'||id==='text'||id==='markdown'||id==='toimages'||id==='compress'){await convertPdf(files[0],id);return}
 const src=await readPdf(files[0]);
 if(id==='merge'){if(files.length<2)throw Error('Cần ít nhất hai tệp PDF.');const out=await PDFDocument.create();for(let i=0;i<files.length;i++){progress(10+i/files.length*80,`Đang gộp ${i+1}/${files.length}`);const d=await readPdf(files[i]);(await out.copyPages(d,d.getPageIndices())).forEach(p=>out.addPage(p))}await savePdf(out,'merged-document.pdf');return}
 if(id==='copy'){await savePdf(src,`${base}-copy.pdf`);return}
 if(id==='split'||id==='extract'||id==='delete'){const chosen=parsePageRanges($('#pages').value,src.getPageCount()),indices=id==='delete'?src.getPageIndices().filter(i=>!chosen.includes(i)):chosen;if(!indices.length)throw Error('Không còn trang nào để xuất.');if(id==='split'&&$('#each-page').checked){const entries=[];for(let i=0;i<indices.length;i++){const out=await PDFDocument.create();(await out.copyPages(src,[indices[i]])).forEach(p=>out.addPage(p));entries.push([`${base}-page-${indices[i]+1}.pdf`,new Blob([await out.save()],{type:'application/pdf'})])}await zipDownload(entries,`${base}-split.zip`)}else{const out=await PDFDocument.create();(await out.copyPages(src,indices)).forEach(p=>out.addPage(p));await savePdf(out,`${id}-${base}.pdf`)}return}
 if(id==='rotate'){const pages=$('#rotate-selected').checked?parsePageRanges($('#pages').value,src.getPageCount()):src.getPageIndices(),angle=Number($('#angle').value);for(const i of pages){const p=src.getPage(i);p.setRotation(degrees((p.getRotation().angle+angle)%360))}await savePdf(src,`rotated-${base}.pdf`);return}
 if(id==='watermark'){const font=await embedUnicodeFont(src),text=$('#watermarkText').value||'CONFIDENTIAL',opacity=Number($('#opacity').value);for(const p of src.getPages()){const {width,height}=p.getSize(),size=Math.min(width,height)*.055,tw=font.widthOfTextAtSize(text,size),pos=$('#wm-position').value,x=pos==='center'?(width-tw)/2:pos==='bottom'?(width-tw)/2:width*.1,y=pos==='bottom'?35:height*.48;p.drawText(text,{x,y,size,font,color:rgb(.55,.55,.55),opacity,rotate:degrees(pos==='diagonal'?-35:0)})}await savePdf(src,`watermarked-${base}.pdf`);return}
 if(id==='number'){const font=await embedUnicodeFont(src),prefix=$('#prefix').value,start=Number($('#start-number').value)||1,pos=$('#position').value;src.getPages().forEach((p,i)=>{const {width,height}=p.getSize(),text=`${prefix}${prefix?' ':''}${start+i}`,tw=font.widthOfTextAtSize(text,10);let x=(width-tw)/2,y=22;if(pos==='bottom-right')x=width-tw-28;if(pos==='bottom-left')x=28;if(pos==='top-right'){x=width-tw-28;y=height-28}p.drawText(text,{x,y,size:10,font,color:rgb(.25,.27,.3)})});await savePdf(src,`numbered-${base}.pdf`);return}
 if(id==='crop'){const m=Math.max(0,Math.min(40,Number($('#crop-margin').value)||0))/100;for(const p of src.getPages()){const {width,height}=p.getSize();p.setCropBox(width*m,height*m,width*(1-2*m),height*(1-2*m))}await savePdf(src,`cropped-${base}.pdf`);return}
 if(id==='metadata'){src.setTitle($('#meta-title').value);src.setAuthor($('#meta-author').value);src.setSubject($('#meta-subject').value);src.setKeywords($('#meta-keywords').value.split(',').map(x=>x.trim()).filter(Boolean));await savePdf(src,`metadata-${base}.pdf`);return}
 if(id==='edit'){const font=await embedUnicodeFont(src),type=$('#edit-type').value,text=$('#edit-text').value,x=Number($('#edit-x').value)||50,y=Number($('#edit-y').value)||50,size=Number($('#edit-size').value)||18,color=hexColor($('#edit-color').value);for(const p of src.getPages()){if(type==='text')p.drawText(text,{x,y,size,font,color});else if(type==='rect')p.drawRectangle({x,y,width:size*4,height:size*2,borderColor:color,borderWidth:2,color,opacity:.15});else if(type==='ellipse')p.drawEllipse({x,y,xScale:size*2,yScale:size,borderColor:color,borderWidth:2});else p.drawLine({start:{x,y},end:{x:x+size*4,y:y+size},thickness:2,color})}await savePdf(src,`edited-${base}.pdf`);return}
 if(id==='repair'){const out=await PDFDocument.create();for(let i=0;i<src.getPageCount();i++){try{const [p]=await out.copyPages(src,[i]);out.addPage(p)}catch{}}if(!out.getPageCount())throw Error('Không khôi phục được trang nào.');await savePdf(out,`repaired-${base}.pdf`);return}
 throw new Error('Công cụ này chưa được triển khai trong phiên bản hiện tại.');
}
async function convertPdf(file,id){const name=safeName(file.name);if(id==='text'||id==='markdown'){const pages=await extractPdfText(file),body=id==='text'?pages.map((x,i)=>`--- Page ${i+1} ---\n${x}`).join('\n\n'):pages.map((x,i)=>`## Page ${i+1}\n\n${x}`).join('\n\n');download(new Blob([body],{type:'text/plain;charset=utf-8'}),`${name}.${id==='text'?'txt':'md'}`);return}
 if(id==='toimages'){const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise,entries=[],scale=Math.max(.5,Math.min(3,(Number($('#dpi').value)||150)/96)),type=$('#image-format').value;for(let n=1;n<=pdf.numPages;n++){progress(10+n/pdf.numPages*80,`Đang render trang ${n}/${pdf.numPages}`);const page=await pdf.getPage(n),v=page.getViewport({scale}),c=document.createElement('canvas');c.width=Math.ceil(v.width);c.height=Math.ceil(v.height);await page.render({canvas:c,canvasContext:c.getContext('2d'),viewport:v}).promise;entries.push([`${name}-page-${n}.${type==='image/jpeg'?'jpg':'png'}`,await canvasBlob(c,type,.9)])}await zipDownload(entries,`${name}-images.zip`);return}
 if(id==='compress'){const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise,quality=$('#quality').value,scale=quality==='screen'?110/72:quality==='balanced'?150/72:200/72,out=await PDFDocument.create();for(let n=1;n<=pdf.numPages;n++){progress(10+n/pdf.numPages*80,`Tối ưu trang ${n}/${pdf.numPages}`);const page=await pdf.getPage(n),v=page.getViewport({scale}),c=document.createElement('canvas');c.width=Math.ceil(v.width);c.height=Math.ceil(v.height);await page.render({canvas:c,canvasContext:c.getContext('2d'),viewport:v}).promise;const img=await out.embedJpg(await (await canvasBlob(c,'image/jpeg',quality==='screen'?.62:quality==='balanced'?.78:.9)).arrayBuffer()),original=page.getViewport({scale:1}),p=out.addPage([original.width,original.height]);p.drawImage(img,{x:0,y:0,width:original.width,height:original.height})}const outputSize=await savePdf(out,`${name}-optimized.pdf`);if(outputSize>=file.size)toast('Le fichier optimisé est plus volumineux que l’original. La rasterisation ne réduit pas toujours la taille.','error');return}
 if(id==='word'){const pages=await extractPdfText(file),children=[];pages.forEach((p,i)=>{children.push(new Paragraph({text:`Page ${i+1}`,heading:HeadingLevel.HEADING_2}));p.split(/\n/).forEach(line=>children.push(new Paragraph({children:[new TextRun(line)]}))) });const doc=new Document({sections:[{children}]});download(await Packer.toBlob(doc),`${name}.docx`);return}
 if(id==='excel'){const pages=await extractPdfText(file),rows=[['Page','Extracted text']];pages.forEach((p,i)=>rows.push([i+1,p]));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),'PDF Text');XLSX.writeFile(wb,`${name}.xlsx`);return}
 if(id==='slides'){const pages=await extractPdfText(file),pptx=new pptxgen();pptx.layout='LAYOUT_WIDE';pages.forEach((p,i)=>{const slide=pptx.addSlide();slide.addText(`Page ${i+1}`,{x:.5,y:.35,w:12,h:.45,fontSize:16,bold:true,color:'64748B'});slide.addText(p.slice(0,3000),{x:.6,y:1,w:12,h:5.8,fontSize:15,breakLine:false,fit:'shrink',valign:'top',color:'172033',margin:.1})});await pptx.writeFile({fileName:`${name}.pptx`});return}
}
async function textToPdf(text,filename){const doc=await PDFDocument.create(),font=await embedUnicodeFont(doc),lines=String(text).replace(/\r/g,'').split('\n');let page=doc.addPage([595,842]),y=800;for(const raw of lines){const words=raw.split(/\s+/);let line='';for(const word of words){const next=line?`${line} ${word}`:word;if(font.widthOfTextAtSize(next,10)>510){if(y<45){page=doc.addPage([595,842]);y=800}page.drawText(line,{x:42,y,size:10,font});y-=15;line=word}else line=next}if(y<45){page=doc.addPage([595,842]);y=800}page.drawText(line.slice(0,500),{x:42,y,size:10,font});y-=15}await savePdf(doc,filename)}
async function prepareOrganizer(file){
  const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise;
  const area=$('#preview-area');
  area.innerHTML='<div class="organizer-grid" id="organizer-grid"></div><p class="hint">Kéo thả để sắp xếp. Chọn nút xoay hoặc xóa trên từng trang.</p>';
  const grid=$('#organizer-grid'),pages=[];
  for(let n=1;n<=pdf.numPages;n++){
    const page=await pdf.getPage(n),v=page.getViewport({scale:.24}),c=document.createElement('canvas');
    c.width=v.width;c.height=v.height;
    await page.render({canvas:c,canvasContext:c.getContext('2d'),viewport:v}).promise;
    const item=document.createElement('div');item.className='page-thumb';item.dataset.page=String(n-1);
    item.innerHTML=`<div class="thumb-canvas"></div><div class="thumb-footer"><span>Trang ${n}</span><span><button data-rotate="${n-1}" aria-label="Rotate page">↻</button><button data-delete="${n-1}" aria-label="Delete page">×</button></span></div>`;
    item.querySelector('.thumb-canvas').append(c);grid.append(item);pages.push({rotation:0,deleted:false});
  }
  grid.onclick=e=>{
    const rotate=e.target.closest('[data-rotate]'),remove=e.target.closest('[data-delete]');
    if(rotate){const i=+rotate.dataset.rotate;pages[i].rotation=(pages[i].rotation+90)%360;rotate.closest('.page-thumb').querySelector('canvas').style.transform=`rotate(${pages[i].rotation}deg)`;}
    if(remove){const i=+remove.dataset.delete;pages[i].deleted=true;remove.closest('.page-thumb').classList.add('deleted');}
  };
  Sortable.create(grid,{animation:180,ghostClass:'sortable-ghost'});
  state.organizer={file,pages,grid};
}
async function exportOrganizer(){
  const organizer=state.organizer;if(!organizer)throw Error('Hãy chọn PDF để sắp xếp trước.');
  const {file,pages,grid}=organizer;
  const ordered=[...grid.children].filter(el=>!pages[+el.dataset.page].deleted).map(el=>+el.dataset.page);
  if(!ordered.length)throw Error('Không thể xóa tất cả trang.');
  const src=await readPdf(file),out=await PDFDocument.create(),copied=await out.copyPages(src,ordered);
  copied.forEach((page,i)=>{page.setRotation(degrees((page.getRotation().angle+pages[ordered[i]].rotation)%360));out.addPage(page)});
  await savePdf(out,`${safeName(file.name)}-organized.pdf`);
}
async function signPdf(file){const c=$('#signature-pad');if(!c.getContext('2d').getImageData(0,0,c.width,c.height).data.some((v,i)=>i%4===3&&v>0))throw Error('Hãy vẽ chữ ký trước.');const src=await readPdf(file),png=await src.embedPng(await (await canvasBlob(c,'image/png')).arrayBuffer()),p=src.getPages()[0],{width}=p.getSize();p.drawImage(png,{x:40,y:35,width:Math.min(180,width*.35),height:46});await savePdf(src,`${safeName(file.name)}-signed.pdf`)}
async function fillForm(file){const doc=await readPdf(file),form=doc.getForm(),fields=form.getFields();if(!fields.length)throw Error('Tài liệu không chứa trường AcroForm có thể điền.');const values={};for(const f of fields){const name=f.getName();if(f.constructor.name==='PDFTextField')values[name]=(prompt(`Nhập giá trị cho: ${name}`,f.getText()||'') ?? (f.getText()||''));else if(f.constructor.name==='PDFCheckBox'){if(confirm(`Đánh dấu ${name}?`))f.check();else f.uncheck()}}for(const [name,value] of Object.entries(values))form.getTextField(name).setText(value);form.updateFieldAppearances();await savePdf(doc,`${safeName(file.name)}-filled.pdf`)}
async function redactPdf(file){const pdf=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer())}).promise,out=await PDFDocument.create(),chosen=$('#redact-pages').value?parsePageRanges($('#redact-pages').value,pdf.numPages):Array.from({length:pdf.numPages},(_,i)=>i),x=Number($('#redact-x').value)/100,y=Number($('#redact-y').value)/100,w=Number($('#redact-w').value)/100,h=Number($('#redact-h').value)/100;if([x,y,w,h].some(v=>!Number.isFinite(v)||v<0||v>1)||x+w>1||y+h>1||w===0||h===0)throw Error('Tọa độ vùng che không hợp lệ.');for(let n=1;n<=pdf.numPages;n++){progress(n/pdf.numPages*85,`Đang làm phẳng trang ${n}/${pdf.numPages}`);const page=await pdf.getPage(n),v=page.getViewport({scale:2}),c=document.createElement('canvas');c.width=v.width;c.height=v.height;await page.render({canvas:c,canvasContext:c.getContext('2d'),viewport:v}).promise;if(chosen.includes(n-1)){const ctx=c.getContext('2d');ctx.fillStyle='#000';ctx.fillRect(x*c.width,y*c.height,w*c.width,h*c.height)}const img=await out.embedJpg(await (await canvasBlob(c,'image/jpeg',.98)).arrayBuffer()),orig=page.getViewport({scale:1}),p=out.addPage([orig.width,orig.height]);p.drawImage(img,{x:0,y:0,width:orig.width,height:orig.height})}await savePdf(out,`${safeName(file.name)}-redacted-flat.pdf`)}
renderShell();
