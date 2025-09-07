
        // تعيين مسار worker لـ PDF.js
        pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.12.313/pdf.worker.min.js';

        let documentContent = [];
        let selectedParagraphs = new Set();
        let slides = [];
        let slideIdCounter = 0;

        // تهيئة التطبيق بعد تحميل الصفحة بالكامل
        document.addEventListener('DOMContentLoaded', function() {
            // تعريف العناصر بعد تحميل الصفحة
            const uploadArea = document.getElementById('uploadArea');
            const fileInput = document.getElementById('fileInput');
            const documentViewer = document.getElementById('documentViewer');
            const slidesContainer = document.getElementById('slidesContainer');
            const addSelectedBtn = document.getElementById('addSelectedBtn');
            const exportBtn = document.getElementById('exportBtn');
            const statusMessage = document.getElementById('statusMessage');
            const templateSelector = document.getElementById('templateSelector');
            const templateSelect = document.getElementById('templateSelect');
            const templatePreview = document.getElementById('templatePreview');
            const fontSelect = document.getElementById('fontSelect');
            const pdfInfo = document.getElementById('pdfInfo');
            const fileTypeButtons = document.querySelectorAll('.file-type-btn');

            // إضافةEventListener لأزرار نوع الملف
            fileTypeButtons.forEach(button => {
                button.addEventListener('click', function() {
                    fileTypeButtons.forEach(btn => btn.classList.remove('active'));
                    this.classList.add('active');
                    
                    const fileType = this.dataset.type;
                    if (fileType === 'all') {
                        fileInput.accept = '.docx,.pdf';
                        uploadArea.querySelector('p').textContent = 'ملفات Word (.docx) أو PDF (.pdf)';
                    } else if (fileType === 'docx') {
                        fileInput.accept = '.docx';
                        uploadArea.querySelector('p').textContent = 'ملفات Word فقط (.docx)';
                    } else if (fileType === 'pdf') {
                        fileInput.accept = '.pdf';
                        uploadArea.querySelector('p').textContent = 'ملفات PDF فقط (.pdf)';
                    }
                });
            });

            // تحديث معاينة القالب
            templateSelect.addEventListener('change', updateTemplatePreview);
            
            function updateTemplatePreview() {
                const selectedTemplate = templateSelect.value;
                templatePreview.className = 'template-preview ' + selectedTemplate;
                
                switch(selectedTemplate) {
                    case 'default':
                        templatePreview.textContent = 'معاينة القالب الافتراضي - خلفية بيضاء مع تدرج لطيف';
                        break;
                    case 'professional':
                        templatePreview.textContent = 'معاينة القالب الاحترافي - خلفية داكنة وأنيقة';
                        break;
                    case 'modern':
                        templatePreview.textContent = 'معاينة القالب العصري - ألوان برتقالية جذابة';
                        break;
                    case 'simple':
                        templatePreview.textContent = 'معاينة القالب البسيط - ألوان خضراء منعشة';
                        break;
                    case 'corporate':
                        templatePreview.textContent = 'معاينة قالب الشركات - ألوان زرقاء مهنية';
                        break;
                    case 'creative':
                        templatePreview.textContent = 'معاينة القالب الإبداعي - مزيج من الأحمر والبرتقالي';
                        break;
                    case 'elegant':
                        templatePreview.textContent = 'معاينة القالب الأنيق - تدرج بنفسجي وأزرق';
                        break;
                    case 'tech':
                        templatePreview.textContent = 'معاينة القالب التكنولوجي - ألوان زرقاء وخضراء حديثة';
                        break;
                }
            }

            // إصلاح مشكلة فتح الملفات
            uploadArea.addEventListener('click', () => {
                fileInput.click();
            });
            
            uploadArea.addEventListener('dragover', (e) => {
                e.preventDefault();
                uploadArea.classList.add('active');
            });

            uploadArea.addEventListener('dragleave', () => {
                uploadArea.classList.remove('active');
            });

            uploadArea.addEventListener('drop', (e) => {
                e.preventDefault();
                uploadArea.classList.remove('active');
                const files = e.dataTransfer.files;
                if (files.length > 0) {
                    handleFile(files[0]);
                }
            });

            fileInput.addEventListener('change', (e) => {
                if (e.target.files.length > 0) {
                    handleFile(e.target.files[0]);
                }
            });

            function handleFile(file) {
                const isDocx = file.name.endsWith('.docx');
                const isPdf = file.name.endsWith('.pdf');
                
                if (!isDocx && !isPdf) {
                    showStatus('يرجى اختيار ملف Word (.docx) أو PDF (.pdf) فقط', 'error');
                    return;
                }

                showStatus('جاري قراءة الملف...', 'info');
                
                if (isDocx) {
                    pdfInfo.style.display = 'none';
                    handleDocxFile(file);
                } else if (isPdf) {
                    pdfInfo.style.display = 'block';
                    handlePdfFile(file);
                }
            }

            function handleDocxFile(file) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    const arrayBuffer = e.target.result;
                    
                    mammoth.extractRawText({ arrayBuffer: arrayBuffer })
                        .then(function(result) {
                            const text = result.value;
                            displayDocument(text);
                            showStatus('تم تحميل الملف بنجاح', 'success');
                        })
                        .catch(function(err) {
                            showStatus('خطأ في قراءة الملف', 'error');
                            console.error(err);
                        });
                };
                reader.readAsArrayBuffer(file);
            }

            function handlePdfFile(file) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    const typedArray = new Uint8Array(e.target.result);
                    
                    // تحميل PDF
                    pdfjsLib.getDocument(typedArray).promise.then(function(pdf) {
                        let pdfText = '';
                        const numPages = pdf.numPages;
                        let pagesProcessed = 0;
                        
                        // استخراج النص من كل صفحة
                        for (let pageNum = 1; pageNum <= numPages; pageNum++) {
                            pdf.getPage(pageNum).then(function(page) {
                                return page.getTextContent();
                            }).then(function(textContent) {
                                // جمع النص من الصفحة
                                let pageText = textContent.items.map(item => item.str).join(' ');
                                pdfText += pageText + '\n\n';
                                
                                pagesProcessed++;
                                
                                // إذا تمت معالجة جميع الصفحات، اعرض النص
                                if (pagesProcessed === numPages) {
                                    displayDocument(pdfText);
                                    showStatus('تم تحميل ملف PDF بنجاح', 'success');
                                }
                            }).catch(function(err) {
                                console.error('Error extracting text from page', pageNum, err);
                                pagesProcessed++;
                                
                                if (pagesProcessed === numPages) {
                                    displayDocument(pdfText);
                                    showStatus('تم تحميل ملف PDF مع بعض الأخطاء في استخراج النص', 'error');
                                }
                            });
                        }
                    }).catch(function(err) {
                        showStatus('خطأ في قراءة ملف PDF', 'error');
                        console.error('Error loading PDF', err);
                    });
                };
                reader.readAsArrayBuffer(file);
            }

            function displayDocument(text) {
                documentContent = text.split('\n').filter(p => p.trim().length > 0);
                documentViewer.innerHTML = '';
                documentViewer.style.display = 'block';
                addSelectedBtn.style.display = 'inline-block';

                documentContent.forEach((paragraph, index) => {
                    const p = document.createElement('p');
                    p.textContent = paragraph;
                    p.dataset.index = index;
                    p.addEventListener('click', () => toggleParagraphSelection(p, index));
                    documentViewer.appendChild(p);
                });
            }

            function toggleParagraphSelection(element, index) {
                if (selectedParagraphs.has(index)) {
                    selectedParagraphs.delete(index);
                    element.classList.remove('selected');
                } else {
                    selectedParagraphs.add(index);
                    element.classList.add('selected');
                    element.classList.add('shake');
                    setTimeout(() => {
                        element.classList.remove('shake');
                    }, 500);
                }
            }

            addSelectedBtn.addEventListener('click', () => {
                if (selectedParagraphs.size === 0) {
                    showStatus('يرجى تحديد فقرة واحدة على الأقل', 'error');
                    return;
                }

                const selectedText = Array.from(selectedParagraphs)
                    .sort((a, b) => a - b)
                    .map(index => documentContent[index])
                    .join('\n');

                // Extract first line as title
                const lines = selectedText.split('\n');
                const title = lines[0].substring(0, 50); // First 50 chars as title
                const content = lines.join('\n');

                addSlide(title, content);
                
                // Clear selection
                selectedParagraphs.clear();
                document.querySelectorAll('.document-viewer p').forEach(p => {
                    p.classList.remove('selected');
                });

                showStatus('تمت إضافة الشريحة بنجاح', 'success');
            });

            function addSlide(title, content) {
                const slideId = slideIdCounter++;
                const slide = {
                    id: slideId,
                    title: title || `الشريحة ${slides.length + 1}`,
                    content: content,
                    image: null
                };
                slides.push(slide);
                renderSlides();
                exportBtn.style.display = 'inline-block';
                templateSelector.style.display = 'block';
            }

            function renderSlides() {
                if (slides.length === 0) {
                    slidesContainer.innerHTML = `
                        <p style="text-align: center; color: #999; padding: 40px;">
                            لم تتم إضافة شرائح بعد<br>
                            حدد فقرات من المستند لإضافتها
                        </p>
                    `;
                    exportBtn.style.display = 'none';
                    templateSelector.style.display = 'none';
                    return;
                }

                slidesContainer.innerHTML = '';
                slides.forEach((slide, index) => {
                    const slideElement = createSlideElement(slide, index);
                    slidesContainer.appendChild(slideElement);
                });
            }

            function createSlideElement(slide, index) {
                const div = document.createElement('div');
                div.className = 'slide-item';
                div.innerHTML = `
                    <div class="slide-header">
                        <span class="slide-number">${index + 1}</span>
                        <input type="text" class="slide-title-input" id="title-${slide.id}" value="${slide.title}" onchange="updateSlideTitle(${slide.id}, this.value)">
                    </div>
                    <div class="slide-content" id="content-${slide.id}">${slide.content}</div>
                    <div class="editing-area" id="edit-area-${slide.id}" style="display: none;">
                        <textarea class="edit-textarea" id="edit-text-${slide.id}">${slide.content}</textarea>
                    </div>
                    <div class="image-upload-area" onclick="uploadImage(${slide.id})">
                        📷 انقر لإضافة صورة
                        <input type="file" id="image-${slide.id}" accept="image/*" style="display: none;" onchange="handleImageUpload(${slide.id}, this)">
                    </div>
                    ${slide.image ? `<img src="${slide.image}" class="slide-image" alt="صورة الشريحة">` : ''}
                    <div class="slide-actions">
                        <button class="btn btn-secondary btn-sm" onclick="editSlide(${slide.id})">✏️ تعديل</button>
                        <button class="btn btn-success btn-sm" id="save-btn-${slide.id}" onclick="saveSlide(${slide.id})" style="display: none;">💾 حفظ</button>
                        <button class="btn btn-danger btn-sm" onclick="deleteSlide(${slide.id})">🗑️ حذف</button>
                        <button class="btn btn-secondary btn-sm" onclick="moveSlide(${index}, -1)" ${index === 0 ? 'disabled' : ''}>⬆️</button>
                        <button class="btn btn-secondary btn-sm" onclick="moveSlide(${index}, 1)" ${index === slides.length - 1 ? 'disabled' : ''}>⬇️</button>
                    </div>
                `;
                return div;
            }

            window.updateSlideTitle = function(slideId, newTitle) {
                const slide = slides.find(s => s.id === slideId);
                if (slide) {
                    slide.title = newTitle;
                }
            }

            window.uploadImage = function(slideId) {
                document.getElementById(`image-${slideId}`).click();
            }

            window.handleImageUpload = function(slideId, input) {
                const file = input.files[0];
                if (file) {
                    const reader = new FileReader();
                    reader.onload = function(e) {
                        const slide = slides.find(s => s.id === slideId);
                        if (slide) {
                            slide.image = e.target.result;
                            renderSlides();
                            showStatus('تمت إضافة الصورة بنجاح', 'success');
                        }
                    };
                    reader.readAsDataURL(file);
                }
            }

            window.editSlide = function(slideId) {
                document.getElementById(`content-${slideId}`).style.display = 'none';
                document.getElementById(`edit-area-${slideId}`).style.display = 'block';
                document.getElementById(`save-btn-${slideId}`).style.display = 'inline-block';
            }

            window.saveSlide = function(slideId) {
                const newContent = document.getElementById(`edit-text-${slideId}`).value;
                const slide = slides.find(s => s.id === slideId);
                if (slide) {
                    slide.content = newContent;
                    renderSlides();
                    showStatus('تم حفظ التعديلات', 'success');
                }
            }

            window.deleteSlide = function(slideId) {
                if (confirm('هل أنت متأكد من حذف هذه الشريحة؟')) {
                    slides = slides.filter(s => s.id !== slideId);
                    renderSlides();
                    showStatus('تم حذف الشريحة', 'success');
                }
            }

            window.moveSlide = function(index, direction) {
                const newIndex = index + direction;
                if (newIndex >= 0 && newIndex < slides.length) {
                    [slides[index], slides[newIndex]] = [slides[newIndex], slides[index]];
                    renderSlides();
                }
            }

            // Export to PowerPoint using PptxGenJS
            exportBtn.addEventListener('click', async () => {
                if (slides.length === 0) {
                    showStatus('لا توجد شرائح للتصدير', 'error');
                    return;
                }

                showStatus('جاري إنشاء ملف PowerPoint...', 'info');
                
                try {
                    // Create new presentation
                    let pptx = new PptxGenJS();
                    
                    // Set presentation properties
                    pptx.author = 'Word to PowerPoint Converter';
                    pptx.company = 'Your Company';
                    pptx.revision = '1';
                    pptx.subject = 'Converted Presentation';
                    pptx.title = 'عرض تقديمي';
                    
                    // Set layout
                    pptx.layout = 'LAYOUT_WIDE';
                    
                    // Get selected template and font
                    const template = document.getElementById('templateSelect').value;
                    const selectedFont = document.getElementById('fontSelect').value;
                    
                    // Add slides
                    for (let i = 0; i < slides.length; i++) {
                        const slideData = slides[i];
                        let slide = pptx.addSlide();
                        
                        // Apply template styling
                        applyTemplate(slide, template);
                        
                        // Add title
                        slide.addText(slideData.title, {
                            x: 0.5,
                            y: 0.5,
                            w: '90%',
                            h: 1,
                            fontSize: 32,
                            bold: true,
                            color: template === 'professional' ? 'FFFFFF' : '363636',
                            align: 'right',
                            rtlMode: true,
                            fontFace: selectedFont
                        });
                        
                        // Add content with proper RTL formatting
                        const contentLines = slideData.content.split('\n');
                        let contentFormatted = contentLines.join('\n');
                        
                        slide.addText(contentFormatted, {
                            x: 0.5,
                            y: 2,
                            w: '90%',
                            h: 4,
                            fontSize: 18,
                            color: template === 'professional' ? 'FFFFFF' : '363636',
                            align: 'right',
                            rtlMode: true,
                            fontFace: selectedFont,
                            valign: 'top',
                            lineSpacing: 28
                        });
                        
                        // Add image if exists
                        if (slideData.image) {
                            // Extract base64 data
                            const base64Data = slideData.image.split(',')[1];
                            const imageType = slideData.image.split(';')[0].split('/')[1];
                            
                            slide.addImage({
                                data: `image/${imageType};base64,${base64Data}`,
                                x: 1,
                                y: 3.5,
                                w: 3,
                                h: 2.5
                            });
                        }
                        
                        // Add slide number
                        slide.addText(`${i + 1}`, {
                            x: 0.3,
                            y: '90%',
                            w: 0.5,
                            h: 0.5,
                            fontSize: 12,
                            color: template === 'professional' ? 'CCCCCC' : '999999',
                            align: 'center'
                        });
                    }
                    
                    // Save the presentation
                    pptx.writeFile({ fileName: 'العرض_التقديمي.pptx' })
                        .then(() => {
                            showStatus('تم تصدير العرض التقديمي بنجاح!', 'success');
                        })
                        .catch((err) => {
                            console.error(err);
                            showStatus('حدث خطأ أثناء حفظ الملف', 'error');
                        });
                        
                } catch (error) {
                    console.error('Export error:', error);
                    showStatus('حدث خطأ أثناء إنشاء العرض التقديمي', 'error');
                }
            });

            function applyTemplate(slide, template) {
                switch(template) {
                    case 'professional':
                        slide.background = { color: '2C3E50' };
                        break;
                    case 'modern':
                        slide.background = { color: 'FD746C' };
                        break;
                    case 'simple':
                        slide.background = { color: '56AB2F' };
                        break;
                    case 'corporate':
                        slide.background = { color: '396AFC' };
                        break;
                    case 'creative':
                        slide.background = { color: 'FF5E62' };
                        break;
                    case 'elegant':
                        slide.background = { color: '6A11CB' };
                        break;
                    case 'tech':
                        slide.background = { color: '0CEBEB' };
                        break;
                    default:
                        slide.background = { color: 'FFFFFF' };
                }
            }

            function showStatus(message, type) {
                statusMessage.className = '';
                statusMessage.classList.add('status-message', `status-${type}`);
                statusMessage.textContent = message;
                statusMessage.style.display = 'block';
                
                if (type !== 'info') {
                    setTimeout(() => {
                        statusMessage.style.display = 'none';
                    }, 4000);
                }
            }

            // Initialize template preview
            updateTemplatePreview();
        });
