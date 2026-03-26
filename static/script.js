document.addEventListener('DOMContentLoaded', () => {
    // Tab Switching Logic
    const navItems = document.querySelectorAll('.nav-item');
    const tabContents = document.querySelectorAll('.tab-content');
    const tabTitle = document.getElementById('tab-title');

    navItems.forEach(item => {
        item.addEventListener('click', () => {
            const tabId = item.getAttribute('data-tab');
            navItems.forEach(nav => nav.classList.remove('active'));
            item.classList.add('active');
            tabContents.forEach(content => content.classList.remove('active'));
            document.getElementById(tabId).classList.add('active');
            tabTitle.innerText = item.innerText.trim();
        });
    });

    const loader = document.getElementById('loader');
    const loaderText = document.getElementById('loader-text');
    const resultsContainer = document.getElementById('results');
    const recentJobsList = document.getElementById('recent-jobs');

    function showLoader(text = "Processing...") { 
        loaderText.innerText = text;
        loader.classList.remove('hidden'); 
    }
    function hideLoader() { loader.classList.add('hidden'); }

    // History Logic
    function saveJob(title, url) {
        const jobs = JSON.parse(localStorage.getItem('uni-jobs') || '[]');
        jobs.unshift({ title, url, time: new Date().toISOString() });
        localStorage.setItem('uni-jobs', JSON.stringify(jobs.slice(0, 10)));
        loadHistory();
    }

    function loadHistory() {
        const jobs = JSON.parse(localStorage.getItem('uni-jobs') || '[]');
        if (jobs.length === 0) return;
        
        recentJobsList.innerHTML = '';
        jobs.forEach(job => {
            const a = document.createElement('a');
            a.className = 'job-item';
            a.href = job.url;
            a.target = '_blank';
            a.title = job.title;
            const date = new Date(job.time).toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'});
            a.innerHTML = `<i class="fas fa-file-archive"></i> ${date} - ${job.title}`;
            recentJobsList.appendChild(a);
        });
    }

    loadHistory();

    function renderResultsTable(data) {
        if (!data.generated_files && !data.errors) return '';
        
        let html = `
            <div class="results-table-container">
                <table class="results-table">
                    <thead>
                        <tr>
                            <th>File / Row</th>
                            <th>Status</th>
                        </tr>
                    </thead>
                    <tbody>
        `;
        
        // Successful files
        (data.generated_files || []).forEach(file => {
            html += `
                <tr>
                    <td>${file}</td>
                    <td><span class="status-tag status-success">Success</span></td>
                </tr>
            `;
        });
        
        // Errors
        (data.errors || []).forEach(err => {
            html += `
                <tr>
                    <td>${err}</td>
                    <td><span class="status-tag status-error">Error</span></td>
                </tr>
            `;
        });
        
        html += `</tbody></table></div>`;
        return html;
    }

    function addResult(title, sub, url, additionalHtml = '') {
        const card = document.createElement('div');
        card.className = 'card glass result-card-expanded';
        card.style.display = 'block';
        card.style.marginBottom = '1.5rem';
        card.innerHTML = `
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 1rem;">
                <div class="result-info">
                    <h4>${title}</h4>
                    <span>${sub}</span>
                </div>
                <a href="${url}" class="download-link" download>
                    <i class="fas fa-download"></i> Download All
                </a>
            </div>
            ${additionalHtml}
        `;
        resultsContainer.prepend(card);
        resultsContainer.scrollIntoView({ behavior: 'smooth' });
    }

    async function handleFormSubmit(event, endpoint, successTitle) {
        event.preventDefault();
        showLoader();
        
        const formData = new FormData(event.target);
        
        try {
            const response = await fetch(endpoint, {
                method: 'POST',
                body: formData
            });
            const data = await response.json();
            
            if (data.success) {
                const sub = new Date().toLocaleTimeString();
                const tableHtml = renderResultsTable(data);
                addResult(successTitle, sub, data.download_url, tableHtml);
                saveJob(successTitle, data.download_url);
                event.target.reset();
            } else {
                alert('Error: ' + data.error);
            }
        } catch (error) {
            console.error('Request failed', error);
            alert('Something went wrong. Check console.');
        } finally {
            hideLoader();
        }
    }

    // Preview Logic
    const previewBtn = document.getElementById('preview-btn');
    const previewModal = document.getElementById('preview-modal');
    const previewBody = document.getElementById('preview-body');
    const closePreview = document.getElementById('close-preview');

    previewBtn.addEventListener('click', async () => {
        const form = document.getElementById('mail-merge-form');
        const excel = form.querySelector('input[name="excel"]').files[0];
        const templates = form.querySelector('input[name="templates[]"]').files[0];

        if (!excel || !templates) {
            alert('Please select at least one Excel file and one Template first.');
            return;
        }

        showLoader("Generating Preview...");
        const formData = new FormData();
        formData.append('excel', excel);
        formData.append('template', templates);

        try {
            const response = await fetch('/api/preview', {
                method: 'POST',
                body: formData
            });
            const data = await response.json();
            if (data.success) {
                previewBody.innerText = data.preview;
                previewModal.classList.remove('hidden');
            } else {
                alert('Preview failed: ' + data.error);
            }
        } catch (e) {
            alert('Error generating preview.');
        } finally {
            hideLoader();
        }
    });

    closePreview.addEventListener('click', () => previewModal.classList.add('hidden'));

    // Form Event Listeners
    document.getElementById('mail-merge-form').addEventListener('submit', (e) => 
        handleFormSubmit(e, '/api/mail-merge', 'Mail Merge')
    );
    document.getElementById('pdf-to-docx-form').addEventListener('submit', (e) => 
        handleFormSubmit(e, '/api/convert/pdf-to-docx', 'PDF to DOCX')
    );
    document.getElementById('images-to-pdf-form').addEventListener('submit', (e) => 
        handleFormSubmit(e, '/api/convert/images-to-pdf', 'Images to PDF')
    );
    document.getElementById('video-compress-form').addEventListener('submit', (e) => 
        handleFormSubmit(e, '/api/video/compress', 'Video Compression')
    );
    document.getElementById('video-convert-form').addEventListener('submit', (e) => 
        handleFormSubmit(e, '/api/video/convert', 'Video Conversion')
    );
});
