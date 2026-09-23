document.addEventListener('DOMContentLoaded', () => {
    const uploadInput = document.getElementById('excel-upload');
    const uploadStatus = document.getElementById('upload-status');
    const searchInput = document.getElementById('campaign-id-input');
    const suffixInput = document.getElementById('suffix-input');
    const searchBtn = document.getElementById('search-btn');
    const resultsContainer = document.getElementById('results-container');

    const STORAGE_KEY = 'ads_data';

    // Helper to format currency (Chỉ hiển thị số)
    const formatCurrency = (amount) => {
        if (!amount || isNaN(amount)) return amount || '0';
        return amount.toString();
    };

    // Handle file upload
    uploadInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (!file) return;

        uploadStatus.textContent = 'Đang xử lý file...';
        uploadStatus.className = 'status-message';

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = e.target.result;
                const workbook = XLSX.read(data, { type: 'binary' });
                
                // Giả sử dữ liệu ở sheet đầu tiên
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // Chuyển đổi thành JSON
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
                
                if (jsonData.length === 0) {
                    throw new Error("File Excel không có dữ liệu.");
                }

                // Lưu vào localStorage
                localStorage.setItem(STORAGE_KEY, JSON.stringify(jsonData));
                
                uploadStatus.textContent = `Tải lên thành công! Đã lưu ${jsonData.length} dòng dữ liệu.`;
                uploadStatus.className = 'status-message success';
                
                // Cập nhật lại sidebar
                renderSidebar(jsonData);
                
                // Reset input file
                uploadInput.value = '';
                
            } catch (error) {
                console.error("Lỗi đọc file:", error);
                uploadStatus.textContent = 'Lỗi: Không thể đọc file Excel. ' + error.message;
                uploadStatus.className = 'status-message error';
            }
        };
        
        reader.onerror = () => {
            uploadStatus.textContent = 'Lỗi: Không thể đọc file.';
            uploadStatus.className = 'status-message error';
        };

        reader.readAsBinaryString(file);
    });

    // Normalize string for comparison (trim and lowercase)
    const normalizeStr = (str) => {
        return (str || '').toString().trim().toLowerCase();
    };

    // Loại bỏ đuôi tùy chỉnh hoặc 0000 ở cuối của ID
    const cleanId = (idStr) => {
        let str = normalizeStr(idStr);
        const suffix = (suffixInput.value || '').trim();
        
        if (str.endsWith('0000')) {
            return str.slice(0, -4);
        }
        if (suffix && str.endsWith(suffix)) {
            return str.slice(0, -suffix.length);
        }
        return str;
    };

    // Find key in object that matches a string ignoring case and whitespace
    const findKey = (obj, keyToFind) => {
        const normalizedKeyToFind = normalizeStr(keyToFind);
        return Object.keys(obj).find(k => normalizeStr(k) === normalizedKeyToFind);
    };

    // Handle search
    const performSearch = () => {
        const query = searchInput.value.trim();
        if (!query) {
            alert('Vui lòng nhập ID chiến dịch.');
            return;
        }

        const storedData = localStorage.getItem(STORAGE_KEY);
        if (!storedData) {
            resultsContainer.innerHTML = '<div class="empty-state" style="color: var(--error)">Chưa có dữ liệu. Vui lòng tải lên file Excel trước.</div>';
            return;
        }

        try {
            const data = JSON.parse(storedData);
            
            // Lọc dữ liệu dựa trên ID chiến dịch hoặc Mã quảng cáo
            const cleanQuery = cleanId(query);
            const results = data.filter(row => {
                const campaignIdKey = findKey(row, 'ID chiến dịch');
                const adIdKey = findKey(row, 'Mã quảng cáo');
                
                const matchCampaign = campaignIdKey && cleanId(row[campaignIdKey]) === cleanQuery;
                const matchAd = adIdKey && cleanId(row[adIdKey]) === cleanQuery;
                
                return matchCampaign || matchAd;
            });

            renderResults(results, query, cleanQuery);
            
            // Cập nhật trạng thái active ở sidebar
            if (window.updateActiveSidebarItem) {
                window.updateActiveSidebarItem(query);
            }
        } catch (error) {
            console.error("Lỗi xử lý dữ liệu:", error);
            resultsContainer.innerHTML = '<div class="empty-state" style="color: var(--error)">Dữ liệu bị lỗi. Vui lòng tải lại file.</div>';
        }
    };

    searchBtn.addEventListener('click', performSearch);
    searchInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') {
            performSearch();
        }
    });

    const renderResults = (results, query, cleanQuery) => {
        if (results.length === 0) {
            resultsContainer.innerHTML = `<div class="empty-state">Không tìm thấy kết quả cho từ khóa: <strong>${query}</strong></div>`;
            return;
        }

        let html = '';
        results.forEach(row => {
            const campaignNameKey = findKey(row, 'Tên chiến dịch') || 'Tên chiến dịch';
            const adGroupKey = findKey(row, 'Tên nhóm quảng cáo') || 'Tên nhóm quảng cáo';
            const amountKey = findKey(row, 'Số tiền đã chi tiêu (VND)') || 'Số tiền đã chi tiêu (VND)';
            const adIdKey = findKey(row, 'Mã quảng cáo') || 'Mã quảng cáo';
            const adNameKey = findKey(row, 'Tên quảng cáo') || 'Tên quảng cáo';

            const campaignName = row[campaignNameKey] || 'N/A';
            const adGroup = row[adGroupKey] || 'N/A';
            const suffix = (suffixInput.value || '').trim();
            const adId = row[adIdKey] ? cleanId(row[adIdKey]) + suffix : 'N/A';
            const adName = row[adNameKey] || 'N/A';
            let amount = row[amountKey] || 0;
            
            // Format number if it's numeric
            if (!isNaN(parseFloat(amount))) {
                 amount = formatCurrency(parseFloat(amount));
            }

            html += `
                <div class="result-card">
                    <div class="result-header">
                        <div class="result-campaign-name">${campaignName}</div>
                        <div class="result-campaign-id">Từ khóa: ${cleanQuery || query}</div>
                    </div>
                    <div class="result-details">
                        <div class="detail-item">
                            <div class="detail-label">Tên Quảng Cáo</div>
                            <div class="detail-value">${adName}</div>
                        </div>
                        <div class="detail-item">
                            <div class="detail-label">Mã Quảng Cáo</div>
                            <div class="detail-value">${adId}</div>
                        </div>
                        <div class="detail-item">
                            <div class="detail-label">Nhóm Quảng Cáo</div>
                            <div class="detail-value">${adGroup}</div>
                        </div>
                        <div class="detail-item">
                            <div class="detail-label">Số Tiền Đã Chi Tiêu</div>
                            <div class="detail-value amount">${amount}</div>
                        </div>
                    </div>
                </div>
            `;
        });

        resultsContainer.innerHTML = html;
    };

    // Render danh sách chiến dịch bên sidebar
    const renderSidebar = (data) => {
        const sidebarContainer = document.getElementById('campaign-list-container');
        if (!data || data.length === 0) {
            sidebarContainer.innerHTML = '<div class="empty-state">Chưa có dữ liệu</div>';
            return;
        }

        // Lấy danh sách chiến dịch độc nhất (unique)
        const uniqueCampaigns = {};
        data.forEach(row => {
            const idKey = findKey(row, 'ID chiến dịch');
            const nameKey = findKey(row, 'Tên chiến dịch');
            
            if (idKey && nameKey) {
                const id = cleanId(row[idKey]);
                const name = row[nameKey];
                if (id && name && !uniqueCampaigns[id]) {
                    uniqueCampaigns[id] = name;
                }
            }
        });

        const campaignIds = Object.keys(uniqueCampaigns);
        if (campaignIds.length === 0) {
            sidebarContainer.innerHTML = '<div class="empty-state">Không tìm thấy thông tin chiến dịch</div>';
            return;
        }

        let html = '';
        campaignIds.forEach(id => {
            html += `
                <div class="campaign-list-item" data-id="${id}">
                    <div class="campaign-list-item-name">${uniqueCampaigns[id]}</div>
                    <div class="campaign-list-item-id">ID: ${id}</div>
                </div>
            `;
        });

        sidebarContainer.innerHTML = html;

        // Hàm cập nhật trạng thái active trên sidebar
        const updateActiveSidebarItem = (searchId) => {
            const listItems = document.querySelectorAll('.campaign-list-item');
            listItems.forEach(el => el.classList.remove('active'));
            
            if (!searchId) return;
            const cleanedSearchId = cleanId(searchId);
            
            listItems.forEach(el => {
                if (cleanId(el.getAttribute('data-id')) === cleanedSearchId) {
                    el.classList.add('active');
                    // Tự động cuộn đến item đó
                    el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                }
            });
        };

        // Gắn vào window để gọi từ performSearch
        window.updateActiveSidebarItem = updateActiveSidebarItem;

        // Thêm sự kiện click để tự động điền vào ô tìm kiếm và tìm luôn
        const listItems = document.querySelectorAll('.campaign-list-item');
        listItems.forEach(item => {
            item.addEventListener('click', () => {
                searchInput.value = item.getAttribute('data-id');
                performSearch();
            });
        });
    };

    // Khởi tạo ban đầu: kiểm tra xem có dữ liệu trong localStorage không
    const init = () => {
        const storedData = localStorage.getItem(STORAGE_KEY);
        if (storedData) {
            try {
                const data = JSON.parse(storedData);
                renderSidebar(data);
            } catch (e) {
                console.error("Lỗi parse data ban đầu:", e);
            }
        }
    };

    // Khi người dùng đổi số đuôi, tự động render lại sidebar và kết quả tìm kiếm nếu có
    suffixInput.addEventListener('input', () => {
        init();
        if (searchInput.value.trim()) {
            performSearch();
        }
    });

    init();
});
