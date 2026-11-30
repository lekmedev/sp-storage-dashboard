// gx-html.js — HTML tĩnh cho Graph Explorer Toolkit, tách nguyên văn từ v8.3.1
// renderBody(feature): skeleton panel (.sp-loading / .sp-loading-text / .sp-result / .sp-footer)
// renderError(title, desc, icon): khối lỗi .gx-error
// Nạp qua @require; main script gọi window.GX_HTML.renderBody(this).

window.GX_HTML = {
    renderBody(feature) {
        return `<div class="sp-view sp-view-list">
    <div class="gx-loading sp-loading" style="display:none;">
        <div class="gx-spinner"></div>
        <span class="sp-loading-text">Đang chuẩn bị...</span>
    </div>
    <div class="sp-result" style="flex-grow: 1; display: flex; flex-direction: column; overflow: hidden;">
        <div style="padding: 30px; text-align:center; color:#666; font-size:13px;">Bấm nút "Tính Dung Lượng SP" ở trên để bắt đầu lấy thông tin.</div>
    </div>
    <div class="sp-footer">
        <div><span class="sp-total-label">Tổng cộng:</span> <span class="sp-total-value">0 GB</span></div>
        <div class="sp-footer-actions">
            <button class="sp-copy-btn">📋 Copy Dữ Liệu</button>
            <button class="sp-copy-dropdown-toggle">▼</button>
            <div class="sp-copy-dropdown-menu">
                <button class="sp-copy-dropdown-item" data-export="excel" title="Xuất toàn bộ cấu trúc sang Excel">📊 Xuất dữ liệu Excel (.xlsx)</button>
            </div>
        </div>
    </div>
</div>

<div class="sp-view sp-view-tree">
    <div class="sp-tree-header">
        <button class="sp-back-btn">← Quay lại danh sách Drive</button>
        <div class="sp-tree-drive-name"></div>
        <div class="sp-col-chips" style="display:none" title="Bấm để ẩn/hiện cột cho gọn màn hình">
            <span class="sp-col-chip" data-col="date">📅 Ngày</span>
            <span class="sp-col-chip" data-col="size">💾 Dung lượng</span>
            <span class="sp-col-chip" data-col="bar">📊 Bar</span>
        </div>
        <div class="sp-toolbar-sep"></div>
        <div class="sp-sort-group" title="Sắp xếp theo — bấm lại để đảo chiều tăng/giảm">
            <button type="button" class="sp-sort-chip" data-key="size">⇅ Dung lượng<span class="sp-sort-dir"></span></button>
            <button type="button" class="sp-sort-chip" data-key="date">⇅ Ngày<span class="sp-sort-dir"></span></button>
        </div>
    </div>
    <div class="gx-loading sp-tree-loading">
        <div class="gx-spinner"></div>
        <span>Đang tải cấu trúc thư mục...</span>
    </div>
    <div class="sp-tree-container">
        <div class="sp-tree-wrapper-inner"></div>
    </div>
</div>`;
    },

    renderError(title, desc, icon) {
        return `<div class="gx-error">
    <div class="gx-error-icon">${icon}</div>
    <div>
        <div class="gx-error-title">${title}</div>
        <div class="gx-error-desc">${desc}</div>
    </div>
</div>`;
    }
};
