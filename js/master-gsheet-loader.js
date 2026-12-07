/**
 * MODULE ĐỘC LẬP: TẢI DANH SÁCH SV TOÀN TRƯỜNG TỪ GOOGLE SHEETS VÀO RAM
 * - Chặn mọi yêu cầu fetch() tới "DANH_SACH_SV_TOAN_TRUONG.xlsx" và trả về dữ liệu .xlsx từ RAM.
 * - Không can thiệp vào bất kỳ file JS hiện tại nào.
 * - Tự động fallback về file cục bộ nếu mất mạng hoặc Google Sheet chưa mở quyền xem công khai.
 */
(function (global) {
    'use strict';

    const DEFAULT_SHEET_ID = '1GjjrbQWc7YIkED59_7KlfzvY004Aa1av';
    const TARGET_FILE_KEYWORD = 'DANH_SACH_SV_TOAN_TRUONG.xlsx';

    const originalFetch = global.fetch.bind(global);
    let sheetId = DEFAULT_SHEET_ID;
    let cachedArrayBuffer = null;
    let loadingPromise = null;
    let dataSourceLabel = 'Chưa tải';

    function buildGoogleSheetXlsxUrl(id) {
        return `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx`;
    }

    /**
     * Tải file .xlsx từ Google Sheets vào RAM (chỉ tải 1 lần, các lần sau đọc trực tiếp từ RAM)
     */
    async function loadMasterToRam(forceRefresh = false) {
        if (cachedArrayBuffer && !forceRefresh) {
            return cachedArrayBuffer;
        }
        if (loadingPromise && !forceRefresh) {
            return loadingPromise;
        }

        loadingPromise = (async () => {
            const gsheetUrl = buildGoogleSheetXlsxUrl(sheetId);
            try {
                const res = await originalFetch(gsheetUrl, {
                    method: 'GET',
                    mode: 'cors',
                    cache: 'no-store'
                });

                if (!res.ok) {
                    throw new Error(`HTTP ${res.status} khi tải Google Sheet`);
                }

                const contentType = res.headers.get('content-type') || '';
                // Nếu Google trả về trang HTML (do chưa bật quyền "Bất kỳ ai có liên kết đều xem được")
                if (contentType.includes('text/html')) {
                    throw new Error('Google Sheet chưa bật quyền chia sẻ công khai (Anyone with the link - Viewer).');
                }

                const buf = await res.arrayBuffer();
                if (!buf || buf.byteLength < 100) {
                    throw new Error('Dữ liệu Google Sheet trả về rỗng.');
                }

                cachedArrayBuffer = buf;
                dataSourceLabel = `Google Sheets (ID: ${sheetId})`;
                console.log(`✅ [MasterGSheetLoader] Đã tải danh sách SV toàn trường từ Google Sheets vào RAM (${(buf.byteLength / 1024).toFixed(1)} KB).`);
                return cachedArrayBuffer;
            } catch (err) {
                console.warn(`⚠️ [MasterGSheetLoader] Không tải được từ Google Sheets (${err.message}). Chuyển sang dùng file cục bộ dự phòng.`);
                loadingPromise = null;
                return null;
            }
        })();

        return loadingPromise;
    }

    /**
     * Ghi đè nhẹ window.fetch để điều hướng mọi truy cập tới DANH_SACH_SV_TOAN_TRUONG.xlsx vào RAM
     */
    global.fetch = async function (input, init) {
        const urlStr = typeof input === 'string'
            ? input
            : (input && typeof input.url === 'string' ? input.url : '');

        if (urlStr && urlStr.includes(TARGET_FILE_KEYWORD)) {
            const ramBuf = await loadMasterToRam(false);
            if (ramBuf) {
                // Trả về bản sao ArrayBuffer (slice(0)) để nhiều module đọc đồng thời không bị lỗi detached buffer
                return new Response(ramBuf.slice(0), {
                    status: 200,
                    statusText: 'OK (RAM Cache - Google Sheets)',
                    headers: {
                        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    }
                });
            }
            // Fallback: gọi file cục bộ gốc nếu Google Sheets lỗi
            dataSourceLabel = 'File cục bộ (sample_files)';
        }

        return originalFetch(input, init);
    };

    // Kích hoạt tải ngầm ngay lập tức khi nạp script
    loadMasterToRam(false);

    // API công khai để kiểm tra trạng thái hoặc làm mới dữ liệu từ RAM khi cần
    global.MasterGSheetLoader = {
        setSheetId(newId) {
            if (newId && newId !== sheetId) {
                sheetId = String(newId).trim();
                cachedArrayBuffer = null;
                loadingPromise = null;
            }
        },
        reload: () => loadMasterToRam(true),
        getStatus: () => ({
            loadedInRam: Boolean(cachedArrayBuffer),
            sizeBytes: cachedArrayBuffer ? cachedArrayBuffer.byteLength : 0,
            source: dataSourceLabel,
            sheetId
        })
    };
})(window);
