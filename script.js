let bookings = JSON.parse(localStorage.getItem('homestay_db_v13')) || [];
let users = JSON.parse(localStorage.getItem('homestay_users')) || [];
let currentUser = JSON.parse(localStorage.getItem('homestay_current_user')) || null;

const roomsCount = 10;
let weeklyOffset = 0;
let authMode = 'login'; // login hoặc register

// --- KHỞI TẠO HỆ THỐNG ---
function init() {
    if (currentUser) {
        document.getElementById('auth-screen').classList.add('hidden');
        document.getElementById('main-app').classList.remove('hidden');
        document.getElementById('user-display').innerText = currentUser.name;
        renderRooms();
    }
    
    const rSelect = document.getElementById('bk-room-id');
    if (rSelect) {
        rSelect.innerHTML = "";
        for (let i = 1; i <= roomsCount; i++) rSelect.innerHTML += `<option value="R${i}">Phòng R${i}</option>`;
    }
}

// --- HỆ THỐNG ĐĂNG NHẬP / ĐĂNG KÝ ---
function toggleAuthMode() {
    authMode = authMode === 'login' ? 'register' : 'login';
    document.getElementById('auth-title').innerText = authMode === 'login' ? 'Đăng nhập hệ thống' : 'Đăng ký tài khoản';
    document.getElementById('register-fields').classList.toggle('hidden', authMode === 'login');
    document.getElementById('auth-btn').innerText = authMode === 'login' ? 'ĐĂNG NHẬP' : 'ĐĂNG KÝ';
    document.getElementById('auth-toggle-text').innerText = authMode === 'login' ? 'Chưa có tài khoản?' : 'Đã có tài khoản?';
    document.getElementById('auth-toggle-btn').innerText = authMode === 'login' ? 'Đăng ký ngay' : 'Đăng nhập ngay';
}

function handleAuth() {
    const phone = document.getElementById('auth-phone').value.trim();
    if (!phone) return showToast("Vui lòng nhập số điện thoại!", "error");

    if (authMode === 'register') {
        const name = document.getElementById('auth-name').value.trim();
        if (!name) return showToast("Vui lòng nhập họ tên!", "error");
        if (users.find(u => u.phone === phone)) return showToast("Số điện thoại này đã đăng ký!", "error");
        
        const newUser = { phone, name };
        users.push(newUser);
        localStorage.setItem('homestay_users', JSON.stringify(users));
        showToast("Đăng ký thành công! Hãy đăng nhập.");
        toggleAuthMode();
    } else {
        const user = users.find(u => u.phone === phone);
        if (!user) return showToast("Tài khoản không tồn tại!", "error");
        
        currentUser = user;
        localStorage.setItem('homestay_current_user', JSON.stringify(currentUser));
        init();
        showToast(`Chào mừng trở lại, ${user.name}!`);
    }
}

function logout() {
    localStorage.removeItem('homestay_current_user');
    location.reload();
}

// --- XUẤT EXCEL ---
function exportToExcel() {
    if (bookings.length === 0) return showToast("Không có dữ liệu để xuất!", "error");
    
    // Chuẩn bị dữ liệu cho bảng Excel
    const data = bookings.map(b => ({
        "Tên khách hàng": b.name,
        "Số điện thoại": b.phone || "N/A",
        "Phòng": b.roomId,
        "Ngày Check-in": b.checkIn,
        "Ngày Check-out": b.checkOut,
        "Số đêm": Math.ceil((new Date(b.checkOut) - new Date(b.checkIn)) / 86400000),
        "Tổng tiền (VND)": b.totalPrice,
        "Nguồn": b.source
    }));

    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Bao-cao-booking");
    
    const fileName = `Bao_cao_Homestay_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(workbook, fileName);
    showToast("Đã tải file Excel xuống!");
}

// --- LOGIC NGHIỆP VỤ ---
function showToast(msg, type = 'success') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.innerHTML = `<i class="fas ${type === 'success' ? 'fa-check-circle' : 'fa-times-circle'}"></i> <span>${msg}</span>`;
    container.appendChild(toast);
    setTimeout(() => { toast.style.opacity = '0'; setTimeout(() => toast.remove(), 500); }, 3000);
}

function switchTab(tab) {
    ['sec-booking', 'sec-rooms', 'sec-reports'].forEach(s => document.getElementById(s).classList.add('hidden'));
    ['btn-booking', 'btn-rooms', 'btn-reports'].forEach(b => document.getElementById(b).className = 'flex-1 py-4 text-center text-slate-500');
    document.getElementById(`sec-${tab}`).classList.remove('hidden');
    document.getElementById(`btn-${tab}`).className = 'flex-1 py-4 text-center tab-active';
    if (tab === 'rooms') renderRooms();
    if (tab === 'reports') renderReports();
}

function autoCalculatePrice() {
    const cin = document.getElementById('bk-in').value;
    const cout = document.getElementById('bk-out').value;
    if (cin && cout) {
        let total = 0; let curr = new Date(cin);
        while (curr < new Date(cout)) {
            total += (curr.getDay() === 5 || curr.getDay() === 6) ? 1500000 : 1200000;
            curr.setDate(curr.getDate() + 1);
        }
        document.getElementById('bk-price').placeholder = `Tạm tính: ${total.toLocaleString()}đ`;
    }
}

function addBooking() {
    const name = document.getElementById('bk-name').value.trim();
    const phone = document.getElementById('bk-phone').value.trim();
    const cin = document.getElementById('bk-in').value;
    const cout = document.getElementById('bk-out').value;
    const rid = document.getElementById('bk-room-id').value;

    if (!name || !cin || !cout) return showToast("Vui lòng điền đủ thông tin!", "error");

    const today = new Date(); today.setHours(0,0,0,0);
    const dIn = new Date(cin); const dOut = new Date(cout);

    if (dIn < today) return showToast("Ngày nhận phòng không hợp lệ!", "error");
    if (dOut <= dIn) return showToast("Ngày trả phòng phải sau ngày nhận!", "error");

    const conflict = bookings.some(b => b.roomId === rid && (dIn < new Date(b.checkOut) && dOut > new Date(b.checkIn)));
    if (conflict) return showToast(`Phòng ${rid} đã có lịch trong thời gian này!`, "error");

    let price = parseInt(document.getElementById('bk-price').value);
    if (!price) {
        price = 0; let curr = new Date(cin);
        while (curr < new Date(cout)) { price += (curr.getDay() === 5 || curr.getDay() === 6) ? 1500000 : 1200000; curr.setDate(curr.getDate() + 1); }
    }

    bookings.push({ name, phone, roomId: rid, checkIn: cin, checkOut: cout, source: document.getElementById('bk-source').value, totalPrice: price, id: Date.now() });
    localStorage.setItem('homestay_db_v13', JSON.stringify(bookings));
    showToast(`Đã đặt phòng ${rid} thành công!`);
    switchTab('rooms');
}

// --- RENDER SƠ ĐỒ & BÁO CÁO ---
function renderRooms() {
    const gOcc = document.getElementById('grid-occupied');
    const gOut = document.getElementById('grid-checkout');
    const gIn = document.getElementById('grid-checkin');
    gOcc.innerHTML = ''; gOut.innerHTML = ''; gIn.innerHTML = '';

    const now = new Date(); const todayStr = now.toISOString().split('T')[0];

    for(let i=1; i<=roomsCount; i++) {
        const rid = `R${i}`;
        const active = bookings.find(b => rid === b.roomId && now >= new Date(b.checkIn) && now < new Date(b.checkOut));
        const incoming = bookings.find(b => rid === b.roomId && b.checkIn === todayStr && !active);

        if (active) {
            gOcc.innerHTML += `<div class="room-card border-t-red-500 border-t-8 p-4 shadow-sm"><span class="text-xl font-black">${rid}</span><p class="font-bold truncate mt-2 text-indigo-700">${active.name}</p></div>`;
            if (active.checkOut === todayStr) gOut.innerHTML += `<div class="room-card border-t-orange-500 border-t-8 p-4 shadow-sm"><span class="text-xl font-black">${rid}</span><p class="font-bold truncate mt-2 text-xs text-orange-600">${active.name}</p></div>`;
        }
        if (incoming) gIn.innerHTML += `<div class="room-card border-t-amber-500 border-t-8 p-4 shadow-sm"><span class="text-xl font-black">${rid}</span><p class="font-bold truncate mt-2 text-xs text-amber-600">${incoming.name}</p></div>`;
    }
}

function getMonday(d) {
    d = new Date(d); let day = d.getDay();
    let diff = d.getDate() - day + (day === 0 ? -6 : 1);
    return new Date(d.setDate(diff));
}

function moveWeeklyGrid(dir) { weeklyOffset += dir; renderWeeklyGrid(); }

function renderWeeklyGrid() {
    const table = document.getElementById('table-weekly-grid');
    const rangeLabel = document.getElementById('weekly-grid-range');
    table.innerHTML = '';
    let monday = getMonday(new Date());
    monday.setDate(monday.getDate() + (weeklyOffset * 7));
    monday.setHours(0,0,0,0);
    const dates = [];
    const header = document.createElement('tr');
    header.innerHTML = '<th>Phòng</th>';
    for (let i = 0; i < 7; i++) {
        let d = new Date(monday); d.setDate(monday.getDate() + i);
        const dStr = d.toISOString().split('T')[0];
        dates.push(dStr);
        header.innerHTML += `<th>${d.toLocaleDateString('vi-VN', { weekday: 'short', day: '2-digit' })}</th>`;
    }
    table.appendChild(header);
    rangeLabel.innerText = `${new Date(dates[0]).toLocaleDateString('vi-VN')} - ${new Date(dates[6]).toLocaleDateString('vi-VN')}`;
    for (let r = 1; r <= roomsCount; r++) {
        const rid = `R${r}`;
        const row = document.createElement('tr');
        row.innerHTML = `<td class="font-bold text-indigo-700">${rid}</td>`;
        dates.forEach(dt => {
            const b = bookings.find(bk => bk.roomId === rid && (new Date(dt) >= new Date(bk.checkIn) && new Date(dt) < new Date(bk.checkOut)));
            row.innerHTML += b ? `<td class="cell-booked">${b.name}</td>` : `<td>-</td>`;
        });
        table.appendChild(row);
    }
}

function renderReports() {
    renderWeeklyGrid();
    const filter = document.getElementById('stat-filter').value;
    const detF = document.getElementById('detail-filter').value;
    const today = new Date(); today.setHours(0,0,0,0);
    
    // KPI
    let rev = 0, sold = 0, count = 0;
    const filteredStats = bookings.filter(b => isDateInPeriod(b.checkIn, filter));
    filteredStats.forEach(b => {
        rev += b.totalPrice;
        count++;
        sold += Math.ceil((new Date(b.checkOut) - new Date(b.checkIn)) / 86400000);
    });
    document.getElementById('stat-revenue').innerText = rev.toLocaleString() + 'đ';
    document.getElementById('stat-booking-count').innerText = count;
    const possible = (filter === 'month' ? 30 : 7) * roomsCount;
    document.getElementById('stat-occupancy').innerText = Math.round((sold/possible)*100) + "%";

    // Section 3: Warning
    const warnList = document.getElementById('warning-list'); warnList.innerHTML = '';
    const next3 = new Date(today); next3.setDate(today.getDate() + 3);
    const warns = bookings.filter(b => { const d = new Date(b.checkIn); return d >= today && d <= next3; });
    document.getElementById('section-warning').classList.toggle('hidden', warns.length === 0);
    warns.forEach(b => warnList.innerHTML += `<div class="bg-white p-3 rounded-xl border-l-4 border-red-500 shadow-sm text-xs font-bold text-red-700">[${b.checkIn}] ${b.roomId}: ${b.name}</div>`);

    // Section 4: Detail
    const dBody = document.getElementById('rpt-detail-body'); dBody.innerHTML = '';
    bookings.filter(b => isDateInPeriod(b.checkIn, detF)).forEach(b => {
        const n = Math.ceil((new Date(b.checkOut) - new Date(b.checkIn)) / 86400000);
        dBody.innerHTML += `
            <tr class="hover:bg-slate-50 transition-colors">
                <td class="p-4 font-bold text-slate-700">${b.name}</td>
                <td class="text-xs font-mono text-slate-500">${b.phone || "N/A"}</td>
                <td class="text-center font-black text-indigo-600">${b.roomId}</td>
                <td class="text-center text-xs">${b.checkIn}</td>
                <td class="text-center text-xs">${b.checkOut}</td>
                <td class="text-center font-bold">${n}</td>
                <td class="text-right p-4 font-black text-indigo-700">${b.totalPrice.toLocaleString()}đ</td>
            </tr>`;
    });
}

function isDateInPeriod(dateStr, period) {
    const d = new Date(dateStr); const now = new Date();
    if (period === 'day') return d.toDateString() === now.toDateString();
    if (period === 'week') {
        const mon = getMonday(now); mon.setHours(0,0,0,0);
        const sun = new Date(mon); sun.setDate(mon.getDate() + 7);
        return d >= mon && d < sun;
    }
    return d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear();
}

setInterval(() => {
    const clock = document.getElementById('current-time');
    if (clock) clock.innerText = new Date().toLocaleString('vi-VN');
}, 1000);

init();