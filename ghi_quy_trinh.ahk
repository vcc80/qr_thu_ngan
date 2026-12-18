#Requires AutoHotkey v2.0
#SingleInstance Force
Persistent
; ============================================================
;  GHI NHẬN THAO TÁC – HỆ THỐNG Y KHOA DÂN Y
;  Ghi lại màn hình / nút / ô đang dùng để thống kê quy trình.
;  Không ghi mật khẩu. Luôn có biểu tượng ở khay hệ thống.
;  File được tải từ trang Theo dõi (đã gắn sẵn máy chủ + chi nhánh).
; ============================================================
URL := "{{URL}}"
KEY := "{{KEY}}"
CHINHANH := "{{CN}}"
PHIENBAN := "v26 - 18/12 (ghi toàn bộ nội dung màn hình)"
AN := "{{AN}}"            ; "1" = chạy ẩn, không hiện biểu tượng khay

; Bỏ qua mọi lỗi phát sinh khi chạy -> KHÔNG tự tắt, lần sau thử lại
loiCuoi := ""
OnError(BoQuaLoi)
BoQuaLoi(e, mode) {
  m := IsObject(e) ? e.Message : e
  ln := IsObject(e) ? " dòng " e.Line : ""
  global loiCuoi := FormatTime(, "HH:mm:ss") " (lỗi:" ln " " m ")"
  try FileAppend FormatTime(, "yyyy-MM-dd HH:mm:ss") "`t" ln "`t" m "`n", A_AppData "\QRTheoDoi\loi.txt", "UTF-8"
  return 1        ; chặn hộp lỗi, giữ chương trình chạy tiếp
}

GHI_NHATKY := true     ; đặt false để tắt nhật ký
Log(msg) {
  if !GHI_NHATKY
    return
  try {
    f := A_AppData "\QRTheoDoi\nhatky.txt"
    if (FileExist(f) && FileGetSize(f) > 300000)
      FileDelete f
    FileAppend FormatTime(, "HH:mm:ss") "  " msg "`n", f, "UTF-8"
  }
}

DirCreate A_AppData "\QRTheoDoi"
; Chặn chạy nhầm FILE MẪU chưa điền thông tin
if (InStr(URL, "{{") || InStr(KEY, "{{")) {
  try FileAppend FormatTime(, "HH:mm:ss") "  !! File MAU chua dien thong tin - hay tai file .ahk tu trang Theo doi`n", A_AppData "\QRTheoDoi\nhatky.txt", "UTF-8"
  if (AN != "1")
    MsgBox "Day la FILE MAU, chua dien dia chi may chu.`n`nHay vao trang Theo doi -> Cai dat theo doi -> bam 'tai file .ahk' (hoac dung file .bat) de co file da dien san.", "Ghi nhan thao tac", "Icon!"
  ExitApp
}
INI := A_AppData "\QRTheoDoi\may.ini"
MAY_ID := IniRead(INI, "may", "id", "")
if (MAY_ID = "") {
  MAY_ID := A_ComputerName "-" Random(100000, 999999)
  IniWrite MAY_ID, INI, "may", "id"
}
VITRI := IniRead(INI, "may", "vitri", "")      ; tên vị trí: admin đặt trên trang Theo dõi
if (VITRI = "")
  VITRI := A_ComputerName
IP := ""

OPT_GIATRI := true, OPT_KHAC := true, OPT_PHIM := false, OPT_CHITIET := false, OPT_TOANBO := false
winSeen := Map()
goBuffer := "", goOcuaBuffer := 0
paused := false
queue := []            ; các phiên đã kết thúc, chờ gửi
cur := 0               ; phiên hiện tại
today := FormatTime(, "yyyy-MM-dd"), phienHomNay := 0, buocHomNay := 0
lastAction := "", lastDlg := 0, focusH := 0, focusVal := "", focusLbl := ""
cache := {main: 0, items: [], t: 0}
http := 0, sending := 0, DOITEN := 0

; ---------- khay hệ thống ----------
if (AN = "1") {
  A_IconHidden := true
} else {
A_TrayMenu.Delete()
A_TrayMenu.Add("Đang ghi nhận: " VITRI, (*) => 0)
A_TrayMenu.Disable("1&")
A_TrayMenu.Add("Tạm dừng 30 phút", TamDung)
A_TrayMenu.Add("Đổi tên vị trí máy", DoiViTri)
A_TrayMenu.Add()
A_TrayMenu.Add("Thoát", (*) => (KetThucPhien("thoát"), GuiDuLieu(true), ExitApp()))
CapNhatTip()
}
if (AN != "1")
TrayTip "Máy " VITRI " đang ghi nhận thao tác để cải tiến quy trình.", "Ghi nhận thao tác"

SetTimer Poll, 1000
SetTimer GuiDuLieu, 60000          ; gửi mỗi 60 giây (KHÔNG đặt timer thứ 2 cho GuiDuLieu, sẽ bị đè!)
SetTimer GuiLanDau, -5000          ; gửi lần đầu sau 5 giây (dùng hàm riêng để không đè timer trên)
SetTimer LayIP, 600000
LayIP()
Log("=== KHOI DONG " PHIENBAN " | may=" MAY_ID " | vitri=" VITRI " | cn=" CHINHANH " ===")

GuiLanDau(*) {
  SetTimer GuiLanDau, 0            ; chỉ chạy một lần
  GuiDuLieu()
}

; Ghi phím gõ (tuỳ chọn OPT_PHIM): CHỈ trong Trinasoft, KHÔNG ghi ô mật khẩu
ihook := InputHook("V")           ; V = không chặn phím, chỉ nghe
ihook.OnChar := PhimChar
ihook.Start()
PhimChar(ih, c) {
  global goBuffer, goOcuaBuffer, focusH
  if (!OPT_PHIM || paused)
    return
  if !WinActive("ahk_exe Trinasoft.exe")
    return
  if (focusH = 0)                 ; focusH=0 nghĩa là ô mật khẩu / không phải ô nhập -> bỏ
    return
  goBuffer .= c, goOcuaBuffer := focusH
}
FlushPhim() {
  global goBuffer
  if (goBuffer != "") {
    ThemBuoc("Gõ", false, goBuffer)
    goBuffer := ""
  }
}

~LButton Up:: SetTimer GhiClick, -60
~Enter:: GhiPhim("Enter")
~NumpadEnter:: GhiPhim("Enter")
~Esc:: GhiPhim("Esc")
~F1:: GhiPhim("F1")
~F2:: GhiPhim("F2")
~F3:: GhiPhim("F3")
~F4:: GhiPhim("F4")
~F5:: GhiPhim("F5")
~F6:: GhiPhim("F6")
~F7:: GhiPhim("F7")
~F8:: GhiPhim("F8")
~F10:: GhiPhim("F10")
~F11:: GhiPhim("F11")
~F12:: GhiPhim("F12")

; ============================================================
LayIP() {          ; IP công cộng của nhà mạng -> gợi ý chi nhánh
  global IP
  try {
    r := ComObject("WinHttp.WinHttpRequest.5.1")
    r.Open("GET", "https://api.ipify.org", false)
    try r.Option[9] := 2688    ; bật TLS 1.0/1.1/1.2 (cần cho Windows 7)
    r.SetTimeouts(3000, 3000, 3000, 3000), r.Send()
    if RegExMatch(r.ResponseText, "^\d+\.\d+\.\d+\.\d+$")
      IP := r.ResponseText
  }
}
HoiViTri() {
  global VITRI
  ib := InputBox("Nhập tên vị trí của máy này`n(VD: Thu ngân 1 – Trảng Dài, Tiếp đón, Phòng khám Nội…)", "Ghi nhận thao tác", "w380 h150", VITRI)
  if (ib.Result = "OK" && Trim(ib.Value) != "") {
    VITRI := Trim(ib.Value)
    IniWrite VITRI, INI, "may", "vitri"
  }
}
DoiViTri(*) {
  global DOITEN := 1
  HoiViTri(), CapNhatTip(), GuiDuLieu()
}
HetTamDung() {
  global paused := false
  CapNhatTip()
}
CapNhatTip() {
  if (AN = "1")
    return
  A_IconTip := (paused ? "TẠM DỪNG – " : "Đang ghi nhận thao tác – ") VITRI
  try A_TrayMenu.Rename("1&", (paused ? "Tạm dừng: " : "Đang ghi nhận: ") VITRI)
}
TamDung(*) {
  global paused
  KetThucPhien("tạm dừng")
  paused := true, CapNhatTip()
  SetTimer HetTamDung, -1800000
}

; ---------- vòng kiểm tra mỗi giây ----------
Poll() {
  global cur, lastDlg, today, phienHomNay, buocHomNay
  if paused
    return
  d := FormatTime(, "yyyy-MM-dd")
  if (d != today) {
    KetThucPhien("qua ngày"), today := d, phienHomNay := 0, buocHomNay := 0
  }
  if (A_TimeIdlePhysical > 120000) {          ; rảnh > 2 phút: kết thúc phiên
    if cur
      KetThucPhien("rảnh")
    return
  }
  TheoDoiCuaSo()
  hwnd := WinExist("A")
  if !hwnd
    return
  try exe := WinGetProcessName(hwnd), title := WinGetTitle(hwnd), cls := WinGetClass(hwnd)
  catch
    return
  if (exe = "Trinasoft.exe") {
    if LaHopThoai(hwnd, cls, title) {          ; hộp thông báo / cửa sổ phụ
      if (hwnd != lastDlg) {
        lastDlg := hwnd
        ThemBuoc("Thông báo: " NoiDungHopThoai(hwnd, title), true)
      }
      return
    }
    app := "Trinasoft", scr := ManHinhTrinasoft(hwnd)
    TheoDoiO(hwnd)
  } else if OPT_KHAC {
    app := RegExReplace(exe, "i)\.exe$"), scr := SubStr(title, 1, 80)
    if (app = "chrome" || app = "msedge" || app = "firefox")
      scr := RegExReplace(scr, " [-–] (Google Chrome|Microsoft Edge|Mozilla Firefox)$")
  } else {
    app := "Khác", scr := ""
  }
  k := app "|" scr
  if (!cur || cur.key != k) {
    KetThucPhien("đổi màn hình")
    cur := {key: k, app: app, scr: scr, t0: A_Now, tick: A_TickCount, steps: [], vals: [], msgs: []}
    if (OPT_TOANBO && app = "Trinasoft")
      GhiToanBoMan(hwnd)
  }
}

; Ghi TOÀN BỘ nội dung các ô trên màn hình (tuỳ chọn OPT_TOANBO).
; KHÔNG ghi ô mật khẩu. Dùng cache.items đã dựng trong ManHinhTrinasoft().
GhiToanBoMan(main) {
  global cur, cache
  if !cur
    return
  parts := [], tong := 0
  for it in cache.items {
    c := it.cls, t := Trim(it.txt)
    if (t = "")
      continue
    isEdit := InStr(c, "EDIT") || c = "Edit"
    isCombo := InStr(c, "COMBOBOX")
    isStatic := InStr(c, "STATIC")
    if !(isEdit || isCombo || isStatic)
      continue
    if (isEdit) {
      st := 0
      try st := ControlGetStyle(it.h)
      if (st & 0x20)                     ; ES_PASSWORD: bỏ qua ô mật khẩu
        continue
    }
    lbl := isStatic ? "" : (NhanCua(it.h) ":")
    gt := lbl SubStr(t, 1, 50)
    parts.Push(gt), tong += StrLen(gt)
    if (tong > 1500)                     ; chặn trần kích thước gói tin
      break
  }
  if parts.Length {
    cur.steps.Push("Nội dung màn hình (" parts.Length " ô)")
    cur.vals.Push("[TOÀN BỘ] " Join(parts, " | "))
  }
}

; Cửa sổ phụ của Trinasoft: hộp MessageBox chuẩn, hoặc form nhỏ bật lên (có cửa sổ cha)
LaHopThoai(h, cls, title) {
  if (cls = "#32770")
    return true
  if (SubStr(title, 1, 12) = "Trinasoft - ")      ; cửa sổ chính
    return false
  owner := DllCall("GetWindow", "Ptr", h, "UInt", 4, "Ptr")   ; GW_OWNER
  WinGetPos ,, &w, &hh, h
  return owner || (w < 900 && hh < 700)
}
NoiDungHopThoai(h, title) {
  txt := ""
  try {
    for c in WinGetControlsHwnd(h) {
      cl := WinGetClass(c), t := Trim(ControlGetText(c))
      if (t = "" || InStr(cl, "BUTTON") || cl = "Button")
        continue
      if !DllCall("IsWindowVisible", "Ptr", c)
        continue
      txt .= (txt = "" ? "" : " / ") t
    }
  }
  if (txt = "")
    try txt := WinGetText(h)
  txt := RegExReplace(Trim((title != "" ? "[" title "] " : "") txt), "\s+", " ")
  return SubStr(txt, 1, 200) || "(không đọc được nội dung)"
}

; Tên màn hình Trinasoft: tiêu đề in hoa của cửa sổ con trên cùng
ManHinhTrinasoft(main) {
  global cache
  if (cache.main = main && A_TickCount - cache.t < 1500)
    return cache.scr
  ctls := WinGetControlsHwnd(main), child := 0
  for h in ctls {
    t := ""
    try t := ControlGetText(h)
    if (t = "Trinasoft" && InStr(WinGetClass(h), "Window.8")) {
      child := DllCall("GetWindow", "Ptr", DllCall("GetParent", "Ptr", h, "Ptr"), "UInt", 5, "Ptr")
      break
    }
  }
  items := [], scr := "", best := 99999
  for h in ctls {
    if (child && !DllCall("IsChild", "Ptr", child, "Ptr", h)) || !DllCall("IsWindowVisible", "Ptr", h)
      continue
    try {
      ControlGetPos &x, &y, &w, &hh, h
      c := WinGetClass(h), t := ControlGetText(h)
      items.Push({h: h, cls: c, txt: t, x: x, y: y, w: w, hh: hh})
      if InStr(c, "STATIC") && w > 600 && RegExMatch(Trim(t), "^[A-ZÀ-Ỹ\s\-]{6,}$") && y < best
        scr := Trim(t), best := y
    }
  }
  if (scr = "")
    scr := RegExReplace(WinGetTitle(main), "\s*-\s*v\..*$")
  cache := {main: main, items: items, t: A_TickCount, scr: scr}
  return scr
}

; Ghi ô đang nhập: khi rời ô thì ghi tên ô (và giá trị nếu bật tuỳ chọn)
TheoDoiO(main) {
  global focusH, focusVal, focusLbl
  h := 0
  try h := ControlGetFocus(main)
  if (h = focusH)
    return
  FlushPhim()
  if focusH {
    v := ""
    try v := ControlGetText(focusH)
    if (v != focusVal) {
      ghi := OPT_GIATRI ? (focusVal != "" ? focusVal " -> " v : v) : ""   ; giá trị TRƯỚC -> SAU khi sửa
      ThemBuoc("Nhập [" focusLbl "]" (OPT_CHITIET ? DinhDanh(focusH, main) : ""), false, ghi)
    }
  }
  focusH := h, focusVal := "", focusLbl := ""
  if !h
    return
  try {
    c := WinGetClass(h)
    if !(InStr(c, "EDIT") || InStr(c, "COMBOBOX") || c = "Edit") {
      focusH := 0
      return
    }
    if (InStr(c, "EDIT") && (ControlGetStyle(h) & 0x20)) {     ; ô mật khẩu: không ghi
      focusH := 0
      return
    }
    focusVal := ControlGetText(h), focusLbl := NhanCua(h)
  }
}

NhanCua(h) {          ; nhãn gần nhất bên trái cùng hàng
  ControlGetPos &x, &y, &w, &hh, h
  cy := y + hh / 2, best := "", bx := -99999
  for it in cache.items
    if InStr(it.cls, "STATIC") && it.x < x && Abs(it.y + it.hh / 2 - cy) < 14 && it.x > bx && Trim(it.txt) != ""
      best := it.txt, bx := it.x
  return best != "" ? Trim(RegExReplace(best, "\s*:\s*$")) : "ô " RegExReplace(WinGetClass(h), "WindowsForms10\.|\.app.*")
}

; Vòng đời cửa sổ Trinasoft: mở / đóng / thời gian (bật OPT_CHITIET)
TheoDoiCuaSo() {
  global winSeen
  if !OPT_CHITIET
    return
  curSet := Map()
  for h in WinGetList("ahk_exe Trinasoft.exe") {
    if !DllCall("IsWindowVisible", "Ptr", h)
      continue
    tt := ""
    try tt := WinGetTitle(h)
    curSet[h] := tt
    if !winSeen.Has(h) {
      winSeen[h] := { title: tt, t0: A_TickCount }
      ThemBuoc("Mở cửa sổ [" SubStr(tt, 1, 80) "]")
    }
  }
  for h, info in winSeen.Clone() {
    if !curSet.Has(h) {
      giay := Round((A_TickCount - info.t0) / 1000)
      ThemBuoc("Đóng cửa sổ [" SubStr(info.title, 1, 80) "] sau " giay "s")
      winSeen.Delete(h)
    }
  }
}

; Mã định danh ô/nút để nhắm khi tự động hoá: ClassNN + vị trí trong cửa sổ
DinhDanh(ctl, win) {
  if !OPT_CHITIET
    return ""
  out := ""
  try {
    cn := ControlGetClassNN(ctl, win)
    ControlGetPos &x, &y, &w, &hh, ctl, win
    out := " {" cn " @" x "," y " " w "x" hh "}"
  }
  return out
}

GhiClick() {
  if paused
    return
  try {
    MouseGetPos ,, &win, &ctl, 2
    if !win || WinGetProcessName(win) != "Trinasoft.exe" || !ctl
      return
    c := WinGetClass(ctl), t := Trim(StrReplace(ControlGetText(ctl), "&"))
    id := DinhDanh(ctl, win)
    if InStr(c, "BUTTON") || c = "Button"
      ThemBuoc("Nút " t id, LaHopThoai(win, WinGetClass(win), WinGetTitle(win)))
    else if (t = "toolStrip1" || InStr(c, "Window.8") && t = "")
      ThemBuoc("Bấm thanh công cụ/bảng" id)
    else if InStr(c, "COMBOBOX")
      ThemBuoc("Mở danh sách [" NhanCua(ctl) "]" id)
  }
}
GhiPhim(k) {
  if !paused && WinActive("ahk_exe Trinasoft.exe") {
    FlushPhim()
    ThemBuoc("Phím " k)
  }
}

ThemBuoc(s, laThongBao := false, giaTri := "") {
  global cur, lastAction, buocHomNay
  if !cur
    return
  t := Round((A_TickCount - cur.tick) / 1000)
  cur.steps.Push(s), buocHomNay++
  cur.vals.Push(t "s " s (giaTri != "" ? " = " SubStr(giaTri, 1, 60) : ""))
  if (InStr(s, "Thông báo:") = 1)
    cur.msgs.Push(s)
  else if (laThongBao && cur.msgs.Length)        ; nút bấm trong hộp thông báo: ghi kèm cách xử lý
    cur.msgs[cur.msgs.Length] .= " → " SubStr(s, 5)
  lastAction := FormatTime(, "HH:mm:ss") " " s
  ; nút kết thúc một lượt làm việc -> tách phiên
  if RegExMatch(s, "^Nút (Lưu|Lưu và in|In hóa đơn|Hủy|Bỏ qua|Hoàn)")
    KetThucPhien("lưu", true)
}

KetThucPhien(lydo := "", giuManHinh := false) {
  global cur, queue, phienHomNay
  if !cur
    return
  giay := Round((A_TickCount - cur.tick) / 1000)
  if (giay >= 2 || cur.steps.Length) {
    chuoi := "", n := 0
    for s in cur.steps {
      if (n >= 60) {
        chuoi .= " › …"
        break
      }
      chuoi .= (n ? " › " : "") s, n++
    }
    queue.Push({ngay: FormatTime(cur.t0, "yyyy-MM-dd"), ungdung: cur.app, manhinh: cur.scr,
      batdau: FormatTime(cur.t0, "HH:mm:ss"), ketthuc: FormatTime(, "HH:mm:ss"), giay: giay,
      sobuoc: cur.steps.Length, chuoi: chuoi, thongbao: Join(cur.msgs, " | "), chitiet: (OPT_GIATRI || OPT_TOANBO) ? Join(cur.vals, " | ") : ""})
    if (cur.app = "Trinasoft" && cur.steps.Length)
      phienHomNay++
    if (queue.Length > 3000)
      queue.RemoveAt(1, queue.Length - 3000)
  }
  if giuManHinh
    cur := {key: cur.key, app: cur.app, scr: cur.scr, t0: A_Now, tick: A_TickCount, steps: [], vals: [], msgs: []}
  else
    cur := 0
}

; ---------- gửi lên máy chủ (không chặn bàn phím/chuột) ----------
GuiDuLieu(dongBo := false) {
  global http, sending
  Log("GuiDuLieu: queue=" queue.Length (IsSet(sending)&&sending ? " (dang cho phan hoi)" : ""))
  if (IsSet(sending) && sending) {
    if (A_TickCount - sending.t > 45000)      ; kẹt quá lâu -> bỏ qua, gửi lại
      sending := 0, SetTimer(KiemTraGui, 0)
    else
      return
  }
  live := cur ? cur : {app: "", scr: ""}
  batch := []
  loop Min(queue.Length, 300)
    batch.Push(queue[A_Index])
  js := '{"action":"agent","key":"' J(KEY) '","may":{"id":"' J(MAY_ID) '","vitri":"' J(VITRI) '","chinhanh":"' J(CHINHANH) '","tenmay":"' J(A_ComputerName) '","phienban":"' PHIENBAN '","doiten":' DOITEN ',"ip":"' IP '"},'
     . '"live":{"ungdung":"' J(paused ? "Tạm dừng" : live.app) '","manhinh":"' J(live.scr) '","ranhgiay":' Round(A_TimeIdlePhysical / 1000)
     . ',"thaotaccuoi":"' J(loiCuoi != "" ? lastAction " " loiCuoi : lastAction) '","phienhomnay":' phienHomNay ',"buochomnay":' buocHomNay '},"phien":['
  for i, p in batch {
    js .= (i > 1 ? "," : "") "{"
    first := true
    for k, v in p.OwnProps()
      js .= (first ? "" : ",") '"' k '":"' J(v) '"', first := false
    js .= "}"
  }
  js .= "]}"
  try {
    http := ComObject("WinHttp.WinHttpRequest.5.1")
    http.Open("POST", URL, !dongBo)
    try http.Option[9] := 2688    ; bật TLS 1.0/1.1/1.2 (cần cho Windows 7)
    http.SetTimeouts(5000, 5000, 15000, 15000)
    http.SetRequestHeader("Content-Type", "text/plain; charset=utf-8")
    http.Send(js)
    Log("  -> da gui " StrLen(js) " ky tu, cho phan hoi...")
    sending := {n: batch.Length, t: A_TickCount}
    if dongBo
      KiemTraGui()
    else
      SetTimer KiemTraGui, 500
  } catch as e {
    Log("  !! LOI khi gui: " (IsObject(e) ? e.Message : e))
    sending := 0
  }
}
KiemTraGui() {
  global sending, OPT_GIATRI, OPT_KHAC, OPT_PHIM, OPT_CHITIET, OPT_TOANBO, VITRI, DOITEN
  if !sending
    return SetTimer(KiemTraGui, 0)
  try {
    if !http.WaitForResponse(0) {
      if (A_TickCount - sending.t > 30000) {
        Log("  !! het gio cho phan hoi (30s) - may chu khong tra loi")
        sending := 0, SetTimer(KiemTraGui, 0)
      }
      return
    }
    SetTimer KiemTraGui, 0
    r := http.ResponseText
    Log("  <- phan hoi: " SubStr(r, 1, 60))
    if InStr(r, '"ok":true') {
      DOITEN := 0
      if sending.n
        queue.RemoveAt(1, Min(sending.n, queue.Length))
      OPT_GIATRI := !InStr(r, '"giaTriO":false')
      OPT_KHAC := !InStr(r, '"phanMemKhac":false')
      OPT_PHIM := InStr(r, '"ghiPhim":true') > 0
      OPT_CHITIET := InStr(r, '"chiTiet":true') > 0
      OPT_TOANBO := InStr(r, '"toanBo":true') > 0
      if RegExMatch(r, '"vitri":"((?:[^"\\]|\\.)*)"', &m) && m[1] != "" {
        v := UnJ(m[1])
        if (v != VITRI) {
          VITRI := v
          IniWrite VITRI, INI, "may", "vitri"
          CapNhatTip()
        }
      }
    }
  } catch {
    SetTimer KiemTraGui, 0      ; gặp lỗi khi đọc phản hồi -> dừng chờ, cho gửi lại
  }
  sending := 0
}

J(s) {
  o := ""
  loop parse String(s) {
    c := Ord(A_LoopField)
    if (c = 34 || c = 92)
      o .= "\" A_LoopField
    else if (c < 32 || c > 126)
      o .= Format("\u{:04x}", c)
    else
      o .= A_LoopField
  }
  return o
}
UnJ(s) => RegExReplace(s, "\\(.)", "$1")
Join(a, sep) {
  o := ""
  for i, v in a
    o .= (i > 1 ? sep : "") v
  return o
}
