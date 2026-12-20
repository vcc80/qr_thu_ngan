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
PHIENBAN := "v30 - 21/12 (thêm Excel/Word theo máy)"
; PHIENBAN cũ: "v29.1 - 21/12 (nguồn theo thiết bị + ngữ cảnh click)"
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

OPT_GIATRI := true, OPT_KHAC := true, OPT_PHIM := false, OPT_CHITIET := false, OPT_TOANBO := false, OPT_OFFICE := false   ; OPT_OFFICE: admin bật riêng cho từng máy
NGUNG := Map()      ; màn hình đã đủ dữ liệu: chỉ ghi nhẹ (chuỗi thao tác) để bắt bước mới

; Màn hình hiện tại có nằm trong danh sách tạm ngưng ghi chi tiết?
DangNgung(scr) {
  global NGUNG
  if (scr = "")
    return false
  for k in NGUNG
    if InStr(scr, k)
      return true
  return false
}
winSeen := Map()
goBuffer := "", goOcuaBuffer := 0
paused := false
queue := []            ; các phiên đã kết thúc, chờ gửi
cur := 0               ; phiên hiện tại
today := FormatTime(, "yyyy-MM-dd"), phienHomNay := 0, buocHomNay := 0
lastAction := "", lastDlg := 0, focusH := 0, focusVal := "", focusLbl := ""
cache := {main: 0, items: [], t: 0}
; --- v28: tách NGUỒN dữ liệu của từng ô ---
DEM := Map()           ; hwnd ô -> {nguoi, tatca, quet, dan, ds, chuot}: thao tác trong ô đó
goT0 := 0, goT1 := 0, goN := 0, goH := 0   ; đo tốc độ gõ để nhận ra máy quét mã
oTruoc := Map(), oTruocMain := 0           ; giá trị các ô ở lần đọc trước
tuDien := Map(), tuDienT := 0              ; ô Trinasoft vừa tự điền (không ai thao tác), chờ ghi
LC_H := 0, LC_T := 0, LC_X := 0, LC_Y := 0  ; click trước (nhận double-click)
VUAROI := Map()                            ; ô người vừa thao tác (không tính là tự điền trong 3 giây)
; ================= v29: NGUỒN TÍN HIỆU THEO THIẾT BỊ (Raw Input) =================
; Windows gắn mỗi phím / click với THIẾT BỊ phát ra nó. Phím do phần mềm gửi (Trinasoft, script,
; điều khiển từ xa) không có thiết bị (hDevice = 0).
RI_K := [], RI_M := []                     ; phím xuống / nút chuột thả gần đây {vk|nut, dev, t}
RI_TEN := Map()                            ; hDevice -> tên rút gọn (VID_xxxx&PID_yyyy)
MAYQUET_TEN := Map()                       ; tên thiết bị đã học là MÁY QUÉT (lưu trong may_quet.txt)
DocMayQuet() {                             ; đọc danh sách máy quét đã học
  global MAYQUET_TEN
  try {
    for dong in StrSplit(FileRead(A_ScriptDir "\may_quet.txt", "UTF-8"), "`n", "`r")
      if (Trim(dong) != "")
        MAYQUET_TEN[Trim(dong)] := 1
  }
}
DocMayQuet()
RI_Gui := Gui("+ToolWindow -Caption")
DangKyRaw() {
  global RI_Gui
  sz := 8 + A_PtrSize                      ; RAWINPUTDEVICE
  rid := Buffer(2 * sz, 0)
  NumPut("UShort", 1, "UShort", 6, "UInt", 0x100, "Ptr", RI_Gui.Hwnd, rid, 0)    ; bàn phím, RIDEV_INPUTSINK
  NumPut("UShort", 1, "UShort", 2, "UInt", 0x100, "Ptr", RI_Gui.Hwnd, rid, sz)   ; chuột
  return DllCall("RegisterRawInputDevices", "Ptr", rid, "UInt", 2, "UInt", sz)
}
RAW_OK := false
try RAW_OK := DangKyRaw()
OnMessage(0x00FF, NhanRaw)
NhanRaw(wParam, lParam, *) {
  global RI_K, RI_M
  hs := 8 + 2 * A_PtrSize                  ; RAWINPUTHEADER
  sz := 0
  DllCall("GetRawInputData", "Ptr", lParam, "UInt", 0x10000003, "Ptr", 0, "UInt*", &sz, "UInt", hs)
  if (sz = 0 || sz > 512)
    return
  buf := Buffer(sz, 0)
  if (DllCall("GetRawInputData", "Ptr", lParam, "UInt", 0x10000003, "Ptr", buf, "UInt*", &sz, "UInt", hs) <= 0)
    return
  typ := NumGet(buf, 0, "UInt"), dev := NumGet(buf, 8, "Ptr"), t := A_TickCount
  if (typ = 1) {                           ; bàn phím
    fl := NumGet(buf, hs + 2, "UShort"), vk := NumGet(buf, hs + 6, "UShort")
    if !(fl & 1) {                         ; chỉ lấy phím XUỐNG
      RI_K.Push({vk: vk, dev: dev, t: t})
      if (RI_K.Length > 80)
        RI_K.RemoveAt(1)
    }
  } else if (typ = 0) {                    ; chuột
    bf := NumGet(buf, hs + 4, "UShort")
    if (bf & 0x000A) {                     ; thả nút trái (0x2) / phải (0x8)
      RI_M.Push({nut: (bf & 0x2) ? "L" : "R", dev: dev, t: t})
      if (RI_M.Length > 20)
        RI_M.RemoveAt(1)
    }
  }
}
TenThietBi(dev) {
  global RI_TEN
  if !dev
    return "phần mềm"
  if RI_TEN.Has(dev)
    return RI_TEN[dev]
  n := 0, s := ""
  try {
    DllCall("GetRawInputDeviceInfoW", "Ptr", dev, "UInt", 0x20000007, "Ptr", 0, "UInt*", &n)
    if n {
      b := Buffer(n * 2 + 2, 0)
      DllCall("GetRawInputDeviceInfoW", "Ptr", dev, "UInt", 0x20000007, "Ptr", b, "UInt*", &n)
      s := StrGet(b, "UTF-16")
    }
  }
  ten := RegExMatch(s, "i)VID_([0-9A-F]{4}).{0,3}PID_([0-9A-F]{4})", &m) ? "VID_" m[1] "&PID_" m[2] : (s = "" ? "không rõ" : SubStr(RegExReplace(s, "^.*?#"), 1, 30))
  RI_TEN[dev] := ten
  return ten
}
; Tìm phím xuống tương ứng trong Raw Input: trả hDevice, 0 = phần mềm gửi, -1 = không thấy
NguonPhim(vk, t) {
  global RI_K
  i := RI_K.Length
  while (i >= 1) {
    e := RI_K[i]
    if (e.vk = vk && Abs(e.t - t) < 300 && !e.HasOwnProp("dung")) {
      e.dung := 1
      return e.dev
    }
    i -= 1
  }
  return -1
}
NguonChuot(nut, t) {
  global RI_M
  i := RI_M.Length
  while (i >= 1) {
    e := RI_M[i]
    if (e.nut = nut && Abs(e.t - t) < 400 && !e.HasOwnProp("dung")) {
      e.dung := 1
      return e.dev
    }
    i -= 1
  }
  return -1
}
; Thiết bị chiếm đa số trong một chuỗi phím (để biết chuỗi gõ đến từ bàn phím hay máy quét)
ThietBiChuoi(t0, t1) {
  global RI_K
  dem := Map(), best := -1, bn := 0
  for e in RI_K
    if (e.t >= t0 - 80 && e.t <= t1 + 80)
      dem[e.dev] := (dem.Has(e.dev) ? dem[e.dev] : 0) + 1
  for d, n in dem
    if (n > bn)
      best := d, bn := n
  return best
}
LoaiThietBi(dev) {     ; nhãn ngắn cho log
  global MAYQUET_TEN
  if (dev = -1)
    return ""
  if (dev = 0)
    return "phần mềm"
  ten := TenThietBi(dev)
  return MAYQUET_TEN.Has(ten) ? "máy quét " ten : ten
}
HocMayQuet(dev) {      ; thiết bị vừa gõ với tốc độ máy quét -> ghi nhớ là máy quét
  global MAYQUET_TEN
  if (dev <= 0)
    return
  ten := TenThietBi(dev)
  if !MAYQUET_TEN.Has(ten) {
    MAYQUET_TEN[ten] := 1
    try FileAppend(ten "`n", A_ScriptDir "\may_quet.txt", "UTF-8")
  }
}
; ================= v29: PHẦN TỬ DƯỚI CON TRỎ (UI Automation) =================
UIA := 0
UiaTai(x, y) {
  global UIA
  kq := {loai: "", ten: "", id: "", gt: ""}
  try {
    if !UIA
      UIA := ComObject("{ff48dba4-60ef-4201-aa87-54103eef594e}", "{30cbe57d-d9d0-452a-ab13-7ac5ac4825ee}")
    el := 0
    ComCall(7, UIA, "Int64", (y << 32) | (x & 0xFFFFFFFF), "Ptr*", &el)    ; ElementFromPoint
    if !el
      return kq
    kq.ten := UiaProp(el, 30005), kq.id := UiaProp(el, 30011), kq.loai := UiaProp(el, 30004)
    if (UiaProp(el, 30019) != "1")         ; ô mật khẩu: KHÔNG đọc giá trị
      kq.gt := UiaProp(el, 30045)
    ObjRelease(el)
  }
  return kq
}
UiaProp(el, pid) {
  v := Buffer(24, 0), s := ""
  try {
    ComCall(10, el, "Int", pid, "Ptr", v)                                   ; GetCurrentPropertyValue
    vt := NumGet(v, 0, "UShort")
    if (vt = 8)
      s := StrGet(NumGet(v, 8, "Ptr"), "UTF-16")
    else if (vt = 2 || vt = 3)
      s := String(NumGet(v, 8, "Int"))
    else if (vt = 11)
      s := NumGet(v, 8, "Short") ? "1" : "0"
    DllCall("oleaut32\VariantClear", "Ptr", v)
  }
  return Trim(SubStr(s, 1, 60))
}

; ============================================================
; EXCEL / WORD (chỉ khi admin bật "Ghi Excel/Word" cho máy này)
; Lấy vị trí bằng COM của Office (file, sheet, ô, trang) chỉ vào lúc
; đổi ô / copy / dán / click - không ghi chương trình nào khác.
; ============================================================
OF_SEL := "", OF_SHEET := "", OF_FILE := "", OF_VAL := "", OF_GO := 0, OF_DAN := 0
LASTCOPY := 0
OfficeApp(w := "A") {          ; "Excel" / "Word" / "" (chỉ khi đã bật cho máy này)
  if !OPT_OFFICE
    return ""
  try {
    e := StrUpper(WinGetProcessName(w))
    return e = "EXCEL.EXE" ? "Excel" : e = "WINWORD.EXE" ? "Word" : ""
  }
  return ""
}
ExcelViTri(layGT := false) {
  try {
    xl := ComObjActive("Excel.Application")
    r := {file: xl.ActiveWorkbook.Name, sheet: xl.ActiveSheet.Name, addr: "", rows: 0, cols: 0, val: ""}
    try {
      s := xl.Selection
      r.addr := s.Address(0, 0), r.rows := s.Rows.Count, r.cols := s.Columns.Count
      if (layGT && r.rows = 1 && r.cols = 1)
        r.val := String(s.Formula)
    }
    return r
  }
  return 0
}
ExcelGiaTri(sheet, addr) {
  try return String(ComObjActive("Excel.Application").ActiveWorkbook.Sheets[sheet].Range[addr].Formula)
  return "?"
}
WordViTri() {
  try {
    wd := ComObjActive("Word.Application"), s := wd.Selection
    r := {file: wd.ActiveDocument.Name, trang: "", dong: "", kytu: 0}
    try r.trang := s.Information(3), r.dong := s.Information(10), r.kytu := s.End - s.Start
    return r
  }
  return 0
}
MoTaViTri(app) {               ; mô tả chỗ đang chọn, dùng cho copy / dán
  if (app = "Excel") {
    if (x := ExcelViTri())
      return "Excel " x.file " › " x.sheet "!" x.addr (x.rows * x.cols > 1 ? " (" x.rows "×" x.cols ")" : "")
  } else if (app = "Word") {
    if (x := WordViTri())
      return "Word " x.file " trang " x.trang " dòng " x.dong (x.kytu ? " (" x.kytu " ký tự)" : "")
  } else if (app = "Trinasoft") {
    h := OHienTai()
    return "Trinasoft [" (h ? NhanCua(h) : "?") "]"
  }
  return ""
}
; Poll gọi mỗi giây khi Excel đang mở: đổi ô -> ghi ô cũ có bị sửa không, rồi ô mới
TheoDoiExcel() {
  global OF_SEL, OF_SHEET, OF_FILE, OF_VAL, OF_GO, OF_DAN
  x := ExcelViTri(true)
  if (!x || x.addr = "")
    return
  if (x.addr = OF_SEL && x.sheet = OF_SHEET && x.file = OF_FILE)
    return
  if (OF_SEL != "" && OF_FILE = x.file && !InStr(OF_SEL, ":")) {
    moi := ExcelGiaTri(OF_SHEET, OF_SEL)
    if (moi != "?" && moi != OF_VAL) {
      src := OF_DAN ? "dán" : OF_GO ? "gõ tay" : "khác"
      ThemBuoc("Sửa ô [" OF_SHEET "!" OF_SEL "] (" src ")", false, OPT_GIATRI ? (OF_VAL != "" ? OF_VAL " -> " moi : moi) : "")
    }
  }
  ThemBuoc("Ô [" x.sheet "!" x.addr "]", false, x.rows * x.cols > 1 ? x.rows "×" x.cols : "")
  OF_SEL := x.addr, OF_SHEET := x.sheet, OF_FILE := x.file, OF_VAL := x.val, OF_GO := 0, OF_DAN := 0
}
; Copy (Ctrl+C, chuột phải, menu...): ghi nguồn + nội dung (nếu bật ghi giá trị)
OnClipboardChange(ClipDoi)
ClipDoi(loai) {
  global LASTCOPY
  if (paused || loai != 1)
    return
  try {
    w := WinExist("A"), e := WinGetProcessName(w)
  } catch
    return
  app := (e = "Trinasoft.exe") ? "Trinasoft" : OfficeApp(w)
  if (app = "") {
    LASTCOPY := {src: "chương trình khác", t: A_TickCount, txt: ""}   ; không ghi nội dung chương trình khác
    return
  }
  ; chỉ ghi copy trong Trinasoft khi máy có bật Excel/Word (để biết dữ liệu đi đâu)
  if (app = "Trinasoft" && !OPT_OFFICE)
    return
  txt := ""
  try txt := A_Clipboard
  mt := MoTaViTri(app)
  LASTCOPY := {src: mt, t: A_TickCount, txt: txt}
  ThemBuoc("Copy [" mt "]", false, OPT_GIATRI ? RutGon(txt) : StrLen(txt) " ký tự")
}
RutGon(s) {
  s := RegExReplace(s, "\R", " ⏎ "), s := StrReplace(s, "`t", " ⇥ ")
  return StrLen(s) > 200 ? SubStr(s, 1, 200) "…" : s
}
NguonCopy() {                  ; mô tả lần copy gần nhất (trong 30 phút)
  if (!LASTCOPY || A_TickCount - LASTCOPY.t > 1800000)
    return ""
  return " ← " LASTCOPY.src
}
GhiClickOffice(info) {
  try {
    dev := NguonChuot(info.nut, info.t), u := info.uia
    pm := (dev = 0) ? "(phần mềm) " : ""
    ten := u.ten != "" ? u.ten : (u.loai != "" ? u.loai : "vùng trống")
    ct := "điểm " info.x "," info.y (LoaiThietBi(dev) != "" ? " · " LoaiThietBi(dev) : "") (u.loai != "" ? " · " u.loai : "")
    ThemBuoc(pm (info.nut = "R" ? "Click phải " : info.dbl ? "Double-click " : "Click ") info.app " [" SubStr(ten, 1, 60) "]", false, ct)
  }
}

KiemO() {              ; con trỏ đã sang ô khác? -> ghi ô vừa rời ngay lập tức
  global focusH
  if paused
    return
  w := 0, h := 0
  try {
    w := WinExist("A")
    if !w || WinGetProcessName(w) != "Trinasoft.exe"
      return
    h := ControlGetFocus(w)
  }
  if (h != focusH)
    TheoDoiO(w)
}
DemO(h) {
  global DEM
  if !h
    return {nguoi: 0, tatca: 0, quet: 0, dan: 0, ds: 0, chuot: 0}
  if !DEM.Has(h)
    DEM[h] := {nguoi: 0, tatca: 0, quet: 0, dan: 0, ds: 0, chuot: 0}
  return DEM[h]
}
OHienTai() {           ; ô đang có con trỏ trong cửa sổ Trinasoft (0 nếu không phải)
  h := 0
  try {
    if !WinActive("ahk_exe Trinasoft.exe")
      return 0
    h := ControlGetFocus("A")
  }
  return h
}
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

try ProcessSetPriority "BelowNormal"     ; nhường máy cho Trinasoft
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
ihook := InputHook("VI")          ; V = chỉ nghe; I = BỎ QUA phím do script AutoHotkey gửi -> chỉ còn người + máy quét
ihook.OnChar := PhimChar
ihook.Start()
ihAll := InputHook("V")           ; nghe TẤT CẢ, kể cả script -> chênh lệch = phím do script gửi
ihAll.OnChar := PhimAll
ihAll.Start()
PhimAll(ih, c) {
  if paused
    return
  h := OHienTai()
  if h
    DemO(h).tatca += 1
}
PhimChar(ih, c) {
  global goBuffer, goOcuaBuffer, focusH, goT0, goT1, goN, goH
  if paused
    return
  if (Ord(c) < 32 && Ord(c) != 8)   ; Enter/Tab/… không phải chữ gõ (Enter đã ghi riêng thành "Phím Enter")
    return
  KiemO()
  h := OHienTai()
  if !h {
    if (OfficeApp() != "")
      PhimOffice(c)
    return
  }
  try {
    if (InStr(WinGetClass(h), "EDIT") && (ControlGetStyle(h) & 0x20))   ; ô mật khẩu: không đếm, không ghi
      return
  }
  DemO(h).nguoi += 1
  t := A_TickCount
  if (goN = 0 || h != goH || t - goT1 > 300)    ; chuỗi phím mới
    goT0 := t, goN := 0, goH := h
  goN += 1, goT1 := t
  if (!OPT_PHIM || (cur && DangNgung(cur.scr)) || Ord(c) = 8)
    return
  goBuffer .= c, goOcuaBuffer := h
}
; Máy quét mã gõ >= 5 ký tự, trung bình < 35 ms/ký tự; người gõ chậm hơn nhiều
LaQuetMa() {
  global goN, goT0, goT1
  return goN >= 5 && (goT1 - goT0) / (goN - 1) < 35
}
FlushPhim() {
  global goBuffer, goN, goH, goT0, goT1, MAYQUET_TEN
  if (goN = 0 && goBuffer = "")
    return
  dev := ThietBiChuoi(goT0, goT1)
  quet := LaQuetMa()
  if (quet && dev > 0)
    HocMayQuet(dev)                                  ; tốc độ máy quét -> nhớ thiết bị này là máy quét
  else if (dev > 0 && MAYQUET_TEN.Has(TenThietBi(dev)))
    quet := true                                     ; thiết bị đã biết là máy quét
  if quet {
    d := DemO(goH), d.quet += 1, d.nguoi := 0      ; ký tự của máy quét không tính là người gõ
  }
  tb := LoaiThietBi(dev)
  if (goBuffer != "")
    ThemBuoc((dev = 0 ? "Gõ (phần mềm)" : quet ? "Quét mã" : "Gõ"), false, goBuffer (tb != "" ? " · " tb : ""))
  else if quet
    ThemBuoc("Quét mã", false, tb)
  goBuffer := "", goN := 0
}
; Gõ trong Excel/Word: gộp thành 1 bước "Gõ" (người / máy quét / phần mềm theo thiết bị)
OFB := "", OFN := 0, OFT0 := 0, OFT1 := 0
PhimOffice(c) {
  global OFB, OFN, OFT0, OFT1, OF_GO
  t := A_TickCount
  if (OFN && t - OFT1 > 3000)
    FlushPhimOffice()
  if !OFN
    OFT0 := t
  OFN += 1, OFT1 := t, OF_GO := 1
  if (Ord(c) != 8)
    OFB .= c
}
FlushPhimOffice() {
  global OFB, OFN, OFT0, OFT1
  if !OFN
    return
  dev := ThietBiChuoi(OFT0, OFT1)
  quet := (OFN >= 5 && (OFT1 - OFT0) / (OFN - 1) < 35) || (dev > 0 && MAYQUET_TEN.Has(TenThietBi(dev)))
  ThemBuoc(dev = 0 ? "Gõ (phần mềm)" : quet ? "Quét mã" : "Gõ", false, (OPT_GIATRI ? RutGon(OFB) : OFN " ký tự") (LoaiThietBi(dev) != "" ? " · " LoaiThietBi(dev) : ""))
  OFB := "", OFN := 0
}
FlushTuDien() {        ; ghi gộp các ô Trinasoft tự điền (chỉ ghi TÊN ô, không ghi giá trị)
  global tuDien
  if !tuDien.Count
    return
  global OPT_GIATRI
  ds := []
  for h in tuDien {
    v := ""
    if OPT_GIATRI {
      try v := SubStr(Trim(ControlGetText(h)), 1, 30)
      try {
        if (InStr(WinGetClass(h), "EDIT") && (ControlGetStyle(h) & 0x20))
          v := ""
      }
    }
    try ds.Push(NhanCua(h) (v != "" ? ": " v : ""))
  }
  tuDien := Map()
  ThemBuoc("Trinasoft tự điền " ds.Length " ô", false, Join(ds, ", "))
}
; So giá trị các ô với lần đọc trước: ô ĐỔI mà con trỏ không ở đó = chương trình tự điền
SoSanhO(main) {
  global cache, oTruoc, oTruocMain, focusH, tuDien, tuDienT, VUAROI, DEM
  dauTien := (oTruocMain != main)
  moi := Map()
  for it in cache.items {
    if !(InStr(it.cls, "EDIT") || InStr(it.cls, "COMBOBOX"))
      continue
    moi[it.h] := it.txt
    nguoiCham := (VUAROI.Has(it.h) && A_TickCount - VUAROI[it.h] < 3000) || DEM.Has(it.h)
    if (!dauTien && !nguoiCham && oTruoc.Has(it.h) && oTruoc[it.h] != it.txt && it.h != focusH && it.txt != "")
      tuDien[it.h] := 1, tuDienT := A_TickCount
  }
  oTruoc := moi, oTruocMain := main
  if (tuDien.Count && A_TickCount - tuDienT >= 1500)
    FlushTuDien()
}
~^v:: NguonDan()
NguonDan() {
  global OF_DAN
  if paused
    return
  if WinActive("ahk_exe Trinasoft.exe") {
    h := OHienTai()
    DemO(h).dan += 1
    FlushPhim(), ThemBuoc("Dán (Ctrl+V)" (h ? " [" NhanCua(h) "]" : "") NguonCopy(), false, (OPT_GIATRI && LASTCOPY) ? RutGon(LASTCOPY.txt) : "")
  } else if ((oa := OfficeApp()) != "") {
    FlushPhimOffice(), OF_DAN := 1
    ThemBuoc("Dán (Ctrl+V) vào [" MoTaViTri(oa) "]" NguonCopy())
  }
}

~LButton Up:: ChupClick("L")
; Chụp NGAY lúc thả chuột (trước khi màn hình đổi): vị trí, ô/nút, phần tử UI Automation
ChupClick(nut) {
  global LC_H, LC_T, LC_X, LC_Y
  if paused
    return
  try {
    CoordMode "Mouse", "Screen"
    MouseGetPos &x, &y, &win, &ctl, 2
    if !win
      return
    if ((oa := OfficeApp(win)) != "") {
      FlushPhimOffice()
      t := A_TickCount, dct := DllCall("GetDoubleClickTime", "UInt")
      dbl := (nut = "L" && t - LC_T <= dct && Abs(x - LC_X) <= 4 && Abs(y - LC_Y) <= 4)
      if (nut = "L")
        LC_H := 0, LC_T := dbl ? 0 : t, LC_X := x, LC_Y := y
      SetTimer(GhiClickOffice.Bind({nut: nut, x: x, y: y, t: t, dbl: dbl, app: oa, uia: UiaTai(x, y)}), -60)
      return
    }
    if WinGetProcessName(win) != "Trinasoft.exe"
      return
    t := A_TickCount
    if (nut = "L") {
      KiemO()
      DemO(OHienTai()).chuot += 1
    }
    dct := DllCall("GetDoubleClickTime", "UInt")
    dbl := (nut = "L" && ctl = LC_H && t - LC_T <= dct && Abs(x - LC_X) <= 4 && Abs(y - LC_Y) <= 4)
    if (nut = "L")
      LC_H := ctl, LC_T := dbl ? 0 : t, LC_X := x, LC_Y := y
    rx := "", ry := ""
    if ctl {
      try {
        WinGetPos &cx, &cy, , , "ahk_id " ctl
        rx := x - cx, ry := y - cy
      }
    }
    info := {nut: nut, x: x, y: y, rx: rx, ry: ry, win: win, ctl: ctl, t: t, dbl: dbl, uia: UiaTai(x, y)}
    SetTimer(GhiClick.Bind(info), -60)
  }
}
GhiClick(info) {
  global OPT_GIATRI
  try {
    win := info.win, ctl := info.ctl, u := info.uia
    dev := NguonChuot(info.nut, info.t)
    pm := (dev = 0) ? "(phần mềm) " : ""            ; click do phần mềm / điều khiển từ xa gửi
    dbl := info.dbl ? "Double-click " : ""
    ; thông tin chi tiết cho phân tích & tự động hoá: điểm click, vị trí trong ô, thiết bị, phần tử UIA
    ct := "điểm " info.x "," info.y (info.rx != "" ? " · trong ô " info.rx "," info.ry : "") (LoaiThietBi(dev) != "" ? " · " LoaiThietBi(dev) : "")
    if (u.loai != "" || u.ten != "" || u.id != "")
      ct .= " · phần tử: " u.loai (u.ten != "" ? " '" u.ten "'" : "") (u.id != "" ? " id=" u.id : "") ((OPT_GIATRI && u.gt != "") ? " = " u.gt : "")
    idU := u.id != "" ? " {id=" u.id "}" : ""
    if (info.nut = "R") {
      c := ctl ? WinGetClass(ctl) : ""
      ThemBuoc(pm "Click phải [" (InStr(c, "EDIT") || InStr(c, "COMBOBOX") ? NhanCua(ctl) : (u.ten != "" ? u.ten : RegExReplace(c, "WindowsForms10\.|\.app.*"))) "]" idU, false, ct)
      return
    }
    if (WinGetClass(win) = "#32768") {               ; menu bật lên
      ThemBuoc(pm "Chọn menu" (u.ten != "" ? " [" u.ten "]" : ""), false, ct)
      return
    }
    if !ctl {
      ThemBuoc(pm dbl "Click [" (u.ten != "" ? u.ten : "vùng trống") "]" idU, false, ct)
      return
    }
    c := WinGetClass(ctl), t := Trim(StrReplace(ControlGetText(ctl), "&"))
    id := DinhDanh(ctl, win) idU
    if InStr(c, "BUTTON") || c = "Button" {
      st := 0
      try st := ControlGetStyle(ctl) & 0xF
      if (st = 2 || st = 3 || st = 5 || st = 6) {          ; ô tick (checkbox)
        ck := 0
        try ck := ControlGetChecked(ctl)
        ThemBuoc(pm (ck ? "Tick [" : "Bỏ tick [") t "]" id, false, ct)
      } else if (st = 4 || st = 9)                         ; nút chọn một (radio)
        ThemBuoc(pm "Chọn [" t "]" id, false, ct)
      else
        ThemBuoc(pm dbl "Nút " t id, LaHopThoai(win, WinGetClass(win), WinGetTitle(win)), ct)
    }
    else if (t = "toolStrip1" || InStr(c, "Window.8") && t = "") {
      ; thanh công cụ -> tên nút; bảng -> "Bấm bảng [cột]" (dòng & giá trị nằm ở phần chi tiết)
      if (u.ten != "" && RegExMatch(u.ten, "^(.*?)\s+(Row|Dòng)\s+\d+", &mr))
        ThemBuoc(pm dbl "Bấm bảng [" Trim(mr[1]) "]" id, false, ct)
      else if (u.ten != "")
        ThemBuoc(pm dbl "Bấm [" u.ten "]" id, false, ct)
      else
        ThemBuoc(pm dbl "Bấm thanh công cụ/bảng" id, false, ct)
    }
    else if InStr(c, "COMBOBOX")
      DemO(ctl).ds += 1, ThemBuoc(pm "Mở danh sách [" NhanCua(ctl) "]" id, false, ct)
    else if InStr(c, "EDIT")
      ThemBuoc(pm dbl "Click ô [" NhanCua(ctl) "]" id, false, ct)
    else if InStr(c, "SysTabControl32")
      ThemBuoc(pm "Chọn tab" (u.ten != "" ? " [" u.ten "]" : "") id, false, ct)
    else if InStr(c, "SysDateTimePick32")
      ThemBuoc(pm "Chọn ngày [" NhanCua(ctl) "]" id, false, ct)
    else
      ThemBuoc(pm dbl "Click [" (u.ten != "" ? u.ten : RegExReplace(c, "WindowsForms10\.|\.app.*") (t != "" ? " " SubStr(t, 1, 30) : "")) "]" id, false, ct)
  }
}
~RButton Up:: ChupClick("R")
; Mọi phím điều hướng / chức năng / tổ hợp đều là 1 bước của quy trình
DangKyPhim() {
  for k in ["Enter", "NumpadEnter", "Esc", "Tab", "Delete", "Insert", "Up", "Down", "Left", "Right", "PgUp", "PgDn", "Home", "End"]
    Hotkey("~" k, GhiPhimHK.Bind(k = "NumpadEnter" ? "Enter" : k, k))
  Hotkey("~+Tab", GhiPhimHK.Bind("Shift+Tab", "Tab"))
  Loop 12 {
    f := "F" A_Index
    Hotkey("~" f, GhiPhimHK.Bind(f, f))
    Hotkey("~+" f, GhiPhimHK.Bind("Shift+" f, f))
    Hotkey("~^" f, GhiPhimHK.Bind("Ctrl+" f, f))
    Hotkey("~!" f, GhiPhimHK.Bind("Alt+" f, f))
  }
  for k in StrSplit("abcdefghijklmnopqrstuwxyz0123456789")    ; bỏ v: Ctrl+V đã ghi riêng là "Dán"
    Hotkey("~^" k, GhiPhimHK.Bind("Ctrl+" StrUpper(k), k))
  for k in StrSplit("abcdefghijklmnopqrstuvwxyz0123456789")
    Hotkey("~!" k, GhiPhimHK.Bind("Alt+" StrUpper(k), k))
  Hotkey("~^Enter", GhiPhimHK.Bind("Ctrl+Enter", "Enter"))
}
DangKyPhim()
; Phím do NGƯỜI nhấn thật (GetKeyState "P") hay do Trinasoft tự gửi (vd Enter -> Tab)
GhiPhimHK(ten, phim, *) {
  if paused
    return
  if !WinActive("ahk_exe Trinasoft.exe") {
    if (OfficeApp() = "")
      return
    FlushPhimOffice()
  }
  vatLy := true
  try vatLy := GetKeyState(phim, "P")
  KiemO(), FlushPhim()                    ; chốt ô và chuỗi gõ TRƯỚC khi phím có tác dụng
  vk := GetKeyVK(phim), t := A_TickCount, h := OHienTai()
  SetTimer(GhiPhimMuon.Bind(ten, vk, t, vatLy, h), -40)
}
GhiPhimMuon(ten, vk, t, vatLy, h) {
  dev := NguonPhim(vk, t)
  phanMem := (dev = 0) || (dev = -1 && !vatLy)
  if phanMem {                             ; Trinasoft / script / điều khiển từ xa gửi phím
    ThemBuoc("Phím " ten " (phần mềm)")
    return
  }
  if (ten = "F4")
    DemO(h).ds += 1
  ThemBuoc("Phím " ten, false, LoaiThietBi(dev))
}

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
  global cur, lastDlg, today, phienHomNay, buocHomNay, OF_SEL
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
    SoSanhO(hwnd)
  } else if ((oa := OfficeApp(hwnd)) != "") {
    app := oa, scr := ""
    if (oa = "Excel") {
      if (x := ExcelViTri())
        scr := x.file " › " x.sheet
    } else if (x := WordViTri())
      scr := x.file
    if (scr = "")
      scr := SubStr(title, 1, 80)
  } else if OPT_KHAC {
    app := RegExReplace(exe, "i)\.exe$"), scr := SubStr(title, 1, 80)
    if (app = "chrome" || app = "msedge" || app = "firefox")
      scr := RegExReplace(scr, " [-–] (Google Chrome|Microsoft Edge|Mozilla Firefox)$")
  } else {
    app := "Khác", scr := ""
  }
  k := app "|" scr
  if (!cur || cur.key != k) {
    FlushPhimOffice()
    KetThucPhien("đổi màn hình")
    cur := {key: k, app: app, scr: scr, t0: A_Now, tick: A_TickCount, steps: [], vals: [], msgs: []}
    if (app = "Excel")
      OF_SEL := ""
    if (OPT_TOANBO && app = "Trinasoft" && !DangNgung(scr))
      GhiToanBoMan(hwnd)
  }
  if (app = "Excel")
    TheoDoiExcel()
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
  global focusH, focusVal, focusLbl, DEM, VUAROI, LASTCOPY
  h := 0
  try h := ControlGetFocus(main)
  if (h = focusH)
    return
  FlushPhim()
  if focusH {
    v := ""
    try v := ControlGetText(focusH)
    d := DEM.Has(focusH) ? DEM.Delete(focusH) : DemO(0)
    if (d.nguoi || d.quet || d.dan || d.ds || d.chuot || d.tatca)
      VUAROI[focusH] := A_TickCount
    if (v != focusVal || (d.nguoi > 0 && v != "") || d.quet > 0) {
      ghi := OPT_GIATRI ? (focusVal != "" ? focusVal " -> " v : v) : ""   ; giá trị TRƯỚC -> SAU khi sửa
      ; nguồn: máy quét > người gõ > dán > chọn bằng danh sách/chuột > script > Trinasoft tự điền
      src := d.quet ? "quét mã" : d.nguoi ? "gõ tay" : d.dan ? "dán" : (d.ds || d.chuot) ? "chọn" : (d.tatca > 0) ? "script" : ""
      if (src != "quét mã" && src != "gõ tay" && LASTCOPY && LASTCOPY.txt != "" && Trim(v) != "" && Trim(LASTCOPY.txt) = Trim(v))
        src := "dán" NguonCopy()          ; dán bằng chuột phải / menu: giá trị trùng nội dung vừa copy
      id := OPT_CHITIET ? DinhDanh(focusH, main) : ""
      if (src = "")
        ThemBuoc("Tự điền [" focusLbl "]" id, false, ghi)
      else
        ThemBuoc("Nhập [" focusLbl "] (" src ")" id, false, ghi)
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
    if InStr(it.cls, "STATIC") && it.w < 300 && it.x < x && Abs(it.y + it.hh / 2 - cy) < 14 && it.x > bx && Trim(it.txt) != ""
      best := it.txt, bx := it.x
  if (best = "") {                   ; không có nhãn bên trái: lấy nhãn ngay PHÍA TRÊN ô
    by := 99999
    for it in cache.items
      if InStr(it.cls, "STATIC") && it.w < 300 && Trim(it.txt) != "" && it.y + it.hh <= y + 2 && y - (it.y + it.hh) < 30 && it.x < x + w && it.x + it.w > x && y - it.y < by
        best := it.txt, by := y - it.y
  }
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
  if (!OPT_CHITIET || (cur && DangNgung(cur.scr)))
    return ""
  out := ""
  try {
    cn := ControlGetClassNN(ctl, win)
    ControlGetPos &x, &y, &w, &hh, ctl, win
    out := " {" cn " @" x "," y " " w "x" hh "}"
  }
  return out
}


ThemBuoc(s, laThongBao := false, giaTri := "") {
  global cur, lastAction, buocHomNay
  if !cur
    return
  t := Round((A_TickCount - cur.tick) / 1000)
  cur.steps.Push(s), buocHomNay++
  cur.vals.Push(t "s " s (giaTri != "" ? " = " SubStr(giaTri, 1, InStr(s, "Trinasoft tự điền") ? 400 : 60) : ""))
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
  global cur, queue, phienHomNay, DEM, VUAROI
  if !cur
    return
  FlushTuDien()
  DEM := Map(), VUAROI := Map()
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
      sobuoc: cur.steps.Length, chuoi: chuoi, thongbao: Join(cur.msgs, " | "), chitiet: ((OPT_GIATRI || OPT_TOANBO) && !DangNgung(cur.scr)) ? Join(cur.vals, " | ") : ""})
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
  global sending, OPT_GIATRI, OPT_KHAC, OPT_PHIM, OPT_CHITIET, OPT_TOANBO, OPT_OFFICE, VITRI, DOITEN, NGUNG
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
      OPT_OFFICE := InStr(r, '"office":true') > 0
      if RegExMatch(r, '"ngung":\[(.*?)\]', &mn) {
        NGUNG := Map(), p := 1
        while (p := RegExMatch(mn[1], '"((?:[^"\\]|\\.)*)"', &mi, p)) {
          NGUNG[UnJ(mi[1])] := 1, p += StrLen(mi[0])
        }
      }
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
