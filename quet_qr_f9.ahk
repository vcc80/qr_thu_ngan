#Requires AutoHotkey v2.0
#SingleInstance Force
; ============================================================
;  PHÍM TẮT QR CHUYỂN KHOẢN CHO TRINASOFT
;  Đang ở màn hình thu tiền (BHYT hoặc Dịch vụ) -> bấm F9
;  -> đọc Mã BN, Họ tên, BN trả -> gửi sang trang QR thu ngân.
;  File này được tải từ trang thu ngân, đã gắn sẵn mã quầy.
; ============================================================
TOPIC := "{{TOPIC}}"
RELAY := "https://ntfy.sh/"
HOTKEY_KEY := "F9"

A_IconTip := "QR chuyển khoản – bấm " HOTKEY_KEY " trong Trinasoft"
TrayTip "Đang chạy. Trong Trinasoft bấm " HOTKEY_KEY " để tạo QR.", "QR chuyển khoản"
Hotkey HOTKEY_KEY, GuiQR

GuiQR(*) {
  if !WinActive("ahk_exe Trinasoft.exe") {
    Send "{" HOTKEY_KEY "}"          ; ngoài Trinasoft thì giữ nguyên phím
    return
  }
  try data := DocTrinasoft()
  catch as e {
    MsgBox "Không đọc được màn hình Trinasoft:`n" e.Message, "QR chuyển khoản", "Icon!"
    return
  }
  if (data.mabn = "") {
    MsgBox "Không tìm thấy Mã BN. Hãy mở màn hình thu tiền có bệnh nhân rồi bấm " HOTKEY_KEY ".", "QR chuyển khoản", "Icon!"
    return
  }
  if (data.tien <= 0) {
    MsgBox "BN trả = 0 – không cần tạo QR.", "QR chuyển khoản", "Iconi"
    return
  }
  json := '{"mabn":"' JsonEsc(data.mabn) '","ten":"' JsonEsc(data.ten) '","amount":' data.tien ',"nguon":"' JsonEsc(data.loai) '"}'
  try {
    req := ComObject("WinHttp.WinHttpRequest.5.1")
    req.Open("POST", RELAY TOPIC "-in", false)
    req.SetRequestHeader("Content-Type", "text/plain; charset=utf-8")
    req.Send(json)
    if (req.Status >= 300)
      throw Error("HTTP " req.Status)
  } catch as e {
    MsgBox "Không gửi được sang trang QR (kiểm tra Internet):`n" e.Message, "QR chuyển khoản", "Icon!"
    return
  }
  ToolTip "Đã gửi QR: " data.mabn " – " data.ten " – " FormatTien(data.tien) " đ"
  SetTimer () => ToolTip(), -3000
}

DocTrinasoft() {
  main := WinExist("A")
  ctls := WinGetControlsHwnd(main)
  ; 1) Tìm cửa sổ thu tiền đang ở trên cùng (MDI child)
  child := 0
  for h in ctls {
    t := ""
    try t := ControlGetText(h)
    if (t = "Trinasoft" && InStr(WinGetClass(h), "Window.8")) {
      mdi := DllCall("GetParent", "Ptr", h, "Ptr")
      child := DllCall("GetWindow", "Ptr", mdi, "UInt", 5, "Ptr")   ; GW_CHILD = cửa sổ trên cùng
      break
    }
  }
  inChild(h) => !child || DllCall("IsChild", "Ptr", child, "Ptr", h)
  ; 2) Gom các ô của cửa sổ đó
  items := []
  for h in ctls {
    if !inChild(h) || !DllCall("IsWindowVisible", "Ptr", h)
      continue
    try {
      ControlGetPos &x, &y, &w, &hh, h
      items.Push({h: h, cls: WinGetClass(h), txt: ControlGetText(h), x: x, y: y, w: w, hh: hh})
    }
  }
  r := {mabn: "", ten: "", tien: 0, loai: ""}
  for it in items
    if InStr(it.txt, "BHYT NGOẠI TRÚ")
      r.loai := "BHYT"
    else if InStr(it.txt, "THU TIỀN VIỆN PHÍ")
      r.loai := "DV"
  ; 3) Mã BN: các ô EDIT cùng hàng, bên phải nhãn "Mã BN"
  lb := TimNhan(items, "Mã BN")
  if lb {
    e := OCungHang(items, lb)
    for it in e
      r.mabn .= RegExReplace(it.txt, "\D")
  }
  ; 4) Họ tên
  lb := TimNhan(items, "Họ và tên")
  if lb {
    e := OCungHang(items, lb)
    if e.Length
      r.ten := Trim(e[1].txt)
  }
  ; 5) BN trả: ô số ngoài cùng bên phải trên thanh tổng tiền (toolStrip của chi tiết hóa đơn)
  best := 0
  for ts in items {
    if (ts.txt != "toolStrip1" || ts.y < 200)
      continue
    for it in items
      if InStr(it.cls, "EDIT") && it.hh <= 24 && it.y >= ts.y && it.y <= ts.y + ts.hh && RegExMatch(it.txt, "^[\d,.]+$")
        if !best || it.x > best.x
          best := it
  }
  if best
    r.tien := Round(Number(StrReplace(best.txt, ",")))
  return r
}

TimNhan(items, chu) {
  for it in items
    if InStr(it.cls, "STATIC") && RegExMatch(it.txt, "^\s*" chu "\s*:?\s*$")
      return it
  return 0
}

OCungHang(items, lb) {          ; các ô EDIT cùng hàng với nhãn, từ trái sang phải
  cy := lb.y + lb.hh / 2, arr := []
  for it in items
    if InStr(it.cls, "EDIT") && it.x >= lb.x + lb.w - 10 && Abs(it.y + it.hh / 2 - cy) < 12 && it.x < lb.x + lb.w + 450
      arr.Push(it)
  ; sắp xếp theo x
  loop arr.Length - 1 {
    i := A_Index
    loop arr.Length - i
      if arr[A_Index].x > arr[A_Index + 1].x {
        t := arr[A_Index], arr[A_Index] := arr[A_Index + 1], arr[A_Index + 1] := t
      }
  }
  ; chỉ lấy các ô liền nhau ngay sau nhãn (Mã BN có 2 ô: tiền tố + mã)
  out := [], lastR := lb.x + lb.w
  for it in arr {
    if (it.x - lastR > 40)
      break
    out.Push(it), lastR := it.x + it.w
  }
  return out
}

JsonEsc(s) {
  o := ""
  loop parse s {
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

FormatTien(n) => RegExReplace(n, "\G\d+?(?=(\d{3})+$)", "$0.")
