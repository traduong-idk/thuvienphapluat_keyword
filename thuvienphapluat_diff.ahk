#Requires AutoHotkey v2.0
#Requires AutoHotkey v2.0

; ══════════════════════════════════════════════════════
;  PHASE 1 — Thu thập URL công ty
;  Ctrl+Shift+U: chạy trên trang danh sách / kết quả tìm kiếm
;  URL pattern: thuvienphapluat.vn/ma-so-thue/[slug]-mst-[MST].html
; ══════════════════════════════════════════════════════
^+u::
{
    if WinExist("ahk_class Chrome_WidgetWin_1")
        WinActivate("ahk_class Chrome_WidgetWin_1")
    Sleep(800)
    Send("^+j")
    Sleep(2500)
    jsCmd := 'copy([...document.links].filter(l=>l.href.match(/thuvienphapluat\.vn\/ma-so-thue\/.+-mst-\d+\.html/)).map(l=>l.href).join(String.fromCharCode(10)))'
    A_Clipboard := jsCmd
    Sleep(400)
    Send("^a")
    Sleep(150)
    Send("^v")
    Sleep(300)
    A_Clipboard := ""
    Sleep(100)
    Send("{Enter}")
    if !ClipWait(8)
    {
        Send("{F12}")
        MsgBox("Không lấy được URL — trang chưa load xong. Thử lại.")
        return
    }
    result := A_Clipboard
    Send("{F12}")
    Sleep(500)
    if !InStr(result, "thuvienphapluat.vn")
    {
        MsgBox("Không tìm thấy company URL. Thử lại.")
        return
    }
    ; ── Lọc trùng với những URL đã lưu trước đó ───────────────────
    ; (tránh trường hợp lỡ bấm Ctrl+Shift+U 2 lần trên cùng 1 trang,
    ;  hoặc copy lại URL đã có từ trang trước do overlap phân trang)
    existing := Map()
    if FileExist("E:\company_urls.txt")
    {
        for _, l in StrSplit(Trim(FileRead("E:\company_urls.txt", "UTF-8")), "`n")
        {
            t := Trim(l)
            if t
                existing[t] := true
        }
    }

    newUrls := []
    for _, l in StrSplit(Trim(result), "`n")
    {
        t := Trim(l)
        if t && !existing.Has(t)
        {
            existing[t] := true
            newUrls.Push(t)
        }
    }

    if newUrls.Length = 0
    {
        MsgBox("[!] 0 URL mới (toàn bộ đã có sẵn trong file — có thể bạn vừa bấm lại trên trang cũ). Chuyển trang tiếp theo rồi nhấn Ctrl+Shift+U.")
        return
    }

    newBlock := ""
    for _, u in newUrls
        newBlock .= u . "`n"

    FileAppend(newBlock, "E:\company_urls.txt", "UTF-8")
    MsgBox("[OK] Lưu " newUrls.Length " URLs mới (đã bỏ qua " (StrSplit(Trim(result), "`n").Length - newUrls.Length) " trùng). Chuyển trang tiếp theo rồi nhấn Ctrl+Shift+U.")
}


; ══════════════════════════════════════════════════════
;  PHASE 2 — thuvienphapluat.vn
;  Khác với masothue version:
;    [1] MST: regex /-mst-(\d+)\.html/ từ cuối URL
;    [2] name: strip "NUMBER - " + xóa icon checkmark (✅✓✔)
;    [3] intl_name: từ row label "tên quốc tế" (không dùng b/strong)
;    [4] rep: chỉ lấy dòng đầu (họ tên), bỏ giới tính/chức vụ/quốc tịch
;    [5] Primary code: detect qua text "(ngành nghề chính)"
;        thay vì bold font-weight
;    [6] jsClick chạy TRƯỚC jsX để expand "Hiển thị thêm"
;        → sleep 1500ms để chờ nội dung load
;    [7] textContent thay innerText → đọc được cả hidden rows
;
;  OUTPUT: E:\company_data.jsonl (dùng chung jsonl_to_xlsx.py)
;  TRƯỚC KHI CHẠY: xóa E:\company_data.jsonl nếu đã có!
; ══════════════════════════════════════════════════════
^+d::
{
    if !FileExist("E:\company_urls.txt")
    {
        MsgBox("Chưa có E:\company_urls.txt! Chạy Phase 1 trước.")
        return
    }
    if FileExist("E:\company_data.jsonl")
    {
        ans := MsgBox("Đã có company_data.jsonl từ lần trước.`nXÓA và chạy lại từ đầu?", "Xác nhận", "YesNo")
        if ans = "Yes"
            FileDelete("E:\company_data.jsonl")
        else
            return
    }

    rawText := FileRead("E:\\Diff 2Webs\\1621_diff.txt", "UTF-8")
    lines   := StrSplit(Trim(rawText), "`n")
    seen    := Map()
    urls    := []
    for _, line in lines
    {
        u := Trim(line)
        if u && !seen.Has(u)
        {
            seen[u] := true
            urls.Push(u)
        }
    }

    total := urls.Length
    if total = 0
    {
        MsgBox("File company_urls.txt trống.")
        return
    }

    MsgBox("Bắt đầu xử lý " total " công ty.`nNhấn OK và KHÔNG chạm vào máy tính!")

    ; ── Bước 1: Click "Hiển thị thêm" để mở rộng danh sách ngành ────
    ; Copy "expanded" hoặc "no-expand" vào clipboard để AHK có thể
    ; ClipWait — không fail nếu nút không tồn tại.
    jsClick := '(function(){var found=false;[...document.querySelectorAll("a,button,span")].some(function(el){if(el.innerText.trim().includes("Hi\u1ec3n th\u1ecb th\u00eam")||el.innerText.trim().includes("Xem th\u00eam")){el.click();found=true;return true;}return false;});copy(found?"expanded":"no-expand");})();'

    ; ── Bước 2: Extract toàn bộ dữ liệu công ty ─────────────────────
    ; Thay đổi quan trọng vs masothue JS:
    ;   - d.mst   : match(/-mst-(\d+)\.html/) từ pathname
    ;   - d.name  : replace checkmark chars (✅✓✔ = \u2705\u2713\u2714)
    ;   - intl_name: label "tên quốc tế" trong <tr>
    ;              + fallback b/strong Latin nếu không tìm thấy
    ;   - rep     : split("\n")[0] — chỉ lấy dòng tên, bỏ thông tin phụ
    ;   - primary : nameText.includes("ngành nghề chính") thay bold check
    ;   - code    : textContent.trim() thay innerText — đọc được hidden
    jsX := '(function(){var d={mst:"",name:"",intl_name:"",address:"",status:"",rep:"",phone:"",email:"",primary_code:"",secondary_codes:""};var mm=location.pathname.match(/-mst-(\d+)\.html/);d.mst=mm?mm[1]:"";var h=document.querySelector("h1");if(h)d.name=h.innerText.replace(/^\d+\s*[-\u2013]\s*/,"").replace(/[\u2705\u2714\u2713]/g,"").trim();document.querySelectorAll("tr").forEach(function(tr){var cells=[...tr.children].filter(function(c){return c.tagName==="TD"||c.tagName==="TH";});if(cells.length<2)return;var k=cells[0].innerText.toLowerCase().replace(/\s+/g," ").trim();var v=cells[cells.length-1].innerText.trim();if(k.includes("t\u00ean qu\u1ed1c t\u1ebf")&&!d.intl_name)d.intl_name=v;var isAddr=(k.includes("\u0111\u1ecba ch\u1ec9")||k.includes("address"))&&!k.includes("thu\u1ebf")&&!k.includes("tax");if(isAddr&&!d.address)d.address=v;if((k.includes("t\u00ecnh tr\u1ea1ng")||k.includes("status"))&&!d.status)d.status=v;if((k.includes("ng\u01b0\u1eddi \u0111\u1ea1i di\u1ec7n")||k.includes("representative"))&&!d.rep){var lines=v.split("\n").map(function(l){return l.replace(/^[\u2022\-\u25e6\u00b7\u25cf]\s*/,"").trim();}).filter(Boolean);d.rep=lines[0]||"";}if((k.includes("\u0111i\u1ec7n tho\u1ea1i")||k.includes("phone")||k.includes("telephone"))&&!d.phone)d.phone=v;if(k.includes("email")&&!d.email)d.email=v;});if(!d.intl_name){var bs=document.querySelectorAll("b,strong");for(var b of bs){var t=b.innerText.trim();if(t.length>5&&t.length<200&&/^[A-Za-z0-9\s\-&.,()]+$/.test(t)&&t!==d.name){d.intl_name=t;break;}}}var pc=[],sc=[];var bizTbls=document.querySelectorAll("table");for(var bt of bizTbls){var hCells=[...bt.querySelectorAll("th,td")].slice(0,6);var hTx=hCells.map(function(c){return c.innerText.toLowerCase().trim();});if(hTx.some(function(t){return t.includes("m\u00e3");})&&hTx.some(function(t){return t.includes("ng\u00e0nh");})){[...bt.querySelectorAll("tr")].forEach(function(row){var tds=row.querySelectorAll("td");if(tds.length<2)return;var code=tds[0].textContent.trim();if(!/^\d{3,5}$/.test(code))return;var nameText=(tds[1].textContent||"").toLowerCase();var isChính=nameText.includes("ng\u00e0nh ngh\u1ec1 ch\u00ednh");if(isChính)pc.push(code);else sc.push(code);});break;}}d.primary_code=pc.length===0?"N/A":pc.join(", ");d.secondary_codes=sc.join(", ");copy(JSON.stringify(d));})();'

    if WinExist("ahk_class Chrome_WidgetWin_1")
        WinActivate("ahk_class Chrome_WidgetWin_1")

    successCount := 0

    for idx, url in urls
    {
        ; ── Navigate ───────────────────────────────────────────────
        Send("^l")
        Sleep(500)
        SendInput(url)
        Sleep(400)
        Send("{Enter}")
        Sleep(7000)

        Send("^+j")
        Sleep(2000)

        ; ── Bước 1: Click "Hiển thị thêm" (nếu có) ───────────────
        A_Clipboard := jsClick
        Sleep(400)
        Send("^a")
        Sleep(150)
        Send("^v")
        Sleep(300)
        A_Clipboard := ""
        Sleep(100)
        Send("{Enter}")
        ClipWait(4)    ; không fail nếu nút không tồn tại
        Sleep(1500)    ; chờ content expand / async load

        ; ── Bước 2: Extract dữ liệu ───────────────────────────────
        A_Clipboard := jsX
        Sleep(400)
        Send("^a")
        Sleep(150)
        Send("^v")
        Sleep(300)
        A_Clipboard := ""
        Sleep(100)
        Send("{Enter}")

        if !ClipWait(8)
        {
            Send("{F12}")
            Sleep(500)
            continue
        }

        jsonLine := A_Clipboard
        Send("{F12}")
        Sleep(500)

        if InStr(jsonLine, '"mst"')
        {
            FileAppend(jsonLine . "`n", "E:\company_data.jsonl", "UTF-8")
            successCount++
        }

        Sleep(500)
    }

    MsgBox("HOÀN THÀNH! " successCount "/" total " công ty.`nBây giờ chạy: python jsonl_to_xlsx.py")
}


Esc::ExitApp

