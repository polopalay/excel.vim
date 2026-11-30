" ============================================================================
" GUARD & KHAI BÁO BIẾN GỐC
" ============================================================================
" Ngăn plugin load lại nhiều lần 
if exists('g:loaded_excelPlugin')
    finish
endif
let g:loaded_excelPlugin = 1
" Xác định đường dẫn gốc của plugin (lùi lên 1 cấp từ thư mục chứa file này)
" Ví dụ: nếu file này nằm ở plugin/excelPlugin.vim thì root_dir là thư mục cha
let s:plugin_root = fnamemodify(expand('<sfile>:p:h'), ':h')
let s:rs_root = s:plugin_root . '/rs'
" Xác định đường dẫn tới binary excel đã build (release)
if has('win32') || has('win64')
    let s:excel_bin = s:rs_root . '/target/release/excel.exe'
else
    let s:excel_bin = s:rs_root . '/target/release/excel'
endif
" ============================================================================
" INIT - AUTOCMD ĐĂNG KÝ MỞ FILE / FILETYPE / OVERRIDE ZIP
" ============================================================================
" ----------------------------------------------------------------------------
" Autocmd chính: khi mở file *.xlsx thì gọi hàm ExcelOpen() để xử lý
" thay vì để Vim mở file theo cách thông thường (binary/zip)
" ----------------------------------------------------------------------------
augroup ExcelViewer
    autocmd!
    autocmd BufReadCmd *.xlsx call ExcelOpen()
augroup END
" ----------------------------------------------------------------------------
" Đảm bảo ExcelOpen() được ưu tiên hơn cơ chế xử lý zip mặc định của Vim
" (vì file .xlsx thực chất là 1 file zip, nên plugin zip.vim built-in của Vim
" cũng đăng ký autocmd BufReadCmd cho *.xlsx và có thể tranh quyền xử lý)
" ----------------------------------------------------------------------------
function! s:EnsureExcelOverridesZip() abort
    " Xoá autocmd BufReadCmd của group 'zip' áp dụng riêng cho *.xlsx (nếu có)
    if exists('#zip#BufReadCmd#*.xlsx')
        autocmd! zip BufReadCmd *.xlsx
    endif
    " Xoá autocmd BufWriteCmd của group 'zip' áp dụng riêng cho *.xlsx (nếu có)
    if exists('#zip#BufWriteCmd#*.xlsx')
        autocmd! zip BufWriteCmd *.xlsx
    endif
endfunction
" Gọi hàm trên ở thời điểm VimEnter và SourcePost để đảm bảo zip.vim
" (thường autoload muộn) đã có cơ hội đăng ký autocmd trước khi ta xoá
augroup ExcelViewerInit
    autocmd!
    autocmd VimEnter,SourcePost * call s:EnsureExcelOverridesZip()
augroup END
" ----------------------------------------------------------------------------
" Tự động gán filetype=excel cho mọi file .xlsx, dù mở mới hay đọc lại
" (bổ sung phòng trường hợp filetype chưa được set qua ExcelOpen)
" ----------------------------------------------------------------------------
augroup ExcelFiletype
    autocmd!
    autocmd BufRead,BufNewFile *.xlsx setfiletype excel
augroup END
" ----------------------------------------------------------------------------
" Đảm bảo binary excel đã được build trước khi dùng, nếu chưa thì build
" ----------------------------------------------------------------------------
function! s:EnsureBuilt() abort
    " Build lại cả khi source mới hơn binary (sau khi cập nhật plugin).
    let l:src = glob(s:rs_root . '/src/*.rs', 0, 1) + [s:rs_root . '/Cargo.toml']
    if filereadable(s:excel_bin)
                \ && getftime(s:excel_bin) >= max(map(l:src, 'getftime(v:val)'))
        return 1
    endif
    echo 'Building excel...'
    if executable('cargo') == 0
        echoerr 'cargo not found in PATH'
        return filereadable(s:excel_bin)
    endif
    let l:cmd =
                \ 'cargo build --release --manifest-path '
                \ . shellescape(s:rs_root . '/Cargo.toml')
    let l:out = systemlist(l:cmd)
    if v:shell_error
        echoerr join(l:out, "\n")
        return 0
    endif
    return filereadable(s:excel_bin)
endfunction
" ============================================================================
" HELPER FUNCTIONS
" ============================================================================
" ----------------------------------------------------------------------------
" Tô màu cú pháp (syntax highlight) cho nội dung file Excel hiển thị dạng bảng
" ----------------------------------------------------------------------------
function! ExcelSetupHighlight()
    " Định nghĩa các highlight group riêng cho Excel
    highlight ExcelBorder guifg=#9ca0b0 ctermfg=245
    highlight ExcelDate   guifg=#40a02b ctermfg=70
    highlight ExcelLink   guifg=#0000ff ctermfg=12 gui=underline cterm=underline
    " ExcelNumber dùng chung style với group Number có sẵn của Vim
    highlight default link ExcelNumber Number
    " :syntax là buffer-local và chỉ tính cho dòng đang hiển thị
    call s:ExcelSyntax()
    " --- Style thực từ file Excel (bold/italic/màu chữ/màu nền) ---
    call s:ExcelApplyCellStyles()
endfunction
function! s:ExcelSyntax() abort
    syntax clear
    syntax match ExcelBorder /[+|]\|-\+/
    syntax match ExcelNumber /\v<\d+(\.\d+)?>/
    " dd/mm/yyyy, mm/yyyy, yyyy-mm-dd, dd-mm-yyyy (có thể kèm giờ)
    syntax match ExcelDate /\v<(\d{1,2}\/\d{1,2}\/\d{2,4}(\s+\d{1,2}:\d{2}(:\d{2})?)?|\d{1,2}\/\d{4}|\d{4}-\d{1,2}-\d{1,2}([ T]\s*\d{1,2}:\d{2}(:\d{2})?(\.\d+)?)?|\d{1,2}-\d{1,2}-\d{4})>/
    syntax match ExcelLink /\v%(https?|ftp):\/\/[[:alnum:]\/._~:?#[\]@!$&'()*+,;=%-]+/
endfunction
augroup ExcelSyntaxGroup
    autocmd!
    autocmd Syntax excel call s:ExcelSyntax()
augroup END
if has('nvim')
    let s:ns = nvim_create_namespace('excel_vim')
endif
" Tô 1 vùng theo toạ độ: extmark (Neovim) / text property (Vim). Buffer-local
" và không làm chậm redraw như hàng chục nghìn match theo window.
function! s:ExcelMark(group, line, col, len) abort
    if has('nvim')
        call nvim_buf_set_extmark(0, s:ns, a:line - 1, a:col - 1,
                    \ {'end_col': a:col - 1 + a:len, 'hl_group': a:group})
    elseif has('textprop')
        if empty(prop_type_get(a:group))
            call prop_type_add(a:group, {'highlight': a:group})
        endif
        call prop_add(a:line, a:col, {'type': a:group, 'length': a:len})
    endif
endfunction
" ----------------------------------------------------------------------------
" s:ExcelHighlightGroupName(): sinh tên highlight group duy nhất, ổn định
" theo tổ hợp (bold, italic, font_hex, bg_hex), để không tạo trùng group
" cho cùng 1 kiểu style (Excel thường có rất nhiều cell dùng chung style).
" ----------------------------------------------------------------------------
function! s:ExcelHighlightGroupName(bold, italic, font_hex, bg_hex) abort
    let l:key = a:bold . a:italic . '_' . a:font_hex . '_' . a:bg_hex
    " Tên group Vim không được chứa ký tự đặc biệt như '#' hay '-'
    let l:key = substitute(l:key, '[^A-Za-z0-9_]', '_', 'g')
    return 'ExcelCellStyle_' . l:key
endfunction
" ----------------------------------------------------------------------------
" s:ExcelDefineHighlight(): định nghĩa (hoặc tái sử dụng nếu đã có) 1
" highlight group cho 1 tổ hợp style cụ thể.
" ----------------------------------------------------------------------------
function! s:ExcelDefineHighlight(group, bold, italic, font_hex, bg_hex) abort
    let l:attrs = []
    if a:bold
        call add(l:attrs, 'bold')
    endif
    if a:italic
        call add(l:attrs, 'italic')
    endif
    let l:gui_attr = empty(l:attrs) ? 'NONE' : join(l:attrs, ',')
    let l:cmd = 'highlight ' . a:group . ' gui=' . l:gui_attr . ' cterm=' . l:gui_attr
    if a:font_hex !=# '-'
        let l:cmd .= ' guifg=#' . a:font_hex
        let l:cmd .= ' ctermfg=' . s:ExcelHexToCterm(a:font_hex)
    endif
    if a:bg_hex !=# '-'
        let l:cmd .= ' guibg=#' . a:bg_hex
        let l:cmd .= ' ctermbg=' . s:ExcelHexToCterm(a:bg_hex)
    endif
    execute l:cmd
endfunction
" ----------------------------------------------------------------------------
" s:ExcelHexToCterm(): quy đổi gần đúng "RRGGBB" -> mã màu 256 (cterm) cho
" terminal không hỗ trợ guifg/guibg trực tiếp. Dùng công thức xterm-256
" chuẩn (6x6x6 color cube + grayscale ramp).
" ----------------------------------------------------------------------------
function! s:ExcelHexToCterm(hex) abort
    let l:r = str2nr(a:hex[0:1], 16)
    let l:g = str2nr(a:hex[2:3], 16)
    let l:b = str2nr(a:hex[4:5], 16)
    " Quy mỗi kênh 0-255 về 0-5 (6 mức của color cube xterm-256)
    let l:r6 = (l:r * 5 + 127) / 255
    let l:g6 = (l:g * 5 + 127) / 255
    let l:b6 = (l:b * 5 + 127) / 255
    return 16 + (36 * l:r6) + (6 * l:g6) + l:b6
endfunction
" Cache các highlight group đã định nghĩa trong session, tránh gọi lại
" :highlight nhiều lần không cần thiết cho cùng 1 tổ hợp style.
let s:excel_hl_defined = {}
" ----------------------------------------------------------------------------
" s:ExcelApplyCellStyles(): đọc b:xlsx_style_meta (đã parse từ khối
" khối @@META@@ trong output của lệnh open/save), tạo highlight group
" tương ứng và gọi s:ExcelMark() để tô đúng vùng buffer.
"
" Lưu ý quan trọng về cột: binary excel tính col_start/col_end theo SỐ KÝ TỰ
" Unicode (char index, để khớp độ rộng cột ASCII table có dấu tiếng Việt),
" nhưng extmark / prop_add lại cần BYTE index trong dòng. Nên phải
" convert qua byteidx() trước khi gọi, nếu không vùng tô sẽ bị lệch khi dòng
" có ký tự tiếng Việt nằm trước vị trí cần tô.
" ----------------------------------------------------------------------------
function! s:ExcelApplyCellStyles() abort
    if has('nvim')
        call nvim_buf_clear_namespace(0, s:ns, 0, -1)
    elseif has('textprop')
        call prop_clear(1, line('$'))
    endif
    if !exists('b:xlsx_style_meta') || empty(b:xlsx_style_meta)
        return
    endif
    for l:item in b:xlsx_style_meta
        let [l:line, l:char_start, l:char_end, l:bold, l:italic, l:font_hex, l:bg_hex] = l:item
        if l:line < 1 || l:line > line('$')
            continue
        endif
        let l:text = getline(l:line)
        " char_start/char_end là 1-based, inclusive (char index). byteidx()
        " nhận index 0-based -> char_start - 1 là ký tự đầu tiên cần tô.
        let l:byte_start = byteidxcomp(l:text, l:char_start - 1)
        let l:byte_end = byteidxcomp(l:text, l:char_end)
        if l:byte_start < 0 || l:byte_end < 0
            continue
        endif
        let l:byte_len = l:byte_end - l:byte_start
        if l:byte_len <= 0
            continue
        endif
        let l:group = s:ExcelHighlightGroupName(l:bold, l:italic, l:font_hex, l:bg_hex)
        if !get(s:excel_hl_defined, l:group, 0)
            call s:ExcelDefineHighlight(l:group, l:bold, l:italic, l:font_hex, l:bg_hex)
            let s:excel_hl_defined[l:group] = 1
        endif
        " col tính theo byte (1-based) -> +1 vì byteidx() là 0-based
        call s:ExcelMark(l:group, l:line, l:byte_start + 1, l:byte_len)
    endfor
endfunction
" ----------------------------------------------------------------------------
" s:ExcelCellRefAt(line, vcol): tìm cell Excel (ví dụ "B2") chứa vị trí
" (line, vcol) trong buffer, dựa vào b:xlsx_cells đã parse từ @@META@@.
"
" `charcol` = số thứ tự ký tự (tính cả dấu tổ hợp) như phía Rust, KHÔNG phải
" virtcol(): chữ CJK rộng 2 cột, dấu NFD rộng 0 cột.
" ----------------------------------------------------------------------------
" byte column (col()) -> char column
function! s:ExcelCharCol(line, bytecol) abort
    return strchars(strpart(getline(a:line), 0, a:bytecol - 1)) + 1
endfunction
function! s:ExcelCellRefAt(line, charcol) abort
    for [l:char_start, l:char_end, l:cell_ref] in s:ExcelCellsOnLine(a:line)
        if a:charcol >= l:char_start && a:charcol <= l:char_end
            return l:cell_ref
        endif
    endfor
    return ''
endfunction
" b:xlsx_cells[i] = các ô [col_start, col_end, ref] của dòng buffer 2*i+2.
function! s:ExcelCellsOnLine(line) abort
    if a:line % 2 || a:line < 2
        return []
    endif
    return get(get(b:, 'xlsx_cells', []), a:line / 2 - 1, [])
endfunction
" ----------------------------------------------------------------------------
" s:ExcelCellAtCursor(): trả về địa chỉ cell Excel tại vị trí con trỏ hiện
" tại trong buffer, hoặc '' nếu con trỏ không nằm trong cell nào (dòng viền,
" ngoài bảng, hoặc file không phải buffer Excel).
" ----------------------------------------------------------------------------
function! s:ExcelCellAtCursor() abort
    return s:ExcelCellRefAt(line('.'), s:ExcelCharCol(line('.'), col('.')))
endfunction
" ----------------------------------------------------------------------------
" s:ExcelCellsInVisualSelection(line1, line2): trả về danh sách (không trùng
" lặp) các địa chỉ cell Excel nằm trong vùng [line1,line2] x [vcol1,vcol2].
"
" line1/line2 là source of truth cho dòng (từ <line1>/<line2> của command).
" Cột thì cố lấy từ marks '<'/'>' (chỉ khi marks khớp đúng line1/line2 —
" trường hợp gọi từ Visual mode). Nếu marks không khớp (ví dụ user gõ
" :5,10ExcelBold), fallback line-wise (toàn bộ cell trong các dòng đó).
" ----------------------------------------------------------------------------
function! s:ExcelCellsInVisualSelection(line1, line2) abort
    let l:marks_match = line("'<") == a:line1 && line("'>") == a:line2
    let l:mode = visualmode()
    let l:is_block = l:marks_match && (l:mode ==# "\<C-v>")
    let l:is_linewise = (!l:marks_match) || l:mode ==# 'V'

    " Lấy column range nếu marks khớp, ngược lại bỏ qua check column.
    if l:marks_match
        let l:pos1 = getpos("'<")
        let l:pos2 = getpos("'>")
        " '$' cuối dòng (col rất lớn) tự kẹp về cuối dòng nhờ strpart.
        let l:col1 = s:ExcelCharCol(a:line1, l:pos1[2])
        let l:col2 = s:ExcelCharCol(a:line2, l:pos2[2])
        " Block chọn theo cột HIỂN THỊ.
        if l:is_block
            let l:v1 = virtcol([a:line1, l:pos1[2]])
            let l:v2 = virtcol([a:line2, min([l:pos2[2], col([a:line2, '$']) - 1])])
            let l:block_col_min = min([l:v1, l:v2])
            let l:block_col_max = max([l:v1, l:v2])
        endif
    endif

    let l:refs = []
    let l:seen = {}
    for l:line_no in range(a:line1, a:line2)
      for [l:char_start, l:char_end, l:cell_ref] in s:ExcelCellsOnLine(l:line_no)

        let l:in_range = 0
        if l:is_linewise
            " Line-wise: lấy mọi cell trong dòng, không xét cột.
            let l:in_range = 1
        elseif l:is_block
            let l:text = getline(l:line_no)
            let l:vstart = strdisplaywidth(strcharpart(l:text, 0, l:char_start - 1)) + 1
            let l:vend = strdisplaywidth(strcharpart(l:text, 0, l:char_end))
            let l:in_range = (l:vend >= l:block_col_min && l:vstart <= l:block_col_max)
        elseif l:line_no > a:line1 && l:line_no < a:line2
            " Char-wise, dòng giữa: lấy toàn dòng.
            let l:in_range = 1
        elseif a:line1 == a:line2
            " Char-wise, cùng dòng: cell phải giao với [vcol1, vcol2].
            let l:in_range = (l:char_end >= l:col1 && l:char_start <= l:col2)
        elseif l:line_no == a:line1
            let l:in_range = (l:char_end >= l:col1)
        elseif l:line_no == a:line2
            let l:in_range = (l:char_start <= l:col2)
        endif

        if l:in_range && !has_key(l:seen, l:cell_ref)
            let l:seen[l:cell_ref] = 1
            call add(l:refs, l:cell_ref)
        endif
      endfor
    endfor
    return l:refs
endfunction
" ----------------------------------------------------------------------------
" s:ExcelResolveTargetCells(line1, line2): trả về danh sách cell cần áp style.
"
" Cách phát hiện Visual mode vs Normal mode (KHÔNG dựa vào <range> value vì
" giá trị này có thể không đáng tin cậy giữa các phiên bản Vim):
"   - Nếu line1 != line2: chắc chắn user pass range -> Visual/range mode.
"   - Nếu line1 == line2 == current_line VÀ marks '< '> trùng đúng dòng đó
"     trên CÙNG vị trí cursor hiện tại: Normal mode (cursor).
"   - Trường hợp còn lại (line1 == line2 nhưng khớp marks '< '>):
"     Visual mode trên 1 dòng -> dùng marks để lấy cell theo cột.
"
" Báo lỗi và trả về [] nếu không xác định được cell nào (con trỏ ở dòng
" viền, ngoài bảng, hoặc Visual selection không chạm cell nào).
" ----------------------------------------------------------------------------
function! s:ExcelResolveTargetCells(line1, line2) abort
    " Logic phát hiện Visual mode:
    "
    "   1. Nếu line1 != line2 (range nhiều dòng) -> luôn là Visual/range.
    "   2. Nếu line1 == line2 (cùng 1 dòng): có thể là Normal mode tại con
    "      trỏ, HOẶC Visual char-wise trên 1 dòng. Phân biệt qua marks:
    "      nếu '<'/'>' khớp đúng line1 và cột virtcol('<')/virtcol('>') KHÁC
    "      nhau (selection có độ rộng > 1 ký tự) -> Visual. Còn lại Normal.
    "
    " Cách này tránh hoàn toàn việc phụ thuộc <range> value (vốn có thể
    " không nhất quán giữa các phiên bản Vim).
    let l:is_visual = 0
    if a:line1 != a:line2
        let l:is_visual = 1
    elseif line("'<") == a:line1 && line("'>") == a:line2
                \ && virtcol("'<") != virtcol("'>")
        let l:is_visual = 1
    endif

    if l:is_visual
        let l:refs = s:ExcelCellsInVisualSelection(a:line1, a:line2)
        if empty(l:refs)
            echoerr 'Selection does not cover any cell'
            return []
        endif
        return l:refs
    endif
    let l:ref = s:ExcelCellAtCursor()
    if empty(l:ref)
        echoerr 'Cursor is not inside any cell'
        return []
    endif
    return [l:ref]
endfunction
" ----------------------------------------------------------------------------
" ExcelCmd(): hàm dùng chung để gọi binary excel với 1 mode
" (open/save/sheets/...) cùng các tham số bổ sung, trả về output dạng list
" các dòng (mỗi dòng 1 string), giống cách systemlist() hoạt động.
" ----------------------------------------------------------------------------
function! s:ExcelCmd(mode, ...) abort
    let l:cmd =
                \ shellescape(s:excel_bin)
                \ . ' '
                \ . a:mode
                \ . ' '
                \ . shellescape(b:xlsx_file)
    for arg in a:000
        let l:cmd .= ' ' . shellescape(arg)
    endfor
    " File bị chương trình khác sửa sau lần nạp cuối -> không ghi đè (:w! để ép).
    " ponytail: so mtime giây + size; đổi sang hash nếu cần chính xác hơn.
    if !exists('b:xlsx_stamps')
        let b:xlsx_stamps = {}
    endif
    let l:file = b:xlsx_file
    let l:writes = index(['open', 'sheets'], a:mode) < 0
    if l:writes && has_key(b:xlsx_stamps, l:file)
                \ && b:xlsx_stamps[l:file] != [getftime(l:file), getfsize(l:file)]
        return systemlist('echo ' . shellescape('NOT saved: file changed on disk (:e! to reload, :w! to overwrite)') . ' && exit 1')
    endif
    " Lệnh sửa file in lại bảng theo đúng mode hiển thị công thức hiện tại.
    let $EXCEL_SHOW_FORMULAS = get(b:, 'xlsx_show_formulas', 0) ? '1' : '0'
    let l:out = systemlist(l:cmd)
    " Sau khi nạp (open) hoặc tự ghi: đây là bản mà buffer đang dựa vào.
    if !v:shell_error && (a:mode ==# 'open' || (l:writes && has_key(b:xlsx_stamps, l:file)) || a:mode ==# 'create')
        let b:xlsx_stamps[l:file] = [getftime(l:file), getfsize(l:file)]
    endif
    return l:out
endfunction
" ----------------------------------------------------------------------------
" s:ExcelLoadIntoBuffer(): gọi binary excel với mode 'open' (hoặc bất kỳ mode
" nào trả ra bảng ASCII + metadata style), tách metadata, nạp bảng vào buffer
" và lưu lại metadata vào b:xlsx_style_meta để ExcelSetupHighlight() dùng.
" Dùng chung cho ExcelOpen/ExcelSave/ExcelSheetOpen để tránh lặp code.
" ----------------------------------------------------------------------------
function! s:ExcelLoadIntoBuffer(raw_output) abort
    " Không có metadata (binary cũ/lỗi) -> KHÔNG đụng buffer, tránh lần :w sau
    " ghi đè file bằng bảng rỗng.
    let l:marker = index(a:raw_output, '@@META@@')
    if l:marker < 1
        echoerr 'Unexpected output from excel binary (run :ExcelBuild): ' . join(a:raw_output[:5], ' ')
        return 0
    endif
    let l:lines = a:raw_output[: l:marker - 1]
    let l:meta = json_decode(a:raw_output[l:marker + 1])
    let b:xlsx_style_meta = l:meta.style
    let b:xlsx_cells = l:meta.cells
    let b:xlsx_formula_map = l:meta.formulas
    " Cập nhật tại chỗ: giữ nguyên con trỏ và vị trí cuộn.
    setlocal modifiable
    let l:view = winsaveview()
    " Mỗi lần nạp XOÁ undo: `u` quay về bảng cũ (trước khi lưu/merge/đổi sheet)
    " rồi :w sẽ ghi đè sheet khác, mất công thức hoặc lệch cột. setline luôn
    " chạy (kể cả khi text không đổi) để undo chắc chắn bị xoá.
    let l:undolevels = &l:undolevels
    setlocal undolevels=-1
    call setline(1, l:lines)
    if line('$') > len(l:lines)
        silent call deletebufline('%', len(l:lines) + 1, '$')
    endif
    let &l:undolevels = l:undolevels
    call winrestview(l:view)
    call ExcelSetupHighlight()
    call s:ExcelUpdateStatusCell()
    return 1
endfunction
" ----------------------------------------------------------------------------
" s:ExcelReloadBuffer(sheet): gọi binary excel với mode 'open' cho sheet
" `sheet`, TỰ ĐỘNG kèm flag hiện công thức nếu b:xlsx_show_formulas đang
" bật (xem ExcelShowFormula()), rồi nạp kết quả vào buffer. Dùng CHUNG cho
" ExcelOpen/ExcelSheetOpen/ExcelShowFormula. Lệnh sửa file không đi qua đây
" mà dùng output của chính lệnh đó (s:ExcelEdit), env EXCEL_SHOW_FORMULAS.
" Trả về 1 nếu thành công, 0 nếu lỗi (đã echoerr nội dung lỗi từ binary).
" ----------------------------------------------------------------------------
function! s:ExcelReloadBuffer(sheet) abort
    let l:flag = get(b:, 'xlsx_show_formulas', 0) ? '1' : '0'
    let l:output = s:ExcelCmd('open', a:sheet, l:flag)
    if v:shell_error
        echoerr join(l:output, "\n")
        return 0
    endif
    return s:ExcelLoadIntoBuffer(l:output)
endfunction
" Lệnh sửa thẳng file: binary ghi rồi in bảng mới trong cùng 1 process.
function! s:ExcelEdit(mode, ...) abort
    if !s:ExcelClean()
        return 0
    endif
    let l:output = call('s:ExcelCmd', [a:mode] + a:000 + [b:xlsx_sheet])
    if v:shell_error
        echoerr join(l:output, "\n")
        return 0
    endif
    if !s:ExcelLoadIntoBuffer(l:output)
        return 0
    endif
    set nomodified
    return 1
endfunction
" Các lệnh nạp lại bảng từ file sẽ làm mất phần đang sửa trong buffer.
function! s:ExcelClean() abort
    if &modified
        echoerr 'Unsaved changes; :w first'
        return 0
    endif
    return 1
endfunction
" ----------------------------------------------------------------------------
" s:ExcelUpdateStatusCell(): cập nhật biến buffer-local `b:xlsx_status_cell`
" với địa chỉ ô Excel tại con trỏ hiện tại (vd "B3" hoặc "" nếu ngoài bảng),
" và `b:xlsx_status_formula` với formula của ô đó (vd "=SUM(A1:A4)", hoặc
" "" nếu ô không có công thức) — đây chính là cơ chế "hover" hiển thị
" formula: vì terminal Vim không có khái niệm hover bằng chuột, ta dùng lại
" đúng cơ chế cursor đã có sẵn của statusline (xem ExcelStatusLine()).
" Hàm này được gọi qua autocmd CursorMoved/CursorMovedI để statusline luôn
" hiển thị đúng vị trí. Dùng cache thay vì gọi trực tiếp trong statusline
" để tránh overhead — statusline có thể bị Vim redraw rất thường xuyên.
" ----------------------------------------------------------------------------
function! s:ExcelUpdateStatusCell() abort
    let b:xlsx_status_cell = s:ExcelCellAtCursor()
    let b:xlsx_status_formula = get(get(b:, 'xlsx_formula_map', {}), b:xlsx_status_cell, '')
endfunction
" ----------------------------------------------------------------------------
" ExcelStatusLine(): hàm gọi từ 'statusline' của Vim để hiển thị địa chỉ ô
" Excel tại con trỏ, kèm formula của ô đó nếu có. Format:
" "Sheet1 / B3 =SUM(A1:A4) — file.xlsx" (phần formula chỉ xuất hiện khi ô
" hiện tại có công thức). Trả về string đã thoát các ký tự đặc biệt để
" dùng trực tiếp trong %{...} của statusline.
" ----------------------------------------------------------------------------
function! ExcelStatusLine() abort
    if !exists('b:xlsx_file')
        return ''
    endif
    let l:sheet = exists('b:xlsx_sheet') ? b:xlsx_sheet : '?'
    let l:cell = get(b:, 'xlsx_status_cell', '')
    let l:cell_part = empty(l:cell) ? '(outside table)' : l:cell
    let l:formula = get(b:, 'xlsx_status_formula', '')
    let l:formula_part = empty(l:formula) ? '' : ('  ' . l:formula)
    return l:sheet . ' / ' . l:cell_part . l:formula_part
endfunction
" ----------------------------------------------------------------------------
" ExcelGoto(ref): nhảy con trỏ đến ô có địa chỉ Excel `ref` (vd "B3"). Tra
" trong b:xlsx_cells (tìm entry đầu tiên có cell_ref khớp) để biết
" line/char_start trong buffer, rồi cursor() đến đó. Báo lỗi nếu không tìm
" thấy (ô ngoài phạm vi hiển thị hiện tại).
" ----------------------------------------------------------------------------
function! ExcelGoto(ref) abort
    if !exists('b:xlsx_cells')
        echoerr 'This buffer is not an Excel file'
        return
    endif
    let l:target = toupper(trim(a:ref))
    for l:i in range(len(b:xlsx_cells))
        for [l:char_start, l:char_end, l:cell_ref] in b:xlsx_cells[l:i]
            if l:cell_ref ==# l:target
                " Convert char-index -> byte-index để cursor() đứng đúng vị trí
                " trên dòng có ký tự nhiều byte (tiếng Việt).
                let l:line = l:i * 2 + 2
                call cursor(l:line, byteidxcomp(getline(l:line), l:char_start - 1) + 1)
                return
            endif
        endfor
    endfor
    echoerr 'Cell not found: ' . a:ref
endfunction
" ----------------------------------------------------------------------------
" ExcelGotoComplete(): Tab-completion cho :ExcelGoto, liệt kê toàn bộ cell
" ref khả dụng trong cellmap hiện tại.
" ----------------------------------------------------------------------------
function! ExcelGotoComplete(A, L, P) abort
    let l:refs = {}
    for l:row in get(b:, 'xlsx_cells', [])
        for l:cell in l:row
            let l:refs[l:cell[2]] = 1
        endfor
    endfor
    return sort(filter(keys(l:refs), 'v:val =~? "^" . a:A'))
endfunction
" ----------------------------------------------------------------------------
" ExcelSheetComplete(): hàm completion dùng cho các command có
" -complete=customlist (gợi ý tên sheet khi user gõ :ExcelSheetOpen <Tab>)
" ----------------------------------------------------------------------------
function! ExcelSheetComplete(A, L, P) abort
    if !exists('b:xlsx_file')
        return []
    endif
    return filter(
                \ s:ExcelCmd('sheets'),
                \ 'v:val =~? "^" . a:A'
                \ )
endfunction
" ============================================================================
" CORE FUNCTIONS - MỞ / LƯU / QUẢN LÝ SHEET
" ============================================================================
" ----------------------------------------------------------------------------
" ExcelBuild(): build binary excel nếu chưa có
" ----------------------------------------------------------------------------
function! ExcelBuild() abort
    if executable('cargo') == 0
        echoerr 'cargo not found in PATH'
        return
    endif
    echo 'Building excel_rs...'
    let l:cmd =
                \ 'cargo build --release --manifest-path '
                \ . shellescape(s:rs_root . '/Cargo.toml')
    let l:out = systemlist(l:cmd)
    if v:shell_error
        echoerr join(l:out, "\n")
        return
    endif
    echo 'Build success: ' . s:excel_bin
endfunction
" ----------------------------------------------------------------------------
" ExcelOpen(): đọc file .xlsx qua binary excel, hiển thị nội dung dạng bảng text trong buffer hiện tại
" ----------------------------------------------------------------------------
" Khoá buffer trước khi nạp: nếu mở lỗi, :w không thể ghi đè file bằng
" buffer rỗng. Chỉ mở khoá khi nạp thành công.
function! s:ExcelLock() abort
    setlocal buftype=nofile noswapfile nomodifiable
    augroup ExcelBuffer
        autocmd! * <buffer>
    augroup END
endfunction
function! ExcelOpen()
    call s:ExcelLock()
    " Không chặn gọi lại: :e / :e! phải nạp lại bảng, nếu không buffer rỗng
    " và :w sẽ xoá trắng sheet.
	if !s:EnsureBuilt()
    	echoerr 'Build failed'
    	return
	endif
    let b:xlsx_buffer = 1
    " Lấy đường dẫn file vừa được match bởi autocmd
    let l:file = expand('<amatch>')
    " Nếu không lấy được (trường hợp gọi thủ công, không qua autocmd)
    " thì lấy từ tên file của buffer hiện tại
    if empty(l:file)
        let l:file = expand('%:p')
    endif
    " Lưu đường dẫn tuyệt đối của file .xlsx vào biến buffer-local
    let b:xlsx_file = fnamemodify(l:file, ':p')
    if !exists('b:xlsx_sheet')
        let b:xlsx_sheet = ''
    endif
    " Kiểm tra binary excel có tồn tại không
    if !executable(s:excel_bin) && !filereadable(s:excel_bin)
        echoerr 'excel binary not found: ' . s:excel_bin
        unlet! b:xlsx_buffer
        return
    endif
    " Gọi binary excel với lệnh 'open' để chuyển .xlsx -> text dạng bảng
    if !s:ExcelReloadBuffer(b:xlsx_sheet)
        unlet! b:xlsx_buffer
        return
    endif
    " Thiết lập các option cho buffer:
    " - buftype=acwrite: buffer không gắn trực tiếp với file thật,
    "   việc ghi (write) sẽ được xử lý thủ công qua autocmd BufWriteCmd
    " - bufhidden=hide: ẩn buffer khi đóng tab/window thay vì xoá hẳn
    " - noswapfile: không tạo swap file (vì đây là buffer "ảo")
    " - filetype=excel: để áp dụng highlight/ftplugin riêng cho Excel
    setlocal buftype=acwrite modifiable noreadonly
    setlocal bufhidden=hide
    setlocal noswapfile
    setlocal filetype=excel
    " Statusline tùy chỉnh: hiển thị tên sheet + địa chỉ ô tại con trỏ (vd
    " "Sheet1 / B3"). Thông tin này KHÔNG nằm trong buffer text -> không bị
    " yank/visual copy theo, an toàn cho thao tác sao chép nội dung ô.
    setlocal statusline=%{ExcelStatusLine()}\ —\ %f%=%l,%c\ \ %P
    " Đăng ký autocmd lưu file: khi user gõ :w, gọi ExcelSave() thay vì
    " để Vim ghi buffer ra file theo cách thông thường
    augroup ExcelBuffer
        autocmd! * <buffer>
        autocmd BufWriteCmd <buffer> call ExcelSave(expand('<amatch>'))
        " Cập nhật cache địa chỉ ô khi con trỏ di chuyển — statusline sẽ
        " lấy giá trị này (qua ExcelStatusLine) thay vì tính lại mỗi lần
        " redraw, tránh overhead nếu cellmap lớn.
        autocmd CursorMoved,CursorMovedI <buffer> call s:ExcelUpdateStatusCell()
    augroup END
    " Đánh dấu buffer là "chưa chỉnh sửa" (vừa mở xong, chưa có thay đổi gì)
    set nomodified
endfunction
" ----------------------------------------------------------------------------
" ExcelSave(): lưu nội dung buffer (dạng bảng text) trở lại thành file .xlsx
" thông qua binary excel; buffer được cập nhật tại chỗ
" ----------------------------------------------------------------------------
function! ExcelSave(...)
    if !exists('b:xlsx_file')
        echoerr 'This buffer is not an Excel file'
        return
    endif
    " :w other.xlsx -> ghi sang file khác, buffer vẫn gắn với file gốc.
    let l:target = a:0 && !empty(a:1) ? fnamemodify(a:1, ':p') : b:xlsx_file
    let l:other = resolve(l:target) !=# resolve(b:xlsx_file)
    if l:other
        if filereadable(l:target) && !v:cmdbang
            echoerr 'File exists (add ! to override): ' . l:target
            return
        endif
        let l:existed = filereadable(l:target)
        if writefile(readfile(b:xlsx_file, 'b'), l:target, 'b') != 0
            echoerr 'Cannot write ' . l:target
            return
        endif
        if !l:existed
            call setfperm(l:target, getfperm(b:xlsx_file))
        endif
    elseif v:cmdbang && has_key(get(b:, 'xlsx_stamps', {}), b:xlsx_file)
        let l:forced = remove(b:xlsx_stamps, b:xlsx_file)
    endif
    " Tạo file tạm để chứa nội dung hiện tại của buffer
    let l:tmp = tempname()
    call writefile(getline(1, '$'), l:tmp)
    let l:origin = b:xlsx_file
    let b:xlsx_file = l:target
    " binary ghi file và in luôn bảng mới -> 1 process, không mở lại
    let l:result = s:ExcelCmd('save', l:tmp, b:xlsx_sheet)
    let l:failed = v:shell_error
    if !l:failed && !l:other
        let b:xlsx_stamps[l:origin] = [getftime(l:origin), getfsize(l:origin)]
    endif
    let b:xlsx_file = l:origin
    call delete(l:tmp)
    if l:failed
        if exists('l:forced')
            let b:xlsx_stamps[l:origin] = l:forced
        endif
        echoerr join(l:result, "\n")
        return
    endif
    if l:other
        echo 'Written: ' . l:target
        return
    endif
    if !s:ExcelLoadIntoBuffer(l:result)
        return
    endif
    " Đánh dấu lại buffer là "đã lưu, không còn thay đổi"
    set nomodified
    echo 'Excel saved'
endfunction
" ----------------------------------------------------------------------------
" ExcelSheets(): liệt kê tên tất cả các sheet trong file .xlsx hiện tại
" ----------------------------------------------------------------------------
function! ExcelSheets()
    echo join(
                \ s:ExcelCmd('sheets'),
                \ "\n"
                \ )
endfunction
" ----------------------------------------------------------------------------
" ExcelSheetOpen(): chuyển buffer hiện tại sang hiển thị 1 sheet khác
" ----------------------------------------------------------------------------
function! ExcelSheetOpen(sheet)
    if !s:ExcelClean()
        return
    endif
    let l:previous = b:xlsx_sheet
    let b:xlsx_sheet = a:sheet
    if !s:ExcelReloadBuffer(a:sheet)
        let b:xlsx_sheet = l:previous
        return
    endif
    call cursor(1, 1)
    set nomodified
endfunction
" ----------------------------------------------------------------------------
" ExcelSheetAdd(): tạo 1 sheet mới và chuyển buffer sang hiển thị sheet đó
" ----------------------------------------------------------------------------
function! ExcelSheetAdd(sheet)
    if !s:ExcelClean()
        return
    endif
    let l:result = s:ExcelCmd('addsheet', a:sheet)
    if v:shell_error
        echoerr join(l:result, "\n")
        return
    endif
    call ExcelSheetOpen(a:sheet)
    echo 'Sheet created: ' . a:sheet
endfunction
" ----------------------------------------------------------------------------
" ExcelSheetRename(): hiển thị menu chọn sheet rồi đổi tên sheet đó
" ----------------------------------------------------------------------------
function! ExcelSheetRename() abort
    if !s:ExcelClean()
        return
    endif
    let l:sheets = s:ExcelCmd('sheets')
    if empty(l:sheets)
        echoerr 'No sheets found'
        return
    endif
    let l:menu = ['Select sheet to rename:']
    for i in range(len(l:sheets))
        call add(l:menu, printf('%d. %s', i + 1, l:sheets[i]))
    endfor
    let l:old = inputlist(l:menu)
    if l:old < 1 || l:old > len(l:sheets)
        return
    endif
    let l:old_name = l:sheets[l:old - 1]
    let l:new_name = input(
                \ 'New sheet name: ',
                \ l:old_name
                \ )
    if empty(l:new_name)
        return
    endif
    let l:result = s:ExcelCmd(
                \ 'rensheet',
                \ l:old_name,
                \ l:new_name
                \ )
    if v:shell_error
        echoerr join(l:result, "\n")
        return
    endif
    if exists('b:xlsx_sheet')
                \ && b:xlsx_sheet ==# l:old_name
        let b:xlsx_sheet = l:new_name
    endif
    echo 'Sheet renamed: '
                \ . l:old_name
                \ . ' -> '
                \ . l:new_name
endfunction
" ----------------------------------------------------------------------------
" ExcelSheetDelete(): xoá 1 sheet sau khi xác nhận, rồi chuyển sang sheet
" đầu tiên còn lại (nếu có)
" ----------------------------------------------------------------------------
function! ExcelSheetDelete(sheet)
    if !s:ExcelClean()
        return
    endif
    if confirm(
                \ 'Delete sheet "' . a:sheet . '" ?',
                \ "&Yes\n&No",
                \ 2
                \ ) != 1
        return
    endif
    let l:result = s:ExcelCmd('delsheet', a:sheet)
    if v:shell_error
        echoerr join(l:result, "\n")
        return
    endif
    let l:sheets = s:ExcelCmd('sheets')
    if !empty(l:sheets)
        call ExcelSheetOpen(l:sheets[0])
    endif
    echo 'Sheet deleted: ' . a:sheet
endfunction
" ----------------------------------------------------------------------------
" Bộ màu chuẩn (tiếng Anh, khớp với Rust) dùng cho completion của
" :ExcelSetBg/:ExcelSetFg. "none" để xoá màu (trả về mặc định).
" ----------------------------------------------------------------------------
let s:excel_color_names = ['red', 'green', 'blue', 'yellow', 'orange', 'purple', 'gray', 'white', 'black', 'none']
" ----------------------------------------------------------------------------
" s:ExcelRunStyleCmd(): gọi binary excel với 1 mode style
" (setbg/setfg/togglebold/toggleitalic) cho TẤT CẢ cell trong `cell_refs` —
" join thành 1 chuỗi comma-separated rồi gọi binary 1 LẦN duy nhất (binary
" hỗ trợ "B2,C3,D5" hoặc "B2:D5" trong cùng 1 tham số), rồi reload buffer.
"
" Việc batch trong 1 lần gọi giúp:
"   - Nhanh hơn nhiều khi áp style cho 1 vùng lớn (N cell -> 1 process spawn
"     thay vì N spawn).
"   - Atomic: hoặc tất cả cell được áp style, hoặc không cell nào (nếu lỗi
"     ở giữa thì file không bị nửa vời).
" ----------------------------------------------------------------------------
function! s:ExcelRunStyleCmd(mode, cell_refs, extra_arg) abort
    if empty(a:cell_refs)
        return 0
    endif
    let l:joined = join(a:cell_refs, ',')
    return a:extra_arg ==# ''
                \ ? s:ExcelEdit(a:mode, l:joined)
                \ : s:ExcelEdit(a:mode, l:joined, a:extra_arg)
endfunction
" ----------------------------------------------------------------------------
" ExcelSetBg([color]): đổi màu nền cho cell tại con trỏ (Normal mode) hoặc
" toàn bộ cell trong vùng chọn (Visual mode, gọi qua :'<,'>ExcelSetBg).
" `color` là tên màu chuẩn (red/green/blue/yellow/orange/purple/gray/white/
" black) hoặc mã hex "#RRGGBB". Dùng "none" để xoá màu nền.
" ----------------------------------------------------------------------------
function! ExcelSetBg(color, line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    if s:ExcelRunStyleCmd('setbg', l:refs, a:color)
        echo 'Background color changed (' . len(l:refs) . ' cells): ' . join(l:refs, ', ') . ' -> ' . a:color
    endif
endfunction
" ----------------------------------------------------------------------------
" ExcelSetFg([color]): đổi màu chữ, tương tự ExcelSetBg.
" ----------------------------------------------------------------------------
function! ExcelSetFg(color, line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    if s:ExcelRunStyleCmd('setfg', l:refs, a:color)
        echo 'Font color changed (' . len(l:refs) . ' cells): ' . join(l:refs, ', ') . ' -> ' . a:color
    endif
endfunction
" ----------------------------------------------------------------------------
" ExcelBold([visual]): đảo trạng thái in đậm cho cell tại con trỏ hoặc toàn
" bộ vùng chọn. Mỗi cell được đảo ĐỘC LẬP (cell đang đậm sẽ tắt, cell đang
" không đậm sẽ bật) — giống đúng hành vi nút Bold trong Excel khi áp cho
" 1 vùng có cell trộn lẫn đậm/không đậm.
" ----------------------------------------------------------------------------
function! ExcelBold(line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    if s:ExcelRunStyleCmd('togglebold', l:refs, '')
        echo 'Bold toggled (' . len(l:refs) . ' cells): ' . join(l:refs, ', ')
    endif
endfunction
" ----------------------------------------------------------------------------
" ExcelItalic([visual]): đảo trạng thái in nghiêng, tương tự ExcelBold.
" ----------------------------------------------------------------------------
function! ExcelItalic(line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    if s:ExcelRunStyleCmd('toggleitalic', l:refs, '')
        echo 'Italic toggled (' . len(l:refs) . ' cells): ' . join(l:refs, ', ')
    endif
endfunction
" ----------------------------------------------------------------------------
" s:ExcelBoundingBoxRef(cell_refs): từ list cell ref ["B2","C3","A1"], tính
" ra "min_ref:max_ref" (vd "A1:C3") — bounding box bao trùm tất cả cell.
" Dùng để truyền 1 range duy nhất cho lệnh merge thay vì list cell rời.
" ----------------------------------------------------------------------------
function! s:ExcelBoundingBoxRef(cell_refs) abort
    if empty(a:cell_refs)
        return ''
    endif
    let l:min_row = 0
    let l:max_row = 0
    let l:min_col_letters = ''
    let l:max_col_letters = ''
    let l:min_col_n = 0
    let l:max_col_n = 0
    let l:first = 1
    for l:ref in a:cell_refs
        " Tách "B12" -> ("B", 12). Cột là phần chữ đầu, dòng là phần số sau.
        let l:m = matchlist(l:ref, '^\([A-Z]\+\)\(\d\+\)$')
        if empty(l:m)
            continue
        endif
        let l:letters = l:m[1]
        let l:row = str2nr(l:m[2])
        " Quy đổi cột chữ -> số: A=1, B=2, ..., Z=26, AA=27...
        let l:col_n = 0
        for l:ch in split(l:letters, '\zs')
            let l:col_n = l:col_n * 26 + (char2nr(l:ch) - char2nr('A') + 1)
        endfor
        if l:first
            let l:min_row = l:row
            let l:max_row = l:row
            let l:min_col_n = l:col_n
            let l:max_col_n = l:col_n
            let l:min_col_letters = l:letters
            let l:max_col_letters = l:letters
            let l:first = 0
        else
            if l:row < l:min_row | let l:min_row = l:row | endif
            if l:row > l:max_row | let l:max_row = l:row | endif
            if l:col_n < l:min_col_n
                let l:min_col_n = l:col_n
                let l:min_col_letters = l:letters
            endif
            if l:col_n > l:max_col_n
                let l:max_col_n = l:col_n
                let l:max_col_letters = l:letters
            endif
        endif
    endfor
    if l:first
        return ''
    endif
    return l:min_col_letters . l:min_row . ':' . l:max_col_letters . l:max_row
endfunction
" ----------------------------------------------------------------------------
" ExcelMerge(line1, line2): gộp các ô đã chọn (Visual mode) thành 1 vùng
" merge. Tính bounding box của Visual selection (min_row..max_row x
" min_col..max_col) rồi gọi binary mode 'merge'.
"
" Nếu gọi từ Normal mode (line1==line2 và không có visual selection thực
" sự), báo lỗi — vì merge 1 cell không có ý nghĩa.
" ----------------------------------------------------------------------------
function! ExcelMerge(line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    if len(l:refs) < 2
        echoerr 'Need to select at least 2 cells to merge (use Visual mode v/V/Ctrl-V)'
        return
    endif
    let l:bbox = s:ExcelBoundingBoxRef(l:refs)
    if empty(l:bbox)
        echoerr 'Could not determine merge range'
        return
    endif
    if !s:ExcelEdit('merge', l:bbox)
        return
    endif
    echo 'Merged range: ' . l:bbox
endfunction
" ----------------------------------------------------------------------------
" ExcelUnmerge(line1, line2): bỏ gộp 1 hoặc nhiều vùng merge.
" - Normal mode tại 1 ô trong vùng đã gộp: bỏ đúng vùng đó.
" - Visual mode: bỏ MỌI vùng merge giao với selection.
" ----------------------------------------------------------------------------
function! ExcelUnmerge(line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    " Với unmerge, ta truyền bounding box (nếu nhiều cell) hoặc cell đơn —
    " binary tự tìm và bỏ mọi merge giao với input đó.
    let l:input = len(l:refs) == 1 ? l:refs[0] : s:ExcelBoundingBoxRef(l:refs)
    if !s:ExcelEdit('unmerge', l:input)
        return
    endif
    echo 'Unmerged: ' . l:input
endfunction
" ----------------------------------------------------------------------------
" ExcelShowFormula(): bật/tắt mode hiển thị CÔNG THỨC ("=SUM(A1:A4)") ngay
" trong bảng thay vì giá trị đã tính — giống Ctrl+` trong Excel. Gọi lại
" lần 2 để quay về hiển thị giá trị bình thường. b:xlsx_show_formulas
" được lưu trên buffer nên giữ nguyên trạng thái qua mọi lần :w / đổi màu
" / merge... (mọi điểm reload đều đi qua s:ExcelReloadBuffer, tự đọc lại
" flag này mỗi lần).
"
" Khi mode đang BẬT, các cell có công thức hiển thị nguyên văn "=...".
" Sửa trực tiếp 1 trong các cell đó rồi :w hoạt động bình thường — vì nội
" dung hiển thị vẫn bắt đầu bằng "=", save_logic nhận diện y như khi gõ
" formula mới, không cần xử lý gì khác ở phía Rust.
" ----------------------------------------------------------------------------
function! ExcelShowFormula() abort
    if !exists('b:xlsx_file')
        echoerr 'This buffer is not an Excel file'
        return
    endif
    if !s:ExcelClean()
        return
    endif
    let b:xlsx_show_formulas = !get(b:, 'xlsx_show_formulas', 0)
    if !s:ExcelReloadBuffer(b:xlsx_sheet)
        " Lỗi -> rollback flag để lần gọi sau không bị kẹt ở trạng thái sai
        let b:xlsx_show_formulas = !b:xlsx_show_formulas
        return
    endif
    set nomodified
    echo b:xlsx_show_formulas ? 'Showing formulas' : 'Showing values'
endfunction
" ----------------------------------------------------------------------------
" ExcelApplyFormula(line1, line2): "Apply Formula" — tương đương kéo fill
" handle trong Excel. BẮT BUỘC gọi từ Visual mode (v/V/Ctrl-V), chọn 1
" vùng mà Ô ĐẦU TIÊN (trên cùng / bên trái nhất trong vùng) đang có công
" thức — ví dụ đang đứng ở B2 = "=B1+1", Visual chọn B2:B10 rồi gọi lệnh
" này: B3 sẽ tự thành "=B2+1", B4 thành "=B3+1", ... (mỗi ô dịch tham
" chiếu theo đúng độ lệch (dòng, cột) so với B2). Visual chọn ngang 1 dòng
" thì dịch theo cột tương tự. Visual chọn cả khối 2D cũng hoạt động vì độ
" lệch được tính riêng cho từng ô đích.
"
" Báo lỗi nếu: không ở Visual mode (chỉ có 1 ô), hoặc ô đầu tiên trong
" vùng chọn không có công thức sẵn.
" ----------------------------------------------------------------------------
function! ExcelApplyFormula(line1, line2) abort
    let l:refs = s:ExcelResolveTargetCells(a:line1, a:line2)
    if empty(l:refs)
        return
    endif
    if len(l:refs) < 2
        echoerr 'Cần Visual chọn ít nhất 2 ô: ô đầu (có công thức mẫu) + các ô áp dụng theo'
        return
    endif
    if !s:ExcelEdit('applyformula', join(l:refs, ','))
        return
    endif
    echo 'Applied formula from ' . l:refs[0] . ' to ' . (len(l:refs) - 1) . ' cell(s)'
endfunction
" ----------------------------------------------------------------------------
" ExcelColorComplete(): gợi ý tên màu chuẩn khi user gõ Tab ở tham số màu
" của :ExcelSetBg/:ExcelSetFg.
" ----------------------------------------------------------------------------
function! ExcelColorComplete(A, L, P) abort
    return filter(copy(s:excel_color_names), 'v:val =~? "^" . a:A')
endfunction
" ============================================================================
" USER-FACING
" ============================================================================
" ----------------------------------------------------------------------------
" Các lệnh thủ công (command) để người dùng gọi trực tiếp nếu cần:
"   :ExcelSave                  -> lưu buffer hiện tại ra file .xlsx
"   :ExcelSheets                 -> liệt kê tên các sheet
"   :ExcelSheetRename            -> đổi tên 1 sheet (qua menu chọn)
"   :ExcelSheetOpen <name>       -> mở/chuyển sang sheet <name> (hỗ trợ Tab complete)
"   :ExcelSheetAdd <name>        -> tạo sheet mới tên <name>
"   :ExcelSheetDelete <name>     -> xoá sheet <name> (hỗ trợ Tab complete)
"   :ExcelSetBg <color>          -> đổi màu nền cell tại con trỏ
"   :'<,'>ExcelSetBg <color>     -> đổi màu nền toàn bộ cell trong vùng chọn (Visual mode)
"   :ExcelSetFg <color>          -> đổi màu chữ cell tại con trỏ (hỗ trợ Visual mode như trên)
"   :ExcelBold                   -> đảo in đậm cell tại con trỏ (hỗ trợ Visual mode)
"   :ExcelItalic                 -> đảo in nghiêng cell tại con trỏ (hỗ trợ Visual mode)
"   :'<,'>ExcelMerge             -> GỘP các ô trong vùng Visual selection thành 1 ô
"                                  (yêu cầu Visual mode, ít nhất 2 ô; giá trị chỉ giữ
"                                  ở ô top-left, các ô khác bị xoá value — giống Excel)
"   :ExcelUnmerge                -> BỎ GỘP vùng chứa ô tại con trỏ
"   :'<,'>ExcelUnmerge           -> bỏ gộp mọi vùng giao với Visual selection
"   :ExcelGoto <ref>             -> nhảy con trỏ đến ô (vd :ExcelGoto B3); Tab để gợi ý
"
"   STATUSLINE: tự động hiển thị "<sheet> / <cell_ref>" ở thanh status —
"   thông tin này KHÔNG nằm trong buffer text nên không bị yank/copy theo,
"   thay thế tốt cho việc hiển thị tiêu đề cột A/B/C/... trong text.
"
"   Màu hợp lệ: red, green, blue, yellow, orange, purple, gray, white, black,
"   "#RRGGBB", hoặc "none" để xoá màu.
"   LƯU Ý: để chọn 1 vùng ô hình chữ nhật giống Excel (ví dụ B2:D5), nên
"   dùng Visual BLOCK mode (Ctrl-V rồi di chuyển) thay vì Visual thường (v)
"   — vì bảng hiển thị là text ASCII, Visual ký tự thường (v) trên dòng đầu
"   và dòng cuối sẽ chọn theo cột thay vì theo ô, có thể cuốn thêm ô không
"   mong muốn ở 2 đầu dòng. Visual Block (Ctrl-V) hoặc Visual dòng (V) đều
"   cho kết quả đúng như chọn vùng trong Excel.
" ----------------------------------------------------------------------------
command! ExcelBuild call ExcelBuild()
command! ExcelSave call ExcelSave()
command! ExcelSheets call ExcelSheets()
command! ExcelSheetRename call ExcelSheetRename()
command! -nargs=1 -complete=customlist,ExcelSheetComplete ExcelSheetOpen call ExcelSheetOpen(<q-args>)
command! -nargs=1 ExcelSheetAdd call ExcelSheetAdd(<q-args>)
command! -nargs=1 -complete=customlist,ExcelSheetComplete ExcelSheetDelete call ExcelSheetDelete(<q-args>)
command! -range -nargs=1 -complete=customlist,ExcelColorComplete ExcelSetBg call ExcelSetBg(<q-args>, <line1>, <line2>)
command! -range -nargs=1 -complete=customlist,ExcelColorComplete ExcelSetFg call ExcelSetFg(<q-args>, <line1>, <line2>)
command! -range ExcelBold call ExcelBold(<line1>, <line2>)
command! -range ExcelItalic call ExcelItalic(<line1>, <line2>)
command! -range ExcelMerge call ExcelMerge(<line1>, <line2>)
command! -range ExcelUnmerge call ExcelUnmerge(<line1>, <line2>)
command! ExcelShowFormula call ExcelShowFormula()
command! -range ExcelApplyFormula call ExcelApplyFormula(<line1>, <line2>)
command! -nargs=1 -complete=customlist,ExcelGotoComplete ExcelGoto call ExcelGoto(<q-args>)
