-- filter.lua : captions with Word fields (STYLEREF + SEQ), 1x1 tables for
-- code/images, full-width tables. Works on pandoc >= 3.0

local IMAGE_WIDTH = "13.5cm"   -- text width 14cm (A4 21cm - 4cm left - 3cm right) minus cell padding

-- label shown in the caption, and the SEQ identifier (no spaces allowed)
local LABEL = {
  image = { text = "Gambar",       seq = "Gambar" },
  code  = { text = "Kode Program", seq = "Kode"   },
  table = { text = "Tabel",        seq = "Tabel"  },
}

----------------------------------------------------------------- helpers
local function empty_caption()
  if pandoc.Caption then return pandoc.Caption() end
  return { long = {} }
end

local function make_cell(blocks)
  if pandoc.Cell then return pandoc.Cell(blocks) end
  return pandoc.TableCell(blocks)
end

local function make_1x1_table(cell_blocks, align)
  local row = pandoc.Row({ make_cell(cell_blocks) })
  local body
  if pandoc.TableBody then
    body = pandoc.TableBody({ row })
  else
    body = { attr = pandoc.Attr(), body = { row }, head = {}, row_head_columns = 0 }
  end
  local head = pandoc.TableHead and pandoc.TableHead({}) or { pandoc.Attr(), {} }
  local foot = pandoc.TableFoot and pandoc.TableFoot({}) or { pandoc.Attr(), {} }
  return pandoc.Table(empty_caption(), { { align or pandoc.AlignLeft, 1 } }, head, { body }, foot)
end

local function extract_single_image(inlines)
  local img = nil
  for _, item in ipairs(inlines) do
    if item.t == "Image" then
      if img ~= nil then return nil end
      img = item
    elseif item.t ~= "Space" and item.t ~= "SoftBreak" and item.t ~= "LineBreak" then
      return nil
    end
  end
  return img
end

local function image_table(img)
  local attr = img.attr
  if not attr.attributes["width"] then attr.attributes["width"] = IMAGE_WIDTH end
  attr.attributes["height"] = nil
  local clean = pandoc.Image({}, img.src, img.title, attr)
  return make_1x1_table({ pandoc.Plain({ clean }) }, pandoc.AlignCenter)
end

-- drop a hand-typed "Gambar 1." / "Tabel 2.1" prefix, the filter numbers captions itself
local function strip_prefix(inlines, label)
  local s = pandoc.utils.stringify(inlines)
  local prefix = s:match("^" .. label .. "%s+[%d%.]+%s*")
  if not prefix then return inlines end
  local out, removed = {}, 0
  for _, il in ipairs(inlines) do
    if removed < #prefix then
      removed = removed + #pandoc.utils.stringify(il)
    else
      table.insert(out, il)
    end
  end
  return out
end

------------------------------------------------- Word caption with fields
local BOLD = "<w:rPr><w:b/><w:bCs/></w:rPr>"

local function bold_text(t)
  return ('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'):format(BOLD, t)
end

local function field(instr, cached)
  return ('<w:r>%s<w:fldChar w:fldCharType="begin"/></w:r>'
    .. '<w:r>%s<w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
    .. '<w:r>%s<w:fldChar w:fldCharType="separate"/></w:r>'
    .. '<w:r>%s<w:t>%s</w:t></w:r>'
    .. '<w:r>%s<w:fldChar w:fldCharType="end"/></w:r>'):format(BOLD, BOLD, instr, BOLD, BOLD, cached, BOLD)
end

-- "Gambar {STYLEREF 1 \s}.{SEQ Gambar \* ARABIC \s 1} Title"
local function caption_block(kind, inlines, chapter, n, style)
  local lab = LABEL[kind]
  local numbering = bold_text(lab.text .. " ")
    .. field([[STYLEREF 1 \s]], tostring(chapter))
    .. bold_text(".")
    .. field("SEQ " .. lab.seq .. [[ \* ARABIC \s 1]], tostring(n))
  local content = { pandoc.RawInline("openxml", numbering), pandoc.Space() }
  for _, il in ipairs(strip_prefix(inlines, lab.text)) do table.insert(content, il) end
  return pandoc.Div({ pandoc.Para(content) }, pandoc.Attr("", {}, { ["custom-style"] = style }))
end

------------------------------------------------------------ cover + TOC
local function raw(xml) return pandoc.RawBlock("openxml", xml) end
local function esc(t)
  return (t:gsub("&", "&amp;"):gsub("<", "&lt;"):gsub(">", "&gt;"))
end
local function mstr(v) if v == nil then return nil end return pandoc.utils.stringify(v) end

local PAGE_BREAK = [[<w:p><w:r><w:br w:type="page"/></w:r></w:p>]]
local EMPTY      = [[<w:p><w:pPr><w:pStyle w:val="CoverText"/></w:pPr></w:p>]]

local function styled(text, style)
  return pandoc.Div({ pandoc.Para({ pandoc.Str(text) }) },
                    pandoc.Attr("", {}, { ["custom-style"] = style }))
end

local function students_table(list)
  local none = "<w:%s w:val=\"none\" w:sz=\"0\" w:space=\"0\" w:color=\"auto\"/>"
  local borders = ""
  for _, side in ipairs({ "top", "left", "bottom", "right", "insideH", "insideV" }) do
    borders = borders .. none:format(side)
  end
  local rows = {}
  for _, st in ipairs(list) do
    local name = esc(mstr(st.name) or "")
    local nim  = esc(mstr(st.nim) or "")
    rows[#rows + 1] =
      '<w:tr><w:trPr><w:jc w:val="center"/></w:trPr>'
      .. '<w:tc><w:tcPr><w:tcW w:w="3823" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:pStyle w:val="CoverName"/></w:pPr>'
      .. '<w:r><w:t xml:space="preserve">' .. name .. '</w:t></w:r></w:p></w:tc>'
      .. '<w:tc><w:tcPr><w:tcW w:w="1417" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:pStyle w:val="CoverNim"/></w:pPr>'
      .. '<w:r><w:t xml:space="preserve">' .. nim .. '</w:t></w:r></w:p></w:tc></w:tr>'
  end
  return raw('<w:tbl><w:tblPr><w:tblW w:w="5240" w:type="dxa"/><w:jc w:val="center"/>'
    .. '<w:tblBorders>' .. borders .. '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>'
    .. '<w:tblGrid><w:gridCol w:w="3823"/><w:gridCol w:w="1417"/></w:tblGrid>'
    .. table.concat(rows) .. '</w:tbl>')
end

-- The title paragraph itself is written by pandoc (style "Title") from `title:`.
local function cover_blocks(meta)
  local b = {}
  local function add(x) table.insert(b, x) end
  local function empty(n) for _ = 1, n do add(raw(EMPTY)) end end

  empty(2)
  local logo = mstr(meta.logo) or "assets/logo.png"
  local img = pandoc.Image({}, logo, "", pandoc.Attr("", {}, { width = "6cm" }))
  add(pandoc.Div({ pandoc.Plain({ img }) }, pandoc.Attr("", {}, { ["custom-style"] = "Cover Text" })))
  empty(2)

  local sup = mstr(meta.supervisor)
  if sup then
    add(styled("Dosen pembimbing:", "Cover Text"))
    add(styled(sup, "Cover Small"))
    empty(2)
  end

  local list = meta.students
  if list then
    if list.name then list = { list } end        -- a single map instead of a list
    add(styled("Oleh:", "Cover Text"))
    add(students_table(list))
    empty(6)
  end

  -- footer: `cover_footer:` list, up to 4 lines. Without it, the classic four lines.
  local footer = {}
  if meta.cover_footer then
    local cf = meta.cover_footer
    if cf.t == "MetaInlines" or cf.t == "MetaString" then cf = { cf } end
    for _, item in ipairs(cf) do
      if #footer < 4 then table.insert(footer, mstr(item)) end
    end
  else
    footer = {
      mstr(meta.program)    or "PROGRAM STUDI SARJANA TEKNOLOGI INFORMASI",
      mstr(meta.faculty)    or "FAKULTAS TEKNIK",
      mstr(meta.university) or "UNIVERSITAS UDAYANA",
    }
    local year = mstr(meta.year)
    if year then table.insert(footer, year) end
  end
  for _, line in ipairs(footer) do add(styled(line, "Cover Bold")) end
  add(raw(PAGE_BREAK))
  return b
end

local function toc_blocks(meta)
  local title = esc(mstr(meta.daftar_isi_title) or "DAFTAR ISI")
  return {
    raw('<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:t>' .. title .. '</w:t></w:r></w:p>'
      .. '<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
      .. '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
      .. '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
      .. '<w:r><w:t>Klik kanan di sini, lalu pilih Update Field.</w:t></w:r>'
      .. '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'),
    raw(PAGE_BREAK),
  }
end

local function page_break()
  return raw(PAGE_BREAK)
end

local function is_tex_newpage(format, text)
  return (format == "tex" or format == "latex")
    and (text:match("^%s*\\newpage%s*$") or text:match("^%s*\\pagebreak%s*$")) ~= nil
end

local function extract_single_newpage(inlines)
  local found = false
  for _, item in ipairs(inlines) do
    if item.t == "RawInline" and is_tex_newpage(item.format, item.text) then
      if found then return false end
      found = true
    elseif item.t ~= "Space" and item.t ~= "SoftBreak" and item.t ~= "LineBreak" then
      return false
    end
  end
  return found
end

local function replace_inline_newpage(blk)
  return blk:walk({
    RawInline = function(el)
      if is_tex_newpage(el.format, el.text) then
        return pandoc.RawInline("openxml", '<w:r><w:br w:type="page"/></w:r>')
      end
    end
  })
end

------------------------------------------------------------------- main
-- one empty paragraph in Normal style
local SPACER = [[<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>]]

function Pandoc(doc)
  local out, chapter, counter = {}, 0, {}
  local last_is_spacer = false
  local last_level = nil
  local after_table = false

  local function push(b)
    table.insert(out, b)
    last_is_spacer = false
  end
  -- never stack two spacers
  local function spacer()
    if not last_is_spacer then
      table.insert(out, pandoc.RawBlock("openxml", SPACER))
      last_is_spacer = true
    end
  end
  local function nxt(kind)
    counter[kind] = (counter[kind] or 0) + 1
    return counter[kind]
  end

  for i, blk in ipairs(doc.blocks) do
    local prev_was_table = after_table
    after_table = false
    if blk.t == "Header" then
      if blk.level == 1 and not blk.classes:includes("unnumbered") then
        chapter = chapter + 1
        counter = {}
      end
      -- blank line BEFORE a header unless it is a child (deeper) of the previous header:
      --   # -> ## -> ###      no gap
      --   ## ... ##, ## ... #  one empty Normal line (also when paragraphs sit in between)
      if last_level and blk.level <= last_level then
        spacer()
      end
      last_level = blk.level
      if blk.level == 1 and blk.classes:includes("unnumbered") then
        -- {- .center} / {- align=center}; no option = plain "Heading 1 Unnumbered"
        local style = "Heading 1 Unnumbered"
        local align = blk.attributes["align"]
        if blk.classes:includes("center") or align == "center" then
          style = "Heading 1 Unnumbered Center"
        end
        push(pandoc.Div({ pandoc.Para(blk.content) },
                        pandoc.Attr(blk.identifier, {}, { ["custom-style"] = style })))
      else
        push(blk)
      end

    elseif blk.t == "CodeBlock" then
      local cap = blk.attributes["caption"]
      blk.attributes["caption"] = nil
      spacer()
      push(make_1x1_table({ blk }))
      if cap and cap ~= "" then
        push(caption_block("code", { pandoc.Str(cap) }, chapter, nxt("code"), "Caption"))
      end

    elseif blk.t == "Para" and extract_single_image(blk.content) then
      local img = extract_single_image(blk.content)
      spacer()
      push(image_table(img))
      if #img.caption > 0 then
        push(caption_block("image", img.caption, chapter, nxt("image"), "Caption"))
      end

    elseif blk.t == "Figure" then
      local img
      for _, b in ipairs(blk.content) do
        if b.t == "Plain" or b.t == "Para" then img = img or extract_single_image(b.content) end
      end
      if img then
        spacer()
        push(image_table(img))
        for _, cb in ipairs(blk.caption.long) do
          if cb.t == "Plain" or cb.t == "Para" then
            push(caption_block("image", cb.content, chapter, nxt("image"), "Caption"))
            break
          end
        end
      else
        push(blk)
      end

    elseif blk.t == "Table" then
      spacer()
      -- caption ABOVE the table, left aligned
      for _, cb in ipairs(blk.caption.long or {}) do
        if cb.t == "Plain" or cb.t == "Para" then
          push(caption_block("table", cb.content, chapter, nxt("table"), "Table Caption"))
          break
        end
      end
      blk.caption = empty_caption()
      local n = #blk.colspecs
      if n > 1 then
        local specs = {}
        for j, cs in ipairs(blk.colspecs) do specs[j] = { cs[1], 1 / n } end
        blk.colspecs = specs
      end
      push(blk)
      after_table = true

    elseif blk.t == "RawBlock" and is_tex_newpage(blk.format, blk.text) then
      push(page_break())
      last_level = nil

    elseif blk.t == "Para" and extract_single_newpage(blk.content) then
      push(page_break())
      last_level = nil

    elseif blk.t == "BulletList" or blk.t == "OrderedList" then
      -- Plain items would get the table-cell style "Compact"; Para gets the normal body style
      push(blk:walk({ Plain = function(p) return pandoc.Para(p.content) end }))

    else
      blk = replace_inline_newpage(blk)
      if prev_was_table and blk.t == "Para" then
        -- first paragraph after a table: 1.5 lines space before ("After Table" style)
        push(pandoc.Div({ blk }, pandoc.Attr("", {}, { ["custom-style"] = "After Table" })))
      else
        push(blk)
      end
    end
  end
  local final = {}
  local meta = doc.meta
  local use_cover = not (meta.cover and meta.cover == false)
  if use_cover and (meta.students or meta.supervisor) then
    meta.author = nil                      -- cover prints the names itself
    for _, x in ipairs(cover_blocks(meta)) do table.insert(final, x) end
  end
  if meta.daftar_isi and meta.daftar_isi ~= false then
    for _, x in ipairs(toc_blocks(meta)) do table.insert(final, x) end
  end
  for _, x in ipairs(out) do table.insert(final, x) end
  doc.blocks = final
  doc.meta = meta
  return doc
end
