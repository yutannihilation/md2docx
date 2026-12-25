-- Makes Quarto 2 (q2) write Word documents that look like mdd's output.
-- Use it together with mdd-reference.docx:
--
--   format:
--     docx:
--       reference-doc: mdd-reference.docx
--   filters:
--     - quarto      # mdd.lua must come after this entry
--     - mdd.lua
--
-- Do not set number-sections: Word numbers the headings through their styles.
--
-- Fonts, sizes and indents are defined by the styles in mdd-reference.docx. This
-- filter handles the rest: tables and code blocks (including their borders),
-- numbered captions, and text rules.

if not FORMAT:match('docx') then
  return {}
end

-- Before the "quarto" entry, q2 runs filters without pandoc.image and with
-- cross-references still unresolved.
if not pandoc.image then
  error('mdd.lua must be listed after "quarto" in filters:')
end

-- Text width in twips: page width 11906 minus the left and right margins (1701 each).
-- Change it together with the margins in mdd-reference.docx.
local BODY_WIDTH = 8504

local convert_blocks -- defined below; lists, tables and divs call it recursively

-- True while the last thing written is a table (see code_block).
local after_table = false
local counters = { Table = 0, Figure = 0 }
-- Cross-reference id -> label such as "表1".
local labels = {}

---------------------------------------------------------------------------
-- OpenXML helpers
---------------------------------------------------------------------------

local function escape(s)
  return (s:gsub('[&<>"]', { ['&'] = '&amp;', ['<'] = '&lt;', ['>'] = '&gt;', ['"'] = '&quot;' }))
end

-- Word derives a style id from the style name by removing the spaces.
local function style_id(name)
  return (name:gsub(' ', ''))
end

local function block_xml(xml)
  return pandoc.RawBlock('openxml', xml)
end

local function text_xml(s)
  return '<w:t xml:space="preserve">' .. escape(s) .. '</w:t>'
end

-- Runs are written as raw XML because pandoc adds an East Asian font hint to its
-- own runs, which changes the font of symbols such as "→" and "①".
local function run(content, char_style)
  local props = char_style and '<w:rPr><w:rStyle w:val="' .. style_id(char_style) .. '" /></w:rPr>' or ''
  return pandoc.RawInline('openxml', '<w:r>' .. props .. content .. '</w:r>')
end

-- Without a paragraph in between, Word joins two tables into one.
local function separate_tables(out)
  if after_table then
    out:insert(block_xml('<w:p><w:pPr><w:rPr><w:sz w:val="8" /><w:szCs w:val="8" /></w:rPr></w:pPr></w:p>'))
  end
end

local function paragraph(style, inlines)
  if #inlines == 0 then
    -- pandoc drops empty paragraphs, but a table cell needs one.
    return block_xml('<w:p><w:pPr><w:pStyle w:val="' .. style_id(style) .. '" /></w:pPr></w:p>')
  end
  return pandoc.Div({ pandoc.Para(inlines) }, pandoc.Attr('', {}, { ['custom-style'] = style }))
end

---------------------------------------------------------------------------
-- Text
---------------------------------------------------------------------------

local function is_ascii(c)
  return c > 0x20 and c < 0x7F
end

local function is_japanese(c)
  return (c >= 0x3000 and c <= 0x30FF) -- CJK symbols, hiragana, katakana
    or (c >= 0x3400 and c <= 0x4DBF)
    or (c >= 0x4E00 and c <= 0x9FFF)
    or (c >= 0xFF00 and c <= 0xFFEF)
end

-- Same as process_text in mdd: drop a space between ASCII and Japanese characters.
local function remove_spaces(s)
  local chars = {}
  for _, c in utf8.codes(s) do
    chars[#chars + 1] = c
  end
  local out = {}
  for i, c in ipairs(chars) do
    local prev, next = chars[i - 1], chars[i + 1]
    local drop = c == 0x20 and prev and next
      and ((is_ascii(prev) and is_japanese(next)) or (is_japanese(prev) and is_ascii(next)))
    if not drop then
      out[#out + 1] = utf8.char(c)
    end
  end
  return table.concat(out)
end

-- The Markdown source, or nil when it cannot be found. q2 does not pass its path, but
-- the document's directory is in the resource path and the output has the same name.
local function read_source()
  local stem = pandoc.path.split_extension(pandoc.path.filename(PANDOC_STATE.output_file or ''))
  for _, directory in ipairs(PANDOC_STATE.resource_path) do
    for _, extension in ipairs({ '.qmd', '.md' }) do
      local file = io.open(pandoc.path.join({ directory, stem .. extension }))
      if file then
        -- Leave out lines such as "---" and "|---|---|", which are not dashes in the text,
        -- and escapes. The spaces allow searching for whole words.
        local text = file:read('a'):gsub('[^\r\n]+', function(line)
          return line:match('^[%s|:%-]+$') and line:find('---', 1, true) and '' or nil
        end)
        file:close()
        return ' ' .. text:gsub('\\(%p)', '%1'):gsub('%s+', ' ') .. ' '
      end
    end
  end
end

local source = read_source()
local warned = false
local TYPED = { ['–'] = '--', ['—'] = '---', ['…'] = '...', ['’'] = "'" }

local function only_plain(typed, word)
  return source:find(typed, 1, true) and not source:find(word, 1, true)
end

-- q2 always turns --, ---, ... and ' into typographic characters, but mdd keeps them.
-- Undo that for a word if only the plain spelling appears in the source, either anywhere
-- or between spaces. The second test tells "a -- b" from "1–3".
local function restore_typed(word)
  local typed = word:gsub('\xE2\x80[\x93\x94\x99\xA6]', TYPED)
  if typed == word then
    return word
  end
  if not source then
    if not warned then
      pandoc.log.warn('mdd.lua: the source file was not found, so "--", "..." and "\'" stay converted. '
        .. 'Give the output the same name as the source.')
      warned = true
    end
    return word
  end
  if only_plain(typed, word) or only_plain(' ' .. typed .. ' ', ' ' .. word .. ' ') then
    return typed
  end
  return word
end

local QUOTE = { DoubleQuote = '"', SingleQuote = "'" }

-- Same as to_plain_text in mdd.
local function plain_text(inlines)
  local out = {}
  for _, el in ipairs(inlines) do
    if el.t == 'Str' then
      out[#out + 1] = restore_typed(el.text)
    elseif el.t == 'Space' then
      out[#out + 1] = ' '
    elseif el.t == 'Code' then
      out[#out + 1] = '「' .. el.text .. '」'
    elseif el.t == 'Quoted' then
      local q = QUOTE[el.quotetype]
      out[#out + 1] = q .. plain_text(el.content) .. q
    elseif el.t ~= 'Note' and el.content then
      out[#out + 1] = plain_text(el.content)
    end
  end
  return table.concat(out)
end

-- Takes the images out of a paragraph, because mdd shows every image as a figure of its own.
local function take_images(inlines)
  local images = pandoc.List()
  local rest = pandoc.Inlines(inlines):walk({
    traverse = 'topdown',
    Image = function(img)
      images:insert(img)
      return {}
    end,
    Note = function(note)
      return note, false
    end,
  })
  return rest, images
end

local function is_text_only(inlines)
  local text_only = true
  local function found()
    text_only = false
  end
  pandoc.Inlines(inlines):walk({ Image = found, Math = found, Note = found })
  return text_only
end

local function is_reference(el)
  return el.t == 'Link' and el.classes:includes('quarto-xref')
end

-- The label is filled in by relabel once all captions are numbered.
local function reference(link, char_style)
  link.attributes['char-style'] = char_style
  link.content = { run(text_xml(plain_text(link.content)), char_style) }
  return link
end

-- mdd prints bold, italic and strikethrough as normal text.
local UNWRAP = { Strong = true, Emph = true, Strikeout = true, Underline = true }

local convert_inlines
convert_inlines = function(inlines, char_style)
  local out = pandoc.List()
  local buffer = {}

  local function flush()
    if #buffer > 0 then
      out:insert(run(text_xml(remove_spaces(table.concat(buffer))), char_style))
      buffer = {}
    end
  end

  local function add(list)
    for _, el in ipairs(list) do
      if el.t == 'Str' then
        buffer[#buffer + 1] = restore_typed(el.text)
      elseif el.t == 'Space' then
        buffer[#buffer + 1] = ' '
      elseif el.t == 'Quoted' then
        buffer[#buffer + 1] = QUOTE[el.quotetype]
        add(el.content)
        buffer[#buffer + 1] = QUOTE[el.quotetype]
      else
        flush()
        if el.t == 'SoftBreak' then
          out:insert(run(text_xml(' '), char_style))
        elseif el.t == 'LineBreak' then
          out:insert(run('<w:br />'))
        elseif el.t == 'Code' then
          out:insert(run(text_xml('「' .. el.text .. '」'), char_style))
        elseif UNWRAP[el.t] then
          add(el.content)
          flush()
        elseif is_reference(el) then
          out:insert(reference(el, char_style))
        elseif el.t == 'Link' then
          if is_text_only(el.content) then
            local label = plain_text(el.content)
            el.content = { run(text_xml(remove_spaces(label ~= '' and label or el.target)), char_style) }
          else
            el.content = convert_inlines(el.content, char_style)
          end
          out:insert(el)
        elseif el.t == 'Span' then
          el.content = convert_inlines(el.content, char_style)
          out:insert(el)
        else
          out:insert(el) -- math, footnotes, inline images, raw XML
        end
      end
    end
  end

  add(inlines)
  flush()
  return out
end

---------------------------------------------------------------------------
-- Headings and caption text
---------------------------------------------------------------------------

-- Word numbers the headings, so a number typed in the text is removed, as mdd does.
local TYPED_NUMBER = {
  '^%d+%s+(.*)$',
  '^%d+%.%d+%s+(.*)$',
  '^%d+%.%d+%.%d+%s+(.*)$',
  '^%(%d+%)%s*(.*)$',
}

local function strip_number(level, text)
  if level == 5 then
    local first = text ~= '' and utf8.codepoint(text) or 0
    if first >= 0x2460 and first <= 0x2473 then -- ① to ⑳
      return (text:sub(utf8.offset(text, 2)):gsub('^%s+', ''))
    end
    return text
  end
  return TYPED_NUMBER[level] and text:match(TYPED_NUMBER[level]) or text
end

-- mdd drops links and line breaks here and keeps all other spaces. For a heading, pass
-- its level to remove the typed number.
local function convert_title(inlines, char_style, level)
  local out = pandoc.List()
  local buffer = ''
  local at_start = true

  local function flush()
    if at_start and level then
      buffer = strip_number(level, (buffer:gsub('^%s+', '')))
    end
    at_start = false
    if buffer ~= '' then
      out:insert(run(text_xml(buffer), char_style))
      buffer = ''
    end
  end

  local function add(list)
    for _, el in ipairs(list) do
      if is_reference(el) then
        flush()
        out:insert(reference(el, char_style))
      elseif el.t == 'Quoted' then
        buffer = buffer .. QUOTE[el.quotetype]
        add(el.content)
        buffer = buffer .. QUOTE[el.quotetype]
      elseif el.t == 'Note' or el.t == 'Math' or el.t == 'Cite' or el.t == 'RawInline' or el.t == 'Image' then
        flush()
        out:insert(el)
      elseif el.content then
        add(el.content)
      else
        buffer = buffer .. plain_text({ el })
      end
    end
  end

  add(inlines)
  buffer = buffer:gsub('%s+$', '')
  flush()
  return out
end

---------------------------------------------------------------------------
-- Captions and figures
---------------------------------------------------------------------------

-- "表N" or "図N", where N is a Word SEQ field.
local function caption(kind, id, title)
  local prefix = kind == 'Table' and '表' or '図'
  local para_style = kind == 'Table' and 'Table Caption' or 'Image Caption'
  local char_style = kind == 'Table' and 'Mdd Table Caption Char' or nil

  counters[kind] = counters[kind] + 1
  local number = tostring(counters[kind])
  if id ~= '' then
    labels[id] = prefix .. number
  end

  local inlines = pandoc.List({
    run(text_xml(prefix), char_style),
    run('<w:fldChar w:fldCharType="begin" />', char_style),
    run('<w:instrText xml:space="preserve"> SEQ ' .. kind .. ' \\* ARABIC </w:instrText>', char_style),
    run('<w:fldChar w:fldCharType="separate" />', char_style),
    run(text_xml(number), char_style),
    run('<w:fldChar w:fldCharType="end" />', char_style),
  })
  if #title > 0 then
    inlines:insert(run(text_xml(' '), char_style))
    inlines:extend(convert_title(title, char_style))
  end
  return paragraph(para_style, inlines)
end

local function image(out, img, id, title)
  after_table = false
  local found, _, data = pcall(pandoc.mediabag.fetch, img.src)
  if not found or not data then
    out:insert(paragraph('Normal', { run(text_xml('[画像: ' .. plain_text(title) .. ']')) }))
    return
  end
  -- mdd shows images at 96 dpi whatever the file says. pandoc shrinks wide ones to fit.
  if not img.attributes.width and not img.attributes.height then
    local ok, size = pcall(pandoc.image.size, data)
    if ok then
      img.attributes.width = size.width .. 'px'
    end
  end
  out:insert(paragraph('Captioned Figure', { img }))
  out:insert(caption('Figure', id, title))
end

local function images_as_figures(out, images)
  for _, img in ipairs(images) do
    image(out, img, '', img.caption)
  end
end

---------------------------------------------------------------------------
-- Tables
---------------------------------------------------------------------------

local function column_widths(count)
  local widths = {}
  for i = 1, count do
    widths[i] = BODY_WIDTH // count + (i <= BODY_WIDTH % count and 1 or 0)
  end
  return widths
end

-- Borders and padding are written on each table, as mdd does, because some viewers
-- (macOS Quick Look, for example) ignore borders that come from a table style.
local function table_format(border_size, sides, vertical_padding, horizontal_padding)
  local borders, padding = {}, {}
  for i, side in ipairs(sides) do
    borders[i] = '<w:' .. side .. ' w:val="single" w:sz="' .. border_size .. '" w:space="0" w:color="000000" />'
  end
  for i, side in ipairs({ 'top', 'left', 'bottom', 'right' }) do
    local size = i % 2 == 1 and vertical_padding or horizontal_padding
    padding[i] = '<w:' .. side .. ' w:w="' .. size .. '" w:type="dxa" />'
  end
  return '<w:tblBorders>' .. table.concat(borders) .. '</w:tblBorders><w:tblLayout w:type="fixed" />'
    .. '<w:tblCellMar>' .. table.concat(padding) .. '</w:tblCellMar>'
end

local DATA_TABLE = table_format(2, { 'top', 'left', 'bottom', 'right', 'insideH', 'insideV' }, 80, 80)
local CODE_TABLE = table_format(4, { 'top', 'left', 'bottom', 'right' }, 20, 100)

local function table_start(format, widths)
  local grid = {}
  for i, w in ipairs(widths) do
    grid[i] = '<w:gridCol w:w="' .. w .. '" />'
  end
  return '<w:tbl><w:tblPr><w:tblStyle w:val="TableNormal" />'
    .. '<w:tblW w:w="5000" w:type="pct" /><w:jc w:val="center" />' .. format
    .. '</w:tblPr><w:tblGrid>' .. table.concat(grid) .. '</w:tblGrid>'
end

local BODY_STYLE = {
  AlignCenter = 'Mdd Table Body Center',
  AlignRight = 'Mdd Table Body Right',
}

local function table_cell(out, cell, width, para_style, char_style)
  out:insert(block_xml('<w:tc><w:tcPr><w:tcW w:w="' .. width .. '" w:type="dxa" />'
    .. '<w:vAlign w:val="center" /></w:tcPr>'))
  after_table = false
  for _, b in ipairs(cell.contents) do
    if b.t == 'Plain' or b.t == 'Para' then
      out:insert(paragraph(para_style, convert_inlines(b.content, char_style)))
      after_table = false
    else
      out:extend(convert_blocks({ b }))
    end
  end
  -- Word requires every cell to end with a paragraph.
  if #cell.contents == 0 or after_table then
    out:insert(paragraph(para_style, {}))
  end
  out:insert(block_xml('</w:tc>'))
end

local function all_rows(tbl)
  local rows = pandoc.List()
  rows:extend(tbl.head.rows)
  for _, body in ipairs(tbl.bodies) do
    rows:extend(body.head)
    rows:extend(body.body)
  end
  rows:extend(tbl.foot.rows)
  return rows
end

local function has_merged_cells(rows)
  return rows:find_if(function(row)
    return row.cells:find_if(function(cell)
      return cell.row_span > 1 or cell.col_span > 1
    end) ~= nil
  end) ~= nil
end

local function data_table(out, tbl, id, title)
  local rows = all_rows(tbl)
  out:insert(caption('Table', id, title))
  if has_merged_cells(rows) then
    -- mdd has no merged cells, so leave the layout of these tables to pandoc.
    tbl.caption = { long = {} }
    out:insert(tbl)
    after_table = true
    return
  end

  local widths = column_widths(#tbl.colspecs)
  out:insert(block_xml(table_start(DATA_TABLE, widths)))
  for r, row in ipairs(rows) do
    local header = r <= #tbl.head.rows
    out:insert(block_xml('<w:tr><w:trPr><w:cantSplit /></w:trPr>'))
    for c, cell in ipairs(row.cells) do
      if header then
        table_cell(out, cell, widths[c], 'Mdd Table Header', 'Mdd Table Header Char')
      else
        local align = cell.alignment ~= 'AlignDefault' and cell.alignment or tbl.colspecs[c][1]
        table_cell(out, cell, widths[c], BODY_STYLE[align] or 'Mdd Table Body', 'Mdd Table Body Char')
      end
    end
    out:insert(block_xml('</w:tr>'))
  end
  out:insert(block_xml('</w:tbl>'))
  after_table = true
end

-- Quarto wraps a figure or table that has a #fig- or #tbl- id in a one-cell table.
-- Returns the Div inside that wrapper, or nil for any other table.
local function crossref_float(tbl)
  local rows = all_rows(tbl)
  local cell = #rows == 1 and #rows[1].cells == 1 and rows[1].cells[1]
  local div = cell and #cell.contents == 1 and cell.contents[1]
  if div and div.t == 'Div' and (div.identifier:match('^fig%-') or div.identifier:match('^tbl%-')) then
    return div
  end
end

-- Quarto also uses tables without a header to place figures. mdd has no such layout.
local function is_layout(tbl)
  local found = false
  for _, row in ipairs(#tbl.head.rows == 0 and all_rows(tbl) or {}) do
    for _, cell in ipairs(row.cells) do
      for _, b in ipairs(cell.contents) do
        found = found or b.t == 'Div' or b.t == 'Figure' or b.t == 'Table'
      end
    end
  end
  return found
end

-- The caption that Quarto writes is raw XML, "Table", a no-break space, "1", a
-- delimiter, a space, and the text. Returns the text, or nil for other blocks.
local function crossref_title(block)
  local first = block.t == 'Para' and block.content[1]
  if not first or first.t ~= 'RawInline' then
    return nil
  end
  local title = pandoc.List()
  local label, text = false, false
  for _, el in ipairs(block.content) do
    if text then
      title:insert(el)
    elseif el.t == 'Str' and el.text == '\u{A0}' then
      label = true
    elseif label and el.t == 'Space' then
      text = true
    end
  end
  return title
end

-- Converts a numbered float that holds one table or one image. Returns false for
-- anything else, such as subfigures.
local function convert_float(out, div)
  local content, title
  for _, b in ipairs(div.content) do
    local found = crossref_title(b)
    if found then
      title = found
    elseif content then
      return false
    else
      content = b
    end
  end
  if not content then
    return false
  end

  local rest, images = nil, {}
  if content.t == 'Plain' or content.t == 'Para' then
    rest, images = take_images(content.content)
  end
  local is_image = #images == 1 and #rest == 0
  if not is_image and content.t ~= 'Table' then
    return false
  end

  -- An empty Div keeps the bookmark that the references link to.
  out:insert(pandoc.Div({}, pandoc.Attr(div.identifier)))
  if is_image then
    image(out, images[1], div.identifier, title or {})
  else
    data_table(out, content, div.identifier, title or {})
  end
  return true
end

local function convert_table(out, tbl)
  local div = crossref_float(tbl)
  if div and convert_float(out, div) then
    return
  end
  if is_layout(tbl) then
    separate_tables(out)
    out:insert(tbl)
    after_table = true
  else
    data_table(out, tbl, '', pandoc.utils.blocks_to_inlines(tbl.caption.long))
  end
end

---------------------------------------------------------------------------
-- Code blocks
---------------------------------------------------------------------------

local function code_block(out, el)
  if el.text == '' then
    return
  end
  separate_tables(out)
  local lines = {}
  for line in (el.text .. '\n'):gmatch('(.-)\r?\n') do
    lines[#lines + 1] = text_xml(line)
  end
  out:insert(block_xml(table_start(CODE_TABLE, { BODY_WIDTH })
    .. '<w:tr><w:tc><w:tcPr><w:tcW w:w="' .. BODY_WIDTH .. '" w:type="dxa" />'
    .. '<w:shd w:val="clear" w:color="auto" w:fill="F5F5F5" /></w:tcPr>'
    .. '<w:p><w:pPr><w:pStyle w:val="MddCode" /></w:pPr>'
    .. '<w:r><w:rPr><w:rStyle w:val="MddCodeChar" /></w:rPr>' .. table.concat(lines, '<w:br />') .. '</w:r>'
    .. '</w:p></w:tc></w:tr></w:tbl>'))
  after_table = true
end

---------------------------------------------------------------------------
-- Lists
---------------------------------------------------------------------------

local function numbered_style(name, level, max)
  level = math.min(level, max)
  return level == 1 and name or name .. ' ' .. level
end

local function convert_list(out, list, level)
  for i, item in ipairs(list.content) do
    local ordered = list.t == 'OrderedList'
    local style, inlines
    if ordered then
      style = numbered_style('List Number', level, 5)
      inlines = pandoc.List({ run(text_xml((list.start + i - 1) .. '. ')) })
    else
      style = numbered_style('List Bullet', level, 3)
      inlines = pandoc.List()
    end

    local first = item[1]
    local has_text = first and (first.t == 'Plain' or first.t == 'Para')
    local images = {}
    if has_text then
      local rest
      rest, images = take_images(first.content)
      inlines:extend(convert_inlines(rest))
    end
    out:insert(paragraph(style, inlines))
    after_table = false
    images_as_figures(out, images)

    for j = has_text and 2 or 1, #item do
      local child = item[j]
      if child.t == 'BulletList' or child.t == 'OrderedList' then
        convert_list(out, child, level + 1)
      else
        out:extend(convert_blocks({ child }))
      end
    end
  end
end

---------------------------------------------------------------------------
-- Blocks
---------------------------------------------------------------------------

local function convert_paragraph(out, el)
  -- Quarto puts a paragraph with a single space around figures, tables and callouts.
  if #el.content == 1 and el.content[1].t == 'Str' and el.content[1].text == ' ' then
    return
  end
  if plain_text(el.content) == '\\pagebreak' then
    out:insert(block_xml('<w:p><w:r><w:br w:type="page" /></w:r></w:p>'))
    after_table = false
    return
  end

  -- Paragraphs that Quarto built itself, such as callout titles with an icon, start
  -- with raw XML and keep their images.
  local first = el.content[1]
  if not (first and first.t == 'RawInline') then
    local rest, images = take_images(el.content)
    images_as_figures(out, images)
    if #rest == 0 then
      return
    end
    el.content = rest
  end
  el.content = convert_inlines(el.content)
  -- Like mdd, keep the empty paragraph that is left where a bold image was.
  out:insert(#el.content > 0 and el or paragraph('Body Text', {}))
  after_table = false
end

local function convert_figure(out, el)
  local images = pandoc.List()
  pandoc.Blocks(el.content):walk({ Image = function(i) images:insert(i) end })
  if #images == 1 then
    image(out, images[1], el.identifier, pandoc.utils.blocks_to_inlines(el.caption.long))
  else
    out:insert(el)
    after_table = false
  end
end

convert_blocks = function(blocks)
  local out = pandoc.List()
  for _, el in ipairs(blocks) do
    if el.t == 'Para' or el.t == 'Plain' then
      convert_paragraph(out, el)
    elseif el.t == 'Header' then
      local rest, images = take_images(el.content)
      images_as_figures(out, images)
      el.content = convert_title(rest, nil, el.level)
      out:insert(el)
      after_table = false
    elseif el.t == 'BulletList' or el.t == 'OrderedList' then
      convert_list(out, el, 1)
    elseif el.t == 'Table' then
      convert_table(out, el)
    elseif el.t == 'CodeBlock' then
      code_block(out, el)
    elseif el.t == 'Figure' then
      convert_figure(out, el)
    elseif el.t == 'BlockQuote' then
      out:extend(convert_blocks(el.content))
    elseif el.t == 'HorizontalRule' then
      out:insert(block_xml('<w:p />'))
      after_table = false
    elseif el.t == 'RawBlock' then
      -- Callouts are written as raw table XML. Other formats print nothing.
      if el.format == 'openxml' then
        if el.text:match('^%s*<w:tbl>') then
          separate_tables(out)
        end
        after_table = el.text:match('</w:tbl>%s*$') ~= nil
      end
      out:insert(el)
    elseif el.t == 'Div' then
      el.content = convert_blocks(el.content)
      out:insert(el)
    else
      out:insert(el)
      after_table = false
    end
  end
  return out
end

-- Quarto writes "Table 1" and counts only items with an id, while mdd counts all of
-- them, so rewrite each reference with the label used in the caption.
local function relabel(link)
  if is_reference(link) then
    local label = labels[link.target:sub(2)]
    if label then
      link.content = { run(text_xml(label), link.attributes['char-style']) }
    end
    link.attributes['char-style'] = nil
    return link
  end
end

function Pandoc(doc)
  doc.blocks = pandoc.Blocks(convert_blocks(doc.blocks)):walk({ Link = relabel })
  return doc
end
