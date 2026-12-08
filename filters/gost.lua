--[[
  gost.lua — нумерация и перекрёстные ссылки по ГОСТ 7.32-2017.

  Разметка в Markdown:
    ![Спектр сигнала](img/spec.png){#fig:spec}      рисунок
    Table: Параметры решётки {#tbl:params}          таблица (после таблицы)
    $$ E = mc^2 $$ {#eq:emc}                        формула
    [@fig:spec]   → «рисунок 3»   (слово из конфига)
    [-@fig:spec]  → «3»           (когда слово пишете сами: «на рисунке [-@fig:spec]»)

  Параметры приходят из build.py через метаданные (gost.*).
]]

local cfg = {}

-- ---------- утилиты ----------

local function meta_str(m, path, default)
  -- параметры приходят двумя способами: плоским ключом «gost.figure_caption»
  -- (так их передаёт -M командной строки) или вложенной таблицей gost: {…}
  -- из YAML-заголовка документа
  local flat = m[path]
  if flat ~= nil then return pandoc.utils.stringify(flat) end

  local cur = m
  for key in string.gmatch(path, "[^%.]+") do
    if cur == nil then return default end
    cur = cur[key]
  end
  if cur == nil then return default end
  return pandoc.utils.stringify(cur)
end

-- Word принимает в именах закладок только буквы, цифры и подчёркивание,
-- имя начинается с буквы и не длиннее 40 символов.
local function sanitize(id)
  local s = id:gsub("[^%w_]", "_")
  if not s:match("^%a") then s = "b_" .. s end
  if #s > 40 then s = s:sub(1, 40) end
  return s
end

local function fill(template, n, text)
  local out = template:gsub("{n}", n)
  out = out:gsub("{text}", text or "")
  return out
end


-- Подпись: закладка должна охватывать ТОЛЬКО номер, иначе поле REF в Word
-- подставит весь текст подписи вместо «1».
local function caption_inlines(template, num, text, anchor)
  local before, after = template:match("^(.-){n}(.*)$")
  local items = {}
  local function push_text(chunk)
    if chunk == nil or chunk == "" then return end
    local lead  = chunk:match("^%s") ~= nil
    local trail = chunk:match("%s$") ~= nil
    local start = #items
    local first = true
    for word in chunk:gmatch("%S+") do
      if not first then table.insert(items, pandoc.Space()) end
      table.insert(items, pandoc.Str(word))
      first = false
    end
    if lead then table.insert(items, start + 1, pandoc.Space()) end
    if trail then table.insert(items, pandoc.Space()) end
  end

  if before == nil then
    return pandoc.Inlines{
      pandoc.Span(pandoc.Inlines(pandoc.Str(fill(template, num, text))),
                  pandoc.Attr(anchor, {"gost-caption"}))
    }
  end

  push_text(before)
  table.insert(items, pandoc.Span(pandoc.Inlines(pandoc.Str(num)),
                                  pandoc.Attr(anchor, {"gost-caption"})))
  push_text((after:gsub("{text}", text or "")))
  return pandoc.Inlines(items)
end

-- ---------- состояние ----------

local counters = { fig = 0, tbl = 0, eq = 0 }
local labels   = {}   -- исходный id → { num = "3", kind = "fig", anchor = "fig_spec" }
local anchors  = {}
local section  = 0    -- номер текущего раздела (для нумерации по разделам)

local CFG_KEY = { fig = "figure", tbl = "table", eq = "equation" }

local function next_number(kind)
  counters[kind] = counters[kind] + 1
  local mode = cfg[CFG_KEY[kind] .. "_numbering"] or "continuous"
  if mode == "by_section" and section > 0 then
    return section .. "." .. counters[kind]
  end
  return tostring(counters[kind])
end

local function unique_anchor(id)
  local base = sanitize(id)
  local anchor = base
  local suffix = 2
  while anchors[anchor] do
    local tail = "_" .. suffix
    anchor = base:sub(1, 40 - #tail) .. tail
    suffix = suffix + 1
  end
  anchors[anchor] = true
  return anchor
end

local DEBUG = os.getenv("GOST_DEBUG") ~= nil

local function register(id, kind)
  if DEBUG then io.stderr:write(("register %s kind=%s section=%d\n"):format(id, kind, section)) end
  local num = next_number(kind)
  local anchor = unique_anchor(id)
  labels[id] = { num = num, kind = kind, anchor = anchor }
  return num, anchor
end

-- ---------- первый проход: нумерация и подписи ----------

-- Тег перед названием («# [-] Введение») — заголовок без номера.
-- Тег убирается из текста и превращается в класс unnumbered, который
-- понимают и pandoc (\section* в LaTeX), и постобработка docx.
local function strip_unnumbered_tag(el)
  local tag = cfg.unnumbered_tag
  if tag == nil or tag == "" then return end
  local first = el.content[1]
  if first == nil or first.t ~= "Str" then return end
  if first.text == tag then
    el.content:remove(1)
    if el.content[1] and el.content[1].t == "Space" then el.content:remove(1) end
  elseif first.text:sub(1, #tag) == tag then
    first.text = first.text:sub(#tag + 1)
  else
    return
  end
  if not el.classes:includes("unnumbered") then el.classes:insert("unnumbered") end
end

local function uppercase_inlines(items)
  for _, item in ipairs(items) do
    if item.t == "Str" then
      item.text = pandoc.text.upper(item.text)
    elseif item.content then
      uppercase_inlines(item.content)
    end
  end
end

local function on_header(el)
  strip_unnumbered_tag(el)
  if el.level == 1 and cfg.uppercase_level1 then uppercase_inlines(el.content) end
  if el.classes:includes("unnumbered") then return el end
  if el.level == 1 then
    section = section + 1
    if cfg.figure_numbering == "by_section" then counters.fig = 0 end
    if cfg.table_numbering  == "by_section" then counters.tbl = 0 end
    if cfg.equation_numbering == "by_section" then counters.eq = 0 end
  end
  return el
end

local function on_figure(el)
  local id = el.identifier
  if id == nil or id == "" then return el end
  local kind = id:match("^(%a+):") or "fig"
  if kind ~= "fig" then return el end

  local num, anchor = register(id, "fig")
  local text = pandoc.utils.stringify(el.caption.long)

  el.caption.long = pandoc.Blocks{
    pandoc.Plain(caption_inlines(cfg.figure_caption, num, text, anchor))
  }
  el.identifier = ""   -- идентификатор перенесён на закладку в подписи
  return el
end

-- Идентификатор таблицы и формулы pandoc сам не разбирает: он остаётся
-- в тексте хвостом вида «{#tbl:params}». Вырезаем его оттуда.
local function split_label(text, prefix)
  local id = text:match("{#(" .. prefix .. ":[%w_%-]+)}%s*$")
  if id == nil then return nil, text end
  local clean = text:gsub("%s*{#" .. prefix .. ":[%w_%-]+}%s*$", "")
  return id, clean
end

local function on_table(el)
  local raw = pandoc.utils.stringify(el.caption.long)
  local id, text = split_label(raw, "tbl")
  if id == nil then
    id = el.identifier
    if id == nil or id == "" or not id:match("^tbl:") then return el end
  end

  local num, anchor = register(id, "tbl")

  el.caption.long = pandoc.Blocks{
    pandoc.Plain(caption_inlines(cfg.table_caption, num, text, anchor))
  }
  el.identifier = ""
  return el
end

-- Формула: абзац из одной display-математики, за которой идёт {#eq:...}
local function on_para(el)
  local inlines = el.content
  -- отбрасываем пробелы по краям
  local items = {}
  for _, it in ipairs(inlines) do
    if it.t ~= "Space" and it.t ~= "SoftBreak" then table.insert(items, it) end
  end
  if #items < 2 then return nil end
  if items[1].t ~= "Math" or items[1].mathtype ~= "DisplayMath" then return nil end

  -- метка формулы: либо Span с id, либо хвост «{#eq:...}» текстом
  local eq_id = nil
  for _, it in ipairs(items) do
    if it.t == "Span" and it.identifier and it.identifier:match("^eq:") then
      eq_id = it.identifier
    end
  end
  if eq_id == nil then
    eq_id = split_label(pandoc.utils.stringify(el.content), "eq")
  end
  if eq_id == nil then return nil end

  local num, anchor = register(eq_id, "eq")
  local number = fill(cfg.equation_number, num, "")
  local math = items[1]

  if FORMAT:match("docx") then
    -- Word: невидимая таблица 3 колонки — пусто | формула | (N)
    local function cell(blocks, align)
      return pandoc.Cell(blocks, align, 1, 1)
    end
    local row = pandoc.Row{
      cell({pandoc.Plain{pandoc.Str("")}}, pandoc.AlignLeft),
      cell({pandoc.Plain{math}}, pandoc.AlignCenter),
      cell({pandoc.Plain{ pandoc.Span(pandoc.Inlines(pandoc.Str(number)), pandoc.Attr(anchor, {"gost-eqnum"})) }}, pandoc.AlignRight),
    }
    local colspecs = {
      {pandoc.AlignLeft,   0.08},
      {pandoc.AlignCenter, 0.76},
      {pandoc.AlignRight,  0.16},
    }
    -- в этой версии API Caption и TableBody строятся обычными таблицами Lua
    local tbl = pandoc.Table(
      { long = pandoc.Blocks({}) },
      colspecs,
      pandoc.TableHead({}),
      { { attr = pandoc.Attr(), body = { row }, head = {}, row_head_columns = 0 } },
      pandoc.TableFoot({}),
      pandoc.Attr("", {"gost-equation"})
    )
    return tbl
  else
    -- LaTeX: номер берём из нашего счётчика (\tag), чтобы он совпадал
    -- со ссылками в тексте при любой схеме нумерации
    local tex = string.format(
      "\\begin{equation}\\tag{%s}\\label{%s}\n%s\n\\end{equation}",
      num, anchor, math.text)
    return pandoc.RawBlock("latex", tex)
  end
end

-- ---------- второй проход: ссылки ----------

local function ref_inline(entry, with_word)
  local word = ""
  if with_word then
    word = cfg[entry.kind .. "_word"] or ""
    if word ~= "" then word = word .. " " end
  end
  local num = entry.num
  if entry.kind == "eq" then num = fill(cfg.equation_number, entry.num, "") end

  -- в LaTeX ссылка на формулу — \eqref: номер и скобки берутся из \tag
  if FORMAT:match("latex") and entry.kind == "eq" then
    local ref = pandoc.RawInline("latex", "\\eqref{" .. entry.anchor .. "}")
    if word == "" then return pandoc.Inlines{ ref } end
    return pandoc.Inlines{ pandoc.Str(word:sub(1, #word - 1)), pandoc.Space(), ref }
  end

  local link = pandoc.Link(
    pandoc.Inlines(pandoc.Str(num)),
    "#" .. entry.anchor,
    "",
    pandoc.Attr("", {"gost-ref"}, {{"data-gost-ref", entry.anchor}})
  )
  if word == "" then
    return pandoc.Inlines{ link }
  end
  return pandoc.Inlines{ pandoc.Str(word:sub(1, #word - 1)), pandoc.Space(), link }
end

local function on_cite(el)
  -- интересуют только наши префиксы, остальное уходит в citeproc
  if #el.citations ~= 1 then return nil end
  local c = el.citations[1]
  local id = c.id
  -- в шаблонах Lua нет альтернации, поэтому префиксы проверяем по отдельности
  if not (id:match("^fig:") or id:match("^tbl:") or id:match("^eq:")) then
    return nil
  end
  local entry = labels[id]
  if entry == nil then
    io.stderr:write("gost.lua: не найдена метка " .. id .. "\n")
    return pandoc.Inlines{ pandoc.Strong(pandoc.Inlines(pandoc.Str("[?" .. id .. "]"))) }
  end
  local with_word = (c.mode ~= "SuppressAuthor")
  return ref_inline(entry, with_word)
end

-- ---------- сборка ----------

function Pandoc(doc)
  local m = doc.meta
  cfg.figure_caption     = meta_str(m, "gost.figure_caption",  "Рисунок {n} — {text}")
  cfg.table_caption      = meta_str(m, "gost.table_caption",   "Таблица {n} — {text}")
  cfg.equation_number    = meta_str(m, "gost.equation_number", "({n})")
  cfg.figure_numbering   = meta_str(m, "gost.figure_numbering", "continuous")
  cfg.table_numbering    = meta_str(m, "gost.table_numbering",  "continuous")
  cfg.equation_numbering = meta_str(m, "gost.equation_numbering", "continuous")
  cfg.fig_word = meta_str(m, "gost.figure_word",  "рисунок")
  cfg.tbl_word = meta_str(m, "gost.table_word",   "таблица")
  cfg.eq_word  = meta_str(m, "gost.equation_word", "формула")
  cfg.unnumbered_tag = meta_str(m, "gost.unnumbered_tag", "[-]")
  cfg.uppercase_level1 = meta_str(m, "gost.uppercase_level1", "false") == "true"

  -- проход 1: нумерация объектов в порядке следования
  local numbered = doc:walk{
    Header = on_header,
    Figure = on_figure,
    Table  = on_table,
    Para   = on_para,
  }
  -- проход 2: подстановка ссылок (все метки уже известны)
  local resolved = numbered:walk{ Cite = on_cite }
  return resolved
end
