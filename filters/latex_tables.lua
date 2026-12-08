--[[
  latex_tables.lua — таблицы сеткой в ветке PDF.

  Pandoc вёрстывает таблицы в стиле booktabs: только горизонтальные линии
  сверху, под шапкой и снизу. ГОСТ 7.32-2017 ждёт полную сетку, поэтому
  таблица пишется в LaTeX здесь, а затем в ней:
    — спецификация колонок собирается заново, с вертикальными линиями «|»;
    — \toprule и \midrule заменяются на \hline, \bottomrule убирается;
    — после каждой строки тела ставится \hline (на разрыве страницы
      последняя строка тоже закрыта линией).

  Запускается ПОСЛЕ --citeproc: внутри сырого LaTeX ссылки [@…] уже
  не разобрать, поэтому они должны быть подставлены заранее.
]]

local function meta_flag(m, key, default)
  local v = m[key]
  if v == nil then return default end
  return pandoc.utils.stringify(v) ~= "false"
end

local ALIGN = {
  AlignRight  = "\\raggedleft",
  AlignCenter = "\\centering",
}

local function colspec(colspecs)
  local n = #colspecs
  local widths, default = {}, false
  for i, cs in ipairs(colspecs) do
    local wdt = cs[2]
    if type(wdt) ~= "number" or wdt <= 0 then default = true end
    widths[i] = wdt
  end
  -- без явных пропорций колонки делятся поровну, как и в docx
  if default then
    for i = 1, n do widths[i] = 1 / n end
  end
  -- поля ячеек и линии вычитаем из ширины строки, чтобы таблица не вылезала
  local avail = string.format(
    "(\\linewidth - %d\\tabcolsep - %d\\arrayrulewidth)", 2 * n, n + 1)
  local parts = { "|" }
  for i, cs in ipairs(colspecs) do
    local align = ALIGN[tostring(cs[1])] or "\\raggedright"
    table.insert(parts, string.format(
      ">{%s\\arraybackslash}p{%s * \\real{%.4f}}|", align, avail, widths[i]))
  end
  return table.concat(parts, "\n  ")
end

-- конец группы {…}, открытой в позиции start
local function matching_brace(s, start)
  local depth = 0
  for i = start, #s do
    local c = s:sub(i, i)
    if c == "{" then depth = depth + 1
    elseif c == "}" then
      depth = depth - 1
      if depth == 0 then return i end
    end
  end
  return nil
end

local function on_table(el)
  local tex = pandoc.write(pandoc.Pandoc({ el }), "latex")

  local head = "\\begin{longtable}[]{"
  local s = tex:find(head, 1, true)
  if s == nil then return nil end
  local open = s + #head - 1
  local close = matching_brace(tex, open)
  if close == nil then return nil end
  tex = tex:sub(1, open) .. colspec(el.colspecs) .. tex:sub(close)

  tex = tex:gsub("\\toprule\\noalign{}", "\\hline")
           :gsub("\\midrule\\noalign{}", "\\hline")
           :gsub("\\bottomrule\\noalign{}\n?", "")

  local foot = "\\endlastfoot\n"
  local f = tex:find(foot, 1, true)
  if f ~= nil then
    local before = tex:sub(1, f + #foot - 1)
    local rows = tex:sub(f + #foot):gsub("\\\\\n", "\\\\ \\hline\n")
    tex = before .. rows
  end
  return pandoc.RawBlock("latex", tex)
end

function Pandoc(doc)
  if not FORMAT:match("latex") then return nil end
  if not meta_flag(doc.meta, "gost.table_border", true) then return nil end
  return doc:walk{ Table = on_table }
end
