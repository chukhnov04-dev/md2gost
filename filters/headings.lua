--[[
  headings.lua — метка заголовков без номера для ветки docx.

  Нумерацию заголовков в docx ставит многоуровневый список Word, привязанный
  к стилям Heading 1…3, поэтому заголовок без номера надо отдельно вывести
  из списка. Pandoc класс unnumbered в docx никак не отражает — фильтр
  кладёт в такой заголовок пустую закладку nonum_N, а postprocess_docx.py
  по ней снимает нумерацию и закладку удаляет.

  Запускается ПОСЛЕ --citeproc: заголовок списка литературы, который
  добавляет citeproc (reference-section-title), тоже должен попасть сюда.
]]

local count = 0

function Header(el)
  if not FORMAT:match("docx") then return nil end
  if not el.classes:includes("unnumbered") then return nil end
  count = count + 1
  el.content:insert(pandoc.Span({}, pandoc.Attr("nonum_" .. count)))
  return el
end
