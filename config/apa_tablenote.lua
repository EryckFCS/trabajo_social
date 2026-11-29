-- apa_tablenote.lua
-- Convierte bloques Div ::: {.tablenote} ... ::: en notas APA 7 consistentes
-- y aplica formato homogéneo de tablas (encabezado en negrita centrado, tablas cortas indivisibles).

function Table(tbl)
  -- Poner encabezados en negrita (y centrados en LaTeX)
  if tbl.head and tbl.head.rows then
    for _, row in ipairs(tbl.head.rows) do
      for _, cell in ipairs(row.cells) do
        for i, blk in ipairs(cell.contents) do
          if blk.t == "Plain" or blk.t == "Para" then
            local inner = { pandoc.Strong(blk.content) }
            if FORMAT:match("latex") then
              table.insert(inner, 1, pandoc.RawInline("latex", "\\centering\\arraybackslash "))
            end
            cell.contents[i] = pandoc.Plain(inner)
          end
        end
      end
    end
  end

  return tbl
end

function Div(el)
  if not el.classes:includes("tablenote") then
    return nil
  end

  if FORMAT:match("latex") then
    local blocks = el.content
    if #blocks == 1 and (blocks[1].t == "Para" or blocks[1].t == "Plain") then
      local inlines = { pandoc.RawInline("latex", "\\begin{tablenoteenv}") }
      for _, inl in ipairs(blocks[1].content) do
        table.insert(inlines, inl)
      end
      table.insert(inlines, pandoc.RawInline("latex", "\\end{tablenoteenv}"))
      return pandoc.Plain(inlines)
    end
    local out = { pandoc.RawBlock("latex", "\\begin{tablenoteenv}") }
    for _, blk in ipairs(blocks) do
      table.insert(out, blk)
    end
    table.insert(out, pandoc.RawBlock("latex", "\\end{tablenoteenv}"))
    return out
  end

  if FORMAT:match("docx") then
    local blocks = el.content
    if #blocks > 0 and (blocks[1].t == "Para" or blocks[1].t == "Plain") then
      local prefix = {
        pandoc.Emph({ pandoc.Str("Nota.") }),
        pandoc.Space()
      }
      local new_inlines = {}
      for _, inl in ipairs(prefix) do
        table.insert(new_inlines, inl)
      end
      for _, inl in ipairs(blocks[1].content) do
        table.insert(new_inlines, inl)
      end
      blocks[1] = pandoc.Para(new_inlines)
    end
    return pandoc.Div(blocks, pandoc.Attr("", {}, { ["custom-style"] = "TableNote" }))
  end

  return nil
end
