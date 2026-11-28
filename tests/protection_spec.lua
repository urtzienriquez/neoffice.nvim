-- A document whose author restricted its editing (Word's "Restrict editing", switched on;
-- LibreOffice's "open read-only", its changes recorded under a password): kept to, as Word and
-- LibreOffice keep you. Read only (and only filling in forms, which neoffice doesn't do): nothing
-- changed or written; comments only: its text not changed, comments written; tracked changes: every
-- edit tracked, tracking not switched off, no change accepted or rejected. Switched off: no matter.
local H = dofile("tests/helpers.lua")
local zip = require("neoffice.zip")
local api = vim.api

local function said_by(fn)
  local said, notify = {}, vim.notify
  vim.notify = function(m) said[#said + 1] = m end
  local ok, err = pcall(fn)
  vim.notify = notify
  assert(ok, err)
  return table.concat(said, "\n")
end
local function word(kind, enforced) -- (rich.docx, restricted to `kind`)
  local path = H.copy("rich.docx")
  local settings = zip.read(path, "word/settings.xml") or '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>'
  settings = settings:gsub("(<w:settings[^>]*>)", '%1<w:documentProtection w:edit="' .. kind .. '" w:enforcement="' .. (enforced and "1" or "0") .. '"/>', 1)
  zip.write(path, { ["word/settings.xml"] = settings })
  return path
end
local function libreoffice(items, tracked) -- (rich.odt, with these settings, its changes recorded)
  local path = H.copy("rich.odt")
  local settings = zip.read(path, "settings.xml")
  local add = {}
  for name, value in pairs(items) do
    add[#add + 1] = ('<config:config-item config:name="%s" config:type="%s">%s</config:config-item>'):format(name, value == "true" and "boolean" or "base64Binary", value)
  end
  settings = settings:gsub('(<config:config%-item%-set config:name="ooo:configuration%-settings">)', "%1" .. table.concat(add), 1)
  local files = { ["settings.xml"] = settings }
  if tracked then
    local content = zip.read(path, "content.xml"):gsub(' text:track%-changes="false"', "")
    if not content:find("<text:tracked-changes", 1, true) then
      content = content:gsub("(<office:text[^>]*>)", "%1<text:tracked-changes/>", 1)
    end
    files["content.xml"] = content
  end
  zip.write(path, files)
  return path
end

describe("a document restricted to reading", function()
  for name, make in pairs({
    ["Word's (no changes)"] = function() return word("readOnly", true) end,
    ["Word's (filling in forms)"] = function() return word("forms", true) end,
    ["LibreOffice's (open read-only)"] = function() return libreoffice({ LoadReadonly = "true" }) end,
  }) do
    it(name .. ": says so, can't be edited, nothing written", function()
      local path = make()
      local said = said_by(function() H.open(path) end)
      assert.truthy(said:find("its author restricted editing", 1, true), said)
      assert.is_false(vim.bo.modifiable)
      local before = H.bytes(path)
      vim.bo.modifiable, vim.bo.readonly = true, false -- (made so by hand: the save still says no)
      H.set(12, "Changed anyway.")
      said = said_by(H.save)
      assert.truthy(said:find("Save failed", 1, true) and said:find("its author restricted editing", 1, true), said)
      assert.equals(before, H.bytes(path))
    end)
  end
end)

describe("a document restricted to comments", function()
  it("keeps its text, and writes the comments added", function()
    local path = word("comments", true)
    said_by(function() H.open(path) end)
    assert.is_false(vim.bo.modifiable)
    assert.is_false(vim.bo.readonly)
    local before = #H.comments()
    H.cursor(12, "paragraph")
    require("neoffice.comments").add(nil, "A remark.") -- (as :Neoffice comment, at the cursor)
    vim.bo.modified = true
    local said = said_by(H.save)
    assert.is_nil(said:find("failed", 1, true), said)
    assert.truthy(zip.read(path, "word/comments.xml"):find("A remark.", 1, true))
    assert.equals(before + 1, #H.comments())
    -- (its text changed by hand: refused)
    vim.bo.modifiable = true
    H.set(12, "Changed anyway.")
    local bytes = H.bytes(path)
    said = said_by(H.save)
    assert.truthy(said:find("only comments can be added", 1, true), said)
    assert.equals(bytes, H.bytes(path))
  end)
end)

describe("a document restricted to tracked changes", function()
  for name, make in pairs({
    ["Word's"] = function() return word("trackedChanges", true) end,
    ["LibreOffice's (recorded under a password)"] = function() return libreoffice({ RedlineProtectionKey = "QUJDREVGRw==" }, true) end,
  }) do
    it(name .. ": edits tracked, tracking stays on, nothing accepted or rejected", function()
      local neo = require("neoffice")
      local was = neo.config.track_changes
      neo.config.track_changes = false -- (whatever setup() says)
      local path = make()
      said_by(function() H.open(path) end)
      neo.config.track_changes = was
      assert.is_true(H.doc().tracking)
      local said = said_by(function() vim.cmd("Neoffice track off") end)
      assert.truthy(said:find("every edit is tracked", 1, true), said)
      assert.is_true(H.doc().tracking)
      H.replace(12, "Last", "Final")
      H.reopen()
      assert.truthy(#H.changes() > 0)
      local before = #H.changes()
      said = said_by(function() vim.cmd("Neoffice accept all") end)
      assert.truthy(said:find("every edit is tracked", 1, true), said)
      assert.equals(before, #H.changes())
    end)
  end
end)

describe("a restriction saved but switched off", function()
  it("is no matter: edited and written as any", function()
    local path = word("forms", false) -- (as official templates often have it)
    local said = said_by(function() H.open(path) end)
    assert.is_nil(said:find("restricted", 1, true), said)
    assert.is_true(vim.bo.modifiable)
    H.set(12, "Edited.")
    H.reopen()
    assert.truthy(vim.tbl_contains(H.lines(), "Edited."))
  end)
end)
