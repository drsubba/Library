-- शीर्षकमा id नभए थप्ने, ताकि PDF को विषयसूचीमा पृष्ठ अङ्क आओस्।
local n = 0
function Header(h)
  if h.identifier == "" then
    n = n + 1
    h.identifier = "h" .. n
  end
  return h
end
