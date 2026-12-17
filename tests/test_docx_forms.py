"""Word content controls and legacy form fields: labels, checkbox state and dropdown choice are dumped."""
from builders import NS_W, docx

from docdiff.loader import load_bytes

W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'


def _t(body):
    return load_bytes(docx(body), "t.docx").text


def _check(checked, alias="Kabul"):
    return ('<w:p><w:sdt><w:sdtPr><w:alias w:val="%s"/><w14:checkbox %s><w14:checked w14:val="%d"/></w14:checkbox></w:sdtPr>'
            '<w:sdtContent><w:r><w:t>%s</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t> onaylıyorum</w:t></w:r></w:p>'
            % (alias, W14, checked, "\u2612" if checked else "\u2610"))


def test_sdt_checkbox_state():
    """Checkbox content control shows [x] / [ ] with its label."""
    assert "Kabul [x] onaylıyorum" in _t(_check(1))
    assert "Kabul [ ] onaylıyorum" in _t(_check(0))
    assert _t(_check(1)) != _t(_check(0))


def test_sdt_dropdown_selected_and_placeholder():
    """Dropdown shows the chosen value; placeholder is not a value."""
    dd = ('<w:p><w:sdt><w:sdtPr><w:alias w:val="Şehir"/><w:dropDownList><w:listItem w:displayText="Ankara" w:value="a"/>'
          '</w:dropDownList>%s</w:sdtPr><w:sdtContent><w:r><w:t>%s</w:t></w:r></w:sdtContent></w:sdt></w:p>')
    assert "[Şehir: Ankara]" in _t(dd % ("", "Ankara"))
    assert "[Şehir: -]" in _t(dd % ("<w:showingPlcHdr/>", "Choose an item."))


def test_sdt_text_control_label_and_plain_sdt_unchanged():
    """Text control gets its label; an unlabeled structural sdt keeps plain content."""
    txt = ('<w:p><w:sdt><w:sdtPr><w:tag w:val="ad"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Ali</w:t></w:r></w:sdtContent></w:sdt></w:p>')
    assert "[ad: Ali]" in _t(txt)
    plain = '<w:p><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>just text</w:t></w:r></w:sdtContent></w:sdt></w:p>'
    assert "\njust text\n" in _t(plain) or _t(plain).strip().endswith("just text")


def test_block_level_checkbox_and_legacy_fields():
    """Block-level checkbox sdt and legacy ffData checkbox/dropdown fields."""
    block = ('<w:sdt><w:sdtPr><w14:checkbox %s><w14:checked w14:val="1"/></w14:checkbox></w:sdtPr><w:sdtContent>'
             '<w:p><w:r><w:t>Item</w:t></w:r></w:p></w:sdtContent></w:sdt>' % W14)
    assert "[x] Item" in _t(block)
    legacy = ('<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Onay"/><w:checkBox><w:default w:val="0"/>'
              '<w:checked/></w:checkBox></w:ffData></w:fldChar></w:r></w:p>'
              '<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Tip"/><w:ddList><w:result w:val="1"/>'
              '<w:listEntry w:val="A"/><w:listEntry w:val="B"/></w:ddList></w:ffData></w:fldChar></w:r></w:p>')
    t = _t(legacy)
    assert "Onay [x]" in t and "[Tip: B]" in t
