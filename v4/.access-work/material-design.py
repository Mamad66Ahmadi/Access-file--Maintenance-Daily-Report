from pathlib import Path
import re

work = Path(__file__).parent / "material-work"


def replace(text, old, new, count=1):
    assert text.count(old) == count, old
    return text.replace(old, new)


def control(text, name):
    for match in re.finditer(r"^                Begin (\w+)\n.*?^                End\n", text, re.M | re.S):
        if f'                    Name ="{name}"\n' in match[0]:
            return match[0]
    raise ValueError(name)


def prop(block, key, value, depth=20):
    pattern = rf"(?m)^{' ' * depth}{key} =.*\n"
    line = f"{' ' * depth}{key} ={value}\n"
    if re.search(pattern, block):
        return re.sub(pattern, lambda _: line, block)
    if depth == 20:
        start = block.index("\n") + 1
    else:
        start = re.search(r"(?m)^ {24}Begin Label\n", block).end()
    return block[:start] + line + block[start:]


def layout(block, x, y, width, height, depth=20):
    for key, value in dict(Left=x, Top=y, Width=width, Height=height, LayoutCachedLeft=x,
                           LayoutCachedTop=y, LayoutCachedWidth=x+width, LayoutCachedHeight=y+height).items():
        block = prop(block, key, value, depth)
    return block


def clone(text, name, new, box, **props):
    block = control(text, name)
    block = re.sub(r"(?m)^(\s*)GUID = Begin\n\s+0x[0-9a-f]+\n\1End\n", "\n", block)
    block = block.replace(f'Name ="{name}"', f'Name ="{new}"')
    block = layout(block, *box)
    for key, value in props.items():
        block = prop(block, key, value)
    return block


def transform(filename, edit):
    source = (work / filename).read_text(encoding="utf-16")
    with (work / ("new-" + filename)).open("w", encoding="utf-16", newline="\r\n") as output:
        output.write(edit(source))


def entry(text):
    text = re.sub(r"(?m)^                    TabIndex =(1[0-6])$", lambda m: f"                    TabIndex ={int(m[1])+2}", text)
    label = clone(text, "labeltxtPermit", "lblMaterial", (3220, 5490, 1780, 300), Caption='"Material"')
    field = clone(text, "txtPermit", "txtMaterial", (500, 5745, 4500, 420), TabIndex=11)
    checkbox = clone(text, "chkActionList", "chkNeedsMaterial", (505, 5465, 325, 300), TabIndex=10, DefaultValue='"True"')
    checkbox = layout(checkbox, 870, 5470, 2100, 285, 28)
    checkbox = prop(checkbox, "Caption", '"Needs material"', 28)
    checkbox = re.sub(r'( {28}Name =")[^"]+', r"\g<1>lblNeedsMaterialEntry", checkbox)
    anchor = control(text, "lblDateHelp")
    text = replace(text, anchor, anchor + label + field + checkbox)
    for old, new in [
        ("Private originalValues(0 To 12)", "Private originalValues(0 To 14)"),
        ("    Me.chkActionList = False", "    Me.chkActionList = False\n    Me.chkNeedsMaterial = True"),
        ("        Me.chkNeedsMaterial = True", "        Me.chkNeedsMaterial = True\n        Me.txtMaterial = Null"),
        ("        Me.txtPermit = records!PermitNumber", "        Me.txtPermit = records!PermitNumber\n        Me.chkNeedsMaterial = records!NeedsMaterial\n        Me.txtMaterial = records!Material"),
        ("    tagID = ChosenLocationID()", '''    If Me.chkNeedsMaterial And IsNull(NullIfBlank(Me.txtMaterial)) Then
        Me.lblStatus.Caption = "Enter the material needed, or uncheck Needs material."
        Me.txtMaterial.SetFocus
        Exit Function
    End If
    If Len(Nz(Me.txtMaterial, "")) > 255 Then
        Me.lblStatus.Caption = "Material can be up to 255 characters."
        Me.txtMaterial.SetFocus
        Exit Function
    End If
    tagID = ChosenLocationID()'''),
        ("    records!PermitNumber = NullIfBlank(Me.txtPermit)", "    records!PermitNumber = NullIfBlank(Me.txtPermit)\n    records!NeedsMaterial = CBool(Me.chkNeedsMaterial)\n    records!Material = NullIfBlank(Me.txtMaterial)"),
        ("Me.txtProgress.value, Me.chkActionList.value)", "Me.txtProgress.value, Me.chkActionList.value, _\n        Me.chkNeedsMaterial.value, Me.txtMaterial.value)"),
        ("    Me.chkActionList = values(10)", "    Me.chkActionList = values(10)\n    Me.chkNeedsMaterial = values(11)\n    Me.txtMaterial = values(12)"),
        ('"txtProgress", "chkActionList")', '"txtProgress", "chkActionList", "chkNeedsMaterial", "txtMaterial")'),
        ("Private Sub chkActionList_AfterUpdate()", "Private Sub txtMaterial_AfterUpdate()\n    MarkChanged\nEnd Sub\n\nPrivate Sub chkNeedsMaterial_AfterUpdate()\n    MarkChanged\nEnd Sub\n\nPrivate Sub chkActionList_AfterUpdate()"),
    ]:
        if old == "    Me.chkActionList = False":
            text = replace(text, "\n" + old + "\n", "\n" + new + "\n")
            text = replace(text, "\n        Me.chkActionList = False\n", "\n        Me.chkActionList = False\n        Me.chkNeedsMaterial = True\n")
        else:
            text = replace(text, old, new)
    text = replace(text, '"ActionList", "LocationTagID")', '"ActionList", "LocationTagID", "NeedsMaterial", "Material")', 2)
    return replace(text, "For fieldIndex = 0 To 12", "For fieldIndex = 0 To UBound(fieldNames)", 2)


def reports(text):
    label = clone(text, "lblActionList", "lblNeedsMaterial", (10700, 1620, 1500, 300), Caption='"Needs material"')
    combo = clone(text, "cboActionList", "cboNeedsMaterial", (10700, 1920, 1500, 420), TabIndex=26)
    anchor = control(text, "cboActionList")
    text = replace(text, anchor, anchor + label + combo)
    for old, new, count in [
        ("    Me.cboActionList = 0", "    Me.cboActionList = 0\n    Me.cboNeedsMaterial = 0", 2),
        ('    searchValue = Trim(Nz(Me.txtSearch, ""))', '''    Select Case CLng(Nz(Me.cboNeedsMaterial, 0))
        Case -1: AppendCriterion criteria, "[NeedsMaterial]=True"
        Case 1: AppendCriterion criteria, "[NeedsMaterial]=False"
    End Select
    searchValue = Trim(Nz(Me.txtSearch, ""))''', 1),
        ('"ProjectName", "PriorityName")', '"ProjectName", "PriorityName", "Material")', 1),
        ("Search description, work order, permit, location, department or project", "Search description, material, work order, permit, location, department or project", 1),
        ('"cboActionList", "txtProgressFilter")', '"cboActionList", "txtProgressFilter", "cboNeedsMaterial")', 1),
        ('"lblActionList", "lblProgress")', '"lblActionList", "lblProgress", "lblNeedsMaterial")', 1),
        ("1450, 1320, 1320)", "1450, 1320, 1320, 1700)", 1),
        ("PermitNumber AS [Permit]", "PermitNumber AS [Permit], [Material], NeedsMaterial AS [Needs Material]", 1),
    ]:
        text = replace(text, old, new, count)
    return text


def grid(text):
    text = re.sub(r"(?m)^                    ColumnOrder =(1[1-4])$", lambda m: f"                    ColumnOrder ={int(m[1])+2}", text)
    anchor = control(text, "colActionList")
    fields = []
    for source, name, caption, box, column, width in [
        ("colActionList", "NeedsMaterial", "Needs material", (3700, 2330, 235, 300), 11, 1740),
        ("colPermitNumber", "Material", "Material", (6200, 2330, 2400, 300), 12, 2700),
    ]:
        block = clone(text, source, "col" + name, box, ControlSource=f'"{name}"', ColumnOrder=column,
                      TabIndex=column+4, ColumnWidth=width)
        block = layout(block, box[0], 1920, width, 300, 28)
        block = prop(block, "Name", '"lblcol' + name + '"', 28)
        block = prop(block, "Caption", f'"{caption}"', 28)
        fields.append(block)
    text = replace(text, anchor, anchor + "".join(fields))
    return text + '''

Private Sub colNeedsMaterial_DblClick(Cancel As Integer)
    EditCurrent
End Sub

Private Sub colMaterial_DblClick(Cancel As Integer)
    EditCurrent
End Sub
'''


def printed(text):
    for name, caption, left, top, height, width in [
        ("Label21", "Description", 9485, 740, 300, 2270),
        ("printDescription", None, 9485, 0, 355, 2270),
    ]:
        old = control(text, name)
        original = layout(old, left, top, width, height)
        fields = []
        for field, title, x, w in [("Material", "Material", 8085, 1400), ("NeedsMaterial", "Needs mat.", 7260, 825)]:
            style = {"Caption": f'"{title}"'} if caption else {"ControlSource": f'"{field}"'}
            if not caption:
                style["TabIndex"] = 12 + len(fields)
                if field == "NeedsMaterial":
                    style["ControlSource"] = r'"=IIf([NeedsMaterial],\"Yes\",\"No\")"'
                    style["TextAlign"] = 2
            fields.append(clone(text, name, ("lblPrint" if caption else "print") + field, (x, top, w, height), **style))
        text = replace(text, old, original + "".join(fields))
    return text


transform("Report Entry.form.txt", entry)
transform("Reports.form.txt", reports)
transform("Report Grid.form.txt", grid)
transform("Daily Reports Print.report.txt", printed)
