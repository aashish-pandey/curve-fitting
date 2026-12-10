"""Qt .ui XML for the add window: page list (left) + form for the selected page (right).

`pages` is a list of dicts, one per page. Keys used:
    title                  label on the left button (default "Page N")
    compound_class         "organic" | "inorganic" | "don't know"
    offset_ppm             text
    manual_peak_selection  "yes" | "no"
    num_peaks              text

Widget names: page_<i> (left button), stack, and per page i:
    compoundClass_<i>, offsetPpm_<i>, manualPeak_<i>, numPeaks_<i>
plus saveButton / cancelButton.
"""
from xml.sax.saxutils import escape

COMPOUND_CLASSES = ["organic", "inorganic", "don't know"]
YES_NO = ["yes", "no"]


def _combo(name, options, current):
    items = "\n".join(
        f'<item><property name="text"><string>{escape(o)}</string></property></item>'
        for o in options)
    idx = options.index(current) if current in options else 0
    return f"""<widget class="QComboBox" name="{name}">
        {items}
        <property name="currentIndex"><number>{idx}</number></property>
       </widget>"""


def _line(name, value):
    return f"""<widget class="QLineEdit" name="{name}">
        <property name="text"><string>{escape(str(value))}</string></property>
       </widget>"""


def _row(label, widget):
    return f"""<item row="ROW" column="0"><widget class="QLabel"><property name="text"><string>{escape(label)}</string></property></widget></item>
      <item row="ROW" column="1">{widget}</item>"""


def _form_page(i, page):
    rows = [
        ("Compound class", _combo(f"compoundClass_{i}", COMPOUND_CLASSES, page.get("compound_class"))),
        ("Offset (ppm)", _line(f"offsetPpm_{i}", page.get("offset_ppm", ""))),
        ("Manual peak selection", _combo(f"manualPeak_{i}", YES_NO, page.get("manual_peak_selection"))),
        ("No. of peaks", _line(f"numPeaks_{i}", page.get("num_peaks", ""))),
    ]
    grid = "\n".join(_row(l, w).replace("ROW", str(r)) for r, (l, w) in enumerate(rows))
    return f"""<widget class="QWidget" name="formPage_{i}">
     <layout class="QVBoxLayout" name="formOuter_{i}">
      <item><layout class="QGridLayout" name="formGrid_{i}">
      {grid}
      </layout></item>
      <item><spacer name="formSpacer_{i}"><property name="orientation"><enum>Qt::Vertical</enum></property></spacer></item>
     </layout>
    </widget>"""


def build_add_ui(pages, title="Add"):
    buttons = "\n".join(
        f'''<item><widget class="QPushButton" name="page_{i}">
          <property name="text"><string>{escape(str(p.get("title", f"Page {i + 1}")))}</string></property>
         </widget></item>'''
        for i, p in enumerate(pages))
    forms = "\n".join(_form_page(i, p)
                      for i, p in enumerate(pages))
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<ui version="4.0">
 <class>AddDialog</class>
 <widget class="QDialog" name="AddDialog">
  <property name="geometry"><rect><x>0</x><y>0</y><width>560</width><height>380</height></rect></property>
  <property name="windowTitle"><string>{escape(title)}</string></property>
  <layout class="QVBoxLayout" name="rootLayout">
   <item>
    <layout class="QHBoxLayout" name="bodyLayout">
     <item>
      <widget class="QScrollArea" name="listScroll">
       <property name="widgetResizable"><bool>true</bool></property>
       <property name="maximumWidth"><number>200</number></property>
       <widget class="QWidget" name="listContents">
        <layout class="QVBoxLayout" name="listLayout">
         {buttons}
         <item><spacer name="listSpacer"><property name="orientation"><enum>Qt::Vertical</enum></property></spacer></item>
        </layout>
       </widget>
      </widget>
     </item>
     <item>
      <widget class="QStackedWidget" name="stack">
       {forms}
      </widget>
     </item>
    </layout>
   </item>
   <item>
    <layout class="QHBoxLayout" name="buttonLayout">
     <item><spacer name="buttonSpacer"><property name="orientation"><enum>Qt::Horizontal</enum></property></spacer></item>
     <item><widget class="QPushButton" name="cancelButton"><property name="text"><string>Cancel</string></property></widget></item>
     <item><widget class="QPushButton" name="saveButton"><property name="text"><string>Save</string></property></widget></item>
    </layout>
   </item>
  </layout>
 </widget>
 <resources/>
 <connections/>
</ui>"""
