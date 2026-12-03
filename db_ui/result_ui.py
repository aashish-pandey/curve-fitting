"""Qt .ui XML for the results window: scrollable name list (left) + detail panel (right).

Widget names: record_<i> (one QPushButton per row), detailLabel
"""
from xml.sax.saxutils import escape


def build_results_ui(rows, title="Results"):
    buttons = "\n".join(
        f'''<item><widget class="QPushButton" name="record_{i}">
          <property name="text"><string>{escape(r["name"])}</string></property>
         </widget></item>'''
        for i, r in enumerate(rows)
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<ui version="4.0">
 <class>ResultsDialog</class>
 <widget class="QDialog" name="ResultsDialog">
  <property name="geometry"><rect><x>0</x><y>0</y><width>560</width><height>380</height></rect></property>
  <property name="windowTitle"><string>{escape(title)}</string></property>
  <layout class="QHBoxLayout" name="rootLayout">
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
    <widget class="QLabel" name="detailLabel">
     <property name="text"><string>Select an item</string></property>
     <property name="alignment"><set>Qt::AlignLeading|Qt::AlignLeft|Qt::AlignTop</set></property>
     <property name="textFormat"><enum>Qt::RichText</enum></property>
     <property name="wordWrap"><bool>true</bool></property>
     <property name="minimumSize"><size><width>240</width><height>240</height></size></property>
    </widget>
   </item>
  </layout>
 </widget>
 <resources/>
 <connections/>
</ui>"""
