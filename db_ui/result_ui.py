"""Qt .ui XML for the results window: scrollable name list (left) + detail panel (right).

Widget names: record_<i> (one QPushButton per row), detailLabel (inside a scroll area,
so long details scroll),
showSamplesButton (right column, fixed at the bottom; hidden until an item is
selected; only when with_samples_button=True)
deleteButton (same place; only when with_delete_button=True)
"""
from xml.sax.saxutils import escape


# The first value of each row dict is used as its button label.
def build_results_ui(rows, title="Results", with_samples_button=False, with_delete_button=False):
    buttons = "\n".join(
        f'''<item><widget class="QPushButton" name="record_{i}">
          <property name="text"><string>{escape(str(next(iter(r.values()), "")))}</string></property>
         </widget></item>'''
        for i, r in enumerate(rows)
    )
    samples_button = """
     <item>
      <widget class="QPushButton" name="showSamplesButton">
       <property name="text"><string>Show samples</string></property>
       <property name="visible"><bool>false</bool></property>
      </widget>
     </item>""" if with_samples_button else ""
    delete_button = """
     <item>
      <widget class="QPushButton" name="deleteButton">
       <property name="text"><string>Delete</string></property>
       <property name="styleSheet"><string>QPushButton { background-color: #d32f2f; color: white; border: none; padding: 6px 12px; border-radius: 3px; } QPushButton:hover { background-color: #b71c1c; }</string></property>
       <property name="visible"><bool>false</bool></property>
      </widget>
     </item>""" if with_delete_button else ""
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<ui version="4.0">
 <class>ResultsDialog</class>
 <widget class="QDialog" name="ResultsDialog">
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
    <layout class="QVBoxLayout" name="rightLayout">
     <item>
      <widget class="QScrollArea" name="detailScroll">
       <property name="widgetResizable"><bool>true</bool></property>
       <property name="horizontalScrollBarPolicy"><enum>Qt::ScrollBarAlwaysOff</enum></property>
       <property name="minimumSize"><size><width>240</width><height>0</height></size></property>
       <widget class="QWidget" name="detailContents">
        <layout class="QVBoxLayout" name="detailLayout">
         <item>
          <widget class="QLabel" name="detailLabel">
           <property name="text"><string>Select an item</string></property>
           <property name="alignment"><set>Qt::AlignLeading|Qt::AlignLeft|Qt::AlignTop</set></property>
           <property name="textFormat"><enum>Qt::RichText</enum></property>
           <property name="wordWrap"><bool>true</bool></property>
          </widget>
         </item>
        </layout>
       </widget>
      </widget>
     </item>{samples_button}{delete_button}
    </layout>
   </item>
    </layout>
   </item>
  </layout>
 </widget>
 <resources/>
 <connections/>
</ui>"""
