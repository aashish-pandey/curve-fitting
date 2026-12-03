"""Qt .ui XML for the main window: Add / Delete buttons on top.

Widget names (for connecting handlers from the mnova folder):
    addButton, deleteButton
"""

MAIN_WINDOW_UI = """<?xml version="1.0" encoding="UTF-8"?>
<ui version="4.0">
 <class>MainDialog</class>
 <widget class="QDialog" name="MainDialog">
  <property name="geometry">
   <rect><x>0</x><y>0</y><width>640</width><height>420</height></rect>
  </property>
  <property name="windowTitle"><string>Solid NMR Database</string></property>
  <layout class="QVBoxLayout" name="rootLayout">
   <item>
    <layout class="QHBoxLayout" name="buttonLayout">
     <item>
      <widget class="QPushButton" name="addButton">
       <property name="text"><string>Add</string></property>
      </widget>
     </item>
     <item>
      <widget class="QPushButton" name="deleteButton">
       <property name="text"><string>Delete</string></property>
      </widget>
     </item>
     <item>
      <spacer name="buttonSpacer">
       <property name="orientation"><enum>Qt::Horizontal</enum></property>
      </spacer>
     </item>
    </layout>
   </item>
   <item>
    <spacer name="bodySpacer">
     <property name="orientation"><enum>Qt::Vertical</enum></property>
    </spacer>
   </item>
  </layout>
 </widget>
 <resources/>
 <connections/>
</ui>"""
