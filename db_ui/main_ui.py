"""Qt .ui XML for the main window: Search / Add / Delete buttons, centred.

Widget names (for connecting handlers from the mnova folder):
    searchButton, addButton, deleteButton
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
    <spacer name="topSpacer">
     <property name="orientation"><enum>Qt::Vertical</enum></property>
    </spacer>
   </item>
   <item>
    <layout class="QHBoxLayout" name="buttonLayout">
     <property name="spacing"><number>24</number></property>
     <item>
      <spacer name="leftSpacer">
       <property name="orientation"><enum>Qt::Horizontal</enum></property>
      </spacer>
     </item>
     <item>
      <widget class="QPushButton" name="searchButton">
       <property name="text"><string>Search</string></property>
       <property name="minimumSize"><size><width>180</width><height>60</height></size></property>
       <property name="styleSheet"><string>font-size: 18px;</string></property>
      </widget>
     </item>
     <item>
      <widget class="QPushButton" name="addButton">
       <property name="text"><string>Add</string></property>
       <property name="minimumSize"><size><width>180</width><height>60</height></size></property>
       <property name="styleSheet"><string>font-size: 18px;</string></property>
      </widget>
     </item>
     <item>
      <widget class="QPushButton" name="deleteButton">
       <property name="text"><string>Delete</string></property>
       <property name="minimumSize"><size><width>180</width><height>60</height></size></property>
       <property name="styleSheet"><string>font-size: 18px;</string></property>
      </widget>
     </item>
     <item>
      <spacer name="rightSpacer">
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
