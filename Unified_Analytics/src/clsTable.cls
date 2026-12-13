Attribute VB_Name = "clsTable"
Option Explicit
' Holds a table read from a sheet/file for modCompare.
Public hdr As Variant      ' 1-based array of header strings
Public v As Variant        ' 2D values (row 1 = header)
Public f As Variant        ' 2D formulas (only when hasF)
Public hasF As Boolean
Public nR As Long          ' data rows
Public nC As Long          ' columns
Public label As String
Public dateCol As Variant   ' 1-based array: True where a column holds dates
