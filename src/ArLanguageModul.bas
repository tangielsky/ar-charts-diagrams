Attribute VB_Name = "ArLanguageModul"
Option Explicit
Option Private Module


Type LanguageDataset
  code As String
  De As String
  EN As String
End Type

Global ldTxt() As LanguageDataset
Public Const AppTextSetupIdent = "*"

Sub ConsoleLog(s As String)
  If develop = True Then Debug.Print s
End Sub

Function GetLanguage() As String
  GetLanguage = ReadWorkbookName(SHEET_SETUP, "app_language", "EN", ThisWorkbook)
End Function

Function Translate(codeString As String) As String
  Translate = ArTranslateToLanguage(GetLanguage(), codeString)
End Function

Sub AppTextUpdate()
  ReDim ldTxt(0)

  'Info
  AddAppText "appName", "AR Charts+Diagrams", "AR Charts+Diagrams"
  AddAppText "appDescription", "Blocklayoutplanung, Materialfluss-Visualisierung und kollaborative Optimierung mit Activity Relationships", "Block layout planning, material flow visualization and collaborative optimization with activity relationships"
  AddAppText "appHelp", "Updates unter:", "Udates:"
  AddAppText "appLicense", "Lizenziert für:", "Licensed to:"


  AddAppText "LizenzcodeEingeben", "Tragen Sie Ihren Lizenzcode ein", "Enter your license code"
  AddAppText "Lizenz", "Lizenzcode eingeben", "Enter license code"
  AddAppText "LizenzUngültig", "Die Lizenz ist nicht gültig.", "The license is not valid."
  AddAppText "LizenzGültig", "Das Produkt wurde lizensiert.", "The product is licensed."

  AddAppText "Planungsraster Vorlagen.xlsx", "Planungsraster Vorlagen.xlsx", "Planning-grid-template.xlsx"
 
'Help
  AddAppText "SetupSheet", "ar-data", "ar-data"
  AddAppText "UpdatesLink", "update", "update"
  AddAppText "LanguageLink", "sprache-einstellen", "set-language"
  AddAppText "GenerateArc", "generieren-und-anpassen", "generate-and-update"
  AddAppText "AutoLayout", "automatische-anordnung", "automatic-arrangement"
  AddAppText "ArcSetupFilter", "activity-relationship-chart-einstellungen-und-filter", "activity-relationship-chart-settings-and-filter"
  
  AddAppText "NewDocument", "neues-ar-dokument", "new-ar-document"
  AddAppText "InsertSpecialShape", "sonderform-einfuegen", "insert-special-shapes"
  AddAppText "ExportArData", "exportieren", "export"
  AddAppText "ArDiagramInsert", "diagramm-starten", "start-diagram"
  AddAppText "ImportArc", "daten-aus-einem-activity-relationship-chart-importieren", "importing-data-from-an-activity-relationship-chart"
  AddAppText "ImportList", "daten-aus-von-nach-tabelle-importieren", "import-data-from-a-from-to-table"
  AddAppText "ImportMatrix", "daten-aus-matrix-tabelle-importieren", "import-data-from-matrix-table"
  AddAppText "InsertSpecialField", "berechnete-felder-einfuegen", "insert-calculated-fields"
  AddAppText "ShapeProperties", "form-eigenschaften", "shape-properties"
  AddAppText "ShowRatinglines", "ard-srd-bewertungslinien-ein-ausblenden", "ard-srd-show-hide-rating-lines"
  AddAppText "InsertLengthScale", "laengenmassstab-form-einfuegen", "insert-length-scale-shape"
  AddAppText "CorruptedInputSheet", "ff2ebf", ""
  AddAppText "DialogRating", "bewerten-im-dialog", "rating-by-dialog"
  AddAppText "LinkSpecialShapes", "berechnete-felder-uebersicht-einfuegen", "insert-calculated-fields-overview"
  AddAppText "InsertPlanningGrid", "planungsraster-einfuegen", "insert-planning-grid"
  AddAppText "ExportDistances", "layout-objekte-entfernungen-exportieren", "export-layout-object-distances"
  AddAppText "ExportAreas", "layout-objekte-flächen-exportieren", "export-layout-object-areas"
  

 
'Ribbons:
'Ribbton Activity Relationship Dokument
  AddAppText "groupArDocument", "Activity Relationship Dokument", "Activity Relationship document"
  AddAppText "menuArDocument", "AR Dokument", "AR document"
  
  AddAppText "buttonArNew", "Neues AR Dokument", "New AR document"
    AddAppText "buttonArNew-T", "Erstellt aus der aktuellen Arbeitsmappe ein Activity Relationship Dokument und fügt dafür das Einstellungstabellenblatt 'AR Data' ein.", "Creates an Activity Relationship document from the current workbook and inserts the settings worksheet 'AR Data'."
  AddAppText "buttonArLanguage", "Sprache / Language", "Sprache / Language"
  AddAppText "buttonArUpdates", "Updates", "Updates"
  AddAppText "buttonArDocumentation", "Dokumentation", "Documentation"

  AddAppText "menuArInput", "Eingaben", "Inputs"
    AddAppText "buttonArInputDepartments", "Layout-Objekte eintragen", "Enter layout-objects"
      AddAppText "buttonArInputDepartments-T", "Layout-Objekte eintragen und formatieren. Grundlage für Activity Relationship Charts und Diagramme.", "Enter and format layout-objects. Basis for Activity Relationship Charts and Diagrams."
    AddAppText "buttonArInputRatings", "Bewertungen eintragen", "Enter ratings"
      AddAppText "buttonArInputRatings-T", "Bewertungsauswahl eintragen und formatieren oder den Standard der SLP-Methode nutzen.", "Enter and format ratings or use standard of SLP method without change."
    AddAppText "buttonArInputReasons", "Bewertungsgründe eintragen", "Enter reasons"
      AddAppText "buttonArInputReasons-T", "Eine Auswahl von Gründen für eine detailliertere Activity Relationship Charts Bewertung erstellen.", "Create a selection of reasons for a more detailed Activity Relationship Charts evaluation."
    AddAppText "buttonArInputDocumentation", "Dokumentation aufrufen", "Access documentation"
      AddAppText "buttonArInputDocumentation-T", "Die Dokumenation wird aufrufen. Dafür muss ein Webbrowser auf dem Computer installiert sein.", "The documentation will be accessed. A web browser must be installed on your computer for this."
  AddAppText "menuArInsert", "Einfügen", "Insert"
    AddAppText "buttonArInsertTemplateGrid", "Planungsraster einfügen", "Insert planning grid"
    AddAppText "buttonArInsertSpecialField", "Berechnetes Feld einfügen", "Insert calculated field"
      AddAppText "buttonArInsertSpecialField-T", "Automatisch berechnetes Feld in die aktuelle Zelle einfügen, z. B. Layout-Scores, Materialflusslängen oder Flächenverbrauch.", "Insert automatically calculated field into the current cell, such as layout scores, material flow lengths or area consumption."
    AddAppText "buttonArLinkSpecialFields", "Berechnete Felder Übersicht einfügen", "Insert calculated fields overview"
      AddAppText "buttonArLinkSpecialFields-T", "Erstellt eine Übersichtstabelle mit Verknüpfungen zu ausgewählten berechneten Feldern ab der aktuellen Zelle.", "Creates a summary table with links to selected calculated fields starting from the current cell."



    AddAppText "buttonArInputAutoFillEvaluations", "Auswertungsbereich automatisch füllen", "Auto fill evaluations area"
      AddAppText "buttonArInputAutoFillEvaluations-T", "Füllt den Auswertungsbereich im Einstellungstabellenblatt automatisch mit allen möglichen Kombinationen für eine manuelle Bewertung direkt in der Tabelle", _
        "Fills the evaluation area in the settings worksheet automatically with all valid combinations"
    AddAppText "buttonArInputUpdateEvaluations", "Auswertungsbereich aktualisieren", "Update evaluations area"
      AddAppText "buttonArInputUpdateEvaluations-T", "Aktualisiert den Auswertungsbereich im Einstellungstabellenblatt", "Updates the evaluation area in the settings worksheet"
  AddAppText "menuArDeleteData", "Löschen", "Delete"
    AddAppText "buttonArDeleteAll", "Alle Eingaben löschen", "Delete all inputs"
    AddAppText "buttonArDeleteRatings", "Bewertungen löschen", "Delete ratings"
    AddAppText "buttonArDeleteDepartments", "Layout-Objekte löschen", "Delete layout-objects"
    AddAppText "buttonArDeleteReasons", "Bewertungsgründe löschen", "Delete rating reasons"
  

  AddAppText "menuArImport", "Importieren", "Import"
    AddAppText "buttonArImportFromArc", "Daten aus Activity Relationship Chart importieren", "Import data from Activity Relationship Chart"
    AddAppText "buttonArImportFromMatrix", "Daten aus Matrix-Tabelle importieren", "Import data from matrix table"
    AddAppText "buttonArImportFromList", "Daten aus Von-Nach Tabelle importieren", "Import data from From-To table"
    AddAppText "buttonArImportMf", "Materialfluss Layout-Objekte einfügen", "Insert material flow layout-objects"
      AddAppText "buttonArImportMf-T", "Layout-Objekte aus der definierten Von-Nach Tabelle in ein leeres Einstellungstabellenblatt 'AR-Data' importieren.", "Import layout-objects from the defined From-To table into an empty settings worksheet '" & SHEET_INPUT & "'."
    AddAppText "buttonArImportFDG", "Koordinaten aus Zwischenablage importieren", "Import coordinates from clipboard"
      AddAppText "buttonArImportFDG-T", "Importiert die Koordinaten eines Force-Directed-Graph aus der Zwischenablage in das Einstellungstabellenblatt.", "Import object coordinates on a Forced-Directed-Graph from clipboard into setup sheet."
      
    AddAppText "buttonArImportDimensions", "Abmessungen aus Diagramm importieren", "Import dimensions from diagram"
      AddAppText "buttonArImportDimensions-T", "Importiert die Abmessungen aller Layout-Objekte des aktuellen Tabellenblatts in das Einstellungstabellenblatt", "Imports the dimensions of all layout-objects in the active sheet into the setup worksheet"
      
    AddAppText "buttonArImportCoordinates", "Koordinaten aus Diagramm importieren", "Import coordinates from diagram"
      AddAppText "buttonArImportCoordinates-T", "Importiert die Positionskoordinaten aller Layout-Objekte des aktuellen Tabellenblatts in das Einstellungstabellenblatt", "Imports the position coordinates of all layout-objects in the active sheet into the setup worksheet"

  AddAppText "menuArExport", "Exportieren", "Export"
    AddAppText "buttonArExportMenu", "Daten aus Activity Relationship Chart exportieren", "Export data from Activity Relationship Chart"
      AddAppText "buttonArExportMenu-T", "Eingetragene AR-Daten als Matrix oder Von-Nach Tabelle in andere Tabellenblätter exportieren.", "Export entered AR data as a matrix or From-To table to other worksheets."
    
    AddAppText "buttonArExportDistances", "Layout-Objekt Entfernungen exportieren", "Export layout-object distances"
      AddAppText "buttonArExportDistances-T", "Ab der aktuellen Zelle wird eine Matrix oder Liste mit den Entfernungen zwischen den einzelnen Layout-Objekten eines gewählten Layouts exportiert.", _
        "Starting from the current cell, a matrix or list with the distances between the individual layout-objects of a selected layout is exported."
      
    AddAppText "buttonArExportAreas", "Layout-Objekt Flächen exportieren", "Export layout-object areas"
      AddAppText "buttonArExportDistances-T", "Ab der aktuellen Zelle wird eine Liste mit den Flächen der einzelnen Layout-Objekte eines gewählten Layouts exportiert.", _
        "Starting from the current cell, a list with the areas of the layout-objects ist exported."
      
      
    AddAppText "buttonArDiagramExportDepartmentsToObj", "Layout-Objektformen als 3D Modell exportieren", "Export layout-object shapes as 3D modell"
      AddAppText "buttonArDiagramExportDepartmentsToObj-T", "Exportiert alle Layout-Objekt- und Sonderformen des aktuellen Tabellenblatts im 3D OBJ Format.", "Exports all layout-object and special shapes on the current worksheet to 3D OBJ format."
      
    AddAppText "buttonArDiagramExportFDG", "Layout-Objektformen als Force-Directed-Graph exportieren", "Export layout-object shapes as Force-Directed-Graph"
      AddAppText "buttonArDiagramExportFDG-T", "Exportiert alle Layout-Objekt- und Sonderformen des aktuellen Tabellenblatts in eine HTML-Seite zur visuellen Simulation.", "Exports all layout-object and special shapes on the current worksheet to an HTML page for visualization und simulation."
      

  AddAppText "buttonArInfo", "Info", "Info"


'Ribbon Activity Relationship Chart
  AddAppText "groupArChart", "Activity Relationship Chart", "Activity Relationship Chart"
  AddAppText "buttonArCreateChart", "Generieren und Anpassen", "Generate and update"
    AddAppText "buttonArCreateChart-T", "Actitity Relationship Charts als Tabelle oder bestehend aus Excel Formen erzeugen, formatieren und mit eingetragenen Bewertungen befüllen.", "Create Activity Relationship Charts as a Excel table or consisting of Excel forms, format them and fill them with entered ratings."
  AddAppText "buttonArRating", "Bewerten im Dialog", "Start rating"
    AddAppText "buttonArRating-T", "Bewertung der eingetragenen Layout-Objekte über ein Dialogformular mit Auswahlfeldern.", "Evaluation of the entered layout-objects via a dialog form with selection fields."
  AddAppText "buttonArEditArc", "Editieren", "Edit chart"
    AddAppText "buttonArEditArc-T", "Direktes Editieren des Activity Relationship Chart im aktiven Tabellenblatt. Die Eingabespalte wird dabei vergrößert. Nach Fertigstellen aller Eingaben muss die Funktion 'Import aus ARC' ausgeführt werden.", "Direct editing of the Activity Relationship Chart in the active worksheet. The input column is enlarged. After completing all entries, the 'Import from ARC' function must be executed."
  AddAppText "buttonArViewArc", "Anzeigen", "View chart"
    AddAppText "buttonArViewArc-T", "Rücksetzen der vergrößerten Eingabespalte des ARCs im aktiven Tabellenblatt.", "Reset the enlarged input column of the ARC in the active worksheet."

  AddAppText "menuArChartFormat", "Formatieren", "Format"
    AddAppText "buttonArChartSetup", "Parameter einstellen", "Setup preferences"
      AddAppText "buttonArChartSetup-T", "Alle Eigenschaften und Formeinstellungen von tabellenbasiertem und formbasiertem ARC im Einstellungstabellenblatt 'AR Data' festlegen.", "Set all properties and shape settings of table-based and shape-based ARC in the 'AR Data' settings sheet."
    AddAppText "buttonArChartFormatShapes", "Layout-Objektformen formatieren", "Format layout-object shapes"
    'AddAppText "buttonArChartProperties", "Zellengröße festlegen", "Set cell sizes"
    
  AddAppText "buttonArSetupArc", "Einstellungen des Activity Relationship Chart", "Setup of Activity Relationship Charts"

'Ribbon Diagramm-Entwicklung
  AddAppText "groupArDiagram", "Diagramm-Entwicklung", "Diagram Development"
  AddAppText "buttonArDiagramStart", "Diagramm starten", "Start diagram"
    AddAppText "buttonArDiagramStart-T", "Ein Activity Relationship Diagram oder Space Relationship Diagram auf Basis von Materialfluss oder anderen Beziehungen entwickeln.", "Develop an Activity Relationship Diagram or Space Relationship Diagram based on material flow or other-than-flow relationships."

  AddAppText "menuArInsertTemplate", "Einfügen", "Insert"
    AddAppText "buttonArInsertLegend", "Bewertungstypen Legende einfügen", "Insert ratings legend shape"
      AddAppText "buttonArInsertLegend-T", "Fügt ein Legende der Bewertungstypen als Excel Form in das aktive Tabellenblatt ein.", "Inserts a legend of the rating types as an Excel form into the active worksheet."
    AddAppText "buttonArInsertLegendLines", "Bewertungstypen Legende mit Linientypen einfügen", "Insert ratings legend shape with line types"
      AddAppText "buttonArInsertLegendLines-T", "Fügt ein Legende der Bewertungstypen mit Linientypen als Excel Form in das aktive Tabellenblatt ein.", "Inserts a legend of the rating types with line types as an Excel form into the active worksheet."
    AddAppText "buttonArInsertLegendReasons", "Bewertungsgründe Legende einfügen", "Insert reasons legend shape"
      AddAppText "buttonArInsertLegendReasons-T", "Fügt ein Legende der Bewertungsgründe als Excel Form in das aktive Tabellenblatt ein.", "Inserts a legend of the reasons as an Excel shape into the active worksheet."
    
    AddAppText "buttonMfInsertLegendFlow", "Materialfluss Legende einfügen", "Insert material flow legend shape"
      AddAppText "buttonMfInsertLegendFlow-T", "Fügt ein Legende für den Materialfluss als Excel Form in das aktive Tabellenblatt ein.", "Inserts a legend of material flow as an Excel shape into the active worksheet."
    
    AddAppText "buttonArInsertLengthScale", "Längenmaßstab Form einfügen", "Insert length scale shape"
      AddAppText "buttonArInsertLengthScale-T", "Fügt die Längenmaßstab Form in das aktive Tabellenblatt ein. Notwendig für alle Space Relationship Diagrams.", "Inserts the length scale shape into the active worksheet. Required for all Space Relationship Diagrams."
    AddAppText "buttonArInsertDiagramArea", "Diagrammfläche einfügen", "Insert diagram area"
      AddAppText "buttonArInsertDiagramArea-T", "Fügt eine Rechteckform um alle vorhandenen Layout-Objekte ein und berechnet Flächen.", "Inserts a rectangular shape around all existing layout-objects and calculates areas."
    AddAppText "buttonArInsertSpecialShape", "Sonder Form einfügen", "Insert special shape"
      AddAppText "buttonArInsertSpecialShape-T", "Fügt zusätzliche und maßstäbliche Excel Formen in das aktive Tabellenblatt ein.", "Inserts additional and scaled Excel shapes into the active worksheet."

  AddAppText "buttonArDiagramShapeProperties", "Form Eigenschaften", "Shape properties"
    AddAppText "buttonArDiagramShapeProperties-T", "Eigenschaften von Formen in Space Relationship Diagrams, wie Länge oder Breite, ändern.", "Change properties of shapes in Space Relationship Diagrams, such as length or width."

  AddAppText "menuArDiagramDepartmentShapes", "Layout-Objektformen", "Layout-object shapes"
    AddAppText "buttonArDiagramChangeUnsized", "Größe anpassen auf Standardform", "Adjust shapes to template shape size"
      AddAppText "buttonArDiagramChangeUnsized-T", "Die Funktion ändert die Abmessungen aller Layout-Objektformen im aktiven Tabellenblatt auf die Größe der Vorlage im Einstellungstabellenblatt 'AR Data'.", "The function changes the dimensions of all layout-object shapes in the active worksheet to the size of the template in the settings worksheet 'AR Data'."
    AddAppText "buttonArDiagramChangeSized", "Größe anpassen nach Maßstab", "Adjust shapes to scale"
      AddAppText "buttonArDiagramChangeSized-T", "Die Funktion ändert die Abmessungen aller Layout-Objektformen im aktiven Tabellenblatt basierend auf dem Längenmaßstab auf die Größe der jeweiligen Länge und Breite im Einstellungstabellenblatt 'AR Data'.", "The function changes the dimensions of all layout-object shapes in the active worksheet based on the length scale to the size of the respective length and width in the settings worksheet 'AR Data'."
    
    AddAppText "buttonArDiagramDepartmentsSendToBack", "Layout-Objektformen in den Hintergrund", "Send to back all layout-object shapes"
    AddAppText "buttonArDiagramDepartmentsBringToFront", "Layout-Objektformen in den Vordergrund", "Bring to front all layout-object shapes"
    
    AddAppText "buttonArDiagramUpdateAllDepartments", "Layout-Objektformen austauschen", "Exchange layout-object shapes"
      AddAppText "buttonArDiagramUpdateAllDepartments-T", "Alle vorhandenen Layout-Objektformen im aktiven Tabellenblatt werden durch die Form aus dem Einstellungstabellenblatt 'AR Data' ausgetauscht.", "All existing layout-object shapes in the active worksheet are exchanged by template shape from the settings worksheet 'AR Data'."
    
    AddAppText "buttonArDiagramUpdateAllDepartmentsOnlyCaptions", "Layout-Objektformen Bezeichnungen aktualisieren", "Update layout-object shape captions"
      AddAppText "buttonArDiagramUpdateAllDepartmentsOnlyCaptions-T", "Die Bezeichnungen aller vorhandenen Layout-Objektformen im aktiven Tabellenblatt werden neu aus der Vorlage im Einstellungstabellenblatt 'AR Data' aktualisiert.", "The captions of all existing layout-objects shapes in the active worksheet are updated with the template shape from the settings worksheet 'AR Data'."
      
    AddAppText "buttonArDiagramUpdateAllDepartmentsOnlyFormats", "Layout-Objektformen Formate übertragen", "Apply layout-object shape formats"
      AddAppText "buttonArDiagramUpdateAllDepartmentsOnlyFormats-T", "Die Formate aller vorhandenen Layout-Objektformen im aktiven Tabellenblatt werden mit den Formaten und der Bezeichnung der Form aus dem Einstellungstabellenblatt 'AR Data' aktualisiert.", "The formats of all existing layout-objects shapes in the active worksheet are updated with the formats and caption of the template shape from the settings worksheet 'AR Data'."
      
    'AddAppText "buttonArAutoLayoutDRLP", "Automatische Anordnung nach DRLP", "Automatic arrangement by DRLP"
    '  AddAppText "buttonArAutoLayoutDRLP-T", "Automatische Anordnung aller Arbeitsplatzformen nach dem Double-Row-Layout-Problem Verfahren", _
    '    "Automatic arrangement of all department shapes by Double-Row-Layout-Problem method"
    AddAppText "buttonArAutoLayout", "Automatische Anordnung", "Automatic arrangement"
      AddAppText "buttonArAutoLayout-T", "Automatische Anordnung aller Layout-Objektformen", "Automatic arrangement of all layout-object shapes"


  AddAppText "menuArDiagramFormat", "Formatieren", "Format"
    AddAppText "buttonArDiagramFormatSetup", "Parameter einstellen", "Setup preferences"
    AddAppText "buttonArDiagramFormatScale", "Längenmaßstab formatieren", "Format length scale"
    AddAppText "buttonArDiagramFormatArea", "Diagrammfläche formatieren", "Format diagram area"
    AddAppText "buttonArDiagramFormatLegend", "Legendentext formatieren", "Format legend text"

  AddAppText "buttonArHighlightDepartmentTrue", "Beziehungslinien hervorheben", "Highlight relationship lines"
    AddAppText "buttonArHighlightDepartmentTrue-T", "Alle Beziehungenslinien (ARC und Materialfluss) der ausgewählten Layout-Objektform werden mit der Highlightfarbe hervorgehoben", "All relationship lines (ARC and material flow) of the selected layout-object shape are highlighted with the highlight color"
    
  AddAppText "buttonArHighlightDepartmentFalse", "Beziehungslinien farblich zurücksetzen", "Unhighlight relationship lines"
  AddAppText "buttonArHighlightDepartmentFalse-T", "Farblich hervorgehobene Beziehungenslinien (ARC und Materialfluss) der ausgewählten Layout-Objektform werden auf die Standardformatierung zurückgesetzt", "Color-highlighted relationship lines (ARC and material flow) of the selected layout-object shape are reset to the default formatting"
  


  AddAppText "buttonArCalcScore", "Score berechnen", "Calc score"
    AddAppText "buttonArCalcScore-T", "Berechnet den Layout Score und andere Werte und aktualisiert berechnete Felder im aktiven Tabellenblatt.", "Calculates the layout score and other values and updates calculated fields in the active worksheet."


'Ribbon Activity+Space Relationship Diagram
  AddAppText "groupArArdSrd", "Activity+Space Relationship Diagram", "Activity+Space Relationship Diagram"

  AddAppText "buttonArDiagramDeleteRatings", "Bewertungen entfernen", "Remove ratings"
    AddAppText "buttonArDiagramDeleteRatings-T", "Löscht alle vorhandenen Bewertungslinien im aktiven Tabellenblatt.", "Removes all existing rating lines on the current worksheet."
  AddAppText "buttonArDiagramInsertRatings", "Bewertungen einfügen", "Insert ratings"
    AddAppText "buttonArDiagramInsertRatings-T", "Fügt alle vorhandenen Bewertungen zwischen den Layout-Objekten ein.", "Inserts all existing rating lines between layout-objects."
  AddAppText "buttonArDiagramInsertRatingsFree", "Bewertungen auswählen", "Choose ratings"
    AddAppText "buttonArDiagramInsertRatingsFree-T", "Bewertungslinien nach Bewertungstypen und Bewertungsgründen ein- und ausblenden.", "Show or hide rating lines according to rating types and rating reasons."

  AddAppText "menuArArdSrdFormat", "Formatieren", "Format"
    AddAppText "buttonArDiagramSetup", "Parameter einstellen", "Setup preferences"
    AddAppText "buttonArDiagramFormatLines", "Verbindungslinien formatieren", "Format connection lines"
    AddAppText "buttonArDiagramFormatShapes", "Layout-Objektformen formatieren", "Format layout-object shapes"



'Ribbon Materialfluss
  AddAppText "groupArMaterialFlow", "Materialfluss", "Material Flow"
  AddAppText "buttonArMfArrowsInsert", "Flusspfeile einfügen", "Insert flow arrows"
    AddAppText "buttonArMfArrowsInsert-T", "Fügt alle vorhandenen Materialflusspfeile zwischen den Layout-Objekten ein.", "Inserts all existing material flow arrows between layout-objects."
  AddAppText "buttonArMfArrowsRemove", "Flusspfeile entfernen", "Remove flow arrows"
    AddAppText "buttonArMfArrowsRemove-T", "Löscht alle vorhandenen Materialflusspfeile im aktiven Tabellenblatt.", "Removes all existing material flow arrows on the current worksheet."

  AddAppText "menuArMfFormat", "Formatieren", "Format"
  AddAppText "buttonArMfSetup", "Parameter einstellen", "Setup preferences"
  AddAppText "buttonArMfFormatLines", "Flusspfeile formatieren", "Format flow arrows"


'Ribbon Tools
  AddAppText "groupArHelper", "Tools", "Tools"

 
  
'Meldungen
  AddAppText "NichtGefunden", "Nicht gefunden: ", "Not found: "
  AddAppText "SheetNotFound", "Das Tabellenblatt ist nicht vorhanden:", "Sheet name does not exist:"
  AddAppText "ColumnNotFound", "Die Spalte ist nicht vorhanden oder fehlerhaft.", "The column does not exists or incorrect."
  AddAppText "ZuwenigDaten1", "Für diese Funktion müssen Daten für Layout-Objekte, Bewertungstypen und Bewertungsgründe vorhanden sein.", _
    "To use this function you have to add layout-objects, rating types and reason codes."
  AddAppText "ZuwenigDaten2", "Öffnen Sie das Arbeitsblatt " & SHEET_INPUT & " und tragen Daten ein. Es müssen mindestens 2 Layout-Objekte eingetragen sein, um weiterzumachen.", _
    "Open the work sheet " & SHEET_INPUT & " and add your data. You have to add at least 2 layout-objects to go on."
  
  AddAppText "InputNotOK1", "Die Funktion kann nicht ausgeführt werden.", "The function cannot be executed."
  AddAppText "InputNotOK2", "Die aktuelle Arbeitsmappe ist noch kein Activity Relationship Dokument. Klicken Sie auf die Schaltfläche 'Neues AR Dokument' um weiterzumachen.", _
    "The current workbook is not yet an Activity Relationship document. Click the 'New AR document' button to continue."


  AddAppText "ArcInsertNotPossible1", "Auf diesem Tabellenblatt kann nichts eingefügt werden.", _
    "You cannot insert any items on this worksheet."
  AddAppText "ArcInsertNotPossible2", "Diese Seite dient nur für die Grunddaten von AR Dokumenten." _
    & vbNewLine & "Sie können alles auf jedem anderen Tabellenblatt in dieser Arbeitsmappe einfügen.", _
    "This page is for the basic data of the AR document only." & vbNewLine & "You can insert everything on other worksheets in this workbook."
  
  AddAppText "DiagramInsertNotPossible1", "Auf diesem Tabellenblatt kann kein Activity Relationship Diagramm eingefügt werden.", _
    "You cannot insert an Activity Relationship Diagram on this worksheet."
  AddAppText "DiagramInsertNotPossible2", "Diese Seite dient nur für die Grunddaten des Diagramms." _
    & vbNewLine & "Sie können ein Diagramm auf jedem anderen Tabellenblatt in dieser Arbeitsmappe einfügen.", _
    "This page is for the basic data of the diagram only." & vbNewLine & "You can insert an diagram on any other worksheet in this workbook."
  
  
  AddAppText "ScaleInsertNotPossible1", "Auf diesem Tabellenblatt kann keine Längenmaßstab Form eingefügt werden.", _
    "You cannot insert a length scale shape on this worksheet."
    
  AddAppText "LegendInsertNotPossible1", "Auf diesem Tabellenblatt kann keine Legenden Form eingefügt werden.", _
    "You cannot insert a diagram legend shape on this worksheet."
    
  AddAppText "LengthScaleNotFound1", "Die Längenmaßstab Form wurde nicht auf diesem Arbeitsblatt gefunden.", "The length scale shape was not found on this sheet."
  AddAppText "LengthScaleNotFound2", "Um die Funktion zu nutzen, müssen Sie diese Form einfügen.", _
    "To use this feature, you must insert this form."
    
  AddAppText "DimensionsNotFound1", "Es sind keine Abmessungen für jedes Layout-Objekt hinterlegt.", "There are no dimensions stored for each layout-object."
  AddAppText "DimensionsNotFound2", "Um die Funktion zu nutzen, müssen Sie Abmessungen (Länge, Breite) eintragen.", _
    "To use the function, you must enter dimensions (length, width)."

  AddAppText "StopDiagrammTitle", "Activity Relationship Diagramm stoppen", "Stop Activity Relationship Diagram"
  AddAppText "StopDiagramm", "Möchten Sie das Activity Relationship Diagramm abbrechen?", "Do you want to cancel the Activity Relationship Diagram?"
  
  AddAppText "NoDepartments", "Für diesen Schritt gibt es keine Layout-Objekte zum Einfügen.", "There are no layout-objects available to insert for this step."
  
  
  AddAppText "ChangeToTitle", "Activity Relationship Diagramm ändern", "Change Activity Relationship Diagram"
  
  AddAppText "ChangeToUnsized1", "Möchten Sie die Formen (Shapes) des Activity Relationship Diagramms auf Standard zurücksetzen?", _
    "Would you like to reset the shapes of the Activity Relationship Diagram to standard size?"
  AddAppText "ChangeToUnsized2", "Alle Formen werden in Länge und Breite angepasst, dass diese keinen Größenbezug zum Längenmaßstab haben und auf die Standard Form Abmessungen zurückgesetzt werden.", _
    "Alle shapes will adjusted to length and width, so that they have no size reference to length scale and are reseted to the default shape."
  
  AddAppText "ChangeToSized1", "Möchten Sie die Formen (Shapes) des Activity Relationship Diagramms mit dem Längemmaßstab skalieren?", _
    "Would you like to scale the shapes of the Activity Relationship Diagram by the length scale?"
  AddAppText "ChangeToSized2", "Alle Formen werden in Länge und Breite angepasst, dass diese einen Größenbezug zum Längenmaßstab haben .", _
    "Alle shapes will adjusted to length and width, so that they have no size reference to length scale and are reseted to the default shape."
   
  
  AddAppText "LayoutDepartmentShapeNotFound1", "Die Einstellungsform ist nicht vorhanden.", "The setup shape is not available anymore."
  AddAppText "LayoutDepartmentShapeNotFound2", "Um das zu reparieren, benennen Sie Ihr Einstellungstabellenblatt um und fügen über die Schaltfläche 'Neues Dokument' ein fehlerfreies hinzu. Dann können Sie die Einstellungsdaten kopieren.", _
    "To fix this, rename your settings worksheet and add a clean one using the 'New Document' button. Then you can copy the settings data."
  
  AddAppText "MfFromTitleNotFound", "Die Bezeichnung der Titelzeile des Von-Layout-Objekts wurde nicht gefunden.", "The title caption of the from-layout-object was not found."
  
  AddAppText "MfDepartmentsCheckForm.InsertAll", "Alle fehlenden Layout-Objekte einfügen", "Insert all missing layout-object shapes"
  AddAppText "MfDepartmentsCheckForm.InsertAll-1", "Sollen alle fehlenden Layout-Objektformen eingefügt werden?", "Should all missing layout-object shapes be inserted?"
  AddAppText "Formänderung nicht möglich1", "Die Formänderung ist nicht möglich.", "The shape change is not possible."
  AddAppText "Formänderung nicht möglich2", "Die Form wurde während der Änderung gewechselt.", "The shape was changed while updating."
  
  AddAppText "ProzessAbbrechen?1", "Der Prozess ist noch nicht abgeschlossen.", "The process is not yet complete."
  AddAppText "ProzessAbbrechen?2", "Soll der Prozess abgebrochen werden?", "Should the process be cancelled?"
  
  AddAppText "ProzessBeendet1", "Der Diagramm Prozess ist abgeschlossen.", "The diagram process is complete."
  AddAppText "ProzessBeendet2", "Alle Layout-Objekte sind eingefügt.", "All layout-objects are inserted."
  
  AddAppText "UpdateShapes", "Layout-Objektformen aktualisieren", "Update layout-object shapes"
  AddAppText "UpdateShapes1", "Sollen alle Layout-Objektformen ausgetauscht werden?", "Should all layout-object shapes be exchaned?"
  AddAppText "UpdateShapes2", "Dabei werden alle Beziehungen und Materialflüsse entfernt und müssen wieder manuell hinzugefügt werden.", "All relationships and material flows are removed and must be added again manually."
  
  AddAppText "UpdateShapesOnlyFormats1", "Sollen die Formateinstellungen aller Layout-Objektformen aktualisiert werden?", "Should all layout-object shapes formats be updated?"
  AddAppText "UpdateShapesOnlyFormats2", "Dabei werden die Texte der Layout-Objektformen neu generiert.", "Layout-object shape captions are regenerated"
  
  AddAppText "UpdateShapesOnlyCaptions1", "Sollen die Bezeichnungen aller Layout-Objektformen aktualisiert werden?", "Should all layout-object shapes captions be updated?"
  AddAppText "UpdateShapesOnlyCaptions2", "Dabei werden die Texte der Layout-Objektformen gelöscht und neu generiert.", "Layout-object shape captions are deleted and regenerated"
  
  
  AddAppText "DeleteTemplateFile", "Planungsraster Vorlagen Arbeitsmappe entfernen", "Remove planning grid template workbook"
  AddAppText "DeleteTemplateFile1", "Soll die Vorlage für Planungsraster entfernt werden?", "Should the planning grid template be removed?"
  AddAppText "DeleteTemplateFile2", "Eine Vorlagen-Arbeitsmappe kann jederzeit wieder als Vorlagen hinzugefügt werden.", "A template workbook can be added again as a template at any time."
  
  AddAppText "SheetInputFehlerhaft", "AR Data Einstellungsblatt ist fehlerhaft", "AR Data input sheet is corrupted"
  AddAppText "SheetInputFehlerhaft1", "Im Einstellungstabellenblatt AR Data sind notwendige Feldnamen nicht mehr vorhanden. Die Aktion kann nicht ausgeführt werden.", "The required field names are no longer present in the " & SHEET_INPUT & " setup worksheet. The action cannot be performed."
  AddAppText "SheetInputFehlerhaft2", "Das Problem kann durch Einfügen eines neuen fehlerfreien AR Data Tabellenblatts und manuellem Kopieren der Daten behoben werden.", "The problem can be solved by inserting a new error-free AR Data version and manually copying the data."
  
  AddAppText "AuswertungenAktualisiert1", "Auswertungen wurden aktualisiert.", "Evaluations has been updated."
  AddAppText "AuswertungenAktualisiert2", "Der Auswertungsbereich im Einstellungstabellenblatt '" & SHEET_INPUT & "' wurde aktualisiert.", "The evaluation area in the setup worksheet '" & SHEET_INPUT & "' has been updated."

  AddAppText "KeineArbeitsplatzformen1", "Auf dem aktuellen Arbeitsblatt wurden keine Layout-Objektformen gefunden.", "No layout-object shapes were found on the current worksheet."
  AddAppText "KeineArbeitsplatzformen2", "Ohne Layout-Objektformen kann die Funktion nicht ausgeführt werden.", "Without layout-object shapes, the function cannot be performed."
  
  
  AddAppText "KeineDaten", "Für die Funktion sind keine Daten vorhanden:", "No data available for this function:"
  
  AddAppText "ImportKoordinaten1", "Sollen die Koordinaten aller Layout-Objektformen des aktuellen Tabellenblatts in das Einstellungstabellenblatt " & SHEET_INPUT & " übernommen werden?", _
    "Should the coordinates of all layout-objects in the active sheet be transferred to the setup worksheet " & SHEET_INPUT & "?"
  AddAppText "ImportKoordinaten2", "Bereits vorhandene Koordinaten werden dabei überschrieben.", "Existing coordinates will be overwritten."
  
  
  AddAppText "ImportAbmessungen1", "Sollen die Abmessungen aller Layout-Objektformen des aktuellen Tabellenblatts in das Einstellungstabellenblatt " & SHEET_INPUT & " übernommen werden?", _
    "Should dimensions of all layout-objects in the active sheet be transferred to the setup worksheet " & SHEET_INPUT & "?"
  AddAppText "ImportAbmessungen2", "Bereits vorhandene Abmessungen werden dabei überschrieben.", "Existing dimensions will be overwritten."
  
  
  AddAppText "DateiÖffnen", "3D Modell einfügen", "Insert 3D Modell"
  AddAppText "ObjErzeugt", "Das 3D Modell wurde erzeugt.", "The 3d modell was created."
  AddAppText "DateiÖffnen2", "Soll das Modell auf das aktive Tabellenblatt eingefügt werden?", "Do you want to insert the model into the active sheet?"
    
  AddAppText "FehlerImportFDG1", "Beim Importieren aus der Zwischenablage ist ein Fehler aufgetreten.", "An error occurred while importing from the clipboard."
  AddAppText "FehlerImportFDG2", "Das Datenformat der Zwischenablage passt nicht um Force-Directed-Graph.", "The clipboard data format does not match Force-Directed-Graph"
  AddAppText "ImportFDGErfolg1", "Die Koordinaten des Force-Directed-Graphs wurden importiert.", "The coordinates of the force-directed graph have been imported."
    
  AddAppText "PfadNichtGefunden", "Der Pfad zum Ordner der Dokumentations-Dateien wurde nicht gefunden. Wählen Sie den Ordner DOC.", _
    "The path to the documentation folder was not found. Choose the folder DOC."
  AddAppText "DateiNichtGefunden", "Die Datei wurde nicht gefunden.", "The file was not found."
  AddAppText "NeuenPfadWählen", "Möchten Sie einen neuen Pfad zur Dokumentation auswählen?", "Do you want to choose a new path to documentation?"
  AddAppText "NeuerPfadGesetzt", "Der neue Pfad zur Dokumentation wurde gesetzt.", "The new path to documentation has been established."
  AddAppText "PfadZurDoku", "Pfad zur Dokumentation festlegen. Wählen Sie den Ordner DOC.", "Choose path to documentation. Choose the folder DOC."
  
  
  AddAppText "ArcGenerateAllRatingsInSetupSheet", "Auswertungsbereich befüllen", "Fill evaluation area"
  AddAppText "ArcGenerateAllRatingsInSetupSheet1", "Soll der Auswertungsbereich in " & SHEET_INPUT & " mit allen Layout-Objekt Kombinationen für eine manuelle Bewertung direkt in der Tabelle befüllt werden?", _
    "Should the evaluation area in " & SHEET_INPUT & " be filled directly in the sheet with all layout object combinations for manual evaluation?"
  AddAppText "ArcGenerateAllRatingsInSetupSheet2", "Bereits vorhandene Bewertungen bleiben dabei erhalten.", "Existing ratings will be retained."
  AddAppText "ArcGenerateAllRatingsInSetupSheetOk0", "Es wurden keine Layout-Objekt Kombinationen eingefügt. Alle Kombinationen sind bereits vorhanden.", _
    "No layout-object combinations were inserted. All combinations already exist."
  AddAppText "ArcGenerateAllRatingsInSetupSheetOk", "Es wurden {{value}} Layout-Objekt Kombinationen eingefügt.", "{{value}} layout object combinations were inserted."
  
  
  'Allgemein
  AddAppText "Ok", "Ok", "Ok"
  AddAppText "Ja", "Ja", "Yes"
  AddAppText "Nein", "Nein", "No"
  AddAppText "Close", "Schließen", "Close"
  AddAppText "Apply", "Übernehmen", "Apply"
  AddAppText "Solve", "Beheben", "Solve"
  AddAppText "Start", "Starten", "Start"
  AddAppText "Attention", "Achtung", "Attention"
  AddAppText "Information", "Information", "Information"
  AddAppText "Cancel", "Abbrechen", "Cancel"
  AddAppText "Import", "Importieren", "Import"
  AddAppText "Insert", "Einfügen", "Insert"
  AddAppText "Ändern", "Ändern", "Change"
  AddAppText "Speichern", "Speichern", "Save"
  AddAppText "Zuweisen", "Zuweisen", "Assign"
  AddAppText "Vorlage", "Vorlagen", "Templates"
  AddAppText "Position", "Position", "Position"
  AddAppText "Arbeitsplatz", "Layout-Objekt", "Layout-object"
  AddAppText "Arbeitsplätze", "Layout-Objekte", "Layout-objects"
  AddAppText "Arbeitsplatzformen", "Layout-Objektform(en)", "Layout-object(s)"
  AddAppText "ist ungültig", "ist ungültig", "is not valid"
  AddAppText "Bewertungstyp", "Bewertungstyp", "Rating type"
  AddAppText "Typ", "Typ", "Type"
  AddAppText "Datei", "Datei", "file"
  AddAppText "Bewertungsgrund", "Bewertungsgrund", "Reason code"
  AddAppText "Grund", "Grund", "Reason"
  AddAppText "Punktebewertung", "Punktebewertung", "Total closeness rating (TCR points)"
  AddAppText "Bezeichnung", "Bezeichnung", "Description"
  AddAppText "ElementeImportiert", "Element(e) geändert oder importiert", "items were changed or imported"
  AddAppText "Bemerkung", "Bemerkung", "Comment"
  AddAppText "NichtBerechnet", "nicht berechnet", "not calculated"
  AddAppText "AlleEinfügen", "Alle einfügen", "Insert all"
  AddAppText "Name", "Name", "Name"
  AddAppText "Update", "Update", "Update"
  AddAppText "keines ausgewählt", "keines ausgewählt", "nothing selected"
  AddAppText "Fläche", "Fläche", "Area"
  AddAppText "KeineElemente", "(keine Layout-Objekts vorhanden)", "(no layout-objects available)"
  AddAppText "MehrereArbeitsplätze", "Mehrere Layout-Objekte:", "More layout-objects:"
  AddAppText "Materialfluss", "Materialfluss", "Material flow"
  AddAppText "Diagrammtyp", "Diagrammtyp", "Diagram type"
  AddAppText "Activity Relationship Diagram", "Activity Relationship Diagram", "Activity Relationship Diagram"
  AddAppText "Activity Relationship Chart", "Activity Relationship Chart", "Activity Relationship Chart"
  AddAppText "Space Relationship Diagram", "Space Relationship Diagram", "Space Relationship Diagram"
  AddAppText "ohne", "ohne", "without"
  AddAppText "mit", "mit", "with"
  AddAppText "Maßstab", "Maßstab", "scale"
  AddAppText "Datenquelle", "Beziehungsquelle", "Relation source"
  AddAppText "Einfügemodus", "Einfügemodus", "Insert method"
  AddAppText "Von-Nach Tabelle", "Von-Nach Tabelle", "from-to table"
  AddAppText "Vorschau", "Vorschau", "Preview"
  
  AddAppText "Reihenfolge", "Reihenfolge", "Sequence"
  AddAppText "Schritt(e)", "Schritt(e)", "step(s)"
  AddAppText "Raster", "Raster", "Grid"
  AddAppText "Charttyp", "Charttyp", "Chart type"
  AddAppText "Format", "Formatierung", "Formatting"
  AddAppText "Auswahl", "Auswahl", "Choice"
  AddAppText "Arbeitsmappe", "Arbeitsmappe", "workbook"
  AddAppText "Fluss", "Fluss", "flow"
  AddAppText "min", "minimaler", "minimun"
  AddAppText "med", "mittlerer", "average"
  AddAppText "max", "maximaler", "maximum"
  AddAppText "Anordnen", "Layout anordnen", "Arrange layout"
  AddAppText "Optimieren", "Optimieren", "Optimizing"
  AddAppText "Gefunden", "Gefunden", "Found"
  AddAppText "Finden", "Suchen nach", "Search for"
  AddAppText "Auswählen", "Auswählen", "Select"
  AddAppText "Alle", "Alle", "All"
  AddAppText "NurAusgewählter", "Nur Ausgewählter", "Only selected"
  AddAppText "Entfernung", "Entfernung", "Distance"
  AddAppText "VonListe", "Von", "From"
  AddAppText "NachListe", "Nach", "To"
  AddAppText "Exportieren", "Exportieren", "Export"
  AddAppText "Matrix", "Matrix", "Matrix"
  AddAppText "Liste", "Liste", "List"
  AddAppText "Layout-Objekt", "Layout-Objekt", "Layout-object"
  AddAppText "Sonderform", "Sonderform", "Special shape"
  AddAppText "DiagramArea", "Diagrammfläche", "Diagram area"
  
  'ShowRatinglinesForm
  AddAppText "ShowRatinglinesForm.Caption", "Bewertungslinien ein-/ausblenden", "Show/hide rating lines"
  AddAppText "ShowRatinglinesForm.Label1", "Markieren Sie alle Bedingungen, um eine Bewertungslinie anzuzeigen.", "Mark all conditions to show a rating line."
  
  'Rating Dialog Userform
  AddAppText "DialogForm.Caption", "Activity Relationship Chart: Layout-Objekt-Beziehungen bewerten", "Activity Relationship Chart: Rate layout-object relations"
  AddAppText "DialogForm.Label1", "Wie wichtig ist, dass diese Layout-Objekte nahe zueinander positioniert sind?", "How important it is that these layout-objects are close to each other?"
  AddAppText "DialogForm.Label3", "Bewertungstyp", "Rating value"
  AddAppText "DialogForm.Label4", "Bewertungsgründe", "Reason code"
  AddAppText "DialogForm.Label5", "Einen auswählen", "Choose one"
  AddAppText "DialogForm.Label6", "Mehrfachauswahl möglich", "Select more"
  AddAppText "DialogForm.Label7", "Bemerkungen", "Comments"
  AddAppText "DialogForm.CommandButtonFirst", "Erste Bewertung", "First rating"
  AddAppText "DialogForm.CommandButtonPrev", "Vorherige Bewertung", "Previous rating"
  AddAppText "DialogForm.CommandButtonNext", "Nächste Bewertung", "Next rating"
  AddAppText "DialogForm.CommandButtonLast", "Letzte Bewertung", "Last rating"
  AddAppText "von", "von", "of"
  AddAppText "Neue Bewertung?", "Neue Bewertung beginnen. Alle Daten werden dabei gelöscht.", "Start a new rating? All data on the chart will be deleted."
  AddAppText "Neue Bewertung", "Neue Bewertung", "New rating"



  'Generate Chart Userform
  AddAppText "GenerateArcForm.CheckboxShapeBackcolor", "Hintergrundfarbe des Bewertungscodes verwenden", "Use background color of rating value"
  AddAppText "GenerateArcForm.Caption", "Activity Relationship Chart einfügen", "Insert Activity Relationship Chart"
  AddAppText "GenerateArcForm.LabelSheet", "Formateinstellungen des Charts", "Format of chart"
  AddAppText "GenerateArcForm.Label3", "Sichtbare Bewertungsgründe", "Visible reason codes"
  AddAppText "GenerateArcForm.NewSheetChart", "Neues Chart einfügen ab Zelle (links, oben)", "Insert new chart beginning cell (left, top)"
  AddAppText "GenerateArcForm.UpdateSheetChart", "Chart anpassen ab Zelle (links, oben)", "Update chart beginning cell (left, top)"
  AddAppText "GenerateArcForm.ButtonUpdateChart", "Chart anpassen", "Update chart"
  AddAppText "GenerateArcForm.ButtonNewChart", "Chart einfügen", "Insert chart"
  
  AddAppText "GenerateArcForm.CheckBoxSheetColor", "Textfarbe verwenden", "Use text color"
  AddAppText "GenerateArcForm.CheckboxSheetSplitted", "Geteilte Bewertung mit Bewertungsgründen", "Splitted rating with reason codes"
  AddAppText "GenerateArcForm.CheckBoxSheetRatings", "Bewertungen anzeigen", "Show ratings"
  AddAppText "GenerateArcForm.CheckBoxSheetCaptions", "Zusätzliche Layout-Objekt Bezeichnungen", "Additional layout-object descriptions"
  
  AddAppText "GenerateArcForm.PageSheet", "Tabellen Chart", "Sheet based chart"
  AddAppText "GenerateArcForm.PageShape", "Shape Chart", "Shape based chart"
  AddAppText "GenerateArcForm.Label4", "Welches Activity Relationship Chart soll eingefügt werden?", "What type of Activity Relationship Chart should be inserted?"
  
  
  'SetupArcForm
  AddAppText "SetupArcForm.Caption", "Activity Relationship Chart Einstellungen", "Activity Relationship Chart setup"
  AddAppText "SetupArcForm.CheckBoxArcDialogAllDepartments", "Immer alle Layout-Objekte anzeigen", "Always show all layout-objects"
  AddAppText "SetupArcForm.Label3", "Filter für Layout-Objekte", "Filter of layout-objects"
  AddAppText "SetupArcForm.Label2", "Bewerten-Dialog", "Rating dialog"
  

  'Output Matrix Userform
  AddAppText "InsertMatrixForm.Caption", "Matrix Tabelle einfügen", "Insert matrix table"
  AddAppText "InsertMatrixForm.Label1", "Welche Tabelle soll in das aktuelle Tabellenblatt an der ausgewählten Zelle eingefügt werden?", "Which table you want to insert to the current sheet at selected cell?"
  AddAppText "InsertMatrixForm.CommandButtonInsert", "Matrix einfügen", "Insert matrix"

'ExportMenuForm
  AddAppText "ExportMenuForm.ButtonInsert", "Einfügen ab aktueller Zelle", "Insert from current cell on"
  AddAppText "ExportMenuForm.Caption", "Activity Relationship Daten exportieren", "Export Activity Relationship data"
  AddAppText "ExportMenuForm.PageMatrix", "Matrix-Tabelle", "Matrix table"
  AddAppText "ExportMenuForm.PageFromTo", "Von-Nach Tabelle", "From-To table"
  AddAppText "ExportMenuForm.LabelMatrix", "Einstellungen", "Setup"
  AddAppText "ExportMenuForm.LabelFromTo", "Einstellungen", "Setup"
  AddAppText "ExportMenuForm.CheckBoxMatrixShowDescriptions", "Bezeichnungen anzeigen", "Show descriptions"
  AddAppText "ExportMenuForm.CheckBoxMatrixFillUpperHalf", "Obere Hälfte befüllen (1)", "Fill upper half (1)"
  AddAppText "ExportMenuForm.Label5", "Auswerten nach", "Evaluate according to"
  AddAppText "ExportMenuForm.CheckBoxMatrixPoints", "Punktebewertung einfügen (nur für Bewertungstyp)", "Insert scoring (only for rating type)"
  AddAppText "ExportMenuForm.CheckBoxFromToCodes", "Bewertungsgründe anzeigen", "Show reasons"

'ImportMatrixForm
  
  AddAppText "ImportMatrixForm.Title", "Matrix-Tabelle importieren", "Import matrix table"
  AddAppText "ImportMatrixForm.Text", "Über diese Funktion können Sie Daten in Ihr Activity Relationship Chart aus einer Matrix-Tabelle importieren. Es werden nur Bewertungen importiert, für die bereits Layout-Objekte definiert wurden.", _
    "This function allows you to import data into your Activity Relationship Chart from a matrix table. Only assessments for which layout-objects has already been defined are imported."
  AddAppText "ImportMatrixForm.Label1", "Markieren Sie dafür den Zellbereich mit den Überschriften aus Zeilen und Spalten", _
    "Select the cell range with the headings from rows and columns"
  AddAppText "ImportMatrixForm.Label5", "Wählen Sie den Bereich", "Select the data range"
  AddAppText "ImportMatrixForm.OptionButton1", "Oberer Bereich (1)", "Upper half (1)"
  AddAppText "ImportMatrixForm.OptionButton2", "Unterer Bereich (2)", "Lower half (2)"
  AddAppText "ImportMatrixForm.Label6", "Welchem Bewertungsgrund zuordnen", "Link to which reason code"
  
  AddAppText "KeinZellbereichMarkiert1", "Es wurde noch kein Zellbereich mit der Matrix-Tabelle ausgewählt.", _
    "You have not yet selected a range of cells with the matrix table."
  AddAppText "KeinZellbereichMarkiert2", "Es müssen mindestens 3x3 Zellen ausgewählt werden. Die Auswahl muss den Layout-Objektnamen als Zeilen- und Spaltenüberschrift beinhalten.", _
    "You must select at least 3x3 cells. The selection must include the layout-object name as row and column heading."

  AddAppText "ZuwenigZellenMarkiert1", "Die Auswahl der Zellen muss quadratisch sein und mindestens 3x3 Zellen groß sein.", _
    "The selection of cells must be square and at least 3x3 cells in size."
  AddAppText "ZuwenigZellenMarkiert2", "Sie muss auch den Layout-Objektnamen als Zeilen- und Spaltenüberschrift beinhalten.", _
    "It must also include the layout-object name as row and column heading."
    
  AddAppText "KeinCodeAusgewählt1", "Sie haben noch keine Begründung ausgewählt.", "You have not selected a rating reason yet."
  AddAppText "KeinCodeAusgewählt2", "Jede Bewertung, die sie importieren, wird diesem Bewertungsgrund zugeordnet.", _
    "Every rating you import will be assigned to this rating reason."
    
  AddAppText "ImportErfolg", "Der Import war erfolgreich!", "The import was successfull!"
  AddAppText "ImportElemente", "Es wurden Daten importiert: ", "Data was imported: "
  AddAppText "ImportKeine0", "Der Import wurde abgeschlossen", "Import finished"
  AddAppText "ImportKeine1", "Es wurden keine Daten importiert." & vbNewLine & "Das kann auch bedeuten, dass die zu importierenden Daten bereits vorhanden sind.", _
    "No data was imported." & vbNewLine & "This may also mean that the data to be imported already exists."

  AddAppText "ShapeVorhandenMarkiert", "Die Layout-Objektform ist vorhanden und wird markiert.", "The layout-object shape exists and is marked."

'ImportListForm
  
  AddAppText "ImportListForm.Title", "Von-Nach Tabelle importieren", "Import From-To table"
  AddAppText "ImportListForm.Text", "Über diese Funktion können Sie Daten in Ihr Activity Relationship Chart aus einer Von-Nach-Tabelle importieren. Es werden nur Bewertungen importiert, für die bereits Layout-Objekte definiert wurden.", _
    "This feature allows you to import data into your Activity Relationship Chart from a From-To table. Only data for which layout-objects have already been defined are imported."
  AddAppText "ImportListForm.Label1", "Markieren Sie den Zellbereich ohne die Zeilen-Überschriften", _
    "Select the cell range without the row headings"
  AddAppText "ImportListForm.Label6", "Welchem Bewertungsgrund zuordnen", "Link to which reason code"
  AddAppText "ImportListForm.Label7", "Reihenfolge der Spalten:", "Sequence of columns:"
  
  AddAppText "ImportListMarkierungUngültig1", "Die Zellauswahl ist ungültig.", "The selected cell range is not valid."
  AddAppText "ImportListMarkierungUngültig2", "Es müssen mindestens 3 und höchstens 4 Spalten ausgewählt werden.", _
    "A minimum of 3 and a maximum of 4 columns must be selected."
  
  
'AR Diagramme
  AddAppText "ardModul.InsertCaption1", "Layout-Objekte ", "Insert layout-objects with "
  AddAppText "ardModul.InsertCaption1s", "", "Insert "
  AddAppText "ardModul.InsertCaption2", " einfügen", ""

'Neues Dokument
  AddAppText "NewDocumentTitle", "Neues AR Dokument bereit", "New AR document ready"
  AddAppText "NewDocument1", "Die Arbeitsmappe ist jetzt bereit für Activity Relationsships.", "The workbook is now ready for Activity Relationships."
  AddAppText "NewDocument2", "Fügen Sie Ihre Layout-Objekte ein und generieren dann Ihre Charts und Diagramme.", "Insert your layout-objects and then generate your charts and diagrams."
  
  AddAppText "AlreadyARDocumentTitle", "Aktuelles Dokument bereit", "Current document ready"
  AddAppText "AlreadyARDocument1", "Ihre aktuelle Arbeitsmappe ist bereits ein Activity Relationship Dokument.", _
    "Your current workbook is already an Activity Relationship document."
  AddAppText "AlreadyARDocument2", "Fügen Sie Ihre Layout-Objekte ein und generieren dann Ihr Chart." & vbNewLine & _
    "Sie können jedes Excel Dokument zu einem Activity Relationship Dokument machen, indem Sie diese Funktion aufrufen.", _
    "Insert your layout-objects and then generate your chart." & vbNewLine & _
    "You can turn any Excel document into an Activity Relationship document by calling this function."


'InsertPlanningGridForm
  AddAppText "InsertPlanningGridForm.Caption", "Planungsraster Tabellenblatt einfügen", "Insert planning grid sheet"
  AddAppText "InsertPlanningGridForm.Label1", "Vorlage für Planungsraster auswählen und einfügen oder Vorlagen-Arbeitsmappe festlegen", _
    "Choose planning grid template or select workbook template"
  AddAppText "InsertPlanningGridForm.Label2", "Tabellenname", "Sheet caption"
  AddAppText "PlanungsrasterVorlageWählen", "Planungsraster-Vorlage wählen", "Choose planning grid template workbook"
  AddAppText "Planungsraster", "Planungsraster", "Planning grid"
  AddAppText "InsertPlanningGridForm.Label5", "Spaltenbreite (1)", "Column width (1)"
  AddAppText "InsertPlanningGridForm.Label6", "Zeilenhöhe (2)", "Row height (2)"
  AddAppText "InsertPlanningGridForm.Label7", "Spalten (3)", "Columns (3)"
  AddAppText "InsertPlanningGridForm.Label8", "Zeilen (4)", "Rows (4)"
  AddAppText "InsertPlanningGridForm.Page1", "Vorlage-Dokument einfügen", "Insert template document"
  AddAppText "InsertPlanningGridForm.Page2", "Tabellenraster einfügen", "Insert sheet grid"
  

'Import
  AddAppText "ImportDataTitle-arc", "Daten aus Activity Relationship Chart importieren", "Import data from Activity Relationship Chart"
  
  AddAppText "ImportDataFromChartSuccessTitle", "Daten aus Chart übernommen", "Data applied from chart"
  AddAppText "ImportDataFromChartSuccess1", "Alle Daten wurden fehlerfrei aus dem Chart übernommen.", _
    "All data was correctly applied from chart."
  AddAppText "ImportDataFromChartSuccess2", "Sie können jetzt weiter mit den Daten arbeiten.", _
    "You can now use them for other functions."
    
  AddAppText "ImportDataFromChartFailureTitle", "Fehler beim Übernehmen aus Chart", "Failure applying data from chart"
  AddAppText "ImportDataFromChartFailure1", "Beim Übernehmen sind Fehler aufgetreten. Nicht alle Daten konnten übernommen werden.", _
    "There were failures while importing data. Not all values could have been applied."
  AddAppText "ImportDataFromChartFailure2", "", ""
  
  AddAppText "ImportDataTitle-matrix", "Daten aus Matrix-Tabelle importieren", "Import data from matrix table"
  
  
  'ARC
  AddAppText "ArcNotFoundOnActiveSheetTitle", "Kein Activity Relationship Chart gefunden", "No Activity Relationship Chart"
  AddAppText "ArcNotFoundOnActiveSheet", "Auf dem aktuellen Tabellenblatt wurde kein Activity Relationship Chart gefunden.", _
    "No Activity Relationship Chart was found on the active sheet."
  AddAppText "ArcNotFoundOnActiveSheet2", "Um diese Funktion zu nutzen, müssen Sie vorher ein Tabellenblatt mit einem generierten Activity Relationship Chart auswählen.", _
    "To use this function you have to select a sheet with a generated Activity Relationship Chart."
  
  AddAppText "ArcFoundOnActiveSheet", "Klicken Sie auf die Schaltfläche 'Importieren', um die Daten dieses Activity Relationship Charts zu übernehmen.", _
    "Click on button 'Import' to apply all data of this Activity Relationship Chart. Existing data will be overwritten. You can't undo this process."
  
  AddAppText "ArcFoundOnActiveSheet2", "Bereits vorhandene Daten werden dabei überschrieben. Der Schritt kann nicht rückgängig gemacht werden.", _
    "Existing data will be overwritten. You can't undo this process."
  
  AddAppText "GotoSetup", "Zu den Einstellungen", "To setup sheet"
  
  
  
'Neues Dokument
  AddAppText "NewDocumentForm.Title", "Neues Activity Relationships Dokument", "New Activity Relationships Document"
  AddAppText "NewDocumentForm.Text", "Mit dieser Funktion können Sie die aktuelle Arbeitsmappe zu einem Activity Relationships Dokument machen." & vbNewLine & vbNewLine & "Dabei wird nur ein Einstellungstabellenblatt in die Arbeitsmappe eingefügt. Weitere Anpassungen erfolgen nicht.", _
    "This function allows you to make the current workbook into an Activity Relationships document." & vbNewLine & vbNewLine & "Only a settings worksheet is inserted into the workbook. No further adjustments are made."
  AddAppText "NewDocumentForm.Label7", "Sprache des Einstellungsblatts", "Language of setup sheet"
  AddAppText "NewDocumentForm.CheckBox1", "Bewertungstypen in Englisch", "Rating values in English"
  AddAppText "NewDocumentForm.CheckBox2", "Vorschläge für Bewertungsgründe einfügen", "Add examples of rating reasons"
  


  'Question Dlg
  AddAppText "DeleteTitle", "Daten löschen", "Delete data"
  
  AddAppText "DeleteAll1", "Möchten Sie alle eingegebenen Daten löschen?", "Do you want to delete all entered data?"
  AddAppText "DeleteAll2", "Sie erhalten dadurch wieder eine leere Vorlage. Formate und Einstellwerte bleiben erhalten. Der Vorgang kann nicht rückgängig gemacht werden.", _
    "This will give you an empty template again. Formats and settings will remain intact. The process cannot be undone."
  
  AddAppText "DeleteNoUndo", "Der Vorgang kann nicht rückgängig gemacht werden.", "The process cannot be undone."

  AddAppText "DeleteRatings1", "Möchten Sie alle Bewertungen löschen?", "Do you want to delete all ratings?"
  
  AddAppText "DeleteReasons1", "Möchten Sie alle Bewertungsgründe löschen?", "Do you want to delete all rating reasons?"
  
  AddAppText "DeleteDepartments1", "Möchten Sie alle Layout-Objektdaten löschen?", "Do you want to delete all layout-object data?"
  AddAppText "AllDeleted1", "Alle eingegebenen Daten wurden gelöscht.", "All entered data has been deleted."
  AddAppText "AllDeleted2", "Das Activity Relationship Dokument ist jetzt bereit für eine Neueingabe.", "The Activity Relationship Document is now ready for new inputs."
  
  AddAppText "ArHoheAnzahl1", "Die Anzahl der Layout-Objektelemente ist sehr hoch. Eine sinnvolle Arbeit mit der Funktion ist dadurch schwierig möglich.", "The number of layout-object elements is very high, making it difficult to work effectively with the function."
  AddAppText "ArHoheAnzahl2", "Soll die Funktion trotzdem weiter ausgeführt werden?", "Should the function continue to execute anyway?"
  
  AddAppText "Layoutobjekt-Zuweisen", "Layout-Objekt zuweisen", "Assign layout-object"
  AddAppText "Layoutobjekt-Zuweisen1", "Soll der Form der Name des ausgewählten Layout-Objekts zugewiesen werden?", "Should the name of the selected layout-object be assigned to the shape?"
  AddAppText "Layoutobjekt-Zuweisen2", "Der Name der ausgewählten Form wird dabei sofort geändert.", "The name of the selected shape is changed immediately."
  
  
  
  
  
  
  'Neues Tabellenblatt
  AddAppText "Raster-3", "Dreieckraster", "Triangle grid"
  AddAppText "Raster-4", "Viereckraster", "Square grid"
  
  'DepartmentsCheckForm
  AddAppText "DepartmentsCheckForm.Caption", "Relationship Diagram prüfen", "Check relationship diagram"
  AddAppText "DepartmentsCheckForm.Label1", "Es wurden alle Elemente gegen die Layout-Objektformen auf dem aktuellen Arbeitsblatt geprüft.", "All item have been checked against the layout-object shapes on the current worksheet."
  'AddAppText "DepartmentsCheckForm.Label2", "Alle Arbeitsplatz Formen sind auf dem aktuellen Arbeitsblatt vorhanden.", "All department shapes are present on the current worksheet."
  'AddAppText "DepartmentsCheckForm.Label2b", "Nicht vorhandene Arbeitsplatz Formen", ""
  
  
  
  'MfDepartmentsCheckForm
  AddAppText "MfDepartmentsCheckForm.Caption", "Von-Nach Tabelle prüfen", "Check From-To table"
  AddAppText "MfDepartmentsCheckForm.Label1", "Es wurden alle Elemente der Von-Nach Tabelle gegen die Layout-Objektformen auf dem aktuellen Arbeitsblatt geprüft.", "All item of the From-To table have been checked against the layout-object shapes on the current worksheet."
  AddAppText "MfDepartmentsCheckForm.Label2", "Alle Layout-Objektformen sind auf dem aktuellen Arbeitsblatt vorhanden.", "All layout-object shapes are present on the current worksheet."
  AddAppText "MfDepartmentsCheckForm.Label2b", "Nicht vorhandene Layout-Objektformen", "Non existing layout-objects"
  
  
  'MfExportDepartmentsToArc
  AddAppText "MfExportDepartmentsToArc", "Layout-Objekte aus Von-Nach Tabelle einfügen", "Insert layout-objects of from-to table"
  AddAppText "MfExportDepartmentsToArc1", "Sollen die fehlenden Layout-Objekte aus der Von-Nach Tabelle in die Layout-Objektliste eingefügt werden?", "Should the missing layout-objects of from-to table be inserted into layout-object list?"
  AddAppText "MfExportDepartmentsToArc2", "Bestehende Bewertungen werden nicht geändert. Hinzufügte Layout-Objekte können manuell wieder gelöscht werden.", "Existing ratings will not be changed. Added layout-objects can be deleted manually."
  
  AddAppText "MfExportDepartmentsToArc3", "Es wurden Materialfluss Layout-Objekte ins ARC eingefügt:", "Material flow layout-objects added:"
  
  'InsertSpecialFieldForm
  AddAppText "InsertSpecialFieldForm.Caption", "Berechnete Felder einfügen", "Insert calculated fields"
  AddAppText "InsertSpecialFieldForm.Label1", "Das ausgewählte berechnete Feld wird an die aktuelle Zellposition eingefügt.", "The selected calculated field is inserted at the current cell position."
  
  
  'LinkSpecialShapesForm
  AddAppText "LinkSpecialShapesForm.Caption", "Berechnete Felder Übersichtstabelle", "Calculated fields overview table"
  AddAppText "Tabellenblätter", "Tabellenblätter", "Worksheets"
  AddAppText "BerechneteFelder", "Berechnete Felder", "Calculated fields"
  AddAppText "LinkSpecialShapesForm.Label3", "Es können mehrere Tabellenblätter und berechnete Felder ausgewählt werden. Bereits vorhandene Zellinhalte werden überschrieben.", _
    "Multiple worksheets and calculated fields can be selected. Existing cell contents will be overwritten."
  
  
  'InsertSpecialShapeForm
  AddAppText "InsertSpecialShapeForm.Caption", "Sonder Formen einfügen", "Insert special shapes"
  AddAppText "InsertSpecialShapeForm.Label1", "Form auswählen", "Choose shape"
  AddAppText "Länge", "Länge", "Length"
  AddAppText "Breite", "Breite", "Width"
  AddAppText "Höhe", "Höhe", "Height"
  AddAppText "Block", "Block (Rechteck)", "Block (rectangle)"
  AddAppText "Weg", "Weg (Linie)", "Aisle (line)"
  
  
  'ArStartDiagramForm
  AddAppText "ArDiagramInsertStartForm.Caption", "Activity Relationship Diagram oder Space Relationship Diagram starten", "Start Activity Relationship Diagram or Space Relationship Diagram"
  
  AddAppText "ArDiagramInsertNextForm.Caption", "Relationship Diagram entwickeln", "Develop relationship diagram"
  AddAppText "ArDiagramInsertNextForm.CommandButtonNext", "Einfügen und weiter", "Insert and next"
  AddAppText "ArDiagramInsertNextForm.Label3", "Einfügesequenz", "Insert sequence"
  AddAppText "KeineElementeVorhanden", "Es sind noch keine Eingaben vorhanden, um die Funktion ausführen zu können.", "There are no inputs yet to execute the function."
  AddAppText "Kreisdiagramm", "Schwerdtfeger Kreisdiagramm", "Schwerdtfeger circle diagram"
  AddAppText "DiagrammLegende", ChrW$(9633) & "Form vorhanden  " & ChrW$(9632) & "Form wird erstellt", ChrW$(9633) & "shape exists  " & ChrW$(9632) & "shape will be created"
  
  
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Option-1", "Alle auf einmal", "All at once"
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Option-2", "Einzeln nach Relevanz", "Single according to importance"
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Option-3", "Bewertungstypen zusammen", "All rating types together"
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Option-4", "Nach Schmigalla Logik", "By Schmigalla logic"
  
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Description-1", "Alle Layout-Objekte werden zusammen in einem Schritt eingefügt", "All layout-objects are inserted in one step together"
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Description-2", "Layout-Objekte werden einzeln und schrittweise nach Punktebewertung eingefügt", "Layout-objects are added individually and gradually according to score evaluation"
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Description-3", "Layout-Objekte werden nach Bewertungstypen zusammen eingefügt (nur ARC)", "Layout-objects are inserted together according to rating types (score, ARC only)"
  AddAppText "ArDiagramInsertStartForm.InsertMethod.Description-4", "Layout-Objekte werden in der Reihenfolge der Schmigalla Logik eingefügt", "Layout-objects are inserted in the order of the Schmigalla logic"
  
  
  
  
  'ArDiagramCircleForm
  AddAppText "ArDiagramCircleForm.Caption", "Kreisdiagramm anordnen", "Arrange circle diagram"
  AddAppText "ArDiagramCircleForm.ExistingData1", "Auf dem aktuellen Tabellenblatt ist bereits ein Kreisdiagramm vorhanden. Es werden die vorhandenen Daten verwendet.", "A circle diagram already exists on the current worksheet. The existing data will be used."
  AddAppText "ArDiagramCircleForm.ExistingData2", "Soll ein neues Kreisdiagramm erzeugt werden, muss ein Tabellenblatt ohne vorhandenes Kreisdiagramm ausgewählt werden.", "If you want to create a new circle diagram, you must select a worksheet without an existing one."
  AddAppText "ArDiagramCircleForm.Error1.1", "Das aktuelle Tabellenblatt entspricht nicht mehr dem Kreisdiagramm und kann nicht aktualisiert werden.", "The current worksheet no longer corresponds to the circle chart and cannot be updated."
  AddAppText "ArDiagramCircleForm.Error1.2", "Zum Aktualisieren muss zum Tabellenblatt des Kreisdiagramm zurückgewechselt werden.", "To refresh, you must switch back to the circle chart worksheet."
  
  AddAppText "KreisdiagrammNeuzeichnen", "Kreisdiagramm neuzeichnen", "Redraw circle diagram"
  AddAppText "KreisdiagrammObjektUhrzeiger", "Layout-Objekt im Uhrzeigersinn verschieben", "Move layout object clockwise"
  AddAppText "KreisdiagrammObjektGegenUhrzeiger", "Layout-Objekt im Gegenuhrzeigersinn verschieben", "Move layout object counter clockwise"
  AddAppText "KreisdiagrammAlleUhrzeiger", "Alle Layout-Objekte im Uhrzeigersinn verschieben", "Move all layout objects clockwise"
  AddAppText "KreisdiagrammAlleGegenUhrzeiger", "Alle Layout-Objekte im Gegenuhrzeigersinn verschieben", "Move all layout objects counter clockwise"
  
  
  'Autolayout Form
  AddAppText "ArAutoLayoutForm.Label1", "Über diese Funktionen kann ein vorhandenes Layout nach unterschiedlichen Methoden automatisch neu angeordnet werden. Es werden dabei keine neuen Layout-Objektformen eingefügt.", "These functions allow an existing layout to be automatically rearranged using various methods. No new layout-object shapes are inserted."
  AddAppText "ArAutoLayoutForm.Label2", "Methode", "Method"
  AddAppText "ArAutoLayoutForm.OptionButton1", "aus den Koordinaten im Einstellungstabellenblatt", "from the coordinates in the settings worksheet"
  AddAppText "ArAutoLayoutForm.OptionButton2", "nach dem SRLP Verfahren (single row layout problem)", "according to the SRLP method (single row layout problem)"
  AddAppText "ArAutoLayoutForm.OptionButton3", "nach dem DRLP Verfahren (double row layout problem)", "according to the DRLP method (double row layout problem)"
  AddAppText "ArAutoLayoutForm.Label3", "Parameter", "Parameter"
  AddAppText "ArAutoLayoutForm.Label4", "Anzahl Iterationen", "Number of iterations"
  AddAppText "ArAutoLayoutForm.Label5", "Mindestabstand Layout-Objekte", "Minimum distance layout-objects"
  AddAppText "ArAutoLayoutForm.Label6", "Wegbreite", "Aisle width"
  AddAppText "ArAutoLayoutForm.LabelTb4", "Anzahl Layout-Objekte in erster Reihe", "Number of layout-objects in first row"
  
  
  'ArExportDistanceForm
  AddAppText "ArExportDistanceForm.Title", "Entfernungen zwischen Layout-Objekten exportieren", "Export distance between layout-objects"
  AddAppText "ArExportDistanceForm.LabelCell", "Einfügen ab aktueller Zelle", "Insert from current cell on"
  AddAppText "ArExportDistanceForm.LabelLayout", "Layout (Space Relationship Diagram)", "Layout (Space Relationship Diagram)"
  AddAppText "ArExportDistanceForm.LabelStyle", "Form", "Style"
  AddAppText "ArExportDistanceForm.Style0", "Entfernungsmatrix [Pixel]", "Distance matrix [pixel]"
  AddAppText "ArExportDistanceForm.Style1", "Entfernungsmatrix [%]", "Distance matrix [%]"
  AddAppText "ArExportDistanceForm.Style2", "Flussmatrix", "Flow matrix"
  AddAppText "ArExportDistanceForm.Style3", "Entfernungsmatrix [Pixel*Fluss]", "Distance matrix [pixel*flow]"
  AddAppText "ArExportDistanceForm.Style4", "Entfernungsmatrix [%*Fluss]", "Distance matrix [%*flow]"
  AddAppText "ArExportDistanceForm.Style5", "Entfernungsliste", "Distance list"

  'ArExportAreaForm
  AddAppText "ArExportAreaForm.Title", "Flächen von Layout-Objekten exportieren", "Export areas of layout-objects"

  
  
  'Felder
  AddAppText "ard_score", "Score aus Activity Relationship Diagram", "Score of Activity Relationship Diagram"
  AddAppText "ard_area", "Fläche aus Activity Relationship Diagram", "Area of Activity Relationship Diagram"
  AddAppText "ard_usage", "Flächennutzung aus Activity Relationship Diagram", "Area usage of Activity Relationship Diagram"
  AddAppText "mf_score", "Score aus Materialfluss", "Score of Material Flow"
  AddAppText "mf_length", "Gesamtlänge aus Materialfluss", "Total Length of Material Flow"
  AddAppText "department_insert_position", "Einfügepunkt für neue Layout-Objektformen im Planungsraster", "Insert position of new layout-object shapes on planning grid"
  
  
  'Einstellungsarbeitsblatt: Texte definieren
  AddAppTextSetup "Einstellungen", "Einstellungstabellenblatt", "Setup sheet"
  AddAppTextSetup "ArbeitsplätzeEinfügen", "Fügen Sie Ihre Layout-Objekte ein", "Add our layout-objects"
  AddAppTextSetup "Arbeitsplätze", "Layout-Objekte", "Layout-objects"
  AddAppTextSetup "Arbeitsplatz", "Layout-Objekt", "Layout-object"
  AddAppTextSetup "Beschreibung", "Beschreibung", "Description"
  AddAppTextSetup "Ausgewählt", "Abgewählt (X=ja)", "Deselected (X=yes)"
  
  AddAppTextSetup "CodeV", "Code {{V1}}", "Code {{V1}}"
  AddAppTextSetup "BeschreibungV", "Bezeichnung {{V2}}", "Description {{V2}}"
  AddAppTextSetup "KurzbezeichnungV", "Bezeichnung 2 {{V3}}", "Description 2 {{V3}}"
  AddAppTextSetup "AbmessungÄndern", "Abmessungen ändern (X=ja)", "Change dimensions (X=yes)"
  AddAppTextSetup "LängeV", "Länge {{V4}}", "Length {{V4}}"
  AddAppTextSetup "BreiteV", "Breite {{V5}}", "Width {{V5}}"
  AddAppTextSetup "HöheV", "Höhe {{V6}}", "Height {{V6}}"
  AddAppTextSetup "DefinierteForm", "Definierte Form (Tabellenname \ Formname)", "Defined shape (sheet name \ shape name)"
  
  AddAppTextSetup "Bewertungstypen", "Bewertungstypen", "Ratings"
  AddAppTextSetup "BewertungstypenDefinieren", "Definieren Sie Bewertungstypen", "Choose your rating values"
  AddAppTextSetup "Typ", "Typ", "Value"
  AddAppTextSetup "Linienformat", "Linienformat", "Linestyle"
  AddAppTextSetup "Hintergrund", "Farben Shape ARC (Text, Hintergrund)", "Colors shape ARC (text, background)"
  AddAppTextSetup "LinieSichtbar", "Linie sichtbar (X=ja)", "Line visible (X=yes)"
  AddAppTextSetup "Punkte", "Punkte", "Score"
  AddAppTextSetup "Code", "Code", "Code"
  AddAppTextSetup "Bewertungsgründe", "Bewertungsgründe", "Rating reasons"
  AddAppTextSetup "BewertungsgründeDefinieren", "Legen Sie Ihre Bewertungsgründe fest", "Define your reason codes"
  AddAppTextSetup "Auswertungen", "Auswertungen", "Statistics"
  AddAppTextSetup "DatenAuswerten", "Activity Relationship Chart Daten für Ihre Auswertungen", "Activity Relationship Chart data for your statistics"
  AddAppTextSetup "Position", "Position", "Position"
  AddAppTextSetup "Arbeitsplatz 1", "Layout-Objekt 1", "Layout-object 1"
  AddAppTextSetup "Arbeitsplatz 2", "Layout-Objekt 2", "Layout-object 2"
  AddAppTextSetup "Bewertungstyp", "Bewertungstyp", "Rating value"
  AddAppTextSetup "Bemerkung", "Bemerkung", "Comment"
  AddAppTextSetup "Bewertungsgründe", "Bewertungsgründe", "Reason codes"
  AddAppTextSetup "ohne", "ohne", "none"
  
  AddAppTextSetup "ImportEinstellungen", "Import Einstellungen", "Import options"
  AddAppTextSetup "NeinJa", "(0=nein, 1=ja)", "(0=no, 1=yes)"
  AddAppTextSetup "ImportBewertung", "Nur Importieren, wenn Bewertung höherwertig", "Import only if higher rating"
  AddAppTextSetup "ImportBemerkung", "Bemerkungen immer überschreiben, anstelle anfügen", "Always overwrite comments, instead of appending"
  AddAppTextSetup "ImportGründe", "Bewertungsgründe immer überschreiben, anstelle anfügen", "Always overwrite reason codes, instead of appending"
  
  
  AddAppTextSetup "Code-1", "Materialfluss", "Flow of material"
  AddAppTextSetup "Code-2", "Unterstützungsprozesse", "Supporting services"
  AddAppTextSetup "Code-3", "Informationsfluss", "Flow of information"
  AddAppTextSetup "Code-4", "Personenfluss", "Flow of persons"
  AddAppTextSetup "Code-5", "Qualifikationsüberdeckung", "Same qualification"
  AddAppTextSetup "Code-6", "Emissionen", "Emissions"
  AddAppTextSetup "ohneGrund", "Grund-ohne", "Reason-none"
  
  
  AddAppTextSetup "Rating-A", "Absolut notwendig", "Absolutely necessary"
  AddAppTextSetup "Rating-E", "Besonders wichtig", "Especially important"
  AddAppTextSetup "Rating-I", "Wichtig", "Important"
  AddAppTextSetup "Rating-O", "Normal", "Ordinary"
  AddAppTextSetup "Rating-U", "Unwichtig", "Unimportant"
  AddAppTextSetup "Rating-X", "Verboten", "Undesirable or prohibited"
  

  
  
  'ARC: Shape
  AddAppTextSetup "ShapeArcFormatierung", "Activity Relationship Shape Chart Einstellungen", "Activity Relationship shape chart setup"
  AddAppTextSetup "Titelelement", "Titelelement (AR1)", "Title item (AR1)"
  AddAppTextSetup "Bewertungselement", "Bewertungselement (AR2)", "Rating item (AR2)"
  AddAppTextSetup "ObererTeil", "oberer Teil mit Bewertungscode", "upper part with rating code"
  AddAppTextSetup "UntererTeil", "unterer Teil mit Bewertungsgründen", "lower part with reason codes"
  AddAppTextSetup "ZusätzlicheBezeichnung", "Zusätzliche Bezeichnung (AR3)", "Additional caption (AR3)"
  AddAppTextSetup "AlleArbeitsplätzeBewerten", "Immer alle Layout-Objekte im Dialog bewerten", "Always evaluate all layout-objects in dialogue"
  AddAppTextSetup "X=ja", "(X=ja)", "(X=yes)"
  
  'ARC: Sheet
  AddAppTextSetup "SheetArcFormatierung", "Activity Relationship Tabellen Chart Einstellungen", "Activity Relationship sheet chart setup"
  AddAppTextSetup "HalbeBreiteBewertungsspalte", "Halbe Breite der Bewertungsspalte (AR4)", "Half width of rating column (AR4)"
  AddAppTextSetup "HalbeHöheArbeitsplatzzeile", "Halbe Höhe der Layout-Objekt-Zeile (AR5)", "Half height of layout-object row (AR5)"
  AddAppTextSetup "BreiteBewertungsspalteNormal", "Breite mittleree Bewertungsspalte im Normalmodus (AR6)", "Width of middle rating column in normal mode (AR6)"
  AddAppTextSetup "BreiteBewertungsspalteEingabe", "Breite mittlere Bewertungsspalte im Eingabemodus (AR7)", "Width of middle rating column in input mode (AR7)"
  AddAppTextSetup "RahmenDicke", "Stärke des Rahmens (AR8)", "Thickness of frame (AR8)"
  AddAppTextSetup "RahmenDickeAuswahl", "[0=dick, 1=normal, 2=dünn]", "[0=thick, 1=normal, 2=thin]"
  
  AddAppTextSetup "TextBewertungsdialog", "Layout-Objektbeschreibung im Bewertungsdialog", "Layout-object description in rating dialog"
  AddAppTextSetup "VariablenNutzen", "Variablennamen verwenden", "Use variable names"
  AddAppTextSetup "TextSeitenBezeichnung", "Seitliche Layout-Objekt Beschriftung", "Side layout-object caption"
  
  'ARD
  AddAppTextSetup "ArdFormatierung", "Activity Relationship Diagramm Einstellungen", "Activity Relationship Diagram setup"
  AddAppTextSetup "ArbeitsplatzElement", "Layout-Objektelement (AD1)", "Layout-object item (AD1)"
  AddAppTextSetup "FormatierungUndGröße", "Formatierung und Größe können definiert werden", "Formatting and size can be defined"
  
  
  'Verbindungsknoten
  'AddAppTextSetup "Verbindungsknoten", "Verbindungsknoten Position der Arbeitsplatzform festlegen", "Define position of department shape connection point"
  AddAppTextSetup "VerbindungsknotenARD", "Verbindungsknoten-Nr. für ARD (AD2)", "Connection point number of ARD (AD2)"
  AddAppTextSetup "VerbindungsknotenMFvon", "Verbindungsknoten-Nr. für Materialfluss VON (AD3)", "Connection point number of material flow FROM (AD3)"
  AddAppTextSetup "VerbindungsknotenMFnach", "Verbindungsknoten-Nr. für Materialfluss NACH (AD4)", "Connection point number of material flow TO (AD4)"
  AddAppTextSetup "0-max", "[0..max, 0 oder 9=mittlerer Punkt der Standard-Form]", "[0..max, 0 or 9=center point of default shape]"
  AddAppTextSetup "HighlightFarbe", "Highlight Farbe von Beziehungslinien", "Highlight color of relation lines"
  AddAppTextSetup "HintergrundfarbeSetzen", "Farbe durch Zellhintergrund definieren", "Define highlight color by cell background color"
  
  'Sonderformen
  AddAppTextSetup "Sonderformen", "Sonderformen Formate", "Special shapes format"

  
  'SRD
  AddAppTextSetup "SrdFormatierung", "Space Relationship Diagram Einstellungen", "Space Relationship Diagram setup"
  AddAppTextSetup "EinheitLänge", "Einheit für Längen (SD1)", "Unit of length (SD1)"
  AddAppTextSetup "Längenmaßstab", "Längenmaßstab im Diagramm entspricht (SD2)", "Length scale in the diagram corresponds to (SD2)"
  AddAppTextSetup "Längenberechnungen", "Entfernungsberechnung (SD3)", "Distance calculation (SD3)"
  AddAppTextSetup "Längenberechnungen-Auswahl", "[0=euklidisch, 1=Manhatten]", "[0=Euclidean, 1=Manhatten]"
  
  
  
  AddAppTextSetup "Flächenformatierung", "Formatcode für Flächen", "Format code of areas"
  AddAppTextSetup "FormatcodeLänge", "Zahlenformat für Längen", "Number format of lengths"
  AddAppTextSetup "FormatcodeFläche", "Zahlenformat für Flächen", "Number format of areas"
  AddAppTextSetup "InfoFormatcode", "Excel Zahlenformat in der Zelle einstellen", "Set Excel number format in the cell"
  
  
  AddAppTextSetup "EinfügeMethode", "Einfügemethode (SD4)", "Insert method (SD4)"
  AddAppTextSetup "EinfügeMethode-Auswahl", "[A=Bewertungstyp, B=Punkte]", "[=rating type, B=score]"
  AddAppTextSetup "LängenmaßstabForm", "Längenmaßstab Form (SD5)", "Length scale shape (SD5)"
  AddAppTextSetup "LegendenFormText", "Legenden Form Text (SD6)", "Legend shape text (SD6)"
  AddAppTextSetup "DiagrammHintergrund", "Fläche des Layouts (SR7)", "Area of layout (SR7)"
  AddAppTextSetup "FormatierungUndSchrift", "Formatierung und Schrift können definiert werden", "Formatting and font can be defined"
  
  
  'Materialfluss
  AddAppTextSetup "MfEinstellungen", "Materialfluss Einstellungen", "Material flow setup"
  AddAppTextSetup "MfTabellenblatt", "Tabellenblattname der Von-Nach Tabelle (MF1)", "Sheet name of from-to table (MF1)"
  AddAppTextSetup "MfVonSpalte", "Spaltenname der VON Spalte (MF2)", "Column name of FROM column (MF2)"
  AddAppTextSetup "MfVonTitel", "Titelbezeichnung der VON Spalte (MF3)", "Title caption of FROM column (MF3)"
  AddAppTextSetup "MfNachSpalte", "Spaltenname der NACH Spalte (MF4)", "Column name of TO column (MF4)"
  AddAppTextSetup "MfFlussSpalte", "Spaltenname der FLUSS Spalte (MF5)", "Column name of FLOW column (MF5)"
  AddAppTextSetup "MfPfeilDickeUndForm", "Pfeilformate und -dicken (MF6)", "Arrow format and thickness (MF6)"
  
  AddAppTextSetup "MfVerbinder", "Pfeilart (MF7)", "Arrow type (MF7)"
  AddAppTextSetup "MfVerbinderTypen", "[0=gerade, 1=gebogen, 2=rechteckig]", "[0=straight, 1=elbow, 2=curve]"
  
  AddAppTextSetup "MfPfeilFarbeBenutzen", "Gestufte Farben verwenden (MF8)", "Use graduated colors (MF8)"
  AddAppTextSetup "MfPfeilFarbeCodes", "(0=nein, 1=ja)", "(0=no, 1=yes)"
  AddAppTextSetup "MfPfeilFarbe", "Abgestufte Farben (MF9)", "Graduated colors (MF9)"
  AddAppTextSetup "MfPfeilMin", "nur min. Dicke", "only min. thickness"
  AddAppTextSetup "MfPfeilMaxUndForm", "Formateinstellung und max. Dicke", "Format setup and max. thickness"
  AddAppTextSetup "MfBereich", "von / bis", "from / to"
  AddAppTextSetup "MfHintergrundfarbe", "Farbe (Hintergrundfarbe der Zelle)", "Color (background color of cell)"
  
  
  AddAppTextSetup "MfTabellennameInfo", "Der Tabellename muss sich innerhalb dieser Arbeitsmappe befinden", "The sheet name must be within this workbook"
   
   
  'Kreisdigarmm
  AddAppTextSetup "Kreisdiagramm", "Kreisdiagramm nach Schwerdtfeger", "Circle diagram according Schwerdtfeger"
  AddAppTextSetup "Kreisdurchmesser", "Kreisdurchmesser", "Circle diameter"
  AddAppTextSetup "FormatEinstellungKreis", "Formateinstellungen der Kreisform", "Format of circle shape"
   
   
  AddAppTextSetup "Score ARD", "ARD Score", "ARD score"
  AddAppTextSetup "Fläche ARD", "ARD Fläche", "ARD area"
  AddAppTextSetup "Flächennutzung ARD", "ARD Flächennutzung", "ARD area usage"
  AddAppTextSetup "Flächennutzung", "Flächennutzung", "Area usage"
  AddAppTextSetup "Score MF", "Materialfluss Score", "Material flow score"
  AddAppTextSetup "Länge MF", "Materialfluss-Länge", "Material flow length"
  
End Sub


Private Sub CheckAppTextUpdate()
On Error GoTo CheckAppTextUpdate_Err
  
  If UBound(ldTxt) > 0 Then Exit Sub
  
CheckAppTextUpdate_Err:
  Call AppTextUpdate
End Sub


Private Function ArTranslateToLanguage(languageCode As String, codeString As String, Optional updateText As Boolean = True) As String
Dim i As Integer
Dim result As String
Dim h As String

On Error GoTo ArTranslateToLanguage_Err

  If develop = True Then
    result = "$" & codeString & "$"
  Else
    result = codeString
  End If
  'Debug.Print UBound(ldTxt)
  Call CheckAppTextUpdate
    
  h = LCase(codeString)
  For i = 1 To UBound(ldTxt)
    If h = LCase(ldTxt(i).code) Then
      If languageCode = "DE" Then
        result = ldTxt(i).De
      ElseIf languageCode = "EN" Then
        result = ldTxt(i).EN
      End If
      Exit For
    End If
  Next
  
  
ArTranslateToLanguage_Err:

  ArTranslateToLanguage = result
End Function


Private Sub AddAppText(code As String, textDE As String, textEN As String)
Dim n As Integer

  n = UBound(ldTxt) + 1
  ReDim Preserve ldTxt(n)
  
  ldTxt(n).code = code
  ldTxt(n).De = textDE
  ldTxt(n).EN = textEN
End Sub


Private Sub AddAppTextSetup(code As String, textDE As String, textEN As String)
  AddAppText AppTextSetupIdent & code, textDE, textEN
End Sub

Sub CopySetupSheet(languageCode As String, ratingValuesInEN As Boolean, exampleReasons As Boolean)
Dim r As Integer
Dim c As Integer
Dim s As String
Dim i As Integer

On Error Resume Next

  'Arbeitsblatt aus Add-in kopieren in aktuelle Arbeitsmappe
  ThisWorkbook.Sheets(SHEET_SETUP_TEMPLATE).Copy before:=ActiveWorkbook.Sheets(1)
  ActiveSheet.name = SHEET_INPUT

  'Setup-Sheet übersetzen
  For r = 1 To 200
    For c = 1 To 40
      s = ActiveSheet.Cells(r, c)
      If s <> "" Then
        If left$(s, 1) = AppTextSetupIdent Then
          ActiveSheet.Cells(r, c) = ArTranslateToLanguage(languageCode, Trim(s))
        End If
      End If
    Next
  Next
  
  'Gründe einfügen ja/nein?
  If exampleReasons = False Then
    Range(Cells(ROW_INPUT_START, COL_REASON_CODE), Cells(ROW_INPUT_START + 9, COL_REASON_CODE + 1)).ClearContents
  End If
  
  'Ratings übersetzen?
  s = languageCode
  If UCase(s) = "DE" And ratingValuesInEN = True Then s = "EN"
  
  For i = 1 To RatingTypesCount()
    ActiveSheet.Cells(ROW_INPUT_START + i - 1, COL_RATING_TYPE + 1) = ArTranslateToLanguage(s, "*Rating-" & ActiveSheet.Cells(ROW_INPUT_START + i - 1, COL_RATING_TYPE))
  Next
  
  
  'Setup-Version einfügen
  Call WriteWorkbookNameAsVariant(SHEET_INPUT, "setup_version", SETUP_VERSION)
  
  ActiveSheet.Cells(ROW_INPUT_START, COL_DEPARTMENT).Select
 
End Sub





Sub OpenHelpPage(helpPage As HelpPageEnum)
Dim s As String
Dim i As Integer
Dim path As String
Dim file As String

On Error Resume Next

  Select Case helpPage
  
    Case HelpPageEnum.Main: s = "index"
    Case HelpPageEnum.SetupSheet: s = Translate("SetupSheet")
    Case HelpPageEnum.GenerateArc: s = Translate("GenerateArc")
    Case HelpPageEnum.AutoLayout: s = Translate("AutoLayout")
    Case HelpPageEnum.ArcSetupFilter: s = Translate("ArcSetupFilter")
    
    Case HelpPageEnum.NewDocument: s = Translate("NewDocument")
    Case HelpPageEnum.InsertSpecialShape: s = Translate("InsertSpecialShape")
    Case HelpPageEnum.ExportArData: s = Translate("ExportArData")
    Case HelpPageEnum.ArDiagramInsert: s = Translate("ArDiagramInsert")
    Case HelpPageEnum.ImportArc: s = Translate("ImportArc")
    Case HelpPageEnum.ImportList: s = Translate("ImportList")
    Case HelpPageEnum.ImportMatrix: s = Translate("ImportMatrix")
    Case HelpPageEnum.InsertSpecialField: s = Translate("InsertSpecialField")
    Case HelpPageEnum.ShapeProperties:  s = Translate("ShapeProperties")
    Case HelpPageEnum.ShowRatinglines: s = Translate("ShowRatinglines")
    Case HelpPageEnum.InsertLengthScale: s = Translate("InsertLengthScale")
    Case HelpPageEnum.CorruptedInputSheet: s = "ff2ebf"
    Case HelpPageEnum.DialogRating: s = Translate("DialogRating")
    Case HelpPageEnum.LinkSpecialShapes: s = Translate("LinkSpecialShapes")
    Case HelpPageEnum.InsertPlanningGrid: s = Translate("InsertPlanningGrid")
    Case HelpPageEnum.Updates: s = Translate("UpdatesLink")
    Case HelpPageEnum.Language: s = Translate("LanguageLink")
    Case HelpPageEnum.ExportDistances: s = Translate("ExportDistances")
    Case HelpPageEnum.ExportAreas: s = Translate("ExportAreas")
    
    
    
    
    Case Else
      s = ""
  End Select


  If left$(s, 1) = "*" Then
    ActiveWorkbook.FollowHyperlink WEB_PAGE & right$(s, Len(s) - 1), , True
  Else
    path = ReadWorkbookName(SHEET_SETUP, "app_help_file", "", ThisWorkbook)
    If ArFolderExists(path) = False Then
      If QuestionDlg("Attention", "PfadNichtGefunden", "NeuenPfadWählen") = True Then
        Call ArSetupHelpPathByDialog
      End If
    Else
      If right$(path, 1) <> Application.PathSeparator Then path = path + Application.PathSeparator
      file = path & GetLanguage() & Application.PathSeparator & s & ".html"
      If ArFileExists(file) = True Then
        ActiveWorkbook.FollowHyperlink file, , True
      Else
        If QuestionDlg("Attention", "DateiNichtGefunden", "NeuenPfadWählen") = True Then
          Call ArSetupHelpPathByDialog
        End If
      End If
    End If
  End If
End Sub



Function ArSetupHelpPathByDialog() As Boolean
Dim path As String
Dim i As Integer

On Error GoTo ArSetupHelpPathByDialog_Err

  ArSetupHelpPathByDialog = True

  path = ""

  With Application.FileDialog(msoFileDialogFolderPicker)
    .AllowMultiSelect = False
    .title = Translate("PfadZurDoku")
    .show
   
    If .SelectedItems.count > 0 Then
      path = .SelectedItems(1)
      If right$(path, 1) <> Application.PathSeparator Then path = path & Application.PathSeparator

      ThisWorkbook.Sheets(SHEET_SETUP).Range("app_help_file") = path
      ThisWorkbook.Save

      Call ShowMsgBox("Attention", "NeuerPfadGesetzt", "*" & path, "ok")

    End If
  End With
  
  Exit Function
  
ArSetupHelpPathByDialog_Err:
  ArSetupHelpPathByDialog = False

End Function


Sub ShowMsgBox(titleCode As String, text1Code As String, text2Code As String, _
  buttonCode As String, Optional icon As String = "", Optional helpPage As Integer = 0, Optional plusAction As PlusActionEnum = PlusActionEnum.none)
  ArMsgBoxForm.caption = Translate(titleCode)
  
On Error Resume Next

  ArMsgBoxForm.TextBoxText1.value = Translate(text1Code)
  
  If left$(text2Code, 1) = "*" Then
    ArMsgBoxForm.TextBoxText2.value = right$(text2Code, Len(text2Code) - 1)
  Else
    ArMsgBoxForm.TextBoxText2.value = Translate(text2Code)
  End If
  
  ArMsgBoxForm.CommandButtonOk.caption = Translate(buttonCode)
  Call ArMsgBoxForm.Prepare(helpPage, icon, plusAction, "GotoSetup")
  
  ArMsgBoxForm.show
End Sub


Function QuestionDlg(titleCode As String, text1Code As String, text2Code As String, Optional icon As String = "", Optional helpPage As HelpPageEnum = HelpPageEnum.none) As Boolean
  
On Error Resume Next
  
  QuestionDlg = False
  ArYesNoForm.caption = Translate(titleCode)
  
  ArYesNoForm.TextBoxText1.value = Translate(text1Code)
  
  If left$(text2Code, 1) = "*" Then
    ArYesNoForm.TextBoxText2.value = right$(text2Code, Len(text2Code) - 1)
  Else
    ArYesNoForm.TextBoxText2.value = Translate(text2Code)
  End If
  
  Call ArYesNoForm.Prepare(helpPage, icon)
  ArYesNoForm.show
  QuestionDlg = QuestionDlgResult
End Function




