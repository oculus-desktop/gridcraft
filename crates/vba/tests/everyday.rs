//! Habits of everyday and recorded macros, checked against the document they leave.
use gridcraft_engine::{
    Session,
    core::{CellRef, Value as CellValue},
};
use gridcraft_vba::{Action, Bridge, Ide, Mode};
type R<T = ()> = Result<T, Box<dyn std::error::Error>>;

/// Runs `Main` over a small data block on the first sheet, with a second, empty sheet.
fn run(source: &str) -> R<Session> {
    let mut s = Session::new();
    s.new_workbook();
    s.execute(
        "range.setValues",
        serde_json::json!({"range": "A1", "values": [["Item", "Kind", "Qty"], ["Fig", "Fruit", 3], ["Leek", "Veg", 5], ["Pear", "Fruit", 7]]}),
    )?;
    s.execute("home.insertSheet", serde_json::json!({"name": "Report"}))?;
    s.execute("sheet.activate", serde_json::json!({"sheet": "Sheet1"}))?;
    let mut b = Bridge::new(&s)?;
    b.consent(true);
    b.set_user_name("Sam Doe");
    let mut ide = Ide::new();
    ide.add_module("Everyday.bas", source)?;
    b.configure(&mut ide)?;
    b.dispatch(&mut s, &mut ide, Action::Run)?;
    for _ in 0..1000 {
        b.tick(&mut s, &mut ide)?;
        if !matches!(ide.mode(), Mode::Running | Mode::Waiting) {
            break;
        }
    }
    assert_eq!(ide.mode(), Mode::Completed, "{:?}", ide.diagnostics);
    Ok(s)
}

fn sheet<'a>(s: &'a Session, name: &str) -> R<&'a gridcraft_engine::model::Sheet> {
    let wb = &s.doc()?.wb;
    Ok(wb.sheet(wb.sheet_index(name).ok_or("no sheet")?).ok_or("no sheet")?)
}

fn value(s: &Session, name: &str, at: &str) -> R<CellValue> {
    Ok(sheet(s, name)?.value(CellRef::parse(at).ok_or("cell")?))
}

#[test]
fn filtered_rows_copy_as_one_block() -> R {
    let s = run(r#"Sub Main()
Range("A1:C4").AutoFilter Field:=2, Criteria1:="Fruit"
Range("A1:C4").SpecialCells(xlCellTypeVisible).Copy Sheets("Report").Range("A1")
End Sub"#)?;
    assert_eq!(value(&s, "Report", "A2")?, CellValue::Text("Fig".into()));
    assert_eq!(value(&s, "Report", "A3")?, CellValue::Text("Pear".into()));
    assert!(value(&s, "Report", "A4")?.is_empty());
    Ok(())
}

#[test]
fn an_empty_chart_takes_its_data_afterwards() -> R {
    let s = run(r#"Sub Main()
Dim co As ChartObject
Set co = ActiveSheet.ChartObjects.Add(Left:=300, Top:=20, Width:=300, Height:=200)
co.Chart.SetSourceData Source:=Range("A1:A4,C1:C4")
co.Chart.ChartType = xlColumnClustered
End Sub"#)?;
    let chart = sheet(&s, "Sheet1")?.charts.first().ok_or("chart")?;
    let [series] = chart.series.as_slice() else { return Err("one series".into()) };
    assert!(series.values.contains("$C$2"), "{}", series.values);
    assert!(series.categories.as_deref().is_some_and(|c| c.contains("$A$2")));
    Ok(())
}

#[test]
fn a_pivot_table_made_from_a_new_cache_totals_the_data() -> R {
    let s = run(r#"Sub Main()
Dim pc As PivotCache, pt As PivotTable
Set pc = ActiveWorkbook.PivotCaches.Create(SourceType:=xlDatabase, SourceData:="Sheet1!A1:C4")
Set pt = pc.CreatePivotTable(TableDestination:="Report!A3", TableName:="P1")
pt.PivotFields("Kind").Orientation = xlRowField
pt.AddDataField pt.PivotFields("Qty"), "Total", xlSum
End Sub"#)?;
    let report = sheet(&s, "Report")?;
    let shown: Vec<f64> = report.used_range().ok_or("empty report")?.iter().filter_map(|c| report.value(c).as_f64()).collect();
    assert!(shown.contains(&10.0) && shown.contains(&5.0) && shown.contains(&15.0), "{shown:?}");
    Ok(())
}

#[test]
fn recorded_freeze_panes_user_name_and_list_validation() -> R {
    let s = run(r#"Sub Main()
With ActiveWindow
.SplitColumn = 0
.SplitRow = 1
End With
ActiveWindow.FreezePanes = True
Range("E1").Value = Application.UserName
Range("E2").Value = Environ("USERNAME")
Range("B2").Validation.Add Type:=xlValidateList, Formula1:="Fruit,Veg"
Range("E4").Value = Range("B2").Validation.Formula1
End Sub"#)?;
    assert_eq!(sheet(&s, "Sheet1")?.freeze, Some((1, 0)));
    for (at, text) in [("E1", "Sam Doe"), ("E2", "Sam Doe"), ("E4", "Fruit,Veg")] {
        assert_eq!(value(&s, "Sheet1", at)?, CellValue::Text(text.into()), "{at}");
    }
    Ok(())
}

fn text(s: &Session, at: &str) -> R<String> {
    Ok(match value(s, "Report", at)? {
        CellValue::Text(text) => text.to_string(),
        other => format!("{other:?}"),
    })
}

#[test]
fn collections_hold_items_by_position_and_key() -> R {
    let s = run(r#"Private seen As New Collection
Sub Main()
Dim c As Collection, v As Variant, s As String, i As Long
Set c = New Collection
c.Add "b", "second"
c.Add "a", Before:=1
c.Add "c", After:=2
For Each v In c
s = s & v
Next
c.Remove 1
For i = 1 To 3
Dim kept As New Collection
kept.Add i
seen.Add i
Next
Fill kept
Sheets("Report").Range("A1").Value = s & c(1) & c("SECOND") & c.Item(2) & c.Count & "/" & kept.Count & seen.Count & TypeName(c) & (TypeOf c Is Collection)
End Sub
Private Sub Fill(target As Collection)
target.Add 9
seen.Add 9
End Sub"#)?;
    assert_eq!(text(&s, "A1")?, "abcbbc2/44CollectionTrue");
    Ok(())
}

#[test]
fn bare_intersect_union_bracket_ranges_and_palette_colours() -> R {
    let s = run(r#"Sub Main()
[A2].Interior.ColorIndex = 6
[A3].Font.ColorIndex = 3
Dim s As String
s = [A2].Interior.ColorIndex & "," & [A3].Font.ColorIndex & "," & [B2].Interior.ColorIndex & "," & [A2].Interior.Color
s = s & "," & Intersect(Range("A1:B3"), Range("B2:C4")).Address & "," & Union(Range("A1"), Range("C1")).Count
If TypeOf Selection Is Range Then s = s & ",range"
Sheets("Report").Range("A1").Value = s
End Sub"#)?;
    assert_eq!(text(&s, "A1")?, "6,3,-4142,65535,$B$2:$B$3,2,range");
    Ok(())
}

#[test]
fn a_recorded_chart_is_selected_and_then_filled() -> R {
    let s = run(r#"Sub Main()
ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select
ActiveChart.SetSourceData Source:=Range("A1:A4,C1:C4")
Range("A1:C4").Select
ActiveSheet.Shapes.AddChart2(251, xlPie).Select
If ActiveChart.ChartType <> xlPie Then Err.Raise 5
Range("A1").Select
If Not ActiveChart Is Nothing Then Err.Raise 5
End Sub"#)?;
    let charts = &sheet(&s, "Sheet1")?.charts;
    assert_eq!(charts.len(), 2);
    assert!(charts.iter().all(|chart| !chart.series.is_empty()));
    Ok(())
}

#[test]
fn end_stops_the_macro_where_it_is() -> R {
    let s = run(r#"Sub Main()
Sheets("Report").Range("A1").Value = "kept"
Halt
Sheets("Report").Range("A2").Value = "never"
End Sub
Private Sub Halt()
End
End Sub"#)?;
    assert_eq!(text(&s, "A1")?, "kept");
    assert!(value(&s, "Report", "A2")?.is_empty());
    Ok(())
}
