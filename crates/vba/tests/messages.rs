//! `MsgBox` and `InputBox` through an embedding's message service.
use gridcraft_engine::{Session, core::CellRef};
use gridcraft_vba::{Action, Bridge, Ide, MessageKind, MessageRequest, MessageResponse, Mode};

type R<T = ()> = Result<T, Box<dyn std::error::Error>>;

fn start(source: &str, services: bool) -> R<(Session, Bridge, Ide)> {
    let mut s = Session::new();
    s.new_workbook();
    let mut b = Bridge::new(&s)?;
    b.set_message_services(services);
    let mut ide = Ide::new();
    ide.add_module("Messages.bas", source)?;
    b.configure(&mut ide)?;
    b.dispatch(&mut s, &mut ide, Action::Run)?;
    Ok((s, b, ide))
}

/// Ticks until the macro asks something or stops.
fn advance(s: &mut Session, b: &mut Bridge, ide: &mut Ide) -> R<Option<MessageRequest>> {
    for _ in 0..1000 {
        b.tick(s, ide)?;
        if let Some(request) = b.take_message_request() {
            return Ok(Some(request));
        }
        if !matches!(ide.mode(), Mode::Running | Mode::Waiting) {
            return Ok(None);
        }
    }
    Err("macro timeout".into())
}

fn text(s: &Session, cell: &str) -> R<String> {
    let value = s.doc()?.wb.sheet(0).ok_or("sheet")?.value(CellRef::parse(cell).ok_or("cell")?);
    Ok(format!("{value:?}"))
}

#[test]
fn answers_reach_the_macro() -> R {
    let source = r#"Sub Main()
    Dim n As String
    n = InputBox("Your name?", "Hello", "Sam")
    If MsgBox("Keep " & n & "?", vbYesNo + vbQuestion) = vbYes Then Range("A1").Value = n
    MsgBox 42
    DoEvents
    Range("A2").Value = "done"
End Sub"#;
    let (mut s, mut b, mut ide) = start(source, true)?;

    let first = advance(&mut s, &mut b, &mut ide)?.ok_or("no input box")?;
    assert_eq!(first.kind, MessageKind::Input { default: "Sam".into() });
    assert_eq!((first.prompt.as_str(), first.title.as_deref()), ("Your name?", Some("Hello")));
    assert!(b.respond_to_message(first.token, MessageResponse::Button(1)).is_ok(), "a wrong kind is recorded as an error");
    // The mismatched answer fails the macro rather than inventing a value.
    advance(&mut s, &mut b, &mut ide)?;
    assert_eq!(ide.mode(), Mode::Failed);

    let (mut s, mut b, mut ide) = start(source, true)?;
    let input = advance(&mut s, &mut b, &mut ide)?.ok_or("no input box")?;
    b.respond_to_message(input.token, MessageResponse::Text(Some("Alex".into()))).map_err(|e| e.description)?;
    let question = advance(&mut s, &mut b, &mut ide)?.ok_or("no question")?;
    assert_eq!(question.kind, MessageKind::Message { buttons: 36 });
    assert_eq!(question.prompt, "Keep Alex?");
    b.respond_to_message(question.token, MessageResponse::Button(6)).map_err(|e| e.description)?;
    let number = advance(&mut s, &mut b, &mut ide)?.ok_or("no number")?;
    assert_eq!(number.prompt, "42");
    b.respond_to_message(number.token, MessageResponse::Button(1)).map_err(|e| e.description)?;
    assert!(advance(&mut s, &mut b, &mut ide)?.is_none());
    assert_eq!(ide.mode(), Mode::Completed, "{:?}", ide.diagnostics);
    assert!(text(&s, "A1")?.contains("Alex"));
    assert!(text(&s, "A2")?.contains("done"));
    Ok(())
}

#[test]
fn a_host_without_a_message_service_refuses() -> R {
    let (mut s, mut b, mut ide) = start("Sub Main()\n    MsgBox \"hi\"\nEnd Sub", false)?;
    let outcome = advance(&mut s, &mut b, &mut ide);
    assert!(outcome.is_err() || ide.mode() == Mode::Failed);
    Ok(())
}

#[test]
fn stopping_while_a_message_waits_cancels_it() -> R {
    let (mut s, mut b, mut ide) = start("Sub Main()\n    MsgBox \"hi\"\n    Range(\"A1\").Value = 1\nEnd Sub", true)?;
    let request = advance(&mut s, &mut b, &mut ide)?.ok_or("no message")?;
    b.dispatch(&mut s, &mut ide, Action::Reset)?;
    assert!(b.respond_to_message(request.token, MessageResponse::Button(1)).is_err());
    assert!(text(&s, "A1")?.contains("Empty"));
    Ok(())
}

#[test]
fn files_and_processes_stay_out_of_reach() -> R {
    for statement in ["Shell \"/bin/true\"", "Open \"/tmp/x\" For Output As #1", "Kill \"/tmp/x\"", "x = Environ(\"HOME\")", "MkDir \"/tmp/y\""] {
        let source = format!("Sub Main()\n    Dim x As Variant\n    {statement}\nEnd Sub");
        let blocked = match start(&source, true) {
            Err(_) => true,
            Ok((mut s, mut b, mut ide)) => advance(&mut s, &mut b, &mut ide).is_err() || ide.mode() != Mode::Completed,
        };
        assert!(blocked, "{statement} ran");
    }
    Ok(())
}
