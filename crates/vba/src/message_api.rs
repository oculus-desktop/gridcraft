//! The VBA library's `MsgBox` and `InputBox`, answered by the embedding application through the
//! same cancelable host continuations as the other prompts. A host that offers no message service
//! keeps the default refusal. `DoEvents` returns at once: execution already runs in bounded slices.
use super::{Bridge, HostResult, Session, Value, failure, values};
use vba_foreign::{Completion, HostIntrinsicCall, Reply};
use vba_values::ScalarKind;

/// Longest prompt, title or default shown, in bytes.
const MAX_TEXT: usize = 16 * 1024;

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum MessageKind {
    /// `buttons` is VBA's style word: the low nibble picks the buttons, 0x70 the icon.
    Message {
        buttons: i32,
    },
    Input {
        default: String,
    },
    /// `ThisWorkbook.Save`: the embedding asks its user, saves if they agree, then answers.
    Save,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct MessageRequest {
    pub token: u64,
    pub kind: MessageKind,
    pub prompt: String,
    /// `None` when the macro gave no title.
    pub title: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum MessageResponse {
    /// A `VbMsgBoxResult`: vbOK 1, vbCancel 2, vbAbort 3, vbRetry 4, vbIgnore 5, vbYes 6, vbNo 7.
    Button(i32),
    /// What was typed; `None` when cancelled, which VBA reports as an empty string.
    Text(Option<String>),
}

fn text(value: &Value) -> HostResult<String> {
    let value = vba_runtime::bind(ScalarKind::String, value).map_err(|_| failure(13, "string required"))?;
    let mut s = values::text(&value)?;
    if s.len() > MAX_TEXT {
        let mut end = MAX_TEXT;
        while !s.is_char_boundary(end) {
            end -= 1;
        }
        s.truncate(end);
    }
    Ok(s)
}

fn given(arguments: &[Option<Value>], index: usize) -> Option<&Value> {
    arguments.get(index).and_then(Option::as_ref).filter(|v| !matches!(v, Value::Missing))
}

fn long(value: &Value) -> HostResult<i32> {
    super::objects::numeric_index(value)
}

pub(crate) fn response_value(kind: &MessageKind, response: MessageResponse) -> HostResult<Value> {
    match (kind, response) {
        (MessageKind::Message { .. }, MessageResponse::Button(n @ 1..=7)) => Ok(Value::Integer(n as i16)),
        (MessageKind::Input { .. }, MessageResponse::Text(t)) => values::vba_text(t.as_deref().unwrap_or_default()),
        (MessageKind::Save, MessageResponse::Button(_)) => Ok(Value::Empty),
        _ => Err(failure(5, "message response does not match request")),
    }
}

impl Bridge {
    pub(crate) fn intrinsic(&mut self, session: &Session, call: &HostIntrinsicCall) -> Option<Reply> {
        let name = call.intrinsic.to_ascii_lowercase();
        if name == "doevents" {
            return Some(Reply::Complete(Completion { value: Value::Integer(0), writes: vec![] }));
        }
        if matches!(name.as_str(), "environ" | "environ$") {
            // The process environment stays out of reach: only the user's name is answered,
            // and any other variable is refused.
            let variable = call.arguments.first().and_then(Option::as_ref).map(text).transpose();
            return Some(
                match self.check(session).and(variable).and_then(|variable| {
                    if variable.is_some_and(|v| v.eq_ignore_ascii_case("USERNAME") || v.eq_ignore_ascii_case("USER")) {
                        values::vba_text(&self.user_name)
                    } else {
                        Err(failure(5, "environment variables are not available to macros"))
                    }
                }) {
                    Ok(value) => Reply::Complete(Completion { value, writes: vec![] }),
                    Err(e) => Reply::Error(e),
                },
            );
        }
        if name == "createobject" {
            let class = call.arguments.first().and_then(Option::as_ref).map(text).transpose();
            return Some(
                match self.check(session).and(class).and_then(|class| match class {
                    Some(class) if class.eq_ignore_ascii_case("Scripting.Dictionary") => self.new_dictionary(),
                    Some(class) if class.eq_ignore_ascii_case("VBA.Collection") => self.new_collection(),
                    _ => Err(failure(429, "ActiveX component can't create object: only Scripting.Dictionary is available")),
                }) {
                    Ok(value) => Reply::Complete(Completion { value, writes: vec![] }),
                    Err(e) => Reply::Error(e),
                },
            );
        }
        if !self.message_services || !matches!(name.as_str(), "msgbox" | "inputbox" | "inputbox$") {
            return None;
        }
        let request = (|| {
            self.check(session)?;
            let a = &call.arguments;
            let prompt = text(given(a, 0).ok_or_else(|| failure(449, "argument not optional"))?)?;
            let (kind, title) = if name == "msgbox" {
                let buttons = given(a, 1).map(long).transpose()?.unwrap_or(0);
                (MessageKind::Message { buttons }, given(a, 2))
            } else {
                let default = given(a, 2).map(text).transpose()?.unwrap_or_default();
                (MessageKind::Input { default }, given(a, 1))
            };
            self.add_message(MessageRequest { token: 0, kind, prompt, title: title.map(text).transpose()? })
        })();
        Some(match request {
            Ok(token) => Reply::Wait(token),
            Err(e) => Reply::Error(e),
        })
    }
}
