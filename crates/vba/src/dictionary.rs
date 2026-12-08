//! `Scripting.Dictionary`, the one class `CreateObject` hands out: an ordered map held in memory,
//! with no access to anything outside the macro.
use super::objects::arguments;
use super::{Bridge, HostCall, HostResult, InvokeKind, Object, Value, failure, values};
use std::collections::HashMap;
use vba_values::{ScalarKind, VbaArray};

const MAX_DICTIONARIES: usize = 4096;
/// Across all dictionaries of one macro project.
const MAX_ENTRIES: usize = 262_144;

#[derive(Default)]
pub(crate) struct Dictionary {
    text_compare: bool,
    entries: Vec<(Value, Value)>,
    index: HashMap<String, usize>,
}

impl Dictionary {
    /// Numbers of any width are one key, as in the Windows object; text is a different key.
    fn slot(&self, key: &Value) -> HostResult<String> {
        Ok(match key {
            Value::String(s) => {
                let s = String::from_utf16_lossy(s.units());
                format!("s{}", if self.text_compare { s.to_lowercase() } else { s })
            }
            Value::Empty => "e".to_owned(),
            Value::Null | Value::Missing | Value::Nothing | Value::Array(_) | Value::Object(_) => {
                return Err(failure(5, "this value can't be a dictionary key"));
            }
            number => match vba_runtime::bind(ScalarKind::Double, number).map_err(values::runtime_error)? {
                Value::Double(n) => format!("n{n}"),
                _ => return Err(failure(13, "numeric key required")),
            },
        })
    }
    fn find(&self, key: &Value) -> HostResult<Option<usize>> {
        Ok(self.index.get(&self.slot(key)?).copied())
    }
    fn list(&self, keys: bool) -> HostResult<Value> {
        let high = i32::try_from(self.entries.len()).map_err(|_| failure(7, "dictionary too large"))? - 1;
        let mut array = VbaArray::new(ScalarKind::Variant, vec![(0, high)], false).map_err(|e| failure(7, e.to_string()))?;
        for (i, (key, item)) in self.entries.iter().enumerate() {
            array.set(i, if keys { key } else { item }.clone()).map_err(|e| failure(7, e.to_string()))?;
        }
        Ok(Value::Array(array))
    }
}

/// A project class instance lives in the VM's own heap, which nothing here keeps alive.
fn storable(value: &Value) -> HostResult<()> {
    match value {
        Value::Object(object) if object.host == 0 => Err(failure(13, "a dictionary can't hold class instances yet")),
        _ => Ok(()),
    }
}

impl Bridge {
    pub(crate) fn new_dictionary(&mut self) -> HostResult<Value> {
        if self.dictionaries.len() >= MAX_DICTIONARIES {
            return Err(failure(7, "too many dictionaries"));
        }
        self.dictionaries.push(Dictionary::default());
        self.intern(Object::Dictionary(self.dictionaries.len() - 1))
    }

    pub(crate) fn dictionary(&mut self, id: usize, call: &HostCall) -> HostResult<Value> {
        let total: usize = self.dictionaries.iter().map(|d| d.entries.len()).sum();
        let d = self.dictionaries.get_mut(id).ok_or_else(|| failure(91, "dictionary is gone"))?;
        let reads = matches!(call.kind, InvokeKind::Get | InvokeKind::Call | InvokeKind::DefaultGet);
        let writes = matches!(call.kind, InvokeKind::Let | InvokeKind::Set | InvokeKind::DefaultLet | InvokeKind::DefaultSet);
        let member = call.member.to_ascii_lowercase();
        let member = match call.kind {
            InvokeKind::Enumerate => "keys",
            InvokeKind::DefaultGet | InvokeKind::DefaultLet | InvokeKind::DefaultSet => "item",
            _ if member.is_empty() => "item",
            _ => member.as_str(),
        };
        let insert = |d: &mut Dictionary, key: Value, item: Value| -> HostResult<()> {
            if total >= MAX_ENTRIES {
                return Err(failure(7, "dictionary entry budget"));
            }
            storable(&key)?;
            let slot = d.slot(&key)?;
            d.index.insert(slot, d.entries.len());
            d.entries.push((key, item));
            Ok(())
        };
        match member {
            "item" if writes => {
                let args = arguments(call, &["Key", "Value"])?;
                storable(&args[1])?;
                match d.find(&args[0])? {
                    Some(at) => d.entries[at].1 = args[1].clone(),
                    None => insert(d, args[0].clone(), args[1].clone())?,
                }
                Ok(Value::Empty)
            }
            "item" if reads => {
                let args = arguments(call, &["Key"])?;
                match d.find(&args[0])? {
                    Some(at) => Ok(d.entries[at].1.clone()),
                    // Reading a missing key adds it, empty: counting loops rely on this.
                    None => insert(d, args[0].clone(), Value::Empty).map(|()| Value::Empty),
                }
            }
            "add" if reads => {
                let args = arguments(call, &["Key", "Item"])?;
                storable(&args[1])?;
                if d.find(&args[0])?.is_some() {
                    return Err(failure(457, "This key is already associated with an element of this collection"));
                }
                insert(d, args[0].clone(), args[1].clone()).map(|()| Value::Empty)
            }
            "exists" if reads => {
                let args = arguments(call, &["Key"])?;
                Ok(Value::Boolean(d.find(&args[0])?.is_some()))
            }
            "remove" if reads => {
                let args = arguments(call, &["Key"])?;
                let at = d.find(&args[0])?.ok_or_else(|| failure(32811, "Element not found"))?;
                let (key, _) = d.entries.remove(at);
                let slot = d.slot(&key)?;
                d.index.remove(&slot);
                for later in d.index.values_mut().filter(|i| **i > at) {
                    *later -= 1;
                }
                Ok(Value::Empty)
            }
            "removeall" if reads => {
                arguments(call, &[])?;
                d.entries.clear();
                d.index.clear();
                Ok(Value::Empty)
            }
            "count" if reads => {
                arguments(call, &[])?;
                Ok(Value::Long(i32::try_from(d.entries.len()).map_err(|_| failure(6, "overflow"))?))
            }
            "keys" | "items" if reads || call.kind == InvokeKind::Enumerate => {
                arguments(call, &[])?;
                d.list(member == "keys")
            }
            "comparemode" if writes => {
                let args = arguments(call, &["Value"])?;
                if !d.entries.is_empty() {
                    return Err(failure(5, "CompareMode can only change while the dictionary is empty"));
                }
                d.text_compare = super::objects::numeric_index(&args[0])? == 1;
                Ok(Value::Empty)
            }
            "comparemode" if reads => Ok(Value::Long(i32::from(d.text_compare))),
            _ => Err(failure(438, format!("Dictionary.{} is not a supported member", call.member))),
        }
    }
}
