//! The VBA `Collection`: an ordered list with optional text keys, held in memory.
//! The compiler creates one for `New Collection` through `CreateObject("VBA.Collection")`.
use super::objects::{arguments, numeric_index, required, string};
use super::{Bridge, HostCall, HostResult, InvokeKind, Object, Value, failure};
use vba_values::{ScalarKind, VbaArray};

const MAX_COLLECTIONS: usize = 4096;
/// Across all collections of one macro project.
const MAX_ITEMS: usize = 262_144;

/// Items with their lowercased keys: keys ignore case.
#[derive(Default)]
pub(crate) struct Collection {
    items: Vec<(Option<String>, Value)>,
}

impl Collection {
    /// The position named by a 1-based index or a key.
    fn find(&self, index: &Value) -> HostResult<usize> {
        if matches!(index, Value::String(_)) {
            let key = string(index)?.to_lowercase();
            return self
                .items
                .iter()
                .position(|(k, _)| k.as_deref() == Some(key.as_str()))
                .ok_or_else(|| failure(5, "Invalid procedure call or argument: no such key"));
        }
        usize::try_from(numeric_index(index)?)
            .ok()
            .and_then(|n| n.checked_sub(1))
            .filter(|n| *n < self.items.len())
            .ok_or_else(|| failure(9, "Subscript out of range"))
    }
}

impl Bridge {
    pub(crate) fn new_collection(&mut self) -> HostResult<Value> {
        if self.collections.len() >= MAX_COLLECTIONS {
            return Err(failure(7, "too many collections"));
        }
        self.collections.push(Collection::default());
        self.intern(Object::Collection(self.collections.len() - 1))
    }

    pub(crate) fn collection(&mut self, id: usize, call: &HostCall) -> HostResult<Value> {
        let total: usize = self.collections.iter().map(|c| c.items.len()).sum();
        let c = self.collections.get_mut(id).ok_or_else(|| failure(91, "collection is gone"))?;
        if matches!(call.kind, InvokeKind::Enumerate) {
            let high = i32::try_from(c.items.len()).map_err(|_| failure(7, "collection too large"))? - 1;
            let mut array = VbaArray::new(ScalarKind::Variant, vec![(0, high)], false).map_err(|e| failure(7, e.to_string()))?;
            for (i, (_, item)) in c.items.iter().enumerate() {
                array.set(i, item.clone()).map_err(|e| failure(7, e.to_string()))?;
            }
            return Ok(Value::Array(array));
        }
        if !matches!(call.kind, InvokeKind::Get | InvokeKind::Call | InvokeKind::DefaultGet) {
            return Err(failure(438, "a Collection item can't be assigned; remove and add it"));
        }
        let member = call.member.to_ascii_lowercase();
        let member = match call.kind {
            InvokeKind::DefaultGet => "item",
            _ if member.is_empty() => "item",
            _ => member.as_str(),
        };
        match member {
            "add" => {
                let args = arguments(call, &["Item", "Key", "Before", "After"])?;
                let item = required(&args, 0)?.clone();
                // A project class instance lives in the VM's own heap, which nothing here keeps alive.
                if matches!(&item, Value::Object(object) if object.host == 0) {
                    return Err(failure(13, "a Collection can't hold class instances or Type values yet"));
                }
                if total >= MAX_ITEMS {
                    return Err(failure(7, "collection item budget"));
                }
                let given = |i: usize| args.get(i).filter(|v| !matches!(v, Value::Missing));
                let key = match given(1) {
                    Some(Value::String(_)) => Some(string(&args[1])?.to_lowercase()),
                    Some(_) => return Err(failure(13, "a Collection key must be text")),
                    None => None,
                };
                if key.is_some() && c.items.iter().any(|(k, _)| *k == key) {
                    return Err(failure(457, "This key is already associated with an element of this collection"));
                }
                let at = match (given(2), given(3)) {
                    (Some(_), Some(_)) => return Err(failure(5, "give Before or After, not both")),
                    (Some(before), None) => c.find(before)?,
                    (None, Some(after)) => c.find(after)? + 1,
                    (None, None) => c.items.len(),
                };
                c.items.insert(at, (key, item));
                Ok(Value::Empty)
            }
            "item" => {
                let args = arguments(call, &["Index"])?;
                let at = c.find(required(&args, 0)?)?;
                Ok(c.items[at].1.clone())
            }
            "remove" => {
                let args = arguments(call, &["Index"])?;
                let at = c.find(required(&args, 0)?)?;
                c.items.remove(at);
                Ok(Value::Empty)
            }
            "count" => {
                arguments(call, &[])?;
                Ok(Value::Long(i32::try_from(c.items.len()).map_err(|_| failure(6, "overflow"))?))
            }
            _ => Err(failure(438, format!("Collection.{} is not a supported member", call.member))),
        }
    }
}
