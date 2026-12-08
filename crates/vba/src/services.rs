//! The clock, `Format` family and date text for macros, over GridCraft's number formats.
//! Text follows Excel's US English conventions, like the rest of the macro host.
use chrono::{Datelike, NaiveDate, NaiveDateTime, NaiveTime, TimeDelta};
use gridcraft_engine::core::{Value as CellValue, date::DateSystem, parse::parse_number_text};
use vba_runtime::{ClockService, DateConversionService, Error, IntrinsicFormattingService, Result};
use vba_values::{Intrinsic, ScalarKind, Value, VbaString};

pub(crate) struct Services;

const MONTHS: [&str; 12] =
    ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS: [&str; 7] = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

fn invalid() -> Error {
    Error::Vba { number: 5, message: "Invalid procedure call or argument".into() }
}
fn text(s: &str) -> Result<VbaString> {
    VbaString::from_utf8(s).map_err(|e| Error::Resource(e.to_string()))
}
fn string(s: &VbaString) -> String {
    String::from_utf16_lossy(s.units())
}
fn epoch() -> Result<NaiveDateTime> {
    NaiveDate::from_ymd_opt(1899, 12, 30).map(|d| d.and_time(NaiveTime::MIN)).ok_or_else(invalid)
}
fn serial_of(at: NaiveDateTime) -> Result<f64> {
    Ok((at - epoch()?).num_milliseconds() as f64 / 86_400_000.0)
}
fn number(value: &Value) -> Result<f64> {
    match vba_runtime::bind(ScalarKind::Double, value)? {
        Value::Double(n) if n.is_finite() => Ok(n),
        _ => Err(invalid()),
    }
}
fn apply(n: f64, code: &str) -> Result<String> {
    gridcraft_engine::numfmt::text_function(&CellValue::Number(n), code, DateSystem::D1900).map_err(|_| invalid())
}
fn general_date(serial: f64) -> Result<String> {
    let code = if serial.fract() == 0.0 {
        "m/d/yyyy"
    } else if serial.abs() < 1.0 {
        "h:mm:ss AM/PM"
    } else {
        "m/d/yyyy h:mm:ss AM/PM"
    };
    apply(serial, code)
}

/// A custom VBA date code spells minutes `n`; the number-format engine spells them `m`.
fn cell_code(code: &str) -> String {
    let mut quoted = false;
    let mut digits = false;
    let mut calendar = false;
    for c in code.chars() {
        match c {
            '"' => quoted = !quoted,
            '0' | '#' if !quoted => digits = true,
            'y' | 'd' | 'h' | 'n' | 's' | 'Y' | 'D' | 'H' | 'N' | 'S' if !quoted => calendar = true,
            _ => {}
        }
    }
    if digits || !calendar {
        return code.to_owned();
    }
    quoted = false;
    code.chars()
        .map(|c| {
            quoted ^= c == '"';
            if !quoted && matches!(c, 'n' | 'N') { 'm' } else { c }
        })
        .collect()
}

fn format(value: &Value, code: &str) -> Result<String> {
    if matches!(value, Value::Null | Value::Empty) {
        return Ok(String::new());
    }
    if let Value::String(s) = value {
        let s = string(s);
        return match parse_number_text(&s) {
            Some(n) if !code.is_empty() => format(&Value::Double(n), code),
            _ => Ok(s),
        };
    }
    let n = number(value)?;
    let named = |yes: &str, no: &str| Ok((if n == 0.0 { no } else { yes }).to_owned());
    match code.to_ascii_lowercase().as_str() {
        "" => match value {
            Value::Date(_) => general_date(n),
            Value::Boolean(b) => Ok((if *b { "True" } else { "False" }).to_owned()),
            _ => apply(n, "General"),
        },
        "general number" => apply(n, "General"),
        "currency" => apply(n, "$#,##0.00;($#,##0.00)"),
        "fixed" => apply(n, "0.00"),
        "standard" => apply(n, "#,##0.00"),
        "percent" => apply(n, "0.00%"),
        "scientific" => apply(n, "0.00E+00"),
        "yes/no" => named("Yes", "No"),
        "true/false" => named("True", "False"),
        "on/off" => named("On", "Off"),
        "general date" => general_date(n),
        "long date" => apply(n, "dddd, mmmm d, yyyy"),
        "medium date" => apply(n, "dd-mmm-yy"),
        "short date" => apply(n, "m/d/yyyy"),
        "long time" => apply(n, "h:mm:ss AM/PM"),
        "medium time" => apply(n, "hh:mm AM/PM"),
        "short time" => apply(n, "hh:mm"),
        // Alone, minutes have no hour beside them for the engine to tell them from months.
        "n" | "nn" => {
            let minute = (n.fract().abs() * 1440.0 + 1.0 / 120.0).floor() as u32 % 60;
            Ok(if code.len() == 2 { format!("{minute:02}") } else { minute.to_string() })
        }
        _ => apply(n, &cell_code(code)),
    }
}

impl IntrinsicFormattingService for Services {
    fn service_id(&self) -> &str {
        "gridcraft-format"
    }
    fn format_intrinsic(&self, function: Intrinsic, arguments: &[Option<Value>], _locale: &str, _calendar: &str) -> Result<VbaString> {
        let argument = |i: usize| arguments.get(i).and_then(Option::as_ref).filter(|v| !matches!(v, Value::Missing));
        let value = argument(0).ok_or_else(invalid)?;
        let out = match function {
            Intrinsic::Format | Intrinsic::FormatDollar => {
                let code = match argument(1) {
                    Some(Value::String(s)) => string(s),
                    Some(_) => return Err(invalid()),
                    None => String::new(),
                };
                format(value, &code)?
            }
            Intrinsic::FormatNumber | Intrinsic::FormatCurrency | Intrinsic::FormatPercent => {
                let digits = match argument(1) {
                    Some(v) => number(v)?,
                    None => -1.0,
                };
                if !(-1.0..=30.0).contains(&digits) {
                    return Err(invalid());
                }
                let digits = if digits < 0.0 { 2 } else { digits.round() as usize };
                // vbTrue is -1, vbFalse 0, vbUseDefault -2.
                let flag = |i: usize, default: bool| -> Result<bool> {
                    Ok(match argument(i) {
                        Some(v) => match number(v)? {
                            n if n == -2.0 => default,
                            n => n != 0.0,
                        },
                        None => default,
                    })
                };
                let mut code = String::from(if flag(4, true)? { "#,##" } else { "" });
                code.push_str(if flag(2, true)? { "0" } else { "#" });
                if digits > 0 {
                    code.push('.');
                    code.push_str(&"0".repeat(digits));
                }
                match function {
                    Intrinsic::FormatCurrency => code.insert(0, '$'),
                    Intrinsic::FormatPercent => code.push('%'),
                    _ => {}
                }
                if flag(3, function == Intrinsic::FormatCurrency)? {
                    code = format!("{code};({code})");
                }
                apply(number(value)?, &code)?
            }
            Intrinsic::FormatDateTime => {
                let kind = match argument(1) {
                    Some(v) => number(v)?,
                    None => 0.0,
                };
                let name = match kind {
                    0.0 => "general date",
                    1.0 => "long date",
                    2.0 => "short date",
                    3.0 => "long time",
                    4.0 => "short time",
                    _ => return Err(invalid()),
                };
                format(value, name)?
            }
            _ => return Err(Error::Unsupported("localized error text is not available".into())),
        };
        text(&out)
    }
}

impl ClockService for Services {
    fn service_id(&self) -> &str {
        "gridcraft-local-clock"
    }
    fn now_serial(&self) -> Result<f64> {
        #[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
        return serial_of(chrono::Local::now().naive_local());
        // The browser gives no local offset without platform calls; this is UTC, as cells are.
        #[cfg(all(target_arch = "wasm32", target_os = "unknown"))]
        return Ok(gridcraft_engine::calc::recalc::now_serial());
    }
}

const TIMES: [&str; 4] = ["%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p"];
const DATES: [&str; 6] = ["%Y-%m-%d", "%m/%d/%Y", "%d %B %Y", "%B %d, %Y", "%d-%b-%Y", "%A, %B %d, %Y"];

fn time_of(s: &str) -> Option<f64> {
    TIMES.iter().find_map(|f| NaiveTime::parse_from_str(s, f).ok()).map(|t| (t - NaiveTime::MIN).num_milliseconds() as f64 / 86_400_000.0)
}
fn date_of(s: &str) -> Option<NaiveDate> {
    // chrono reads "1/2/26" as the year 26; leave two-digit years unrecognized.
    DATES.iter().find_map(|f| NaiveDate::parse_from_str(s, f).ok()).filter(|d| d.year() >= 100)
}

impl DateConversionService for Services {
    fn service_id(&self) -> &str {
        "gridcraft-dates"
    }
    fn parse_date(&self, value: &VbaString, _locale: &str, _calendar: &str) -> Result<Option<f64>> {
        let s = string(value);
        let s = s.trim();
        if let Some(date) = date_of(s) {
            return serial_of(date.and_time(NaiveTime::MIN)).map(Some);
        }
        // "date time", where the date itself may hold spaces.
        for (at, _) in s.match_indices(' ') {
            let (date, time) = s.split_at(at);
            if let (Some(date), Some(time)) = (date_of(date), time_of(time.trim())) {
                return serial_of(date.and_time(NaiveTime::MIN) + TimeDelta::zero()).map(|day| Some(day + time));
            }
        }
        Ok(time_of(s))
    }
    fn parse_time(&self, value: &VbaString, _locale: &str) -> Result<Option<f64>> {
        Ok(time_of(string(value).trim()))
    }
    fn format_time(&self, fraction: f64, _locale: &str) -> Result<Option<VbaString>> {
        text(&apply(fraction, "h:mm:ss AM/PM")?).map(Some)
    }
    fn format_date(&self, serial: f64, _locale: &str, _calendar: &str) -> Result<Option<VbaString>> {
        text(&general_date(serial)?).map(Some)
    }
    fn month_name(&self, month: u8, abbreviate: bool, _locale: &str, _calendar: &str) -> Result<Option<VbaString>> {
        let name = MONTHS.get(usize::from(month).wrapping_sub(1)).ok_or_else(invalid)?;
        text(if abbreviate { &name[..3] } else { name }).map(Some)
    }
    fn weekday_name(&self, weekday: u8, abbreviate: bool, first_day: u8, _locale: &str, _calendar: &str) -> Result<Option<VbaString>> {
        if !(1..=7).contains(&weekday) || first_day > 7 {
            return Err(invalid());
        }
        let name = DAYS[usize::from((weekday - 1 + first_day.max(1) - 1) % 7)];
        text(if abbreviate { &name[..3] } else { name }).map(Some)
    }
    fn is_numeric_text(&self, value: &VbaString, _locale: &str) -> Result<bool> {
        Ok(parse_number_text(string(value).trim()).is_some())
    }
}
