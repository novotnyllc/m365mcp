use serde::{Deserialize, Serialize};
use serde_json::value::RawValue;
use std::{
    collections::HashSet,
    io::{self, Read},
};

pub const MAX_RESULT: usize = 8 * 1024;

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Request<'a> {
    program: String,
    #[serde(borrow)]
    inputs: &'a RawValue,
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct Inputs {
    input1: Vec<Record>,
    #[serde(skip_serializing_if = "Option::is_none")]
    input2: Option<Vec<Record>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    input3: Option<Vec<Record>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    input4: Option<Vec<Record>>,
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields, untagged, rename_all_fields = "camelCase")]
enum Record {
    Mail { day: String, is_read: bool },
    Calendar { day: String, is_cancelled: bool },
}

pub fn request() -> Option<(String, String)> {
    let mut stdin = io::stdin().lock();
    let mut header = [0; 4];
    stdin.read_exact(&mut header).ok()?;
    let size = u32::from_be_bytes(header) as usize;
    if !(1..=384 * 1024).contains(&size) {
        return None;
    }
    let mut body = vec![0; size];
    stdin.read_exact(&mut body).ok()?;
    if stdin.read(&mut [0]).ok()? != 0
        || !std::str::from_utf8(&body)
            .ok()?
            .trim_start()
            .starts_with('{')
    {
        return None;
    }
    let request: Request = serde_json::from_slice(&body).ok()?;
    let raw = request.inputs.get();
    if request.program.trim().is_empty()
        || request.program.len() > 16 * 1024
        || raw.len() > 256 * 1024
    {
        return None;
    }

    // Deriving closed structs rejects duplicate fields. The value round trip
    // also rejects serde's positional struct form and explicit null aliases.
    let inputs: Inputs = serde_json::from_str(raw).ok()?;
    if serde_json::to_value(&inputs).ok()? != serde_json::from_str::<serde_json::Value>(raw).ok()?
        || inputs.input3.is_some() && inputs.input2.is_none()
        || inputs.input4.is_some() && inputs.input3.is_none()
    {
        return None;
    }
    for rows in [
        Some(&inputs.input1),
        inputs.input2.as_ref(),
        inputs.input3.as_ref(),
        inputs.input4.as_ref(),
    ]
    .into_iter()
    .flatten()
    {
        if rows.len() > 100 {
            return None;
        }
        for row in rows {
            let day = match row {
                Record::Mail { day, .. } => day,
                Record::Calendar { day, .. } => day,
            };
            if !valid_day(day) || std::mem::discriminant(row) != std::mem::discriminant(&rows[0]) {
                return None;
            }
        }
    }
    Some((request.program, raw.to_owned()))
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct ResultBody {
    rows: Vec<Count>,
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct Count {
    day: String,
    unread: u16,
    meetings: u16,
}

pub fn valid_result(bytes: &[u8]) -> bool {
    if bytes.len() > MAX_RESULT {
        return false;
    }
    let Ok(result) = serde_json::from_slice::<ResultBody>(bytes) else {
        return false;
    };
    let mut seen = HashSet::new();
    result.rows.len() <= 31
        && result.rows.iter().all(|row| {
            valid_day(&row.day) && seen.insert(&row.day) && row.unread <= 400 && row.meetings <= 400
        })
        && serde_json::to_vec(&result).is_ok_and(|canonical| canonical == bytes)
}

fn valid_day(day: &str) -> bool {
    let bytes = day.as_bytes();
    if bytes.len() != 10
        || bytes[4] != b'-'
        || bytes[7] != b'-'
        || !bytes
            .iter()
            .enumerate()
            .all(|(i, b)| i == 4 || i == 7 || b.is_ascii_digit())
    {
        return false;
    }
    let year = day[..4].parse::<u32>().unwrap();
    let month = day[5..7].parse::<u8>().unwrap();
    let date = day[8..].parse::<u8>().unwrap();
    let last = match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if year.is_multiple_of(400) || year.is_multiple_of(4) && !year.is_multiple_of(100) => 29,
        2 => 28,
        _ => 0,
    };
    year > 0 && date > 0 && date <= last
}
