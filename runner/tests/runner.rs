use serde_json::{Value, json};
use std::{
    io::Write,
    process::{Child, Command, Output, Stdio},
    time::{Duration, Instant},
};

const EMPTY: &str = "function analyze(inputs) { return {rows: []} }";

fn frame(body: &[u8]) -> Vec<u8> {
    [&(body.len() as u32).to_be_bytes()[..], body].concat()
}

fn request(program: &str, inputs: Value) -> Vec<u8> {
    frame(
        json!({"program":program, "inputs":inputs})
            .to_string()
            .as_bytes(),
    )
}

fn start() -> Child {
    Command::new(env!("CARGO_BIN_EXE_supervisor"))
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap()
}

fn feed(bytes: &[u8]) -> Child {
    let mut run = start();
    run.stdin.take().unwrap().write_all(bytes).unwrap();
    run
}

fn reject(output: Output) {
    assert_eq!(output.status.code(), Some(1));
    assert!(output.stderr.is_empty() && output.stdout.is_empty());
}

fn success(program: &str, inputs: Value, expected: Value) {
    let output = feed(&request(program, inputs)).wait_with_output().unwrap();
    assert!(output.status.success() && output.stderr.is_empty());
    assert!(output.stdout.len() <= 8192 + 4);
    let body = &output.stdout[4..];
    assert_eq!(frame(body), output.stdout);
    assert_eq!(serde_json::from_slice::<Value>(body).unwrap(), expected);
}

#[test]
fn one_frame_aggregates_declared_snapshots_in_order() {
    let day = "2024-02-29";
    success(
        r#"function analyze({input1, input2}) {
            return {rows:[{day:input1[0].day,
                unread:input1.filter(row => !row.isRead).length,
                meetings:input2.filter(row => !row.isCancelled).length}]};
        }"#,
        json!({"input1":[{"day":day,"isRead":false},{"day":day,"isRead":true}],
            "input2":[{"day":day,"isCancelled":false}]}),
        json!({"rows":[{"day":day,"unread":1,"meetings":1}]}),
    );
}

#[test]
fn invalid_frames_cannot_emit_or_log_source() {
    let valid = request(EMPTY, json!({"input1":[]}));
    for bytes in [
        vec![], vec![1,2], vec![0;4], vec![255;4], frame(&[255]),
        valid[..valid.len()-1].to_vec(), valid.repeat(2),
        frame(br#"{"program":"PRIVATE","program":"function analyze(){return {rows:[]}}","inputs":{"input1":[]}}"#),
        frame(br#"{"program":"function analyze(){return {rows:[]}}","inputs":{"input1":[],"input1":[]}}"#),
        frame(br#"{"program":"function analyze(){return {rows:[]}}","inputs":{"input1":[{"day":"2025-01-01","isRead":true,"isRead":false}]}}"#),
    ] {
        reject(feed(&bytes).wait_with_output().unwrap());
    }
}

#[test]
fn closed_inputs_are_data() {
    let mail = json!({"day":"2025-01-01","isRead":true});
    for inputs in [
        json!({}),
        json!({"input2":[]}),
        json!({"input1":[],"input3":[]}),
        json!({"input1":[],"input2":null}),
        json!({"input1":[],"args":{}}),
        json!({"input1":[mail,{"day":"2025-01-01","isCancelled":false}]}),
        json!({"input1":[{"day":"2025-01-01","isRead":true,"text":"PRIVATE"}]}),
        json!({"input1":[{"day":"2025-01-01","isRead":true,"isCancelled":false}]}),
        json!({"input1":[{"day":"2025-01-01","isRead":true,"isCancelled":null}]}),
        json!({"input1":[["2025-01-01",true]]}),
        json!({"input1":[{"day":"2025-01-01","isRead":1}]}),
        json!({"input1":[{"day":"2025-02-29","isRead":false}]}),
        json!({"input1":[{"day":"');throw 'PRIVATE';//","isRead":false}]}),
        json!({"input1":vec![&mail;101]}),
    ] {
        reject(feed(&request(EMPTY, inputs)).wait_with_output().unwrap());
    }
}

#[test]
fn malformed_programs_and_non_data_results_fail_silently() {
    let day = "'2026-01-01'";
    let row = format!("{{day:{day},unread:0,meetings:1}}");
    for program in [
        "function analyze(){ throw Error('PRIVATE') }".to_owned(),
        "syntax error PRIVATE".into(),
        "function analyze(){ Promise.resolve().then(()=>{});return {rows:[]} }".into(),
        "function analyze(){return import('os')}".into(),
        "function analyze(){return {rows: [1]}}".into(),
        "function analyze(){return {rows: Array.from({length:32},(_,i)=>({day:new Date(Date.UTC(2026,0,i+1)).toISOString().slice(0,10),unread:i,meetings:0}))}}".into(),
        "function analyze(){return {rows: [{day:'2026-01-01',unread:1}]}}".into(),
        "function analyze(){const rows = []; rows.extra='PRIVATE';return {rows}}".into(),
        "async function analyze(){return {rows:[]}}".into(),
        "function analyze(){return fetch('https://example.invalid')}".into(),
        "function analyze(){return require('fs')}".into(),
        format!("function analyze(){{return {{rows:[{row},{row}]}}}}"),
        format!("function analyze(){{return {{rows:[{row}],hidden:'PRIVATE'}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},day:'2026-06-31'}}]}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},unread:1.5}}]}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},unread:401}}]}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},meetings:-1}}]}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},meetings:NaN}}]}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},meetings:Infinity}}]}}}}"),
        format!("function analyze(){{return {{rows:[{{...{row},x:()=>1}}]}}}}"),
        "function analyze(){return {get rows(){return []}}}".into(),
        "function analyze(){Object.prototype.value=[];return {get rows(){return []}}}".into(),
        "function analyze(){return {rows:[],[Symbol()]:false}}".into(),
        "function analyze(){return Object.defineProperty({rows:[]},'secret',{value:true})}".into(),
        "function analyze(){return {rows:new Array(10000000)}}".into(),
        "function analyze(){return {rows:[],toJSON(){return {rows:[]}}}}".into(),
        "function analyze(){Object.prototype.toJSON=()=>({rows:[]});return {rows:'PRIVATE'}}"
            .into(),
        format!("{}/*{}*/", EMPTY, "😃".repeat(4096)),
    ] {
        reject(
            feed(&request(&program, json!({"input1":[]})))
                .wait_with_output()
                .unwrap(),
        );
    }
}

#[test]
fn no_host_capabilities_or_previous_state() {
    let program = r#"function analyze(inputs) {
        for (const name of ['old','console','process','require','std','os','fetch','XMLHttpRequest',
                            'WebSocket','Deno','setTimeout','Buffer','print','read','load','WebAssembly','Proxy','performance','SharedArrayBuffer']) {
            if (name in globalThis) throw Error(name);
        }
        globalThis.old = true;
        return {rows:[]};
    }"#;
    for _ in 0..2 {
        success(program, json!({"input1":[]}), json!({"rows":[]}));
    }
}

#[test]
fn cpu_and_heap_exhaustion_do_not_survive_the_invocation() {
    for program in [
        "function analyze() {while(true) {}}",
        "function analyze() {const a = 'x'.repeat(70*1024*1024); return {rows:[]}}",
        "function analyze() {return analyze()}",
    ] {
        let started = Instant::now();
        reject(
            feed(&request(program, json!({"input1":[]})))
                .wait_with_output()
                .unwrap(),
        );
        assert!(started.elapsed() < Duration::from_secs(5));
    }
    success(EMPTY, json!({"input1":[]}), json!({"rows":[]}));
}

#[test]
fn a_lost_output_stream_stops_the_worker_independently() {
    let mut child = feed(&request(
        "function analyze(){while(true){}}",
        json!({"input1":[]}),
    ));
    std::thread::sleep(Duration::from_millis(75));
    assert!(child.try_wait().unwrap().is_none());
    drop(child.stdout.take());
    let start = Instant::now();
    reject(child.wait_with_output().unwrap());
    assert!(start.elapsed() < Duration::from_millis(750));
}

#[test]
fn wall_deadline_covers_a_stalled_input_stream_and_missing_eof() {
    let mut child = start();
    let mut stdin = child.stdin.take().unwrap();
    stdin
        .write_all(&request(EMPTY, json!({"input1":[]})))
        .unwrap();
    let start = Instant::now();
    reject(child.wait_with_output().unwrap());
    assert!(start.elapsed() >= Duration::from_secs(2));
    assert!(start.elapsed() < Duration::from_secs(8));
}

#[test]
fn maximal_declared_reads_and_source_survive_split_utf8() {
    let row = json!({"day":"2025-01-01","isRead":false});
    let inputs = json!({
        "input1":vec![&row;100],"input2":vec![&row;100],
        "input3":vec![&row;100],"input4":vec![&row;100]
    });
    let mut program = String::from(
        r#"// 📨
        function analyze(inputs) {
            const total = Object.values(inputs).flat().length;
            return {rows:Array.from({length:31}, (_, i) => ({
                day:"2025-01-" + String(i+1).padStart(2,"0"), unread:i ? 0 : total, meetings:0
            }))};
        }"#,
    );
    program.push_str(&" ".repeat(16 * 1024 - program.len()));
    let input = request(&program, inputs);
    let mut child = start();
    let mut stdin = child.stdin.take().unwrap();
    for part in input.chunks(2) {
        stdin.write_all(part).unwrap();
    }
    drop(stdin);
    let output = child.wait_with_output().unwrap();
    assert!(output.status.success() && output.stderr.is_empty());
    let rows: Vec<_> = (1..=31)
        .map(|i| {
            json!({
                "day":format!("2025-01-{i:02}"), "unread":if i==1{400}else{0}, "meetings":0
            })
        })
        .collect();
    assert_eq!(
        serde_json::from_slice::<Value>(&output.stdout[4..]).unwrap(),
        json!({"rows":rows})
    );
}

#[test]
fn reject_oversized_projections_and_missing_or_untrusted_fields() {
    let spaces = " ".repeat(256 * 1024);
    let body = format!(r#"{{"program":"{EMPTY}","inputs":{{"input1":[{spaces}]}}}}"#);
    reject(feed(&frame(body.as_bytes())).wait_with_output().unwrap());
    for request in [
        format!(r#"{{"program":"{EMPTY}","inputs":{{"input1":[]}},"scope":"PRIVATE"}}"#),
        format!(r#"["{EMPTY}",{{"input1":[]}}]"#),
        format!(r#"{{"program":"{EMPTY}","inputs":{{"input1":[],"input5":[]}}}}"#),
        format!(r#"{{"program":"{EMPTY}","inputs":{{"input1":[],"input4":[]}}}}"#),
    ] {
        reject(feed(&frame(request.as_bytes())).wait_with_output().unwrap());
    }
}

#[test]
fn guest_mutations_cannot_replace_the_aggregate_encoder() {
    let program = r#"
        JSON.stringify = () => 'PRIVATE';
        Object.prototype.toJSON = Array.prototype.toJSON = () => 'PRIVATE';
        Object.getOwnPropertyDescriptor = Reflect.ownKeys = () => { throw 'PRIVATE' };
        function analyze() { return {rows:[{day:"2025-01-01", unread:0, meetings:1}]}; }
    "#;
    success(
        program,
        json!({"input1":[]}),
        json!({"rows":[{"day":"2025-01-01","unread":0,"meetings":1}]}),
    );
}

#[test]
fn oversized_header_fails_before_waiting_for_the_body() {
    let mut child = start();
    let mut stdin = child.stdin.take().unwrap();
    stdin.write_all(&393217u32.to_be_bytes()).unwrap();
    let start = Instant::now();
    reject(child.wait_with_output().unwrap());
    assert!(start.elapsed() < Duration::from_secs(2));
}
