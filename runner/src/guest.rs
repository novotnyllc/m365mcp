use crate::protocol;
use rquickjs::{Context, Function, Runtime, Value, context::intrinsic};

pub fn evaluate() -> Option<String> {
    let (program, data) = protocol::request()?;
    let runtime = Runtime::new().ok()?;
    runtime.set_memory_limit(64 * 1024 * 1024);
    runtime.set_max_stack_size(512 * 1024);
    // The OS CPU limit also covers native methods which do not yield to JS.
    runtime.set_interrupt_handler(Some(Box::new(|| {
        let mut cpu = libc::timespec {
            tv_sec: 0,
            tv_nsec: 0,
        };
        (unsafe { libc::clock_gettime(libc::CLOCK_PROCESS_CPUTIME_ID, &mut cpu) != 0 })
            || cpu.tv_sec >= 1
            || cpu.tv_nsec >= 950_000_000
    })));

    type Builtins = (
        intrinsic::Eval,
        intrinsic::Date,
        intrinsic::RegExpCompiler,
        intrinsic::RegExp,
        intrinsic::Json,
        intrinsic::MapSet,
        intrinsic::Promise,
    );
    let context = Context::custom::<Builtins>(&runtime).ok()?;
    let result = context.with(|ctx| {
        // Capture pristine builtins privately before untrusted program setup.
        // Only the program is source. No host functions or loaders are installed.
        let encode: Function = ctx.eval(include_str!("aggregate.js")).ok()?;
        let inputs = ctx.json_parse(data).ok()?;
        ctx.eval::<(), _>(program).ok()?;
        let analyze: Function = ctx.eval("analyze").ok()?;
        let value: Value = analyze.call((inputs,)).ok()?;
        if value.is_promise() {
            return None;
        }
        encode.call::<_, String>((value,)).ok()
    })?;
    (!runtime.is_job_pending() && result.len() <= protocol::MAX_RESULT).then_some(result)
}
