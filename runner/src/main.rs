//! Single-shot process supervisor. No threads, signal handlers or JS runtime
//! exist at fork. The interpreter cannot write to the controller's streams.
mod guest;
mod protocol;

use std::{
    io::{self, Read, Write},
    os::unix::net::UnixStream,
    process::ExitCode,
    time::{Duration, Instant},
};

const WALL_SECONDS: u32 = 5;

fn main() -> ExitCode {
    std::panic::set_hook(Box::new(|_| {}));
    if std::env::args_os().len() == 1 && supervise().is_some() {
        ExitCode::SUCCESS
    } else {
        ExitCode::FAILURE
    }
}

fn limit(value: libc::rlim_t) -> libc::rlimit {
    libc::rlimit {
        rlim_cur: value,
        rlim_max: value,
    }
}

fn supervise() -> Option<()> {
    let started = Instant::now();
    // OCI USER need not determine the effective user of an exec session.
    // Refuse all input if the kernel cannot establish the required limits.
    unsafe {
        libc::close(libc::STDERR_FILENO);
        if libc::geteuid() == 0
            && (libc::setgroups(0, std::ptr::null()) != 0
                || libc::setgid(65532) != 0
                || libc::setuid(65532) != 0)
        {
            return None;
        }
        if libc::geteuid() == 0
            || libc::getuid() == 0
            || libc::setrlimit(libc::RLIMIT_CORE, &limit(0)) != 0
        {
            return None;
        }
        #[cfg(target_os = "linux")]
        if libc::prctl(libc::PR_SET_NO_NEW_PRIVS, 1, 0, 0, 0) != 0
            || libc::prctl(libc::PR_SET_DUMPABLE, 0, 0, 0, 0) != 0
            || libc::setrlimit(libc::RLIMIT_AS, &limit(128 * 1024 * 1024)) != 0
        {
            return None;
        }
        libc::signal(libc::SIGALRM, libc::SIG_DFL);
        libc::signal(libc::SIGXCPU, libc::SIG_DFL);
        libc::signal(libc::SIGCHLD, libc::SIG_DFL);
        // Last resort against a stuck output stream after validation.
        libc::alarm(WALL_SECONDS + 2);
    }

    let (reader, mut writer) = UnixStream::pair().ok()?;
    let parent = unsafe { libc::getpid() };
    let pid = unsafe { libc::fork() };
    if pid < 0 {
        return None;
    }
    if pid == 0 {
        drop(reader);
        unsafe {
            libc::close(libc::STDOUT_FILENO);
            libc::alarm(WALL_SECONDS + 1);
            #[cfg(target_os = "linux")]
            if libc::prctl(libc::PR_SET_PDEATHSIG, libc::SIGKILL) != 0 {
                libc::_exit(1);
            }
            if libc::getppid() != parent || libc::setrlimit(libc::RLIMIT_CPU, &limit(1)) != 0 {
                libc::_exit(1);
            }
        }
        let ok = guest::evaluate().is_some_and(|body| writer.write_all(body.as_bytes()).is_ok());
        unsafe { libc::_exit(if ok { 0 } else { 1 }) }
    }
    drop(writer);
    unsafe {
        libc::close(libc::STDIN_FILENO);
    }

    // A valid closeInput is required before JS starts. After that only a
    // broken output pipe or our own deadlines can tell us to stop locally.
    let mut output = libc::pollfd {
        fd: libc::STDOUT_FILENO,
        events: libc::POLLERR | libc::POLLHUP,
        revents: 0,
    };
    loop {
        let mut status = 0;
        let waited = unsafe { libc::waitpid(pid, &mut status, libc::WNOHANG) };
        if waited < 0 || (waited == pid && status != 0) {
            return None;
        }
        if waited == pid {
            break;
        }
        if started.elapsed().as_secs() >= u64::from(WALL_SECONDS)
            || unsafe { libc::poll(&mut output, 1, 10) } != 0
        {
            unsafe {
                libc::kill(pid, libc::SIGKILL);
                libc::waitpid(pid, &mut status, 0);
            }
            return None;
        }
    }
    // Only a small bounded aggregate can fit here. Never forward interpreter
    // output before a successful child exit and independent validation.
    let mut body = Vec::new();
    reader
        .take(protocol::MAX_RESULT as u64 + 1)
        .read_to_end(&mut body)
        .ok()?;
    if started.elapsed() >= Duration::from_secs(WALL_SECONDS.into())
        || !protocol::valid_result(&body)
    {
        return None;
    }
    let mut stdout = io::stdout().lock();
    stdout.write_all(&(body.len() as u32).to_be_bytes()).ok()?;
    stdout.write_all(&body).ok()?;
    stdout.flush().ok()
}
