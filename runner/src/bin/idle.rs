// Boot process only. The controller runs /runner/supervisor through exec.
fn main() {
    loop {
        std::thread::park();
    }
}
