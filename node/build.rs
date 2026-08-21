fn main() {
    napi_build::setup();
    // `napi_build::setup` gives the cdylib the undefined-symbol lookup the Node
    // host resolves at load time, but it does not give it to test binaries. The
    // binding's cost proofs are unit tests in this crate, so they need it too;
    // no `napi_*` symbol is ever called from a test.
    // Windows resolves `napi_*` through an import library instead, so
    // `cargo test -p anydoc-node` is a macOS and Linux command.
    match std::env::var("CARGO_CFG_TARGET_OS").as_deref() {
        Ok("macos") => println!("cargo:rustc-link-arg=-Wl,-undefined,dynamic_lookup"),
        Ok("linux") => println!("cargo:rustc-link-arg=-Wl,--unresolved-symbols=ignore-all"),
        _ => {}
    }
}
