// Χωρίς παράθυρο κονσόλας στα Windows (release)
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

fn main() {
    one_lib::run()
}
