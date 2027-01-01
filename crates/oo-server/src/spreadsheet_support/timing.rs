//! Opt-in local diagnostics for successful, non-replayed conditional writes.
//! Never record identifiers, formulas, coordinates, values or request headers.
//! Timings remain on the server and are not part of any API response.
use std::io::Write;
use std::time::Instant;

#[derive(Default)]
pub(crate) struct WriteTiming(Option<Box<Sample>>);

struct Sample {
    start: Instant,
    last: Instant,
    stages: serde_json::Map<String, serde_json::Value>,
}

impl WriteTiming {
    pub(super) fn start(conditional: bool) -> Self {
        if !conditional || std::env::var_os("OO_SHEET_PROFILE").as_deref() != Some("1".as_ref()) {
            return Self::default();
        }
        let start = Instant::now();
        Self(Some(Box::new(Sample {
            start,
            last: start,
            stages: Default::default(),
        })))
    }

    // Include a discarded preflight in queue time. The remaining stages
    // describe exactly the authorized head that will be committed.
    pub(super) fn restart_admission(&mut self) {
        if let Some(sample) = self.0.as_mut() {
            sample.stages.clear();
            sample.last = sample.start;
        }
    }

    pub(super) fn record_reuse(&mut self, reused: bool) {
        if let Some(sample) = self.0.as_mut() {
            sample.stages.insert("reused".into(), reused.into());
        }
    }

    pub(super) async fn measure_put<F: std::future::Future>(&mut self, put: F) -> F::Output {
        let Some(sample) = self.0.as_mut() else {
            return put.await;
        };
        let (result, stages) = crate::store::timing::measure(put).await;
        sample.stages.insert("storeUs".into(), stages.into());
        result
    }

    pub(super) fn mark(&mut self, stage: &'static str) {
        if let Some(sample) = self.0.as_mut() {
            let now = Instant::now();
            sample.stages.insert(
                stage.to_owned(),
                (now.duration_since(sample.last).as_micros() as u64).into(),
            );
            sample.last = now;
        }
    }

    pub(super) fn finish(mut self) {
        self.mark("history");
        if let Some(mut sample) = self.0 {
            sample.stages.insert(
                "total".into(),
                (sample.last.duration_since(sample.start).as_micros() as u64).into(),
            );
            let line = format!(
                "SHEET_WRITE_US {}\n",
                serde_json::Value::Object(sample.stages)
            );
            let _ = std::io::stderr().lock().write_all(line.as_bytes());
        }
    }
}
