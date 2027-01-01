//! Per-future breakdown of an opt-in put_verified. Independent writes can
//! interleave on the same worker. Never associate measurements by log order.
use serde_json::{Map, Value};
use std::cell::RefCell;
use std::future::Future;
use std::time::Instant;

tokio::task_local! {
    static SAMPLE: RefCell<(Instant, Map<String, Value>)>;
}

pub(super) fn mark(stage: &'static str) {
    let _ = SAMPLE.try_with(|sample| {
        let mut sample = sample.borrow_mut();
        let now = Instant::now();
        let micros = now.duration_since(sample.0).as_micros() as u64;
        sample.1.insert(stage.into(), micros.into());
        sample.0 = now;
    });
}

pub(crate) async fn measure<F: Future>(put: F) -> (F::Output, Map<String, Value>) {
    SAMPLE
        .scope(RefCell::new((Instant::now(), Map::new())), async {
            let result = put.await;
            mark("checksum");
            let stages = SAMPLE.with(|s| std::mem::take(&mut s.borrow_mut().1));
            (result, stages)
        })
        .await
}

fn take_sample() -> Option<(Instant, Map<String, Value>)> {
    SAMPLE
        .try_with(|s| {
            let mut sample = s.borrow_mut();
            (sample.0, std::mem::take(&mut sample.1))
        })
        .ok()
}

// A blocking worker has no task-local context from its caller. Move the
// recorded stages with this one operation and resume the same clock on return.
// With diagnostics disabled, skip both the clock and the map.
pub(super) async fn blocking<T: Send + 'static>(
    queue: &'static str,
    resume: &'static str,
    operation: impl FnOnce() -> std::io::Result<T> + Send + 'static,
) -> std::io::Result<T> {
    let sample = take_sample();
    let (result, measured) = tokio::task::spawn_blocking(move || {
        if let Some(sample) = sample {
            SAMPLE.sync_scope(RefCell::new(sample), || {
                mark(queue);
                let result = operation();
                (result, take_sample())
            })
        } else {
            (operation(), None)
        }
    })
    .await
    .map_err(std::io::Error::other)?;
    if let Some(measured) = measured {
        SAMPLE.with(|s| s.replace(measured));
        mark(resume);
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    #[tokio::test(flavor = "current_thread")]
    async fn blocked_disk_operation_allows_other_requests_to_run() {
        let caller = std::thread::current().id();
        let (entered, wait) = tokio::sync::oneshot::channel();
        let (release, resume) = std::sync::mpsc::channel();
        let slow = measure(async {
            mark("before");
            blocking("queued", "resumed", move || {
                entered.send(std::thread::current().id()).unwrap();
                resume
                    .recv_timeout(std::time::Duration::from_secs(5))
                    .unwrap();
                mark("onWorker");
                Ok(())
            })
            .await
        });
        let other = measure(async {
            assert_ne!(wait.await.unwrap(), caller);
            mark("other");
            release.send(()).unwrap();
        });
        let ((result, timings), (_, independent)) = tokio::join!(slow, other);
        result.unwrap();
        for stage in ["before", "queued", "onWorker", "resumed", "checksum"] {
            assert!(timings[stage].is_u64());
        }
        assert!(!timings.contains_key("other"));
        assert_eq!(independent.len(), 2);
        assert!(independent["other"].is_u64());
    }
}
