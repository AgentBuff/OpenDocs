//! Router-local write bursts. A stream always rechecks identity, permissions,
//! the stored revision and its contents before emitting any data.
mod handoff;
use std::collections::HashMap;
use std::sync::{Arc, Mutex, Weak};
use tokio::sync::watch;

type Key = (String, String);
type Channel = watch::Sender<Batch>;

#[derive(Default)]
struct Batch {
    pending: usize,
    committed: u64,
    published: u64,
    next: Option<handoff::Ready>,
}

#[derive(Clone, Default)]
pub(super) struct SheetUpdates(Arc<Mutex<HashMap<Key, Weak<Channel>>>>);

#[derive(Clone)]
pub(crate) struct Updates(Arc<Channel>);

impl SheetUpdates {
    pub(super) fn channel(&self, tenant: &str, id: &str) -> Updates {
        let key = (tenant.to_owned(), id.to_owned());
        let mut channels = self.0.lock().unwrap_or_else(|e| e.into_inner());
        if let Some(channel) = channels.get(&key).and_then(Weak::upgrade) {
            return Updates(channel);
        }
        channels.retain(|_, channel| channel.strong_count() != 0);
        let channel = Arc::new(watch::Sender::new(Batch::default()));
        channels.insert(key, Arc::downgrade(&channel));
        Updates(channel)
    }
}

impl Updates {
    pub(crate) fn begin(self) -> Write {
        self.0.send_if_modified(|batch| {
            batch.pending += 1;
            false
        });
        Write {
            updates: self,
            revision: 0,
        }
    }

    // A protected client reloads its entire filtered snapshot per notice.
    // If a local commit is waiting on the rest of its burst, give that burst
    // a chance to finish. Return the pre-burst cursor to avoid a lost wakeup
    // when the last request fails and the final revision is already known.
    pub(crate) fn pending_publication(&self, current: u64) -> Option<u64> {
        let batch = self.0.borrow();
        (batch.pending > 0
            && batch.committed > batch.published
            && current > batch.published
            && current <= batch.committed)
            .then_some(batch.published)
    }

    /// Check the current value as well as future changes. A commit can land
    /// while the caller is checking access or yielding the previous event.
    pub(crate) async fn newer_than(&self, revision: u64) {
        let mut receiver = self.0.subscribe();
        let _ = receiver.wait_for(|batch| batch.published > revision).await;
    }
}

pub(crate) struct Write {
    updates: Updates,
    pub(crate) revision: u64,
}

impl Drop for Write {
    fn drop(&mut self) {
        // The final request might fail or be canceled. It must still release
        // the wakeup for the successful requests in this burst.
        let mut unused = None;
        self.updates.0.send_if_modified(|batch| {
            batch.pending -= 1;
            if batch.pending == 0 {
                unused = batch.next.take();
            }
            batch.committed = batch.committed.max(self.revision);
            if batch.pending == 0 && batch.committed > batch.published {
                batch.published = batch.committed;
                return true;
            }
            false
        });
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::future::Future;
    use std::task::{Context, Waker};

    #[test]
    fn last_request_releases_highest_committed_revision_even_on_cancellation() {
        let hub = SheetUpdates::default();
        let stream = hub.channel("tenant", "file");
        let mut context = Context::from_waker(Waker::noop());
        let mut waiting = std::pin::pin!(stream.newer_than(1));
        assert!(waiting.as_mut().poll(&mut context).is_pending());
        let mut first = hub.channel("tenant", "file").begin();
        let mut second = hub.channel("tenant", "file").begin();
        let canceled = hub.channel("tenant", "file").begin();
        second.revision = 3;
        drop(second);
        first.revision = 2;
        drop(first);
        assert_eq!(stream.pending_publication(3), Some(0));
        assert_eq!(stream.pending_publication(4), None);
        assert!(waiting.as_mut().poll(&mut context).is_pending());
        drop(canceled);
        assert_eq!(stream.pending_publication(3), None);
        assert!(waiting.as_mut().poll(&mut context).is_ready());
        // The commit may precede registration of the next wait.
        assert!(std::pin::pin!(stream.newer_than(2))
            .poll(&mut context)
            .is_ready());
        let mut replay = stream.clone().begin();
        replay.revision = 2;
        drop(replay);
        assert!(std::pin::pin!(stream.newer_than(3))
            .poll(&mut context)
            .is_pending());
    }

    #[test]
    fn failures_and_unrelated_commits_are_silent_and_idle_channels_are_released() {
        let hub = SheetUpdates::default();
        let stream = hub.channel("tenant", "file");
        let mut context = Context::from_waker(Waker::noop());
        drop(stream.clone().begin());
        for other in [
            hub.channel("another", "file"),
            hub.channel("tenant", "other"),
            SheetUpdates::default().channel("tenant", "file"),
        ] {
            let mut write = other.begin();
            write.revision = 5;
        }
        assert!(std::pin::pin!(stream.newer_than(0))
            .poll(&mut context)
            .is_pending());
        let weak = Arc::downgrade(&stream.0);
        drop(stream);
        assert!(weak.upgrade().is_none());
    }
}
