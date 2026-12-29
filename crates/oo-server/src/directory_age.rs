//! Optional time limit on a deployment-owned directory publication.
//! A polling cycle is not proof of a successful upstream synchronization.
use std::sync::RwLock;
use std::time::{Duration, Instant, SystemTime};

use crate::error::AppError;

struct Publication {
    modified: SystemTime,
    expires: Instant,
}

impl Publication {
    fn new(
        modified: SystemTime,
        limit: Duration,
        wall: SystemTime,
        now: Instant,
    ) -> Result<Self, AppError> {
        let remaining = wall
            .duration_since(modified)
            .ok()
            .and_then(|age| limit.checked_sub(age))
            .filter(|d| !d.is_zero())
            .ok_or(AppError::DirectoryExpired)?;
        let expires = now
            .checked_add(remaining)
            .ok_or(AppError::DirectoryExpired)?;
        Ok(Self { modified, expires })
    }

    fn valid(&self, limit: Duration, wall: SystemTime, now: Instant) -> bool {
        now < self.expires
            && wall
                .duration_since(self.modified)
                .is_ok_and(|age| age < limit)
    }
}

pub struct DirectoryAge {
    limit: Duration,
    latest: RwLock<Publication>,
}

impl DirectoryAge {
    pub fn new(modified: SystemTime, limit: Duration) -> Result<Self, AppError> {
        let latest = Publication::new(modified, limit, SystemTime::now(), Instant::now())?;
        Ok(Self {
            limit,
            latest: RwLock::new(latest),
        })
    }

    pub fn require_fresh(&self) -> Result<(), AppError> {
        let entry = self.latest.read().map_err(|_| AppError::DirectoryExpired)?;
        if entry.valid(self.limit, SystemTime::now(), Instant::now()) {
            Ok(())
        } else {
            Err(AppError::DirectoryExpired)
        }
    }

    // Only the single refresh worker publishes, under the directory write lock.
    // Validate before changing grants and advance the timestamp only after commit.
    pub fn check_update(&self, modified: SystemTime) -> Result<(), AppError> {
        let latest = self.latest.read().map_err(|_| AppError::DirectoryExpired)?;
        if modified <= latest.modified {
            return Err(AppError::DirectoryExpired);
        }
        Publication::new(modified, self.limit, SystemTime::now(), Instant::now()).map(|_| ())
    }

    pub fn publish(&self, modified: SystemTime) -> Result<(), AppError> {
        let mut latest = self
            .latest
            .write()
            .map_err(|_| AppError::DirectoryExpired)?;
        let update = Publication::new(modified, self.limit, SystemTime::now(), Instant::now())?;
        if modified <= latest.modified {
            return Err(AppError::DirectoryExpired);
        }
        *latest = update;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn loading_a_file_does_not_reset_its_age() {
        let limit = Duration::from_secs(60);
        let wall = SystemTime::UNIX_EPOCH + limit;
        let now = Instant::now();
        let left = Duration::from_secs(5);
        let published = wall - limit + left;
        let state = Publication::new(published, limit, wall, now).unwrap();
        assert!(state.valid(limit, wall, now));
        assert!(!state.valid(limit, wall, now + left));
        assert!(!state.valid(limit, wall + left, now));
        assert!(!state.valid(limit, published - left, now));
        assert!(Publication::new(wall - limit, limit, wall, now).is_err());
        assert!(Publication::new(wall + left, limit, wall, now).is_err());
    }

    #[test]
    fn only_a_newer_publication_can_renew_access() {
        let current = SystemTime::now() - Duration::from_secs(5);
        let age = DirectoryAge::new(current, Duration::from_secs(60)).unwrap();
        assert!(age.check_update(current).is_err());
        assert!(age.check_update(current - Duration::from_secs(1)).is_err());
        let next = SystemTime::now();
        age.check_update(next).unwrap();
        age.publish(next).unwrap();
        assert!(age.publish(current).is_err());
        age.require_fresh().unwrap();
    }
}
