//! A token bucket, for the unauthenticated OAuth endpoints and for bearers of
//! subjects Graph has not accepted lately.
//!
//! Deliberately **global**, not per-IP. Behind a reverse proxy or an ingress
//! the peer address is always the proxy's, so a per-IP bucket
//! would have to trust `X-Forwarded-For` — a header the client controls, and
//! which is only trustworthy if every hop in the chain is enumerated and
//! verified. Getting that wrong turns the limiter into something an attacker
//! steps around by adding a header, which is worse than not having one. A
//! global bucket cannot be evaded that way; its cost is that a flood can deny
//! sign-ins to others while it runs, which is already true of the
//! bounded pending-state table it exists to protect.
//!
//! Sized so real use never touches it: sign-ins here are a handful a day, and
//! the default burst is 60.

use std::time::{Duration, Instant};

pub struct TokenBucket {
    burst: u32,
    replenish: Duration,
    state: std::sync::Mutex<State>,
}

struct State {
    tokens: u32,
    last: Instant,
}

impl TokenBucket {
    pub fn new(burst: u32, replenish: Duration) -> Self {
        let burst = burst.max(1);
        Self {
            burst,
            replenish: replenish.max(Duration::from_millis(1)),
            state: std::sync::Mutex::new(State {
                tokens: burst,
                last: Instant::now(),
            }),
        }
    }

    /// Takes one token. Returns `Err(retry_after)` when the bucket is empty.
    pub fn take(&self) -> Result<(), Duration> {
        let Ok(mut state) = self.state.lock() else {
            // A poisoned lock must not become a closed door on the only path
            // to signing in.
            return Ok(());
        };
        let now = Instant::now();
        let elapsed = now.duration_since(state.last);
        let earned =
            u32::try_from(elapsed.as_nanos() / self.replenish.as_nanos()).unwrap_or(u32::MAX);
        if earned > 0 {
            state.tokens = state.tokens.saturating_add(earned).min(self.burst);
            // Carry the remainder rather than resetting to `now`, so a stream
            // of sub-interval requests still accrues credit.
            state.last += self.replenish * earned;
        }
        if state.tokens == 0 {
            return Err(self
                .replenish
                .saturating_sub(now.duration_since(state.last)));
        }
        state.tokens -= 1;
        Ok(())
    }
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
// `from_secs(60)` reads better here than `from_mins(1)`: these are bucket
// intervals, not durations a human waits.
#[allow(unknown_lints, clippy::duration_suboptimal_units)]
mod tests {
    use super::*;

    #[test]
    fn a_full_bucket_allows_its_whole_burst_then_refuses() {
        let bucket = TokenBucket::new(3, Duration::from_secs(60));
        for attempt in 0..3 {
            assert!(bucket.take().is_ok(), "attempt {attempt} refused");
        }
        assert!(bucket.take().is_err(), "burst was not enforced");
    }

    #[test]
    fn tokens_come_back_with_time() {
        let bucket = TokenBucket::new(2, Duration::from_millis(20));
        assert!(bucket.take().is_ok());
        assert!(bucket.take().is_ok());
        assert!(bucket.take().is_err());
        std::thread::sleep(Duration::from_millis(45));
        assert!(bucket.take().is_ok(), "no token after two intervals");
    }

    #[test]
    fn refusal_reports_a_retry_delay_within_one_interval() {
        let bucket = TokenBucket::new(1, Duration::from_secs(30));
        assert!(bucket.take().is_ok());
        let wait = bucket.take().unwrap_err();
        assert!(
            wait <= Duration::from_secs(30),
            "retry-after {wait:?} exceeds the replenish interval"
        );
    }

    #[test]
    fn a_zero_burst_is_clamped_so_the_endpoint_is_never_bricked() {
        let bucket = TokenBucket::new(0, Duration::from_secs(1));
        assert!(bucket.take().is_ok());
    }
}
