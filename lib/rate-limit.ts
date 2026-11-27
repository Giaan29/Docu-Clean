import { LIMITS } from "./limits";

interface Bucket {
  count: number;
  resetAt: number;
}

/**
 * Best-effort in-memory fallback for local use and for plans without a
 * Vercel Firewall rate-limit rule. Serverless instances do not share memory,
 * so production should keep the Firewall rule as the primary limiter.
 */
const buckets = new Map<string, Bucket>();
const MAX_TRACKED_KEYS = 10_000;
let lastSweep = 0;

export interface RateLimitResult {
  allowed: boolean;
  retryAfterSeconds: number;
}

export function checkRateLimit(key: string, now = Date.now()): RateLimitResult {
  const { windowMs, maxRequests } = LIMITS.rateLimit;

  if (now - lastSweep > windowMs || buckets.size > MAX_TRACKED_KEYS) {
    for (const [bucketKey, bucket] of buckets) {
      if (bucket.resetAt <= now) buckets.delete(bucketKey);
    }
    lastSweep = now;
  }

  // Refuse to grow without bound if many distinct keys arrive at once. This
  // fails closed, which is the right choice for abuse protection.
  if (buckets.size >= MAX_TRACKED_KEYS && !buckets.has(key)) {
    return { allowed: false, retryAfterSeconds: Math.ceil(windowMs / 1000) };
  }

  const existing = buckets.get(key);
  if (!existing || existing.resetAt <= now) {
    buckets.set(key, { count: 1, resetAt: now + windowMs });
    return { allowed: true, retryAfterSeconds: 0 };
  }

  if (existing.count >= maxRequests) {
    return {
      allowed: false,
      retryAfterSeconds: Math.max(1, Math.ceil((existing.resetAt - now) / 1000)),
    };
  }

  existing.count += 1;
  return { allowed: true, retryAfterSeconds: 0 };
}

/** Used by tests. */
export function resetRateLimit(): void {
  buckets.clear();
  lastSweep = 0;
}
