"""Document-boundary progress and cooperative cancellation."""

from collections import Counter

STATUSES = (
    "READY",
    "CONVERTED",
    "FAILED",
    "SKIPPED",
)


class BatchProgress:
    def __init__(
        self,
        on_progress=None,
        cancel_requested=None,
    ):
        self.on_progress = on_progress
        self.cancel_requested = cancel_requested

        self.total = 0
        self.processed = 0
        self.cancelled = False

        self.counts = Counter()

    def summary(self):
        return {
            "processed": self.processed,
            "remaining": self.total - self.processed,
            "cancelled": self.cancelled,
        }

    def emit(self, phase, current=None):
        if self.on_progress is not None:
            self.on_progress(
                {
                    "phase": phase,
                    "total": self.total,
                    "current": current,
                    "counts": {key: self.counts[key] for key in STATUSES},
                    **self.summary(),
                }
            )

    def iter_files(self, files, root, entries):
        self.total = len(files)

        self.emit("discovered")

        for source in files:
            if self.cancel_requested is not None and self.cancel_requested():
                self.cancelled = True
                break

            current = source.relative_to(root).as_posix()

            self.emit("started", current)

            previous = len(entries)

            yield source

            if len(entries) != previous + 1:
                raise RuntimeError("Expected one batch result per document.")

            status = entries[-1]["status"]

            if status not in STATUSES:
                raise RuntimeError(f"Unexpected batch status: {status}")

            self.counts[status] += 1
            self.processed += 1

            self.emit("completed", current)

        self.emit("cancelled" if self.cancelled else "finished")
