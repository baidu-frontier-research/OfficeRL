import os

# A bare `ray.init()` -- and the auto-init behind a first `.remote()` -- attaches to whatever
# cluster is already running on this node, which is usually a training job. Named actors are
# cluster-wide, so a test calling `tq.init()` then `tq.close()` finds that job's
# TransferQueueController and kills it. "local" always starts a private cluster instead. Set
# unconditionally: an inherited RAY_ADDRESS points at the same shared cluster.
os.environ["RAY_ADDRESS"] = "local"
