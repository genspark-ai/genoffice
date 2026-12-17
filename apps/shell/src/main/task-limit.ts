/**
 * Linux counts threads against a cgroup's `pids.max` (systemd `TasksMax`).
 * At the limit `pthread_create` fails with EAGAIN and a renderer dies or
 * cannot launch while plenty of memory is free (genoffice#3215). The dead
 * process cannot say so; the cgroup's own counters can.
 */
export interface TaskLimitHit {
  limit: number
  current: number
  /** forks and clones the kernel refused in the cgroup so far */
  refused: number
  cgroup: string
  /** false when this repeats a hit already reported moments ago */
  fresh: boolean
}

export interface TaskLimitDeps {
  platform: string
  /** throws when the file is missing or unreadable */
  readFile: (path: string) => string
  /** living child processes: a launcher may confine them apart from the main process */
  childPids: () => number[]
  now?: () => number
}

const NEAR_LIMIT = 2
/** how often the counters are read while nothing is wrong, which bounds how old
 *  a refusal blamed for a lost process can be */
export const TASK_LIMIT_SAMPLE_MS = 30_000
/** one refusal takes several processes down within moments of each other */
const SAME_OCCURRENCE_MS = 30_000

function readNumber(deps: TaskLimitDeps, path: string): number | null {
  try {
    const text = deps.readFile(path).trim()
    const value = Number(text)
    return text !== '' && Number.isFinite(value) ? value : null
  } catch {
    return null
  }
}

/** the directory holding the pids counters of a process, from its /proc/<pid>/cgroup */
export function pidsCgroupDir(procCgroup: string): string | null {
  let unified: string | null = null
  for (const line of procCgroup.split('\n')) {
    const [id, controllers, ...rest] = line.split(':')
    const path = rest.join(':').trim()
    if (!path.startsWith('/') || path.split('/').includes('..')) continue
    const tail = path === '/' ? '' : path
    if (controllers?.split(',').includes('pids')) return `/sys/fs/cgroup/pids${tail}`
    if (id === '0' && controllers === '') unified = `/sys/fs/cgroup${tail}`
  }
  return unified
}

function refusedCount(deps: TaskLimitDeps, file: string): number | null {
  try {
    const match = /^max\s+(\d+)/m.exec(deps.readFile(file))
    return match ? Number(match[1]) : null
  } catch {
    return null
  }
}

/** a cgroup and its ancestors up to the mount root, which inside a container
 *  is the container's own cgroup */
function chainOf(leaf: string): string[] {
  const chain: string[] = []
  for (
    let dir = leaf;
    dir.length >= '/sys/fs/cgroup'.length;
    dir = dir.slice(0, dir.lastIndexOf('/'))
  )
    chain.push(dir)
  return chain
}

/** the limit closest to being reached among a cgroup and its ancestors */
function tightestLimit(
  deps: TaskLimitDeps,
  leaf: string,
): { limit: number; current: number; cgroup: string } | null {
  let tightest: { limit: number; current: number; cgroup: string } | null = null
  for (const dir of chainOf(leaf)) {
    const limit = readNumber(deps, `${dir}/pids.max`)
    const current = readNumber(deps, `${dir}/pids.current`)
    if (
      limit !== null &&
      current !== null &&
      (!tightest || limit - current < tightest.limit - tightest.current)
    )
      tightest = { limit, current, cgroup: dir }
  }
  return tightest
}

/**
 * `check()`, asked when a process is lost, answers whether a task limit is
 * refusing new threads: a refusal counter of a cgroup the app runs in grew
 * since the last reading, or a limit on it is as good as reached. `sample()`
 * is the regular reading in between: it keeps the counters current and
 * remembers a refusal for the loss that follows it. Always null off Linux.
 */
export function createTaskLimitProbe(deps: TaskLimitDeps): {
  sample(): void
  check(): TaskLimitHit | null
} {
  type Reading = Omit<TaskLimitHit, 'fresh'>
  const refusedSeen = new Map<string, number>()
  let sampled: { reading: Reading; at: number } | null = null
  let last: { hit: TaskLimitHit; at: number } | null = null
  const read = (): { refused: Reading | null; near: Reading | null } => {
    const leaves = new Set<string>()
    for (const pid of [...deps.childPids(), 'self']) {
      try {
        const dir = pidsCgroupDir(deps.readFile(`/proc/${pid}/cgroup`))
        if (dir) leaves.add(dir)
      } catch {
        /* the process is gone or its cgroup is not readable */
      }
    }
    let refusedNow: Reading | null = null
    let nearNow: Reading | null = null
    for (const leaf of leaves) {
      // The leaf's counter covers a refusal in this cgroup whichever level's
      // limit it hit (older kernels count it there). Kernels that count at the
      // limit instead expose a per-level local file; the hierarchical one of an
      // ancestor would also count refusals in unrelated sibling cgroups.
      let refused: number | null = null
      let grew = false
      for (const dir of chainOf(leaf)) {
        const file = dir === leaf ? `${dir}/pids.events` : `${dir}/pids.events.local`
        const count = refusedCount(deps, file)
        if (count === null) continue
        const before = refusedSeen.get(file)
        refusedSeen.set(file, count)
        refused = Math.max(refused ?? 0, count)
        // a counter first seen now may be left over from before the app started
        if (before !== undefined && count > before) grew = true
      }
      const tightest = tightestLimit(deps, leaf)
      if (!tightest) continue
      const reading = { ...tightest, refused: refused ?? 0 }
      if (grew) refusedNow ??= reading
      else if (tightest.limit - tightest.current <= NEAR_LIMIT) nearNow ??= reading
    }
    return { refused: refusedNow, near: nearNow }
  }
  return {
    sample() {
      if (deps.platform !== 'linux') return
      const { refused } = read()
      if (refused) sampled = { reading: refused, at: (deps.now ?? Date.now)() }
    },
    check() {
      if (deps.platform !== 'linux') return null
      const now = (deps.now ?? Date.now)()
      const { refused, near } = read()
      const earlier = sampled && now - sampled.at < SAME_OCCURRENCE_MS ? sampled.reading : null
      sampled = null
      const refusedNow = refused ?? earlier
      const recent = last && now - last.at < SAME_OCCURRENCE_MS ? last.hit : null
      const reading = refusedNow ?? near
      if (!reading) return recent && { ...recent, fresh: false }
      const hit = { ...reading, fresh: refusedNow !== null || !recent }
      last = { hit, at: now }
      return hit
    },
  }
}
