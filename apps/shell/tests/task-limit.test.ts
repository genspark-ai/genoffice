import { describe, expect, it } from 'vitest'
import { TASK_LIMIT_SAMPLE_MS, createTaskLimitProbe, pidsCgroupDir } from '../src/main/task-limit'

const SCOPE = '/sys/fs/cgroup/user.slice/launcher.scope'

const probeOver = (files: Record<string, string>, platform = 'linux', pids: number[] = [41]) => {
  const clock = { now: 0 }
  const probe = createTaskLimitProbe({
    platform,
    readFile: (path) => {
      const text = files[path]
      if (text === undefined) throw new Error(`ENOENT ${path}`)
      return text
    },
    childPids: () => pids,
    now: () => clock.now,
  })
  return { probe, clock }
}

const confined = (max: string, current: number, refused: number): Record<string, string> => ({
  '/proc/41/cgroup': '0::/user.slice/launcher.scope\n',
  '/proc/self/cgroup': '0::/user.slice/launcher.scope\n',
  [`${SCOPE}/pids.max`]: `${max}\n`,
  [`${SCOPE}/pids.current`]: `${current}\n`,
  [`${SCOPE}/pids.events`]: `max ${refused}\n`,
  '/sys/fs/cgroup/user.slice/pids.max': 'max\n',
  '/sys/fs/cgroup/user.slice/pids.current': '900\n',
})

describe('where a process keeps its pids counters', () => {
  it('reads the unified hierarchy', () => {
    expect(pidsCgroupDir('0::/user.slice/app.scope\n')).toBe('/sys/fs/cgroup/user.slice/app.scope')
    expect(pidsCgroupDir('0::/\n')).toBe('/sys/fs/cgroup')
  })

  it('prefers a separately mounted pids controller', () => {
    const v1 = '12:memory:/a\n7:cpu,pids:/user.slice/b\n0::/c\n'
    expect(pidsCgroupDir(v1)).toBe('/sys/fs/cgroup/pids/user.slice/b')
  })

  it('has no answer for a path outside the visible hierarchy', () => {
    expect(pidsCgroupDir('0::/../other\n')).toBeNull()
    expect(pidsCgroupDir('')).toBeNull()
  })
})

describe('a task limit refusing new threads', () => {
  it('is never reported off Linux', () => {
    const { probe } = probeOver(confined('128', 128, 9), 'darwin')
    expect(probe.check()).toBeNull()
  })

  it('is not reported while there is room and nothing was refused since the last check', () => {
    const files = confined('128', 60, 3)
    const { probe } = probeOver(files)
    // the 3 refusals predate the first reading
    expect(probe.check()).toBeNull()
    expect(probe.check()).toBeNull()
  })

  it('is reported when the refusal counter grew, with the limit', () => {
    const files = confined('128', 60, 0)
    const { probe } = probeOver(files)
    expect(probe.check()).toBeNull()
    files[`${SCOPE}/pids.events`] = 'max 4\n'
    // the crashed renderer already gave its threads back
    files[`${SCOPE}/pids.current`] = '97\n'
    expect(probe.check()).toEqual({
      limit: 128,
      current: 97,
      refused: 4,
      cgroup: SCOPE,
      fresh: true,
    })
  })

  it('is reported when the limit is as good as reached, without a counter', () => {
    const files = confined('128', 127, 0)
    delete files[`${SCOPE}/pids.events`]
    const { probe } = probeOver(files)
    expect(probe.check()).toMatchObject({ limit: 128, current: 127, fresh: true })
  })

  it('finds a limit set on an ancestor', () => {
    const files = confined('max', 60, 0)
    files['/sys/fs/cgroup/user.slice/pids.max'] = '512\n'
    files['/sys/fs/cgroup/user.slice/pids.current'] = '400\n'
    const { probe } = probeOver(files)
    expect(probe.check()).toBeNull()
    files[`${SCOPE}/pids.events`] = 'max 1\n'
    expect(probe.check()).toMatchObject({ limit: 512, cgroup: '/sys/fs/cgroup/user.slice' })
  })

  it('sees a refusal counted at the ancestor whose limit was hit', () => {
    const files = confined('max', 60, 0)
    files['/sys/fs/cgroup/user.slice/pids.max'] = '512\n'
    files['/sys/fs/cgroup/user.slice/pids.current'] = '400\n'
    files['/sys/fs/cgroup/user.slice/pids.events.local'] = 'max 0\n'
    const { probe } = probeOver(files)
    expect(probe.check()).toBeNull()
    files['/sys/fs/cgroup/user.slice/pids.events.local'] = 'max 3\n'
    expect(probe.check()).toMatchObject({ limit: 512, refused: 3, fresh: true })
  })

  it('does not take an ancestor counting a sibling cgroup for its own refusal', () => {
    const files = confined('max', 60, 0)
    files['/sys/fs/cgroup/user.slice/pids.max'] = '512\n'
    files['/sys/fs/cgroup/user.slice/pids.current'] = '400\n'
    files['/sys/fs/cgroup/user.slice/pids.events'] = 'max 0\n'
    const { probe } = probeOver(files)
    probe.check()
    files['/sys/fs/cgroup/user.slice/pids.events'] = 'max 3\n'
    expect(probe.check()).toBeNull()
  })

  it('blames a loss for a refusal the regular reading saw just before, not for an old one', () => {
    const files = confined('128', 60, 0)
    const { probe, clock } = probeOver(files)
    probe.sample()
    files[`${SCOPE}/pids.events`] = 'max 2\n'
    clock.now = TASK_LIMIT_SAMPLE_MS
    probe.sample()
    clock.now = TASK_LIMIT_SAMPLE_MS + 10_000
    expect(probe.check()).toMatchObject({ limit: 128, refused: 2, fresh: true })

    files[`${SCOPE}/pids.events`] = 'max 5\n'
    clock.now = 10 * TASK_LIMIT_SAMPLE_MS
    probe.sample()
    clock.now = 12 * TASK_LIMIT_SAMPLE_MS
    expect(probe.check()).toBeNull()
  })

  it('does not carry a near-limit regular reading over to a later loss', () => {
    const files = confined('128', 127, 0)
    const { probe, clock } = probeOver(files)
    probe.sample()
    files[`${SCOPE}/pids.current`] = '90\n'
    clock.now = 5_000
    expect(probe.check()).toBeNull()
  })

  it('counts a refusal against a first reading taken by the regular sample', () => {
    const files = confined('128', 60, 0)
    const { probe } = probeOver(files)
    probe.sample()
    files[`${SCOPE}/pids.events`] = 'max 1\n'
    files[`${SCOPE}/pids.current`] = '90\n'
    expect(probe.check()).toMatchObject({ limit: 128, fresh: true })
  })

  it('ignores a counter that grew where no limit is set', () => {
    const files = confined('max', 60, 0)
    const { probe } = probeOver(files)
    probe.check()
    files[`${SCOPE}/pids.events`] = 'max 1\n'
    expect(probe.check()).toBeNull()
  })

  it('looks at the cgroup of the children when the main process is not confined', () => {
    const files = confined('128', 60, 0)
    files['/proc/self/cgroup'] = '0::/user.slice/session.scope\n'
    const { probe } = probeOver(files)
    probe.check()
    files[`${SCOPE}/pids.events`] = 'max 2\n'
    expect(probe.check()).toMatchObject({ limit: 128, refused: 2 })
  })

  it('falls back to its own cgroup when no child can be read', () => {
    const files = confined('128', 128, 0)
    const { probe } = probeOver(files, 'linux', [999])
    expect(probe.check()).toMatchObject({ limit: 128 })
  })

  it('keeps answering for the processes lost to the same refusal, as one occurrence', () => {
    const files = confined('128', 60, 0)
    const { probe, clock } = probeOver(files)
    probe.check()
    files[`${SCOPE}/pids.events`] = 'max 4\n'
    expect(probe.check()?.fresh).toBe(true)
    clock.now = 5_000
    expect(probe.check()).toMatchObject({ limit: 128, fresh: false })
    clock.now = 60_000
    expect(probe.check()).toBeNull()
  })

  it('counts a refusal after the first as a new occurrence', () => {
    const files = confined('128', 60, 0)
    const { probe, clock } = probeOver(files)
    probe.check()
    files[`${SCOPE}/pids.events`] = 'max 4\n'
    probe.check()
    clock.now = 5_000
    files[`${SCOPE}/pids.events`] = 'max 5\n'
    expect(probe.check()?.fresh).toBe(true)
  })

  it('reads the limit of a container, whose cgroup is the mount root', () => {
    const { probe } = probeOver({
      '/proc/self/cgroup': '0::/\n',
      '/sys/fs/cgroup/pids.max': '256\n',
      '/sys/fs/cgroup/pids.current': '255\n',
    })
    expect(probe.check()).toMatchObject({ limit: 256, cgroup: '/sys/fs/cgroup' })
  })

  it('reads a version 1 pids hierarchy', () => {
    const dir = '/sys/fs/cgroup/pids/user.slice/b'
    const { probe } = probeOver({
      '/proc/self/cgroup': '7:pids:/user.slice/b\n',
      [`${dir}/pids.max`]: '64\n',
      [`${dir}/pids.current`]: '64\n',
    })
    expect(probe.check()).toMatchObject({ limit: 64, cgroup: dir })
  })
})
