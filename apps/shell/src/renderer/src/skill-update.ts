import type { IntegrationsStatus } from '../../shared/integrations-api'

export const skillUpdateDue = (s: IntegrationsStatus): boolean =>
  s.agents.some((a) => a.state.older === true)
