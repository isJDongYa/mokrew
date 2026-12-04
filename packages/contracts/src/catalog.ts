import type { Workspaces } from '@mokrew/growth.workspaces/workspaces';
import type { Templates } from '@mokrew/growth.templates/templates';
import type { Skills } from '@mokrew/growth.skills/skills';
export type Catalog = Pick<Workspaces, keyof Workspaces> & Pick<Templates, keyof Templates> & Pick<Skills, keyof Skills>;
export type { Workspaces, Templates, Skills };
