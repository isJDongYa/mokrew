type Target = {
  slideId?: string;
  masterId?: string;
  masterCreationId?: number;
  slideLayoutId?: string;
  creationId?: number;
};
export type SlideBaseRecord = {
  host: string;
  sequence: readonly string[];
  kind: 'slide' | 'master' | 'layout' | 'invalid';
  issue?: 'invalid-order' | 'invalid-id' | 'invalid-content';
  target?: Target;
};
