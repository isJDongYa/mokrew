import test from 'node:test';
import {exercisePdfEdit,resolvePdfFixture} from '../../pdf-edit-cycle.mjs';
import {readdirSync} from 'node:fs';
import {fixtures,out,parse,sample,save,setup} from './runtime.mjs';

const corpus=readdirSync(fixtures);
export const fixture=id=>resolvePdfFixture(corpus,id);

export function commands(title,specs) {
  test(title,group=>setup(async env=>{
    for(const spec of specs) {
      await group.test(spec.id,()=>exercisePdfEdit(env,spec,{fixture,sample,out,parse,save}));
    }
  }));
}
