import { OOXML_NAMESPACE as ns, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { internalDocxTarget } from '../opc/internalTarget.js';

type Link = {type: string; target: string; targetMode?: string};
type Context = {
  pkg: {hasPart(path:string):boolean; partTypes?:ReadonlyMap<string,string>};
  partDiagnostics?: {code:string; part:string; id:string; role:string}[];
};

// o:relid is the older spelling of the local image relationship. Never
// resolve an unrelated Office-valued attribute as a relationship, or use
// the document's .rels for a reference authored in a header/footer.
export function wordVmlImage(element: Parameters<typeof getOoxmlAttribute>[0], links: ReadonlyMap<string, Link>,
  context: Context, part: string, role: string) {
  if (!element) return;
  const id = getOoxmlAttribute(element, ns.relationshipAttributes, 'id')
    ?? getOoxmlAttribute(element, ns.strictRelationshipAttributes, 'id')
    ?? getOoxmlAttribute(element, ns.officeVml, 'relid');
  if (id === undefined) return;
  const fail = (code: string) => {
    context.partDiagnostics?.push({code, part, id, role});
    return undefined;
  };
  const link = links.get(id);
  if (!link) return fail('vml-image-missing-relationship');
  if (link.type !== ns.relationshipAttributes + '/image' && link.type !== ns.strictRelationshipAttributes + '/image')
    return fail('vml-image-relationship-type');
  const path = internalDocxTarget(link);
  if (!path) return fail('vml-image-external');
  if (!context.pkg.hasPart(path)) return fail('vml-image-missing-part');
  if (context.pkg.partTypes && !context.pkg.partTypes.get(path)?.startsWith('image/'))
    return fail('vml-image-content-type');
  return {id, path};
}
