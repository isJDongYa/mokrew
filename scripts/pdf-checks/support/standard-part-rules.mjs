/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {name, ref} from './standard-session.mjs';

const part={minVersion:2,required:false,extension:{profile:'PDF/VT',baseVersion:'1.6'}};
export const partRules={
    DParts:{...part,owner:ref(4),path:['DParts'],requiredWhen:{not:{key:'Start'}},members:'section-arrays',
        alternatives:[{type:'array',minItems:1}]},
    Start:{...part,owner:ref(6),path:['Start'],requiredWhen:{not:{key:'DParts'}},
        alternatives:[{type:'dictionary',indirect:'required',child:{key:'Type',equals:'Page'}}]},
    NodeNameList:{...part,owner:ref(3),path:['NodeNameList'],requiredInPrintRun:true,members:'names',
        alternatives:[{type:'array'}]},
    ISO_:{owner:ref(1),path:['Extensions','ISO_'],minVersion:1.7,required:false,members:'extensions',
        alternatives:[{type:'array',minVersion:2,indirect:'forbidden'},{type:'dictionary',indirect:'forbidden'}]},
    Trapped:{owner:ref(27),path:['Trapped'],required:false,minVersion:1.3,preserveFrom:2,
        defaultValue:name('Unknown'),alternatives:[{type:'name',values:['True','False','Unknown']}]},
};
