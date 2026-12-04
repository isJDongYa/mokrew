/* Synthetic test profile. The formulas describe artificial ink, not a press. */
#include <lcms2mt.h>
#include <stdio.h>

static int press_to_lab(cmsContext context, const cmsUInt16Number in[], cmsUInt16Number out[], void *cargo) {
    cmsUInt16Number rgb[3];
    for (int channel=0; channel<3; ++channel) {
        rgb[channel]=(cmsUInt16Number)(((unsigned long)(65535-in[channel])*(65535-in[3])+32767)/65535);
    }
    cmsDoTransform(context,(cmsHTRANSFORM)cargo,rgb,out,1);
    return 1;
}

static int lab_to_press(cmsContext context, const cmsUInt16Number in[], cmsUInt16Number out[], void *cargo) {
    cmsUInt16Number rgb[3];
    cmsDoTransform(context,(cmsHTRANSFORM)cargo,in,rgb,1);
    /* Keep black independent in this generated fixture's table. */
    for (int channel=0; channel<3; ++channel) out[channel]=65535-rgb[channel];
    out[3]=0;
    return 1;
}

static cmsPipeline *pipeline(unsigned in, unsigned out, cmsSAMPLER16 sample, cmsHTRANSFORM transform) {
    cmsPipeline *plan=cmsPipelineAlloc(NULL,in,out);
    cmsStage *lattice=cmsStageAllocCLut16bit(NULL,9,in,out,NULL);
    if (!plan || !lattice || !cmsStageSampleCLut16bit(NULL,lattice,sample,transform,0)) return NULL;
    if (!cmsPipelineInsertStage(NULL,plan,cmsAT_END,cmsStageAllocToneCurves(NULL,in,NULL))
        || !cmsPipelineInsertStage(NULL,plan,cmsAT_END,lattice)
        || !cmsPipelineInsertStage(NULL,plan,cmsAT_END,cmsStageAllocToneCurves(NULL,out,NULL))) return NULL;
    return plan;
}

int main(int argc, char **argv) {
    if (argc!=2) return 2;
    cmsHPROFILE rgb=cmsCreate_sRGBProfile(NULL);
    cmsHPROFILE lab=cmsCreateLab4Profile(NULL,NULL);
    cmsHPROFILE press=cmsCreateProfilePlaceholder(NULL);
    if (!rgb || !lab || !press) return 3;
    cmsSetDeviceClass(NULL,press,cmsSigOutputClass);
    cmsSetColorSpace(NULL,press,cmsSigCmykData);
    cmsSetPCS(NULL,press,cmsSigLabData);
    cmsSetProfileVersion(NULL,press,4.3);
    cmsHTRANSFORM forward=cmsCreateTransform(NULL,rgb,TYPE_RGB_16,lab,TYPE_Lab_16,INTENT_RELATIVE_COLORIMETRIC,0);
    cmsHTRANSFORM backward=cmsCreateTransform(NULL,lab,TYPE_Lab_16,rgb,TYPE_RGB_16,INTENT_RELATIVE_COLORIMETRIC,0);
    if (!forward || !backward) return 4;
    cmsPipeline *a=pipeline(4,3,press_to_lab,forward);
    cmsPipeline *b=pipeline(3,4,lab_to_press,backward);
    if (!a || !b) return 5;
    cmsMLU *description=cmsMLUalloc(NULL,1);
    if (!description || !cmsMLUsetASCII(NULL,description,"en","US","mokrew synthetic process proof")) return 6;
    if (!cmsWriteTag(NULL,press,cmsSigProfileDescriptionTag,description)
        || !cmsWriteTag(NULL,press,cmsSigMediaWhitePointTag,cmsD50_XYZ(NULL))
        || !cmsWriteTag(NULL,press,cmsSigAToB0Tag,a) || !cmsWriteTag(NULL,press,cmsSigBToA0Tag,b)
        || !cmsWriteTag(NULL,press,cmsSigAToB1Tag,a) || !cmsWriteTag(NULL,press,cmsSigBToA1Tag,b)
        || !cmsWriteTag(NULL,press,cmsSigAToB2Tag,a) || !cmsWriteTag(NULL,press,cmsSigBToA2Tag,b)
        || !cmsSaveProfileToFile(NULL,press,argv[1])) return 7;
    cmsMLUfree(NULL,description);
    cmsPipelineFree(NULL,a);
    cmsPipelineFree(NULL,b);
    cmsDeleteTransform(NULL,forward);
    cmsDeleteTransform(NULL,backward);
    cmsCloseProfile(NULL,rgb);
    cmsCloseProfile(NULL,lab);
    cmsCloseProfile(NULL,press);
    return 0;
}
