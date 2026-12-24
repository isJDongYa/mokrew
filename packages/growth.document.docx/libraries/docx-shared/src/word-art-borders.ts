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
// WordprocessingML ST_Border, ECMA-376-1 Annex F and ISO/IEC 29500-1:2026 Annex C.
const styles = new Set([
  "apples", "archedScallops", "babyPacifier", "babyRattle", "balloons3Colors", "balloonsHotAir", "basicBlackDashes",
  "basicBlackDots", "basicBlackSquares", "basicThinLines", "basicWhiteDashes", "basicWhiteDots", "basicWhiteSquares", "basicWideInline",
  "basicWideMidline", "basicWideOutline", "bats", "birds", "birdsFlight", "cabins", "cakeSlice",
  "candyCorn", "celticKnotwork", "certificateBanner", "chainLink", "champagneBottle", "checkedBarBlack", "checkedBarColor",
  "checkered", "christmasTree", "circlesLines", "circlesRectangles", "classicalWave", "clocks", "compass",
  "confetti", "confettiGrays", "confettiOutline", "confettiStreamers", "confettiWhite", "cornerTriangles", "couponCutoutDashes",
  "couponCutoutDots", "crazyMaze", "creaturesButterfly", "creaturesFish", "creaturesInsects", "creaturesLadyBug", "crossStitch",
  "cup", "decoArch", "decoArchColor", "decoBlocks", "diamondsGray", "doubleD", "doubleDiamonds",
  "earth1", "earth2", "earth3", "eclipsingSquares1", "eclipsingSquares2", "eggsBlack", "fans",
  "film", "firecrackers", "flowersBlockPrint", "flowersDaisies", "flowersModern1", "flowersModern2", "flowersPansy",
  "flowersRedRose", "flowersRoses", "flowersTeacup", "flowersTiny", "gems", "gingerbreadMan", "gradient",
  "handmade1", "handmade2", "heartBalloon", "heartGray", "hearts", "heebieJeebies", "holly",
  "houseFunky", "hypnotic", "iceCreamCones", "lightBulb", "lightning1", "lightning2", "mapPins",
  "mapleLeaf", "mapleMuffins", "marquee", "marqueeToothed", "moons", "mosaic", "musicNotes",
  "northwest", "ovals", "packages", "palmsBlack", "palmsColor", "paperClips", "papyrus",
  "partyFavor", "partyGlass", "pencils", "people", "peopleHats", "peopleWaving", "poinsettias",
  "postageStamp", "pumpkin1", "pushPinNote1", "pushPinNote2", "pyramids", "pyramidsAbove", "quadrants",
  "rings", "safari", "sawtooth", "sawtoothGray", "scaredCat", "seattle", "shadowedSquares",
  "shapes1", "shapes2", "sharksTeeth", "shorebirdTracks", "skyrocket", "snowflakeFancy", "snowflakes",
  "sombrero", "southwest", "stars", "stars3d", "starsBlack", "starsShadowed", "starsTop",
  "sun", "swirligig", "tornPaper", "tornPaperBlack", "trees", "triangle1", "triangle2",
  "triangleCircle1", "triangleCircle2", "triangleParty", "triangles", "twistedLines1", "twistedLines2", "vine",
  "waveline", "weavingAngles", "weavingBraid", "weavingRibbon", "weavingStrips", "whiteFlowers", "woodwork",
  "xIllusions", "zanyTriangles", "zigZag", "zigZagStitch",
]);

export function isWordArtBorder(style: string): boolean {
  return styles.has(style);
}
