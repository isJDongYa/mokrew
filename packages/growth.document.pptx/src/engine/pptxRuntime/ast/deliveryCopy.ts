export const deliveryChoices = ['comments', 'notes', 'hiddenSlides', 'personalProperties', 'croppedImages', 'externalLinks', 'conventionalPaths', 'fixedText'] as const;
type Choice = typeof deliveryChoices[number];
export type DeliveryPolicy = Readonly<Record<Choice, boolean> & {
  pathChanges?: readonly import('./conventionalPaths.js').PartMove[];
}>;
