import React from 'react';
import { AlignmentRibbon as BaseAlignmentRibbon, AlignmentRibbonProps } from '../AlignmentRibbon';

export const AlignmentRibbon: React.FC<AlignmentRibbonProps> = React.memo((props) => {
  return <BaseAlignmentRibbon {...props} />;
});

export type { AlignmentRibbonProps };
