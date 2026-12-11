import React from 'react';
import {
  WordAiDockedPanel,
  WordAiDockedPanelProps,
} from './WordAiDockedPanel';

export type WordAiAssistantModalProps = WordAiDockedPanelProps;

export const WordAiAssistantModal: React.FC<WordAiAssistantModalProps> = (props) => {
  return <WordAiDockedPanel {...props} />;
};
