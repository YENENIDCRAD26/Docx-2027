import React from 'react';
import { DocumentTemplatesModal } from './DocumentTemplatesModal';
import { WordDocumentState } from '../../types';

interface DocumentTemplateLibraryProps {
  isOpen: boolean;
  onClose: () => void;
  onApplyTemplate: (templateState: Partial<WordDocumentState>) => void;
}

export const DocumentTemplateLibrary: React.FC<DocumentTemplateLibraryProps> = (props) => {
  return <DocumentTemplatesModal {...props} />;
};
