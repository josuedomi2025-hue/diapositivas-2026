export interface Slide {
  id: string;
  title: string;
  subtitle?: string;
  content: string;
  physiologicalBasis: string;
  molecularMechanisms?: string;
  clinicalApplication: string;
  evidenceTable: {
    study: string;
    level: string;
    recommendation: string;
    limitations: string;
  }[];
  doiList: {
    citation: string;
    doi: string;
    url: string;
  }[];
  teacherNotes: string;
  imagePrompt: string;
  imageUrl?: string;
}

export interface Presentation {
  title: string;
  slides: Slide[];
}
