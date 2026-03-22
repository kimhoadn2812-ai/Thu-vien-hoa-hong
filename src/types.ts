export interface Rose {
  id: string;
  name: string;
  type: 'Climbing' | 'Semi-climbing' | 'Shrub' | 'Others';
  origin: string;
  height: string;
  flowerSize: string;
  bloomDuration: string;
  characteristics: string;
  images: string[];
  description: string;
  fragrance?: string;
  careTechnique?: string;
}

export interface CareStep {
  title: string;
  description: string;
  icon: string;
}
