export interface UserProfile {
  displayName: string; jobTitle?: string; department?: string; companyName?: string; email?: string;
  businessPhones?: string[]; mobilePhone?: string; officeLocation?: string; streetAddress?: string;
  postalCode?: string; city?: string; photoDataUrl?: string; photoBytes?: Uint8Array; photoMimeType?: string;
}
export interface OrganizationConfig {
  organizationName: string; website?: string; defaultAddress: string; logo?: string; accentColor: string;
  contactStyle: 'icons' | 'bullets' | 'none';
  defaultGreeting: string; template: 'compact'; avatarWidth: number; avatarHeight: number;
  logoWidth: number; logoHeight: number;
  typography: TypographyConfig;
  insertion: InsertionConfig;
  debug: boolean;
}
export type TypographyFont = 'Aptos' | 'Arial' | 'Calibri' | 'Tahoma' | 'Verdana' | 'Georgia' | 'Times New Roman';
export interface TypographyConfig { fontFamily: TypographyFont; greetingSizePt: number; nameSizePt: number; roleSizePt: number; contactSizePt: number; textColor: string; secondaryTextColor: string }
export interface InsertionConfig { automatic: boolean; newMessages: boolean; replies: boolean; forwards: boolean }
