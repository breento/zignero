export interface UserProfile {
  displayName: string; jobTitle?: string; department?: string; companyName?: string; email?: string;
  businessPhones?: string[]; mobilePhone?: string; officeLocation?: string; streetAddress?: string;
  postalCode?: string; city?: string; photoDataUrl?: string;
}
export interface OrganizationConfig {
  organizationName: string; website: string; defaultAddress: string; logo: string; accentColor: string;
  contactStyle: 'icons' | 'bullets' | 'none';
  defaultGreeting: string; template: 'compact'; avatarWidth: number; avatarHeight: number;
  logoWidth: number; logoHeight: number;
}
