import { SPFI } from "@pnp/sp";

export type UserRole = 'Manager' | 'TeamMember';

export interface IWestportProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  userRole: UserRole;
  currentUserName: string;
  currentUserEmail: string;
  sp: SPFI;
}