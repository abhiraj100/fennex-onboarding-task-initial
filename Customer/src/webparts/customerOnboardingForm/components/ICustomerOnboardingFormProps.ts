// export interface ICustomerOnboardingFormProps {
//   description: string;
//   isDarkTheme: boolean;
//   environmentMessage: string;
//   hasTeamsContext: boolean;
//   userDisplayName: string;
// }

import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ICustomerOnboardingFormProps {
  listName: string;
  context: WebPartContext;
}