declare interface IQuicklinksWebPartStrings {
   PropertyPaneDescription: string;
  GroupNameHeader: string;
  GroupNameLayout: string;
  GroupNameComponent: string;
  GroupNameAdmin: string;
  GroupNameAbout: string;
  BasicGroupName: string;
  GroupDataSource: string;
  DescriptionFieldLabel: string;
  AppLocalEnvironmentSharePoint: string;
  AppLocalEnvironmentTeams: string;
  AppLocalEnvironmentOffice: string;
  AppLocalEnvironmentOutlook: string;
  AppSharePointEnvironment: string;
  AppTeamsTabEnvironment: string;
  AppOfficeEnvironment: string;
  AppOutlookEnvironment: string;
  UnknownEnvironment: string;
  strWebPartTitle: string;
  strWebPartTitlePlaceholder: string;
  strWebPartTitleHiddenLabel: string;
  strWebPartShowAdminLabel: string;


  // PropertyPane:{
  //   GroupName: {
  //     Header: string;
  //     DataSource: string;
  //     Layout: string;
  //     Admin: string;
  //   }
  //   Label:{
  //     webpartTitle: string;

  //   }
  //   PlaceHolder:{

  //   }
  // }
}

declare module 'QuicklinksWebPartStrings' {
  const strings: IQuicklinksWebPartStrings;
  export = strings;
}
