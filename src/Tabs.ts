import tabsData from './files/taps.json';

export type TabType = 'local' | 'shared';

export type TabDefinition = {
  id: string | number;
  resourceName: string;
  displayName: string;
  type: TabType;
  path?: string;
  url?: string;
  navigation: string;
  lastModifiedDateTime?: string;
};

type TabsFile = {
  entries: TabDefinition[];
};

const configuredTabs = (tabsData as TabsFile).entries || [];

export const tabs: TabDefinition[] = configuredTabs.filter(tab =>
  tab.id !== undefined &&
  tab.id !== null &&
  Boolean(tab.resourceName) &&
  Boolean(tab.displayName) &&
  Boolean(tab.navigation) &&
  (tab.type === 'local' || tab.type === 'shared')
);

