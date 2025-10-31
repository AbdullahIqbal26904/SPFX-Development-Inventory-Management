import InventoryService from '../services/InventoryService';

export interface IInventoryManagerProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  service: InventoryService;
  lowStockThreshold?: number; // default 10
  autoRefreshSeconds?: number; // default 30
}
