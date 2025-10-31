export interface IInventoryItem {
  Id: number;
  Title: string; // Item Name
  SKU?: string;
  Quantity: number;
  Price?: number;
  Category?: string;
}

export interface IInventoryItemOData {
  value: Array<IInventoryItem>;
}
