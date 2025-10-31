import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IInventoryItem } from '../models/IInventoryItem';

export interface IInventoryServiceOptions {
  listTitle: string;
}

export default class InventoryService {
  private readonly context: WebPartContext;
  private readonly listTitle: string;

  constructor(context: WebPartContext, options: IInventoryServiceOptions) {
    this.context = context;
    this.listTitle = options.listTitle;
  }

  public async getItems(): Promise<IInventoryItem[]> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(this.listTitle)}')/items?$select=Id,Title,SKU,Quantity,Price,Category&$orderby=Title`;
    const res: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) {
      const errorText = await res.text().catch(() => '');
      throw new Error(`Failed to get items from list "${this.listTitle}": ${res.status} ${res.statusText}. URL: ${url}. ${errorText ? 'Details: ' + errorText : 'Make sure the list exists and has the correct columns (Title, SKU, Quantity, Price, Category).'}`);
    }
    const json = await res.json();
    return (json.value || []) as IInventoryItem[];
  }

  public async getItem(itemId: number): Promise<{ item: IInventoryItem; eTag: string; }> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(this.listTitle)}')/items(${itemId})?$select=Id,Title,SKU,Quantity,Price,Category`;
    const res: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) throw new Error(`Failed to get item ${itemId}: ${res.status} ${res.statusText}`);
    const eTag = res.headers.get('ETag') || '*';
    const item = await res.json() as IInventoryItem;
    return { item, eTag };
  }

  public async setQuantity(itemId: number, quantity: number, eTag?: string): Promise<void> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(this.listTitle)}')/items(${itemId})`;

    const body = JSON.stringify({ Quantity: quantity });
    const options: ISPHttpClientOptions = {
      headers: {
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': eTag || '*',
        'X-HTTP-Method': 'MERGE'
      },
      body
    };

    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, options);
    // SharePoint returns 204 No Content on successful MERGE/UPDATE operations
    if (res.status !== 200 && res.status !== 204) {
      const errorText = await res.text().catch(() => '');
      throw new Error(`Failed to update quantity: ${res.status} ${res.statusText}${errorText ? '. ' + errorText : ''}`);
    }
  }

  public async updateQuantity(itemId: number, delta: number): Promise<number> {
    const { item, eTag } = await this.getItem(itemId);
    const newQty = Math.max(0, (item.Quantity || 0) + delta);
    await this.setQuantity(itemId, newQty, eTag);
    return newQty;
  }

  public async createItem(title: string, sku: string, quantity: number, price?: number, category?: string, eTag?: string): Promise<IInventoryItem> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(this.listTitle)}')/items`;

    const body = JSON.stringify({
      Title: title,
      SKU: sku,
      Quantity: quantity,
      Price: price,
      Category: category
    });

    const options: ISPHttpClientOptions = {
      headers: {
        'Content-type': 'application/json;odata=nometadata',
        'Accept': 'application/json;odata=nometadata'
      },
      body
    };

    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, options);
    if (!res.ok) {
      const errorText = await res.text().catch(() => '');
      throw new Error(`Failed to create item: ${res.status} ${res.statusText}${errorText ? '. ' + errorText : ''}`);
    }
    const item = await res.json() as IInventoryItem;
    return item;
  }

  public async updateItem(itemId: number, updates: Partial<Pick<IInventoryItem, 'Title' | 'SKU' | 'Quantity' | 'Price' | 'Category'>>, eTag?: string): Promise<void> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(this.listTitle)}')/items(${itemId})`;

    const body = JSON.stringify(updates);
    const options: ISPHttpClientOptions = {
      headers: {
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': eTag || '*',
        'X-HTTP-Method': 'MERGE'
      },
      body
    };

    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, options);
    // SharePoint returns 204 No Content on successful MERGE/UPDATE operations
    if (res.status !== 200 && res.status !== 204) {
      const errorText = await res.text().catch(() => '');
      throw new Error(`Failed to update item: ${res.status} ${res.statusText}${errorText ? '. ' + errorText : ''}`);
    }
  }

  public async deleteItem(itemId: number, eTag?: string): Promise<void> {
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(this.listTitle)}')/items(${itemId})`;

    const options: ISPHttpClientOptions = {
      headers: {
        'IF-MATCH': eTag || '*',
        'X-HTTP-Method': 'DELETE'
      }
    };

    const res = await this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, options);
    // SharePoint returns 200 or 204 on successful DELETE operations
    if (res.status !== 200 && res.status !== 204) {
      const errorText = await res.text().catch(() => '');
      throw new Error(`Failed to delete item: ${res.status} ${res.statusText}${errorText ? '. ' + errorText : ''}`);
    }
  }
}
