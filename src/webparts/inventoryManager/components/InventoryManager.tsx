import * as React from 'react';
import styles from './InventoryManager.module.scss';
import type { IInventoryManagerProps } from './IInventoryManagerProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { IInventoryItem } from '../models/IInventoryItem';

interface IState {
  items: IInventoryItem[];
  loading: boolean;
  error?: string;
  adjust: Record<number, number>; // itemId -> delta
  updatingIds: number[];
  showCreateForm: boolean;
  editingItem?: IInventoryItem;
  selectedCategory: string; // "All" or specific category
  formData: {
    Title: string;
    SKU: string;
    Quantity: string;
    Price: string;
    Category: string;
  };
}

export default class InventoryManager extends React.Component<IInventoryManagerProps, IState> {
  private _timer?: number;

  constructor(props: IInventoryManagerProps) {
    super(props);
    this.state = {
      items: [],
      loading: true,
      adjust: {},
      updatingIds: [],
      showCreateForm: false,
      selectedCategory: 'All',
      formData: { Title: '', SKU: '', Quantity: '0', Price: '', Category: '' }
    };
  }

  public componentDidMount(): void {
    this.loadItems().catch(() => { /* no-op */ });
    const interval = (this.props.autoRefreshSeconds ?? 30) * 1000;
    this._timer = window.setInterval(() => { this.loadItems().catch(() => { /* no-op */ }); }, interval) as unknown as number;
  }

  public componentWillUnmount(): void {
    if (this._timer) window.clearInterval(this._timer);
  }

  private async loadItems(): Promise<void> {
    try {
      this.setState({ loading: true, error: undefined });
      const items = await this.props.service.getItems();
      this.setState({ items, loading: false });
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ loading: false, error: message });
    }
  }

  private setAdjust(itemId: number, value: number): void {
    this.setState(prev => ({ adjust: { ...prev.adjust, [itemId]: value } }));
  }

  private async applyDelta(item: IInventoryItem, delta: number): Promise<void> {
    try {
      this.setState(prev => ({ updatingIds: [...prev.updatingIds, item.Id], error: undefined }));
      const newQty = await this.props.service.updateQuantity(item.Id, delta);
      this.setState(prev => ({
        items: prev.items.map(i => i.Id === item.Id ? { ...i, Quantity: newQty } : i),
        updatingIds: prev.updatingIds.filter(id => id !== item.Id),
        adjust: { ...prev.adjust, [item.Id]: 0 }
      }));
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState(prev => ({ updatingIds: prev.updatingIds.filter(id => id !== item.Id), error: message }));
    }
  }

  private openCreateForm(): void {
    this.setState({
      showCreateForm: true,
      editingItem: undefined,
      formData: { Title: '', SKU: '', Quantity: '0', Price: '', Category: '' }
    });
  }

  private openEditForm(item: IInventoryItem): void {
    this.setState({
      showCreateForm: true,
      editingItem: item,
      formData: {
        Title: item.Title || '',
        SKU: item.SKU || '',
        Quantity: String(item.Quantity ?? 0),
        Price: item.Price !== undefined && item.Price !== null ? String(item.Price) : '',
        Category: item.Category || ''
      }
    });
  }

  private closeForm(): void {
    this.setState({ showCreateForm: false, editingItem: undefined });
  }

  private setFormField(field: keyof IState['formData'], value: string): void {
    this.setState(prev => ({ formData: { ...prev.formData, [field]: value } }));
  }

  private async handleCreateOrUpdate(): Promise<void> {
    const { formData, editingItem } = this.state;
    const title = formData.Title.trim();
    const sku = formData.SKU.trim();
    const quantity = parseInt(formData.Quantity, 10);
    const price = formData.Price.trim() ? parseFloat(formData.Price) : undefined;
    const category = formData.Category.trim();

    if (!title) {
      this.setState({ error: 'Item Name is required' });
      return;
    }
    if (isNaN(quantity) || quantity < 0) {
      this.setState({ error: 'Quantity must be a non-negative number' });
      return;
    }

    try {
      this.setState({ loading: true, error: undefined });
      if (editingItem) {
        // Update existing item
        await this.props.service.updateItem(editingItem.Id, {
          Title: title,
          SKU: sku,
          Quantity: quantity,
          Price: price,
          Category: category
        });
      } else {
        // Create new item
        await this.props.service.createItem(title, sku, quantity, price, category);
      }
      await this.loadItems();
      this.closeForm();
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ loading: false, error: message });
    }
  }

  private async handleDelete(item: IInventoryItem): Promise<void> {
    if (!confirm(`Delete "${item.Title}"?`)) return;

    try {
      this.setState(prev => ({ updatingIds: [...prev.updatingIds, item.Id], error: undefined }));
      await this.props.service.deleteItem(item.Id);
      this.setState(prev => ({
        items: prev.items.filter(i => i.Id !== item.Id),
        updatingIds: prev.updatingIds.filter(id => id !== item.Id)
      }));
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState(prev => ({ updatingIds: prev.updatingIds.filter(id => id !== item.Id), error: message }));
    }
  }

  private renderStats(): React.ReactElement {
    const totalItems = this.state.items.length;
    const totalQuantity = this.state.items.reduce((sum, item) => sum + (item.Quantity || 0), 0);
    const threshold = this.props.lowStockThreshold ?? 10;
    const lowStockItems = this.state.items.filter(item => (item.Quantity || 0) < threshold).length;
    const totalValue = this.state.items.reduce((sum, item) => {
      const price = item.Price ?? 0;
      const qty = item.Quantity ?? 0;
      return sum + (price * qty);
    }, 0);

    return (
      <div className={styles.statsBar}>
        <div className={`${styles.statCard} ${styles.info}`}>
          <div className={styles.statLabel}>Total Items</div>
          <div className={styles.statValue}>{totalItems}</div>
        </div>
        <div className={`${styles.statCard} ${styles.success}`}>
          <div className={styles.statLabel}>Total Quantity</div>
          <div className={styles.statValue}>{totalQuantity}</div>
        </div>
        <div className={`${styles.statCard} ${lowStockItems > 0 ? styles.warning : styles.success}`}>
          <div className={styles.statLabel}>Low Stock Alerts</div>
          <div className={styles.statValue}>{lowStockItems}</div>
        </div>
        <div className={`${styles.statCard} ${styles.info}`}>
          <div className={styles.statLabel}>Total Value</div>
          <div className={styles.statValue}>${totalValue.toFixed(2)}</div>
        </div>
      </div>
    );
  }

  private renderTable(): React.ReactElement {
    const threshold = this.props.lowStockThreshold ?? 10;
    const { selectedCategory, items } = this.state;
    
    // Filter items based on selected category
    const filteredItems = selectedCategory === 'All' 
      ? items 
      : items.filter(item => (item.Category || '').toLowerCase() === selectedCategory.toLowerCase());

    // Get unique categories for the filter dropdown
    const uniqueCategoriesSet: { [key: string]: boolean } = {};
    items.forEach(item => {
      const cat = item.Category || 'Uncategorized';
      uniqueCategoriesSet[cat] = true;
    });
    const categories = ['All', ...Object.keys(uniqueCategoriesSet)];

    return (
      <div className={styles.tableContainer}>
        <div className={styles.tableHeader}>
          <h3>Inventory Items</h3>
          <div style={{ display: 'flex', gap: '1rem', alignItems: 'center' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
              <label style={{ fontWeight: 600 }}>Filter by Category:</label>
              <select 
                value={selectedCategory} 
                onChange={(e) => this.setState({ selectedCategory: e.target.value })}
                style={{ padding: '6px 12px', borderRadius: '4px', border: '1px solid #ccc' }}
              >
                {categories.map(cat => (
                  <option key={cat} value={cat}>{cat}</option>
                ))}
              </select>
            </div>
            <button className={styles.primaryButton} onClick={() => this.openCreateForm()}>
              ➕ Add New Item
            </button>
          </div>
        </div>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>Item Name</th>
              <th>SKU</th>
              <th>Category</th>
              <th style={{ textAlign: 'right' }}>Quantity</th>
              <th style={{ textAlign: 'right' }}>Price</th>
              <th style={{ width: 260 }}>Adjust</th>
              <th style={{ width: 120 }}>Actions</th>
            </tr>
          </thead>
          <tbody>
            {filteredItems.map(item => {
              const low = (item.Quantity || 0) < threshold;
              const delta = this.state.adjust[item.Id] ?? 0;
              const busy = this.state.updatingIds.indexOf(item.Id) !== -1;
              return (
                <tr key={item.Id} className={low ? styles.low : ''}>
                  <td>{escape(item.Title || '')}</td>
                  <td>{escape(item.SKU || '')}</td>
                  <td>{escape(item.Category || 'Uncategorized')}</td>
                  <td style={{ textAlign: 'right' }}>{item.Quantity ?? 0}</td>
                  <td style={{ textAlign: 'right' }}>{(item.Price !== undefined && item.Price !== null) ? item.Price.toFixed(2) : '-'}</td>
                  <td>
                    <div className={styles.adjustRow}>
                      <button disabled={busy} onClick={() => this.applyDelta(item, -1)}>-1</button>
                      <button disabled={busy} onClick={() => this.applyDelta(item, +1)}>+1</button>
                      <input
                        type="number"
                        style={{ width: 80, marginLeft: 8, marginRight: 8 }}
                        value={delta}
                        onChange={e => this.setAdjust(item.Id, parseInt(e.target.value || '0', 10))}
                      />
                      <button disabled={busy || !delta} onClick={() => this.applyDelta(item, delta)}>Apply</button>
                    </div>
                  </td>
                  <td>
                    <div className={styles.adjustRow}>
                      <button className={styles.editBtn} disabled={busy} onClick={() => this.openEditForm(item)} title="Edit">✏️ Edit</button>
                      <button className={styles.deleteBtn} disabled={busy} onClick={() => this.handleDelete(item)} title="Delete">🗑️ Delete</button>
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {filteredItems.length === 0 && (
          <div style={{ textAlign: 'center', padding: '2rem', color: '#605e5c' }}>
            No items found{selectedCategory !== 'All' ? ` in category "${selectedCategory}"` : ''}.
          </div>
        )}
      </div>
    );
  }

  private renderForm(): React.ReactElement | null {
    if (!this.state.showCreateForm) return null;

    const { formData, editingItem } = this.state;
    const isEdit = !!editingItem;

    return (
      <div className={styles.modal}>
        <div className={styles.modalContent}>
          <h3>{isEdit ? '📝 Edit Item' : '➕ Create New Item'}</h3>
          <div className={styles.formGroup}>
            <label>Item Name *</label>
            <input
              type="text"
              value={formData.Title}
              onChange={e => this.setFormField('Title', e.target.value)}
              placeholder="e.g., Widget A"
            />
          </div>
          <div className={styles.formGroup}>
            <label>SKU</label>
            <input
              type="text"
              value={formData.SKU}
              onChange={e => this.setFormField('SKU', e.target.value)}
              placeholder="e.g., WDG-001"
            />
          </div>
          <div className={styles.formGroup}>
            <label>Category</label>
            <input
              type="text"
              value={formData.Category}
              onChange={e => this.setFormField('Category', e.target.value)}
              placeholder="e.g., Electronics, Furniture, Office Supplies"
            />
          </div>
          <div className={styles.formGroup}>
            <label>Quantity *</label>
            <input
              type="number"
              value={formData.Quantity}
              onChange={e => this.setFormField('Quantity', e.target.value)}
              min="0"
              placeholder="0"
            />
          </div>
          <div className={styles.formGroup}>
            <label>Price</label>
            <input
              type="number"
              value={formData.Price}
              onChange={e => this.setFormField('Price', e.target.value)}
              placeholder="0.00"
              step="0.01"
            />
          </div>
          <div className={styles.formActions}>
            <button onClick={() => this.closeForm()}>Cancel</button>
            <button className={styles.primaryButton} onClick={() => this.handleCreateOrUpdate()}>
              {isEdit ? '💾 Update Item' : '➕ Create Item'}
            </button>
          </div>
        </div>
      </div>
    );
  }

  public render(): React.ReactElement<IInventoryManagerProps> {
    const { description, isDarkTheme, environmentMessage, hasTeamsContext, userDisplayName } = this.props;
    const { loading, error } = this.state;
    return (
      <section className={`${styles.inventoryManager} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.welcome}>
          <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
          <h2>Inventory Manager</h2>
          <div>{environmentMessage}</div>
          <div>Hi, <strong>{escape(userDisplayName)}</strong>! {description && <span>{escape(description)}</span>}</div>
        </div>

        {error && <div className={styles.error}>{escape(error)}</div>}
        
        {!loading && this.renderStats()}
        
        {loading ? <div style={{ textAlign: 'center', padding: '3rem', fontSize: '16px', color: '#605e5c' }}>⏳ Loading items...</div> : this.renderTable()}
        
        <div className={styles.footerNote}>Auto-refresh every {this.props.autoRefreshSeconds ?? 30}s • Low-stock threshold: {this.props.lowStockThreshold ?? 10} units</div>

        {this.renderForm()}
      </section>
    );
  }
}
