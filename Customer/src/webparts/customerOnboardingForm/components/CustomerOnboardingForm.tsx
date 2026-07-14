import * as React from 'react';
import styles from './CustomerOnboardingForm.module.scss';
import type { ICustomerOnboardingFormProps } from './ICustomerOnboardingFormProps';
import { getSP } from '../pnpjsConfig';
import { SPFI } from '@pnp/sp';
import { DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, TextField, PrimaryButton, DefaultButton, IconButton, Modal, Dialog, DialogType, DialogFooter, Spinner, SpinnerSize } from '@fluentui/react';

export interface ICustomerOnboarding { Id?: number; Title: string; Address: string; NumberOfRigs: string; NumberOfJackUps: string; NumberOfMODUs: string; SiteURL: string; }
type IEditableFieldKey = Exclude<keyof ICustomerOnboarding, 'Id'>;
interface IFieldDef { key: IEditableFieldKey; label: string; required?: boolean; type?: 'number' | 'url'; }
interface ISharePointListItem { Id: number; Title?: string; Address?: string; NumberOfRigs?: number; NumberOfJackUps?: number; NumberOfMODUs?: number; SiteURL?: { Url?: string } | string; }

// These keys are SharePoint *internal* names. Keep them in sync with the list schema in README.md.
const FIELDS: IFieldDef[] = [
  { key: 'Title', label: 'Customer name', required: true }, { key: 'Address', label: 'Address' },
  { key: 'NumberOfRigs', label: 'Number of rigs', type: 'number' }, { key: 'NumberOfJackUps', label: 'Number of jack-ups', type: 'number' },
  { key: 'NumberOfMODUs', label: 'Number of MODUs', type: 'number' }, { key: 'SiteURL', label: 'Site URL', type: 'url' }
];
interface IState { items: ICustomerOnboarding[]; loading: boolean; saving: boolean; error: string; validationErrors: Partial<Record<keyof ICustomerOnboarding, string>>; formOpen: boolean; formMode: 'new' | 'edit'; editing: ICustomerOnboarding; deleteTarget: ICustomerOnboarding | undefined; }
const emptyItem = (): ICustomerOnboarding => ({ Title: '', Address: '', NumberOfRigs: '', NumberOfJackUps: '', NumberOfMODUs: '', SiteURL: '' });
const toErrorMessage = (error: unknown): string => error instanceof Error ? error.message : String(error);

export default class CustomerOnboardingForm extends React.Component<ICustomerOnboardingFormProps, IState> {
  public constructor(props: ICustomerOnboardingFormProps) { super(props); this.state = { items: [], loading: true, saving: false, error: '', validationErrors: {}, formOpen: false, formMode: 'new', editing: emptyItem(), deleteTarget: undefined }; }
  public componentDidMount(): void { getSP(this.props.context); this.loadItems().catch(() => undefined); }
  public componentDidUpdate(previousProps: ICustomerOnboardingFormProps): void { if (previousProps.listName !== this.props.listName) { this.loadItems().catch(() => undefined); } }
  private get sp(): SPFI { return getSP(); }

  private loadItems = async (): Promise<void> => {
    this.setState({ loading: true, error: '' });
    try {
      const rows = await this.sp.web.lists.getByTitle(this.props.listName).items.select('Id', 'Title', 'Address', 'NumberOfRigs', 'NumberOfJackUps', 'NumberOfMODUs', 'SiteURL').orderBy('Id', false)() as ISharePointListItem[];
      this.setState({ items: rows.map(row => ({ Id: row.Id, Title: row.Title || '', Address: row.Address || '', NumberOfRigs: row.NumberOfRigs === undefined ? '' : String(row.NumberOfRigs), NumberOfJackUps: row.NumberOfJackUps === undefined ? '' : String(row.NumberOfJackUps), NumberOfMODUs: row.NumberOfMODUs === undefined ? '' : String(row.NumberOfMODUs), SiteURL: typeof row.SiteURL === 'string' ? row.SiteURL : (row.SiteURL && row.SiteURL.Url) || '' })), loading: false });
    } catch (error) { this.setState({ loading: false, error: `Could not load the "${this.props.listName}" list. ${toErrorMessage(error)}` }); }
  }

  private openNewForm = (): void => this.setState({ formMode: 'new', editing: emptyItem(), validationErrors: {}, formOpen: true });
  private openEditForm = (item: ICustomerOnboarding): void => this.setState({ formMode: 'edit', editing: { ...item }, validationErrors: {}, formOpen: true });
  private closeForm = (): void => { if (!this.state.saving) { this.setState({ formOpen: false }); } }
  private updateField = (key: IEditableFieldKey, value: string): void => this.setState({ editing: { ...this.state.editing, [key]: value }, validationErrors: { ...this.state.validationErrors, [key]: undefined } });
  private validate = (item: ICustomerOnboarding): Partial<Record<keyof ICustomerOnboarding, string>> => {
    const errors: Partial<Record<keyof ICustomerOnboarding, string>> = {};
    if (!item.Title.trim()) { errors.Title = 'Customer name is required.'; }
    (['NumberOfRigs', 'NumberOfJackUps', 'NumberOfMODUs'] as IEditableFieldKey[]).forEach(key => { if (item[key] && (!/^\d+$/.test(item[key]) || Number(item[key]) < 0)) { errors[key] = 'Enter a whole number of zero or more.'; } });
    if (item.SiteURL) { try { const parsedUrl = new URL(item.SiteURL); if (parsedUrl.protocol !== 'https:' && parsedUrl.protocol !== 'http:') { errors.SiteURL = 'Use an http or https URL.'; } } catch (_) { errors.SiteURL = 'Enter a valid absolute URL, for example https://contoso.com.'; } }
    return errors;
  }
  private save = async (): Promise<void> => {
    const validationErrors = this.validate(this.state.editing); if (Object.keys(validationErrors).length) { this.setState({ validationErrors }); return; }
    const item = this.state.editing;
    // SharePoint needs null (rather than an omitted property) to clear an existing optional value.
    // This list's SiteURL field is represented by SharePoint REST as a primitive value.
    // Sending a { Url, Description } object causes InvalidClientQueryException (StartObject vs PrimitiveValue).
    const body = { Title: item.Title.trim(), Address: item.Address.trim(), NumberOfRigs: item.NumberOfRigs === '' ? null : Number(item.NumberOfRigs), NumberOfJackUps: item.NumberOfJackUps === '' ? null : Number(item.NumberOfJackUps), NumberOfMODUs: item.NumberOfMODUs === '' ? null : Number(item.NumberOfMODUs), SiteURL: item.SiteURL || null };
    this.setState({ saving: true, error: '' });
    try { const list = this.sp.web.lists.getByTitle(this.props.listName); if (item.Id !== undefined) { await list.items.getById(item.Id).update(body); } else { await list.items.add(body); } this.setState({ formOpen: false, saving: false }); await this.loadItems(); } catch (error) { this.setState({ saving: false, error: `Could not save this customer. ${toErrorMessage(error)}` }); }
  }
  private askDelete = (item: ICustomerOnboarding): void => this.setState({ deleteTarget: item });
  private cancelDelete = (): void => { if (!this.state.saving) { this.setState({ deleteTarget: undefined }); } }
  private confirmDelete = async (): Promise<void> => { const item = this.state.deleteTarget; if (!item || item.Id === undefined) { return; } this.setState({ saving: true, error: '' }); try { await this.sp.web.lists.getByTitle(this.props.listName).items.getById(item.Id).delete(); this.setState({ deleteTarget: undefined, saving: false }); await this.loadItems(); } catch (error) { this.setState({ saving: false, error: `Could not delete this customer. ${toErrorMessage(error)}` }); } }
  private get columns(): IColumn[] { const dataColumns: IColumn[] = FIELDS.map(field => ({ key: field.key, name: field.label, fieldName: field.key, minWidth: 125, isResizable: true })); return dataColumns.concat([{ key: 'actions', name: 'Actions', minWidth: 90, onRender: (item: ICustomerOnboarding) => <div className={styles.actionsCell}><IconButton iconProps={{ iconName: 'Edit' }} className={styles.editIconButton} title="Edit" ariaLabel="Edit" onClick={() => this.openEditForm(item)} /><IconButton iconProps={{ iconName: 'Delete' }} className={styles.deleteIconButton} title="Delete" ariaLabel="Delete" onClick={() => this.askDelete(item)} /></div> }]); }
  public render(): React.ReactElement<ICustomerOnboardingFormProps> {
    const { items, loading, saving, error, validationErrors, formOpen, formMode, editing, deleteTarget } = this.state;
    return <section className={styles.customerOnboardingForm}><div className={styles.pageHeader}><div><h1 className={styles.title}>Customer Onboarding</h1><p className={styles.subtitle}>Manage customer onboarding details stored in SharePoint.</p></div><PrimaryButton text="New customer" iconProps={{ iconName: 'Add' }} onClick={this.openNewForm} disabled={loading || saving} /></div>{error && <div className={styles.errorBanner} role="alert">{error}</div>}{loading ? <Spinner label="Loading customers..." size={SpinnerSize.medium} /> : <DetailsList items={items} columns={this.columns} layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none} />}{!loading && !items.length && <p className={styles.emptyState}>No customers have been added yet.</p>}<Modal isOpen={formOpen} onDismiss={this.closeForm} isBlocking={saving} containerClassName={styles.modalContainer}><div className={styles.modalHeader}><span className={styles.modalTitle}>{formMode === 'new' ? 'New customer' : 'Edit customer'}</span><IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel="Close" onClick={this.closeForm} disabled={saving} /></div><div className={styles.modalBody}>{FIELDS.map(field => <TextField key={field.key} label={field.label} required={field.required} type={field.type === 'number' ? 'number' : 'text'} value={editing[field.key] as string} errorMessage={validationErrors[field.key]} placeholder={field.type === 'url' ? 'https://contoso.com' : 'Enter value'} onChange={(_, value) => this.updateField(field.key, value || '')} />)}</div><div className={styles.modalFooter}><DefaultButton text="Cancel" onClick={this.closeForm} disabled={saving} /><PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={this.save} disabled={saving} /></div></Modal><Dialog hidden={!deleteTarget} onDismiss={this.cancelDelete} dialogContentProps={{ type: DialogType.normal, title: 'Delete customer?', subText: `This will permanently remove "${deleteTarget ? deleteTarget.Title : ''}" from the SharePoint list.` }}><DialogFooter><DefaultButton text="Cancel" onClick={this.cancelDelete} disabled={saving} /><PrimaryButton text={saving ? 'Deleting...' : 'Delete'} onClick={this.confirmDelete} disabled={saving} className={styles.confirmDeleteButton} /></DialogFooter></Dialog></section>;
  }
}
