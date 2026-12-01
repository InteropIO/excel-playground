/* eslint-disable @typescript-eslint/no-explicit-any */
/*
// initializing new db
dataSource = {
    name: "UserTable",
    columns: [
        { name: "ID", type: "Integer", pk: true, autoIncrement: true, nullable: false },
        { name: "Name", type: "Text", pk: false, autoIncrement: false, nullable: false },
        { name: "Email", type: "Text", pk: false, autoIncrement: false, nullable: true },
    ],
    primaryKey: ["ID"],
    data: [
        [null, "John Doe", "johndoe@example.com"],
        [null, "Jane Smith", "janesmith@example.com"],
        [null, "Sam Wilson", "samwilson@example.com"],
    ]
};
await ioConnectDBService.init(dataSource);
xlService.createLinkedTable({workbook: "Book3", worksheet: "Sheet1", range: "C16", forceCreate: true}, dataSource, undefined).then(console.info);

// loading
ioConnectDBService.init({name: "UserTable",
    file: "interop.io/io.Connect Desktop/UserData/DEMO-INTEROP.IO/io.db"}).then(console.info);

// inserting
dataSource.data = [[null, "Mol Gad", "molgad@example.com"]]
ioConnectDBService.insertData(dataSource).then(console.info);

// query
await ioConnectDBService.executeQuery(dataSource, "select * from UserTable");

// create context menu for any sheet, which works for A1:B5
xlService.createContextMenu("send", ["io","actions"], {range: "A1:B5"}, console.info);

// create dynamic ribbon menu - add in a dropdown that can be executed from the ribbon
xlService.createDynamicRibbonMenu("Another", {range: "A1:B10"}, console.info);
*/

import { IOConnectDesktop } from "@interopio/desktop";
import { IOConnectBrowser } from "@interopio/browser";

export type IOConnectAPI = IOConnectBrowser.API | IOConnectDesktop.API;

export type TableColumnOperation = "Add" | "Delete" | "Rename" | "Update";

export interface TableColumnOperationDescriptor {
    oldName: string;
    name: string;
    position: number | null;
    op: TableColumnOperation;
}

export enum XLRibbonObjectType {
    Box = "Box",
    Button = "Button",
    DynamicMenu = "DynamicMenu",
    Separator = "Separator",
    Group = "Group",
    ButtonGroup = "ButtonGroup",
    Tab = "Tab"
}

export interface XLRibbonObject {
    label?: string;
    image?: string;
    imageMso?: string;
    size?: string;
    tag?: string;
    callback?: SubscriptionInfo;
    type: XLRibbonObjectType;
    controls?: XLRibbonObject[];
    id?: string;
    screenTip?: string;
    superTip?: string;
    horizontal?: boolean;
}

export interface XLServiceResult {
    success?: boolean;
    message?: string;

    // Common properties
    workbook?: string;
    worksheet?: string;
    address?: string;
    subscriptionId?: string;

    // Table-related properties
    tableName?: string;
    columns?: TableColumnInfo[];
    rowsCount?: number;

    // CTP-related properties
    ctpHostId?: string;
    ctpStore?: any;

    // Menu-related properties
    menuId?: string;
    range?: RangeInfo;
    caption?: string;
    subscriptionInfo?: SubscriptionInfo;

    // File operations
    fileName?: string;

    // Window properties
    activeWindow?: string;

    // Ribbon properties
    customTabs?: XLRibbonObject[];
    customRibbonDataLocation?: string;

    // Data properties
    data?: any;
    menu?: any;

    // OLE object properties
    oleObjects?: any[];

    // Shape properties
    shapeObjects?: any[];
}

export interface TableColumnInfo {
    name?: string;
    address?: string;
}


export enum LifetimeType {
    None = "None",
    IOConnectInstance = "GlueInstance",
    Forever = "Forever",
    ExcelSession = "ExcelSession"
}

export type CTPDockPosition =
    "msoCTPDockPositionLeft" | "msoCTPDockPositionTop" | "msoCTPDockPositionRight"
    | "msoCTPDockPositionBottom" | "msoCTPDockPositionFloating";

export type CTPDockPositionRestrict =
    "msoCTPDockPositionRestrictNone" | "msoCTPDockPositionRestrictNoChange"
    | "msoCTPDockPositionRestrictNoHorizontal" | "msoCTPDockPositionRestrictNoVertical";

export interface CTPDescriptor {
    id: string;
    title?: string;
    visible?: boolean;
    /** Recreate the task pane if it already exists (default true) */
    recreate?: boolean;
    dockPosition?: CTPDockPosition;
    dockPositionRestrict?: CTPDockPositionRestrict;
    systemMenu?: boolean;
    ui: UIDescriptor;
}

export interface BarDescriptor {
    position: number;
    value: number;
    valueBase?: number;
    size?: number;
    error?: number;
    errorSize?: number;
    isVisible?: boolean;
    label?: string;
    labelOnTop?: boolean;
    centerLabel?: boolean;
    labelOffset?: number;
    orientation?: "Vertical" | "Horizontal";
}

export interface OHLCDescriptor {
    open: number;
    high: number;
    low: number;
    close: number;
    /** ISO date-time of the candle */
    dateTime: string;
    timeSpan?: string;
}

export interface PlotDescriptor {
    id?: string;
    title?: string;
    ohlc?: OHLCDescriptor[];
    bars?: BarDescriptor[];
}

export interface UIDescriptor {
    type: UIType;
    id?: string;
    text?: string;
    callback?: Partial<CallbackInfo>;
    children?: UIDescriptor[];
    horizontalAlignment?: UIHorizontalAlignment;
    verticalAlignment?: UIVerticalAlignment;
    margin?: Thickness | number;
    backColor?: string;
    foreColor?: string;
    isReadOnly?: boolean;
    toolTip?: string;
    minHeight?: number;
    minWidth?: number;
    maxHeight?: number;
    maxWidth?: number;
    // Plot (ScottPlot candlesticks and/or bars)
    plot?: PlotDescriptor;
    // WebView / Image / Link (the desktop add-in WebView reads its address from `text`)
    url?: string;
    // Image
    alt?: string;
    width?: number;
    height?: number;
    // Dropdown
    options?: Array<{ value: string; label?: string; selected?: boolean }>;
    // Checkbox
    checked?: boolean;
    label?: string;
    // ProgressBar
    value?: number;
    indeterminate?: boolean;
    // Table
    headers?: string[];
    rows?: string[][];
    // Html (raw)
    html?: string;
    // Panel layout
    direction?: "vertical" | "horizontal";
    gap?: number;
}

export type Thickness = { left?: number; top?: number; right?: number; bottom?: number };

export type UIType = "Panel" | "Label" | "TextBox" | "Button" | "ScrollBox" | "Border" | "Plot"
    | "WebView" | "Image" | "Link" | "Dropdown" | "Checkbox" | "ProgressBar" | "Table" | "Html";

export type UIHorizontalAlignment = "Left" | "Center" | "Right" | "Stretch";
export type UIVerticalAlignment = "Top" | "Center" | "Bottom" | "Stretch";

export interface CallbackInfo {
    selectionLimit?: number;
    callbackEndpoint: string;
    callbackInstance?: string;
    callbackApp?: string;
    callbackId?: string;
    targetType?: "All" | "Any" | "Script" | "ScriptStream";
}

export interface SubscriptionInfo extends CallbackInfo {
    lifetime?: LifetimeType;
}

export type DataOrientation = "Horizontal" | "Vertical";

export interface RangeInfo {
    workbook?: string;
    worksheet?: string;
    range?: string;

    numberFormat?: string;
    expandRange?: boolean;
    resizeOrientation?: DataOrientation;

    /** Ensure the workbook and worksheet exist. If they don't, they will be created. */
    forceCreate?: boolean;
}

export enum ColumnType {
    Integer = "Integer",
    Text = "Text",
    Boolean = "Boolean",
    DateTime = "DateTime",
    Float = "Float",
    Decimal = "Decimal",
}

export interface DataSource {
    file: string;
    name: string;
    table?: string;
    description?: string;
    columns: Column[];
    primaryKey?: string[];
    data?: Array<object[]>;
    transient?: boolean;
}

export interface Column {
    pk: boolean;
    autoIncrement: boolean;
    name: string;
    type: ColumnType;
    nullable?: boolean;
    defaultValue?: any;
}

export interface SearchProviderDescriptor {
    name: string;
    types?: string[];
    prefix?: string;
    idField?: number;
    displayField?: number;
    descriptionField?: number;
}

export interface UdfParameterDescriptor {
    name: string;
    description?: string;
}

export interface ButtonDefinition {
    id: number;
    text: string;
}

export interface ModalBoxDescriptor {
    clsName?: string;
    contentClsName?: string;
    wndName?: string;
    title?: string;
    text?: string;
    btnText?: string;
    btnId?: number;
    btnDefinitions?: ButtonDefinition[];
    dismissDelayMs?: number;
    clickMsg?: number;
}

export interface ModalInfo {
    descriptors?: ModalBoxDescriptor[];
    activateMain?: boolean;
    timeout?: number;
    throttle?: number;
}

export enum XLSaveConflictResolution {
    UserResolution = "xlUserResolution",
    LocalSessionChanges = "xlLocalSessionChanges",
    OtherSessionChanges = "xlOtherSessionChanges"
}

export type XLCellType =
    "xlCellTypeAllFormatConditions" | "xlCellTypeAllValidation" | "xlCellTypeBlanks" | "xlCellTypeComments"
    | "xlCellTypeConstants" | "xlCellTypeFormulas" | "xlCellTypeLastCell" | "xlCellTypeSameFormatConditions"
    | "xlCellTypeSameValidation" | "xlCellTypeVisible";

export type XLAutoFilterOperator =
    "xlAnd" | "xlOr" | "xlTop10Items" | "xlBottom10Items" | "xlTop10Percent" | "xlBottom10Percent"
    | "xlFilterValues" | "xlFilterCellColor" | "xlFilterFontColor" | "xlFilterIcon" | "xlFilterDynamic";

export type XLCallback = (origin: any, ...props: any[]) => void;
export type MenuArgs = { returned: { menu?: any; menuId?: string } };
export type ArgsType = { returned: any };
export type TableArgs = { returned: { subscriptionId?: string } };

export class IOConnectDBService {
    private io: IOConnectAPI;
    private methodNs: string;

    constructor(ioInstance: IOConnectAPI, methodNs: string = "T42.DB.") {
        this.io = ioInstance;
        this.methodNs = methodNs;
    }

    init(dataSource: DataSource): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}Init`, { dataSource })
            .then((args: any) => args.returned);
    }

    createTable(dataSource: DataSource): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}CreateTable`, { dataSource })
            .then((args: any) => args.returned);
    }

    insertData(dataSource: DataSource): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}InsertData`, { dataSource })
            .then((args: any) => args.returned);
    }

    updateRow(dataSource: DataSource, rowData: object[], pkValue: any): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}UpdateRow`, { dataSource, rowData, pkValue })
            .then((args: any) => args.returned);
    }

    updateColumns(dataSource: DataSource, updates: Record<string, any>, pkValue: any): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}UpdateColumns`, { dataSource, updates, pkValue })
            .then((args: any) => args.returned);
    }

    executeQuery(dataSource: DataSource, query: string): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}ExecuteQuery`, { dataSource, query })
            .then((args: any) => args.returned);
    }

    dispose(dataSource: DataSource): Promise<object> {
        return this.io.interop.invoke(`${this.methodNs}Dispose`, { dataSource })
            .then((args: any) => args.returned);
    }
}

export class IOConnectXLService {
    private io: IOConnectAPI;
    private methodNs: string;
    private callbackMap: Map<string, XLCallback>;

    private readonly xlServiceCallback = "xlServiceCxtMenuCallback";

    constructor(ioInstance: IOConnectAPI, methodNs: string = "IO.XL.") {
        this.io = ioInstance;
        this.methodNs = methodNs;
        this.callbackMap = new Map();

        this.io.interop.register(this.xlServiceCallback, (args: any) => {
            const { subscriptionId } = args;
            const callback = this.callbackMap.get(subscriptionId);
            if (callback) {
                callback(args);
            } else {
                // TODO: Choose a proper warning mechanism.
                console.warn("Missing callback.")
            }
        });
    }

    createWorkbook(workbookFile: string, worksheet: string, saveConflictResolution: XLSaveConflictResolution = XLSaveConflictResolution.UserResolution): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateWorkbook`, { workbookFile, worksheet, saveConflictResolution })
            .then((args: ArgsType) => args.returned);
    }

    subscribeDeltasRaw(range: RangeInfo, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}SubscribeDeltas`, { range, subscriptionInfo })
            .then((args: ArgsType) => args.returned);
    }

    subscribeDeltas(rangeInfo: RangeInfo, callback: XLCallback): Promise<XLServiceResult> {
        return this.subscribeDeltasRaw(rangeInfo, {
            callbackEndpoint: this.xlServiceCallback
        }).then((returned: any) => {
            const subscriptionId = returned.subscriptionId;
            if (subscriptionId) {
                this.callbackMap.set(subscriptionId, callback);
            } else {
                // TODO: Choose a proper warning mechanism.
                console.warn("No subscription ID.")
            }

            return returned;
        });
    }

    subscribeRaw(range: RangeInfo, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Subscribe`, { range, subscriptionInfo })
            .then((args: ArgsType) => args.returned);
    }

    subscribe(rangeInfo: RangeInfo, callback: XLCallback): Promise<XLServiceResult> {
        return this.subscribeRaw(rangeInfo, {
            callbackEndpoint: this.xlServiceCallback
        }).then((returned: any) => {
            const subscriptionId = returned.subscriptionId;
            if (subscriptionId) {
                this.callbackMap.set(subscriptionId, callback);
            } else {
                // TODO: Choose a proper warning mechanism.
                console.warn("No subscription ID.")
            }

            return returned;
        });
    }

    destroySubscription(subscriptionId: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DestroySubscription`, { subscriptionId })
            .then((args: ArgsType) => args.returned);
    }

    read(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Read`, { range })
            .then((args: ArgsType) => args.returned);
    }

    readSpecial(range: RangeInfo, cellType: XLCellType): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ReadSpecial`, { range, cellType })
            .then((args: ArgsType) => args.returned);
    }

    filter(range: RangeInfo, column: number, criteria: string, op?: XLAutoFilterOperator, selectColumn?: number): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Filter`, { range, column, criteria, op, selectColumn })
            .then((args: ArgsType) => args.returned);
    }

    clearFilters(range: RangeInfo, disableAutoFilter: boolean = false): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ClearFilters`, { range, disableAutoFilter })
            .then((args: ArgsType) => args.returned);
    }

    write(range: RangeInfo, value: object): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Write`, { range, value })
            .then((args: ArgsType) => args.returned);
    }

    createTable(range: RangeInfo, tableName: string, tableStyle: string, columns: string[], value: object[][],
        callback: XLCallback): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateTable`, {
            range, tableName, tableStyle, columns, value, subscriptionInfo: {
                callbackEndpoint: this.xlServiceCallback
            }
        })
            .then((args: TableArgs) => {
                const subscriptionId = args.returned.subscriptionId;
                if (subscriptionId) {
                    this.callbackMap.set(subscriptionId, callback);
                }
                return args.returned;
            });
    }

    createLinkedTable(range: RangeInfo, dataSource: DataSource, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateLinkedTable`, { range, dataSource, subscriptionInfo })
            .then((args: any) => args.returned);
    }

    refreshTable(range: RangeInfo, tableName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}RefreshTable`, { range, tableName })
            .then((args: ArgsType) => args.returned);
    }

    writeTableRows(range: RangeInfo, tableName: string, rowPosition: number | null, value: object[][]): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}WriteTableRows`, { range, tableName, rowPosition, value })
            .then((args: ArgsType) => args.returned);
    }

    readTableRows(range: RangeInfo, tableName: string, fromRow: number, rowsToRead?: number): Promise<XLServiceResult> {

        //TODO: Default fromRow to 1
        //TODO for stas check rowsToRead against the table size
        return this.io.interop.invoke(`${this.methodNs}ReadTableRows`, { range, tableName, fromRow, rowsToRead })
            .then((args: ArgsType) => args.returned);
    }

    updateTableColumns(range: RangeInfo, tableName: string, columnOps: TableColumnOperationDescriptor[]): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}UpdateTableColumns`, { range, tableName, columnOps })
            .then((args: ArgsType) => args.returned);
    }

    describeTableColumns(range: RangeInfo, tableName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DescribeTableColumns`, { range, tableName })
            .then((args: ArgsType) => args.returned);
    }

    readRef(reference: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ReadXlRef`, { reference })
            .then((args: ArgsType) => args.returned);
    }

    writeRef(reference: string, value: object): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}WriteXlRef`, { reference, value })
            .then((args: ArgsType) => args.returned);
    }

    saveAs(range: RangeInfo, fileName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}SaveAs`, { range, fileName })
            .then((args: ArgsType) => args.returned);
    }

    openWorkbook(fileName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}OpenWorkbook`, { fileName })
            .then((args: ArgsType) => args.returned);
    }

    createContextMenuRaw(caption: string, menuPath: string[], toolTip: string | undefined, range: RangeInfo, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateContextMenu`, { caption, menuPath, toolTip, range, subscriptionInfo })
            .then((args: ArgsType) => args.returned);
    }

    destroyContextMenuRaw(menuId: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DestroyContextMenu`, { menuId })
            .then((args: ArgsType) => args.returned);
    }

    writeComment(range: RangeInfo, comment: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}WriteComment`, { range, comment })
            .then((args: ArgsType) => args.returned);
    }

    clearComments(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ClearComments`, { range })
            .then((args: ArgsType) => args.returned);
    }

    clearContents(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ClearContents`, { range })
            .then((args: ArgsType) => args.returned);
    }

    applyStyles(range: RangeInfo, backgroundColor: string, foregroundColor: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ApplyStyles`, { range, backgroundColor, foregroundColor })
            .then((args: ArgsType) => args.returned);
    }

    setRangeFormat(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}SetRangeFormat`, { range })
            .then((args: ArgsType) => args.returned);
    }

    createDynamicRibbonMenuRaw(caption: string, toolTip: string | undefined, range: RangeInfo, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateDynamicRibbonMenu`, { caption, toolTip, range, subscriptionInfo })
            .then((args: ArgsType) => args.returned);
    }

    createOrUpdateCTPRaw(
        range: RangeInfo,
        ctpDescriptor: CTPDescriptor,
        subscriptionInfo: SubscriptionInfo
    ): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateOrUpdateCTP`, {
            range,
            ctpDescriptor,
            subscriptionInfo
        }).then((args: ArgsType) => args.returned);
    }

    createOrUpdateCTP(
        range: RangeInfo,
        ctpDescriptor: CTPDescriptor,
        callback: XLCallback
    ): Promise<XLServiceResult> {
        const subscriptionInfo: SubscriptionInfo = {
            callbackEndpoint: this.xlServiceCallback,
            callbackId: ctpDescriptor.id
        };

        const overrideCallbackEndpoint = (ui: UIDescriptor) => {
            if (ui.type === "Button" && !ui.callback?.callbackEndpoint) {
                ui.callback = {
                    ...ui.callback,
                    callbackEndpoint: this.xlServiceCallback
                };
            }
            ui.children?.forEach(overrideCallbackEndpoint);
        };

        overrideCallbackEndpoint(ctpDescriptor.ui);

        return this.createOrUpdateCTPRaw(range, ctpDescriptor, subscriptionInfo)
            .then(result => {
                const id = ctpDescriptor.id;
                if (id) {
                    this.callbackMap.set(id, callback);
                }
                return result;
            });
    }

    createDynamicRibbonMenu(
        caption: string,
        range: RangeInfo,
        callback: XLCallback,
        toolTip?: string,
    ): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateDynamicRibbonMenu`, {
            caption, toolTip, range, subscriptionInfo: {
                callbackEndpoint: this.xlServiceCallback
            }
        })
            .then((args: MenuArgs) => {
                const menuId = args.returned.menuId;
                if (menuId) {
                    this.callbackMap.set(menuId, callback);
                }
                return args.returned;
            });
    }

    destroyRibbonMenuRaw(menuId: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DestroyRibbonMenu`, { menuId })
            .then((args: ArgsType) => args.returned);
    }

    destroyRibbonMenu(menuId: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DestroyRibbonMenu`, { menuId })
            .then((args: MenuArgs) => {
                // Remove the callback from the map when menu is destroyed
                this.callbackMap.delete(menuId);
                return args.returned;
            });
    }

    createContextMenu(
        caption: string,
        menuPath: string[],
        range: RangeInfo,
        callback: XLCallback,
        toolTip?: string,
    ): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateContextMenu`, {
            caption, menuPath, toolTip, range, subscriptionInfo: {
                callbackEndpoint: this.xlServiceCallback
            }
        })
            .then((args: MenuArgs) => {
                const menuId = args.returned.menuId;
                if (menuId) {
                    this.callbackMap.set(menuId, callback);
                }
                return args.returned;
            });
    }

    destroyContextMenu(menuId: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DestroyContextMenu`, { menuId })
            .then((args: MenuArgs) => {
                // Remove the callback from the map when menu is destroyed
                this.callbackMap.delete(menuId);
                return args.returned;
            });
    }

    activate(range?: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop
            .invoke(`${this.methodNs}Activate`, { range })
            .then((args: ArgsType) => args.returned);
    }

    registerCallbackShortcut(range: RangeInfo, shortcut: string, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}RegisterCallbackShortcut`, { range, shortcut, subscriptionInfo })
            .then((args: ArgsType) => args.returned);
    }

    unregisterCallbackShortcut(shortcut: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}UnregisterCallbackShortcut`, { shortcut })
            .then((args: ArgsType) => args.returned);
    }

    destroyCTP(ctpDescriptor: CTPDescriptor): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DestroyCTP`, { ctpDescriptor })
            .then((args: ArgsType) => args.returned);
    }

    getCTPStore(): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}GetCTPStore`, {})
            .then((args: ArgsType) => args.returned);
    }

    merge(range: RangeInfo, across: boolean = false): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Merge`, { range, across })
            .then((args: ArgsType) => args.returned);
    }

    unmerge(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Unmerge`, { range })
            .then((args: ArgsType) => args.returned);
    }

    getCustomUI(): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}GetCustomUI`, {})
            .then((args: ArgsType) => args.returned);
    }

    linkToCSV(range: RangeInfo, csv: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}LinkToCSV`, { range, csv })
            .then((args: ArgsType) => args.returned);
    }

    registerSearchProvider(range: RangeInfo, descriptor: SearchProviderDescriptor): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}RegisterSearchProvider`, { range, descriptor })
            .then((args: ArgsType) => args.returned);
    }

    unregisterSearchProvider(descriptor: SearchProviderDescriptor): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}UnregisterSearchProvider`, { descriptor })
            .then((args: ArgsType) => args.returned);
    }

    storeRibbonSettings(app?: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}StoreRibbonSettings`, { app })
            .then((args: ArgsType) => args.returned);
    }

    storeServiceConfiguration(app?: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}StoreServiceConfiguration`, { app })
            .then((args: ArgsType) => args.returned);
    }

    createPivotTable(sourceRange: RangeInfo, destinationRange: RangeInfo, pivotName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreatePivotTable`, { sourceRange, destinationRange, pivotName })
            .then((args: ArgsType) => args.returned);
    }

    runMacro(macro: string, params?: any[]): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}RunMacro`, { macro, params })
            .then((args: ArgsType) => args.returned);
    }

    listMacros(workbook?: string, includeGlue: boolean = false): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ListMacros`, { workbook, includeGlue })
            .then((args: ArgsType) => args.returned);
    }

    listWorkbooks(): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ListWorkbooks`, {})
            .then((args: ArgsType) => args.returned);
    }

    listWorksheets(workbook?: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ListWorksheets`, { workbook })
            .then((args: ArgsType) => args.returned);
    }

    getActiveContext(selectionLimit: number = 1): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}GetActiveContext`, { selectionLimit })
            .then((args: ArgsType) => args.returned);
    }

    listTables(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}ListTables`, { range })
            .then((args: ArgsType) => args.returned);
    }

    deleteTableRows(range: RangeInfo, tableName: string, fromRow: number, count?: number): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DeleteTableRows`, { range, tableName, fromRow, count })
            .then((args: ArgsType) => args.returned);
    }

    deleteTable(range: RangeInfo, tableName: string, preserveData: boolean = false): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DeleteTable`, { range, tableName, preserveData })
            .then((args: ArgsType) => args.returned);
    }

    findReplace(range: RangeInfo, find: string, replace?: string, matchCase: boolean = false, matchEntireCell: boolean = false): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}FindReplace`, { range, find, replace, matchCase, matchEntireCell })
            .then((args: ArgsType) => args.returned);
    }

    find(range: RangeInfo, what: string, after?: string, matchCase: boolean = false, matchEntireCell: boolean = false): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}Find`, { range, what, after, matchCase, matchEntireCell })
            .then((args: ArgsType) => args.returned);
    }

    renameWorksheet(range: RangeInfo, newName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}RenameWorksheet`, { range, newName })
            .then((args: ArgsType) => args.returned);
    }

    createWorksheet(workbook?: string, worksheetName?: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}CreateWorksheet`, { workbook, worksheetName })
            .then((args: ArgsType) => args.returned);
    }

    deleteWorksheet(worksheetName: string): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}DeleteWorksheet`, { worksheetName })
            .then((args: ArgsType) => args.returned);
    }

    getUsedRange(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}GetUsedRange`, { range })
            .then((args: ArgsType) => args.returned);
    }

    sortRange(range: RangeInfo, sortColumn: number, descending: boolean = false, hasHeader: boolean = true): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}SortRange`, { range, sortColumn, descending, hasHeader })
            .then((args: ArgsType) => args.returned);
    }

    registerUDF(udfName: string, script: string, deps: string[], imports: string[], helpers: string, parameters: UdfParameterDescriptor[]): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}RegisterUDF`, { udfName, script, deps, imports, helpers, parameters })
            .then((args: ArgsType) => args.returned);
    }

    getOleObjectsInfo(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}GetOleObjectsInfo`, { range })
            .then((args: ArgsType) => args.returned);
    }

    updateOleObject(range: RangeInfo, oleObjectName: string, target: string, value: any, modalInfo?: ModalInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}UpdateOleObject`, { range, oleObjectName, target, value, modalInfo })
            .then((args: ArgsType) => args.returned);
    }

    getShapesInfo(range: RangeInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}GetShapesInfo`, { range })
            .then((args: ArgsType) => args.returned);
    }

    subscribeModalInterceptorsRaw(modalInfo: ModalInfo, subscriptionInfo: SubscriptionInfo): Promise<XLServiceResult> {
        return this.io.interop.invoke(`${this.methodNs}SubscribeModalInterceptors`, { modalInfo, subscriptionInfo })
            .then((args: ArgsType) => args.returned);
    }

    subscribeModalInterceptors(modalInfo: ModalInfo, callback: XLCallback): Promise<XLServiceResult> {
        return this.subscribeModalInterceptorsRaw(modalInfo, {
            callbackEndpoint: this.xlServiceCallback
        }).then((returned: any) => {
            const subscriptionId = returned.subscriptionId;
            if (subscriptionId) {
                this.callbackMap.set(subscriptionId, callback);
            } else {
                console.warn("No subscription ID.")
            }

            return returned;
        });
    }
}