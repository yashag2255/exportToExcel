import {IInputs, IOutputs} from "./generated/ManifestTypes";
import * as XLSX from 'xlsx';

export class excelexport implements ComponentFramework.StandardControl<IInputs, IOutputs> {
    private button!: HTMLButtonElement;
    private container!: HTMLDivElement;
    private printable: string = "[]";
    private filename: string = "export.xlsx";
    private defaultFill: string = "";
    private hoverFill: string = "";
    private pressedFill: string = "";

    constructor() {}

    public init(
        context: ComponentFramework.Context<IInputs>,
        _notifyOutputChanged: () => void,
        _state: ComponentFramework.Dictionary,
        container: HTMLDivElement
    ): void {
        // track resize
        context.mode.trackContainerResize(true);

        // create button
        this.button = document.createElement("button");
        this.button.style.display = "block";
        this.button.style.boxSizing = "border-box";
        this.button.style.width = "100%";
        this.button.style.height = "100%";
        this.button.style.padding = "0";
        this.button.style.margin = "0";
        this.button.style.cursor = "pointer";

        // click event
        this.button.addEventListener("click", () => this.onButtonClick());

        // add to container
        this.container = container;
        container.appendChild(this.button);

        // initial render
        this.updateView(context);
    }

    public updateView(context: ComponentFramework.Context<IInputs>): void {
        // refresh data & filename
        this.printable = context.parameters.dataToExport.raw || "[]";
        const fileParam = context.parameters.FileName.raw || "export";
        this.filename = `${fileParam}.xlsx`;

        // read styles
        this.defaultFill = context.parameters.BackgroundColor.raw || "#0078D4";
        this.hoverFill = context.parameters.HoverFill.raw || this.defaultFill;
        this.pressedFill = context.parameters.PressedFill.raw || this.defaultFill;

        // text and typography
        this.button.textContent = context.parameters.ButtonText.raw || "Export";
        if (context.parameters.TextColor.raw) {
            this.button.style.color = context.parameters.TextColor.raw;
        }
        if (context.parameters.TextSize.raw) {
            this.button.style.fontSize = context.parameters.TextSize.raw + "px";
        }
        if (context.parameters.Font.raw) {
            this.button.style.fontFamily = context.parameters.Font.raw;
            this.button.style.fontWeight = "600";
        }

        // border properties
        if (context.parameters.borderRadius?.raw) {
            this.button.style.borderRadius = context.parameters.borderRadius.raw + "px";
        }
        if (context.parameters.borderColor?.raw) {
            this.button.style.borderColor = context.parameters.borderColor.raw;
            this.button.style.borderStyle = "solid";
        }
        if (context.parameters.borderWidth?.raw) {
            this.button.style.borderWidth = context.parameters.borderWidth.raw + "px";
            this.button.style.borderStyle = "solid";
        }

        // apply default fill
        this.button.style.backgroundColor = this.defaultFill;

        // hover and pressed handlers
        this.button.onmouseover = () => {
            this.button.style.backgroundColor = this.hoverFill;
        };
        this.button.onmouseout = () => {
            this.button.style.backgroundColor = this.defaultFill;
        };
        this.button.onmousedown = () => {
            this.button.style.backgroundColor = this.pressedFill;
        };
        this.button.onmouseup = () => {
            this.button.style.backgroundColor = this.defaultFill;
        };
    }

    private onButtonClick(): void {
        try {
            const data = JSON.parse(this.printable);
            const worksheet: XLSX.WorkSheet = XLSX.utils.json_to_sheet(data);
            const workbook: XLSX.WorkBook = { Sheets: { 'data': worksheet }, SheetNames: ['data'] };
            XLSX.writeFile(workbook, this.filename);
        } catch (error) {
            console.error("Export to Excel failed:", error);
        }
    }

    public getOutputs(): IOutputs {
        return {};
    }

    public destroy(): void {
        this.button.removeEventListener("click", () => this.onButtonClick());
    }
}
