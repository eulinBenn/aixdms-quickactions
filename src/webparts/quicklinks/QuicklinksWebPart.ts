import React from 'react';
import ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  IPropertyPaneField,
  IPropertyPaneGroup,
  PropertyPaneChoiceGroup,
  PropertyPaneDropdown,
  PropertyPaneLink,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart, WebPartContext } from '@microsoft/sp-webpart-base';

import Quicklinks from './components/Quicklinks';
import { IQuicklinksProps } from './components/IQuicklinksProps';
import { IQuickLinkCollectionItem } from '../../shared/models/IObject';
import SharePointServiceProvider from '../../shared/services/ServiceProvider';
import { PropertyPaneDescription, GroupDataSource, GroupNameAdmin, GroupNameHeader, GroupNameLayout, strWebPartShowAdminLabel, strWebPartTitleHiddenLabel, strWebPartTitle, strWebPartTitlePlaceholder } from 'QuicklinksWebPartStrings';
import { IServiceProvider } from '../../shared/services/IServiceProvider';
import { IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { IPropertyFieldGroupOrPerson, PropertyFieldPeoplePicker, PrincipalType as PropertyFieldPrincipalType } from "@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker";
import { IReadonlyTheme, ThemeProvider } from '@microsoft/sp-component-base';
import { FilePicker, IFilePickerResult } from '@pnp/spfx-controls-react/lib/FilePicker';
import { getSP } from '../../shared/services/PnpConfig';
import { PeoplePicker } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { PrincipalType as PeoplePickerPrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';
import HeadingDropdownPropertyPane from '../../shared/propertyPane/HeadingDropdownPropertyPane';
export interface IQuicklinksWebPartProps {
  description: string;
  listID: string;
  isLicenseValidValue: boolean;
  showWebpartTitle: boolean;
  title: string;
  showAdmin: boolean;
  selectedLayout: string;
  alignment: string;
  showTheWaveview: boolean;
  headingLevel: string;
  itemsDisplay: number;
  enableBorder: boolean;
  webPartAdmin: IPropertyFieldGroupOrPerson[];
  selectedThemeIndex: number;
  selectedThemeIndextxt: number;
  context: WebPartContext;
  enableBoxshadow: boolean;
  selectedColors?: {
    themePrimary: string;
    backgroundColor: string;
  };
  selectedColorstxt?: {
    themePrimary: string;
  };
  dataSource: string;
  collectionData: IQuickLinkCollectionItem[];
}

export default class QuicklinksWebPart extends BaseClientSideWebPart<IQuicklinksWebPartProps> {

  private _serviceProvider: IServiceProvider;
  private _secondaryColorOptions: IDropdownOption[] = [];
  private _themeProvider: ThemeProvider | undefined;
  private _themeVariant: IReadonlyTheme | undefined;
  private _secondaryColorOptionsWebpartTitle: IDropdownOption[] = [];

  private _listName: string = "";
  public render(): void {
    const element: React.ReactElement<IQuicklinksProps> = React.createElement(
      Quicklinks,
      {
        attributes: {
          webPartHeader: {
            title: this.properties.title || "Quick Links",
            showWebpartTitle: this.properties.showWebpartTitle,
            showAdmin: this.properties.showAdmin,
            webPartAdmin: this.properties.webPartAdmin,
            headingLevel: this.properties.headingLevel
          },
          layout: {
            selectedLayout: this.properties.selectedLayout,
            alignment: this.properties.alignment,
            enableBorder: this.properties.enableBorder,
            enableBoxshadow: this.properties.enableBoxshadow,
            itemsDisplay: this.properties.itemsDisplay
          },
          appearance: {
            selectedColors: {
              themePrimary: this.properties.selectedColors?.themePrimary,
              backgroundColor: this.properties.selectedColors?.backgroundColor
            },
            selectedColorstxt: {
              themePrimary: this.properties.selectedColorstxt?.themePrimary
            }
          },
          config: {
            dataSource: this.properties.dataSource,
            listID: this.properties.listID,
            listName: this._listName,
            collectionData: this.properties.collectionData
          },

        },
        context: this.context,
        displayMode: this.displayMode,
        provider: this._serviceProvider
      }
    );

    ReactDom.render(element, this.domElement);
  }

   private _loadThemeColors(): void {
    this._themeProvider = this.context.serviceScope.consume(
      ThemeProvider.serviceKey
    );
    this._themeVariant = this._themeProvider?.tryGetTheme();

    if (this._themeVariant) {
      const themeJson = JSON.parse(JSON.stringify(this._themeVariant));
      const secondaryColors = themeJson.secondaryColors?.light || [];

      // Prepare options for the secondary color dropdown

      this._secondaryColorOptions = secondaryColors.map(
        (
          item: { themePrimary: string; backgroundColor: string },
          index: number
        ) => ({
          key: index,
          text: `🎨 Theme ${index + 1} → T: ${item.themePrimary}, BG: ${
            item.backgroundColor
          } ✨`,
        })
      );

      const selectedIndex = this.properties.selectedThemeIndex;
      const selectedColor = secondaryColors[selectedIndex] || null;
      this.properties.selectedColors = selectedColor;

      // Prepare options for the web part title dropdown

      this._secondaryColorOptionsWebpartTitle = secondaryColors
        .map((item: { themePrimary: string }, index: number) => ({
          key: index,
          text: `🎨 Theme ${index + 1} → T: ${item.themePrimary} ✨`,
          themePrimary: item.themePrimary, // Keep the themePrimary color for comparison
        }))
        .filter(
          (
            value: { themePrimary: string },
            index: number,
            self: { themePrimary: string }[]
          ) =>
            // Filter out duplicates by checking if the current themePrimary exists earlier in the array
            index ===
            self.findIndex(
              (t: { themePrimary: string }) =>
                t.themePrimary === value.themePrimary
            )
        );

      const selectedIndextxt = this.properties.selectedThemeIndextxt;
      const selectedColortxt = secondaryColors[selectedIndextxt] || null;
      this.properties.selectedColorstxt = selectedColortxt;
    }
  }

  protected onInit(): Promise<void> {
    this._serviceProvider = new SharePointServiceProvider(this.context);
    this._loadThemeColors();
    return super.onInit()
  }

  private _getColorPreviewField(): IPropertyPaneField<{}> {
    return {
      type: 1, // Custom field
      targetProperty: "colorPreview",
      properties: {
        key: "colorPreview",
        onRender: (elem: HTMLElement) => {
          const bgColor =
            this.properties.selectedColors?.backgroundColor ||
            "[theme: themePrimary]";
          const themePrimary =
            this.properties.selectedColors?.themePrimary || "[theme: white]";

          elem.innerHTML = `
            <div style="margin-top: 10px;">
              <label style="font-weight:bold">Preview:</label>
              <div style="position: relative; width: 100px; height: 55px; margin-top: 10px;">
                <div style="width: 35px; height: 35px; border: 2px solid; border-radius: 10px; position: absolute; top: 0; left: 0; background-color: ${bgColor};"></div>
                <div style="width: 35px; height: 35px; background-color: ${themePrimary}; border-radius: 10px; border: 2px solid; position: absolute; bottom: 0px; right: 40px;"></div>
              </div>
            </div>`;
        },
      },
    };
  }
  private _getColorPreviewFieldforTitle(): IPropertyPaneField<{}> {
    return {
      type: 1, // Custom field
      targetProperty: "colorPreviewTxt",
      properties: {
        key: "colorPreviewTxt",
        onRender: (elem: HTMLElement) => {
          const Titletxt =
            this.properties.selectedColorstxt?.themePrimary ||
            "[theme: themePrimary]";
          elem.innerHTML = `
            <div style="margin-top: 10px;">
              <label style="font-weight:bold">Preview:</label>
              <div style="position: relative; width: 100px; height: 55px; margin-top: 10px;">
                <div style="width: 35px; height: 35px; border: 2px solid; border-radius: 10px; position: absolute; top: 0; left: 0; background-color: ${Titletxt};"></div>
              </div>
            </div>`;
        },
      },
    };
  }

  public _renderThemetitlePicker(): IPropertyPaneField<{}>[] {
    if (this._secondaryColorOptionsWebpartTitle.length > 0) {
      return [
        PropertyPaneDropdown("selectedThemeIndextxt", {
          label: "WebPart Title Theme Color",
          options: this._secondaryColorOptionsWebpartTitle,
          selectedKey: this.properties.selectedThemeIndextxt || 2,
        }),

        this._getColorPreviewFieldforTitle(),
      ];
    } else {
      return [];
    }
  }

  public _renderThemePicker(): IPropertyPaneField<{}>[] {
    if (this._secondaryColorOptions.length > 0) {
      return [
        PropertyPaneDropdown("selectedThemeIndex", {
          label: "Button Hover Theme",
          options: this._secondaryColorOptions,
          selectedKey: this.properties.selectedThemeIndex,
        }),
        this._getColorPreviewField(),
      ];
    } else {
      return [];
    }
  }

  private async getListName(): Promise<void> {
    // Fix: add explicit return type
    if (this.properties.listID) {
      await this._serviceProvider
        .getListName(this.properties.listID)
        .then((listName: string) => {
          this._listName = listName;
          this.context.propertyPane.refresh();
        });
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

    protected onPropertyPaneFieldChanged(
    propertyPath: string,
    oldValue: string | number,
    newValue: string | number
  ): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);

    if (propertyPath === "selectedThemeIndex" && newValue !== oldValue) {
      if (this._themeVariant) {
        const themeJson = JSON.parse(JSON.stringify(this._themeVariant));
        const secondaryColors = themeJson.secondaryColors?.light || [];
        this.properties.selectedColors = secondaryColors[newValue] || null;

        this.context.propertyPane.refresh();
      }
    }
    if (propertyPath === "selectedThemeIndextxt" && newValue !== oldValue) {
      if (this._themeVariant) {
        const themeJson = JSON.parse(JSON.stringify(this._themeVariant));
        const secondaryColorstxt = themeJson.secondaryColors?.light || [];
        this.properties.selectedColorstxt =
          secondaryColorstxt[newValue] || null;

        this.context.propertyPane.refresh();
      }
    }
    if(propertyPath === "listID"){
      this.getListName();
    }
  }

  private rendershowWebpartTitle(): IPropertyPaneField<{}>[] {
    if (this.properties.showWebpartTitle) {
      return [
        HeadingDropdownPropertyPane({
          key: "headingLevel",
          selected: this.properties.headingLevel || "normal",
          onChange: (val: string) => {
            this.properties.headingLevel = val;
            this.context.propertyPane.refresh();
            this.render(); // re-render web part with new heading level
          },
          onRender: (elem: HTMLElement) => {
            // Implement your custom rendering logic here if needed, or leave empty for default
          },
        }),
        PropertyPaneTextField("title", {
          label: strWebPartTitle,
          placeholder: strWebPartTitlePlaceholder,
        }),
        ...this._renderThemetitlePicker(),
      ];
    } else {
      return [];
    }
  }

   private renderCollectionData(): IPropertyPaneField<{}>[] {
    if (this.properties.dataSource === "collection") {
      return [
        PropertyFieldCollectionData("collectionData", {
          key: "collectionData",
          label: "Collection data",
          panelHeader: "Quick Links",
          manageBtnLabel: "Manage collection data",
          value: this.properties.collectionData,
          fields: [
            {
              id: "title",
              title: "Title",
              type: CustomCollectionFieldType.string,
              required: true,
            },
            {
              id: "url",
              title: "URL",
              type: CustomCollectionFieldType.string,
              required: true,
            },
            {
              id: "Iconfile",
              title: "Icon",
              type: CustomCollectionFieldType.custom,
              required: true,
              onCustomRender: (
                field,
                value,
                onUpdate,
                item,
                itemId,
                onError
              ) => {
                return React.createElement(FilePicker, {
                  context: this.context,
                  key: itemId,
                  buttonLabel: "Select Icon",
                  accepts: [".png", ".jpg", ".jpeg", ".svg"],
                  onSave: async (filePickerResult: IFilePickerResult[]) => {
                    try {
                      let fileUrl = "";

                      if (filePickerResult[0].fileAbsoluteUrl) {
                        // File already in SharePoint
                        fileUrl = filePickerResult[0].fileAbsoluteUrl;
                      } else if (
                        filePickerResult[0].fileName &&
                        typeof filePickerResult[0].downloadFileContent ===
                          "function"
                      ) {
                        const fileContent =
                          await filePickerResult[0].downloadFileContent();

                        // Always re-initialize SP here (instead of relying on this.sp)
                        const sp = getSP(this.context);

                        const uploadResult = await sp.web
                          .getFolderByServerRelativePath(
                            `${this.context.pageContext.web.serverRelativeUrl}/SiteAssets`
                          )
                          .files.addUsingPath(
                            filePickerResult[0].fileName,
                            fileContent,
                            { Overwrite: true }
                          );

                        fileUrl = uploadResult.ServerRelativeUrl;
                      }

                      // Update property value
                      onUpdate(field.id, fileUrl);
                    } catch (err) {
                      console.error("Error uploading file:", err);
                      onError(field.id, "Failed to upload file");
                    }
                  },
                });
              },
            },
            {
              id: "target",
              title: "Link target",
              type: CustomCollectionFieldType.dropdown,
              options: [
                { key: "_self", text: "Current tab" },
                { key: "_blank", text: "New tab" },
              ],
              required: true,
            },
            {
              id: "sortOrder",
              title: "Sort Order",
              type: CustomCollectionFieldType.number,
              required: true,
            },
            {
              id: "peopleWrapper",
              title: "Select People (Alternative)",
              type: CustomCollectionFieldType.custom,
              required: true,
              onCustomRender: (
                field,
                value,
                onUpdate,
                item,
                itemId,
                onError
              ) => {
                let defaultSelectedUsers: string[] = [];
                try {
                  defaultSelectedUsers =
                    value && typeof value === "string"
                      ? JSON.parse(value)
                      : Array.isArray(value)
                      ? value
                      : [];
                } catch {
                  defaultSelectedUsers = [];
                }

                // 👉 Ensure the value is at least initialized
                if (!value) {
                  onUpdate(field.id, JSON.stringify([]));
                }

                return React.createElement(
                  "div",
                  {
                    key: `people-wrapper-${itemId}`,
                    style: { width: "100%", marginTop: "5px" },
                  },
                  React.createElement(PeoplePicker, {
                    context: this.context as any,
                    webAbsoluteUrl: this.context.pageContext.web.absoluteUrl,
                    titleText: "",
                    personSelectionLimit: 5,
                    showtooltip: true,
                    required: true,
                    showHiddenInUI: false,
                    principalTypes: [PeoplePickerPrincipalType.User],
                    defaultSelectedUsers: defaultSelectedUsers,
                    resolveDelay: 300,
                    placeholder: "Enter names or email addresses...",
                    onChange: (items) => {
                      try {
                        const selectedEmails = (items || []).map(
                          (u) => u.secondaryText || u.id
                        );
                        onUpdate(field.id, JSON.stringify(selectedEmails));
                      } catch (error) {
                        console.error("Error updating people picker:", error);
                        onError(field.id, "Failed to update selected people");
                      }
                    },
                  })
                );
              },
            },
            {
              id: "Hide",
              title: "Hide",
              type: CustomCollectionFieldType.boolean,
            },
          ],
          disabled: false,
        }),
      ];
    } else {
      return [
        PropertyFieldListPicker("listID", {
          label: "Select List",
          selectedList: this.properties.listID,
          orderBy: PropertyFieldListPickerOrderBy.Title,
          includeHidden: false,
          multiSelect: false,
          disabled: false,
          onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
          properties: this.properties,
          context: this.context,
          // onGetErrorMessage: null,
          deferredValidationTime: 0,
          key: "listPickerFieldId",
        }),
        PropertyPaneSlider("itemsDisplay", {
          label: "No of itemsDisplay",
          min: 2,
          max: 20,
          value: this.properties.itemsDisplay,
        }),
        PropertyPaneLink("editItem", {
          text: "View List",
          href: `${this.context.pageContext.web.absoluteUrl}/Lists/${this._listName}/AllItems.aspx`,
          target: "_blank",
        }),
      ];
    }
  }

  protected getPropertyPaneWebPartGroups(): IPropertyPaneGroup[] {
    return [
      // Web part header group
      {
        groupName: GroupNameHeader,
        isCollapsed: true,
        groupFields: [
          PropertyPaneToggle("showWebpartTitle", {
            label: strWebPartTitleHiddenLabel,
            onText: "Hide",
            offText: "Show",
          }),
          ...this.rendershowWebpartTitle(),
        ],
      },
      {
        groupName: GroupDataSource,
        isCollapsed: false,
        groupFields: [
          PropertyPaneDropdown("dataSource", {
            label: "Select the Data Source",
            options: [
              { key: "list", text: "SharePoint List" },
              { key: "collection", text: "Collection Data" },
            ],
            selectedKey: "list",
          }),

          ...this.renderCollectionData(),
        ],
      },
      {
        isCollapsed: true,
        groupName: GroupNameLayout,
        groupFields: [
          PropertyPaneDropdown("alignment", {
            label: "Alignment",
            options: [
              { key: "left", text: "Left" },
              { key: "center", text: "Center" },
              { key: "right", text: "Right" },
            ],
            selectedKey: "left",
          }),

          PropertyPaneChoiceGroup("selectedLayout", {
            label: "Layouts",
            options: [
              {
                key: "circle",
                text: "Circle View",
                imageSrc: require("../../shared/assets/Circlelayout.svg"),
                imageSize: { width: 48, height: 48 },
                selectedImageSrc: require("../../shared/assets/Circlelayout.svg"),
              },
              {
                key: "rectangle",
                text: "Rectangle View",
                imageSrc: require("../../shared/assets/rectangle.svg"),
                imageSize: { width: 48, height: 48 },
                selectedImageSrc: require("../../shared/assets/rectangle.svg"),
              },
            ],
          }),
          ...this._renderThemePicker(),
          PropertyPaneToggle("enableBorder", {
            label: "Show Border",
            onText: "On",
            offText: "Off",
          }),
          PropertyPaneToggle("enableBoxshadow", {
            label: "Show Box Shadow",
            onText: "On",
            offText: "Off",
          }),
        ],
      },

      // Admin group
      {
        groupName: GroupNameAdmin,
        isCollapsed: true,
        groupFields: [
          PropertyFieldPeoplePicker("webPartAdmin", {
          label: strWebPartShowAdminLabel,
          initialData: this.properties.webPartAdmin,
          allowDuplicate: false,
          principalType: [PropertyFieldPrincipalType.Users],
          context: this.context,
          properties: this.properties,
          deferredValidationTime: 0,
          key: "adminPickerId",
          onPropertyChange: this.onPropertyPaneFieldChanged,
        }),
        ],
      }
    ];
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: PropertyPaneDescription
          },
          displayGroupsAsAccordion: true,
          groups: [...this.getPropertyPaneWebPartGroups()]
        }
      ]
    };
  }
}
