import * as React from "react";
import { useState, useMemo } from "react";
import { PrimaryButton } from "@fluentui/react/lib/Button";
import { TextField } from "@fluentui/react/lib/TextField";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/lists";
import "@pnp/sp/fields";
import "@pnp/sp/views";
import "@pnp/sp/items";
import styles from "./CreateList.module.scss";
import { Dialog, DialogType, DialogFooter } from "@fluentui/react/lib/Dialog";
import { getSP } from "../../services/PnpConfig";

interface ICreateCustomListProps {
  context: WebPartContext;
  onMockItemsComplete?: () => void;
}

const CreateCustomList: React.FC<ICreateCustomListProps> = (
  props: ICreateCustomListProps
) => {
  const sp: SPFI = getSP();
  const [isCreating, setIsCreating] = useState<boolean>(false);
  const [logs, setLogs] = useState<string[]>([]);
  const [listName, setListName] = useState<string>();
  const [currentUserId, setCurrentUserId] = useState<number | null>(null);
  const [popupMessage, setPopupMessage] = useState<string | null>(null);

  const addLog = (message: string): void => {
    setLogs((prev) => [...prev, message]);
  };

  // Initialize current user ID on component mount
  React.useEffect(() => {
    const initializeUser = async (): Promise<void> => {
      try {
        const currentUser = await sp.web.currentUser();
        setCurrentUserId(currentUser.Id);
      } catch (error) {
        console.error("Error getting current user:", error);
      }
    };
    initializeUser().catch((error) => {
      console.error("Failed to initialize user:", error);
    });
  }, [sp]);

  // Mock data for list items
  const mockData = useMemo(
    () => [
      {
        TargetAudienceId: currentUserId,
        TargetWindow: "Open in New Window",
        Title: "Link 1",
        Link: {
          Url: "https://www.microsoft.com",
          Description: "Microsoft Site", // shows in UI
        },
        Order0: 1,
      },
      {
        TargetAudienceId: currentUserId,
        TargetWindow: "Open in New Window",
        Title: "Link 2",
        Link: {
          Url: "https://www.bing.com",
          Description: "Bing Search",
        },
        Order0: 2,
      },
    ],
    [currentUserId]
  );

  const listSchema: any = {
    template: 100,
    name: listName,
    title: listName,
    description: `${listName} List`,
    isTitleRequired: false,
    fields: [
      {
        customColumnXml: `<Field
    Type="Thumbnail"
    Name="Icon"
    DisplayName="Icon"
    StaticName="Icon"
    Required="FALSE"
    Format="Image"
    ID="{${crypto.randomUUID()}}"
    Group="Custom Columns"
    />`,
      },
      {
        customColumnXml: `<Field
            DisplayName="TargetWindow"
            Name="TargetWindow"
            Type="Choice"
            Format="Dropdown">
            <CHOICES>
              <CHOICE>Open in New Window</CHOICE>
              <CHOICE>Open in Same Window</CHOICE>
            </CHOICES>
          </Field>`,
      },
      {
        customColumnXml: `<Field
    DisplayName="TargetAudience"
    Name="TargetAudience"
    Type="User"
    UserSelectionMode="1"
    UserSelectionScope="0"
    Mult="FALSE"
/>`,
      },
      {
        customColumnXml: `<Field
    DisplayName="Link"
    Name="Link"
    Type="URL"
    Format="Hyperlink"
    Required="FALSE"
    Group="Custom Columns"
/>
`,
      },
      {
        customColumnXml: `<Field
    DisplayName="Order0"
    Name="Order0"
    Type="Number"
    Min="0"
    Required="FALSE"
    Group="Custom Columns"
/>
`,
      },
    ],
    calculatedColumns: [],
    views: [
      {
        view: "All Items",
        fieldNames: [
          "TargetAudience",
          "TargetWindow",
          "Icon",
          "Link",
          "Order0",
        ],
      },
    ],
    newViews: [],
  };
  const createListWithItems = async (listSchema: any): Promise<string> => {
    try {
      // 1️⃣ Create the list
      const listCreationResult = await sp.web.lists.add(
        listSchema.name,
        listSchema.description || "",
        listSchema.template || 100,
        false
      );
      const listId = listCreationResult.Id;
      addLog(`✅ List '${listSchema.name}' created successfully.`);

      // 2️⃣ Add fields
      if (listSchema.fields && Array.isArray(listSchema.fields)) {
        for (const field of listSchema.fields) {
          try {
            await sp.web.lists
              .getById(listId)
              .fields.createFieldAsXml(field.customColumnXml);
            const match = field.customColumnXml.match(/DisplayName="([^"]+)"/);
            const fieldName = match ? match[1] : "Unknown Field";
            addLog(`✅ ${fieldName} Field added successfully.`);
          } catch (fieldError) {
            addLog(
              `⚠️ Field may already exist or failed: ${JSON.stringify(
                fieldError
              )}`
            );
          }
        }
      }

      // 3️⃣ Set Title field as not required
      if (!listSchema.isTitleRequired) {
        try {
          await sp.web.lists
            .getById(listId)
            .fields.getByInternalNameOrTitle("Title")
            .update({ Required: false });
          addLog(`✅ Title field set as not required.`);
        } catch (titleError) {
          addLog(`⚠️ Could not update Title field: ${titleError}`);
        }
      }

      // 4️⃣ Add fields to default view
      if (listSchema.views && listSchema.views.length > 0) {
        const defaultView = listSchema.views[0];
        if (defaultView.fieldNames && defaultView.fieldNames.length > 0) {
          for (const field of defaultView.fieldNames) {
            try {
              await sp.web.lists
                .getById(listId)
                .views.getByTitle(defaultView.view)
                .fields.add(field);
            } catch (viewFieldError) {
              addLog(
                `⚠️ Could not add field '${field}' to default view: ${viewFieldError}`
              );
            }
          }
          addLog(`✅ Fields added to default view '${defaultView.view}'`);
        }
      }

      // 5️⃣ Add mock items
      if (mockData && mockData.length > 0) {
        addLog("🔄 Adding mock items...");
        for (const item of mockData) {
          try {
            await sp.web.lists.getById(listId).items.add(item);
            addLog(`✅ Mock item added successfully.`);
          } catch (itemError) {
            addLog(`⚠️ Failed to add mock item: ${itemError}`);
          }
        }
      }

      return listId;
    } catch (err) {
      addLog(`❌ Error creating list: ${err}`);
      throw err;
    }
  };

  const handleCreateList = async (): Promise<void> => {
    if (!currentUserId) {
      setPopupMessage(
        `<strong>User information not loaded yet. Please wait and try again.</strong>`
      );
      return;
    }

    if (!listName?.trim()) {
      setPopupMessage(`<strong>Please enter a list name.</strong>`);
      return;
    }

    setIsCreating(true);
    setLogs([]);

    try {
      addLog("🔄 Checking if list already exists...");

      let existingList = null;
      try {
        existingList = await sp.web.lists.getByTitle(listName).select("Id")();
      } catch {
        existingList = null;
      }

      if (existingList) {
        setPopupMessage(
          `⚠️ <span style="color:#d13438;"><strong>List '${listName}' already exists!</strong></span> Please choose a different name.`
        );
        addLog(`❌ List '${listName}' already exists. Aborting.`);
        setIsCreating(false);
        return;
      }

      // Continue with normal list creation
      addLog("🔄 Starting list creation process...");
      await createListWithItems(listSchema);
      addLog("🎉 List setup completed!");

      setPopupMessage(
        `🎉 <strong>List and Mock Items created successfully!</strong>, If you want to add items, click <a href="${props.context.pageContext.site.absoluteUrl}/Lists/${listName}/AllItems.aspx" target="_blank" data-interception="off" rel="noopener noreferrer">here</a>`
      );
    } catch (error) {
      console.error(error);
      setPopupMessage(`<strong>❌ Error: ${error}</strong>`);
    } finally {
      setIsCreating(false);
    }
  };
  return (
    <>
      <div style={{ padding: "0px 20px 20px 20px", maxWidth: "600px" }}>
        <h3 className={styles.labelField}>List Name</h3>
        <TextField
          placeholder="Enter list name..."
          value={listName}
          onChange={(e, newValue) => setListName(newValue || "")}
          disabled={isCreating}
          styles={{ root: { marginBottom: "15px" } }}
        />
        <div style={{ marginBottom: "20px" }}>
          <PrimaryButton
            text={isCreating ? "Creating..." : "Create List & Fields"}
            onClick={handleCreateList}
            disabled={isCreating}
            className={styles.primaryButton}
          />
          {logs.length > 0 && (
            <PrimaryButton
              text="Clear Logs"
              onClick={() => setLogs([])}
              disabled={isCreating}
              className={styles.primaryButton}
            />
          )}
        </div>

        {logs.length > 0 && (
          <div
            style={{
              marginTop: "20px",
              border: "1px solid #ccc",
              borderRadius: "4px",
              padding: "10px",
              backgroundColor: "#f9f9f9",
              maxHeight: "300px",
              overflowY: "auto",
            }}>
            <h4 style={{ color: "black" }}>Process Log:</h4>
            {logs.map((log, index) => (
              <div
                key={index}
                style={{
                  fontSize: "12px",
                  marginBottom: "4px",
                  fontFamily: "monospace",
                  color: log.includes("❌")
                    ? "#d13438"
                    : log.includes("✅")
                    ? "#107c10"
                    : log.includes("⚠️")
                    ? "#ff8c00"
                    : "#323130",
                }}>
                {log}
              </div>
            ))}
          </div>
        )}
      </div>
      <Dialog
        hidden={!popupMessage}
        onDismiss={() => setPopupMessage(null)}
        dialogContentProps={{
          type: DialogType.normal,
          title: "List Creation Status",
        }}>
        <div
          style={{ fontSize: "14px", lineHeight: "1.5" }}
          dangerouslySetInnerHTML={{ __html: popupMessage || "" }}
        />
        <DialogFooter>
          <PrimaryButton onClick={() => setPopupMessage(null)} text="OK" />
        </DialogFooter>
      </Dialog>
    </>
  );
};
export default CreateCustomList;
