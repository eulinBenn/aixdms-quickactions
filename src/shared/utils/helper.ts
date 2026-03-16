import { IPropertyFieldGroupOrPerson } from "@pnp/spfx-property-controls";
import { ICustomCSSProperties } from "../models/IObject";

export const isValidJson = (jsonString: string): boolean => {
  try {
    JSON.parse(jsonString);
  } catch {
    return false;
  }
  return true;
};

export const truncateText = (text: string, maxLength: number): string => {
  return text.length > maxLength ? text.substring(0, maxLength) + "..." : text;
};

export const requiredPath = (fullPath: string): string => {
  return new URL(fullPath).origin;
};

export function extractSPErrorMessage(error: {
  message: string;
  toString: () => string;
}): string {
  try {
    const message: string = error?.message || error?.toString() || "";
    const jsonStartIndex = message.indexOf('{"odata.error"');
    if (jsonStartIndex !== -1) {
      const jsonString = message.substring(jsonStartIndex);
      const parsed = JSON.parse(jsonString);
      return (
        parsed?.["odata.error"]?.message?.value || "Unknown SharePoint error"
      );
    }
    return message;
  } catch {
    return "Unknown error";
  }
}

export const isUserAvailable = (
  emailId: string,
  users: IPropertyFieldGroupOrPerson[]
): boolean => {
  return users.some((user) => user.email === emailId);
};

export function removeExtension(fileName: string): string {
  return fileName.split(".").slice(0, -1).join(".");
}

export function formatDate(dateString: string): string {
  const date = new Date(dateString);
  const options: Intl.DateTimeFormatOptions = {
    year: "numeric",
    month: "short",
    day: "numeric",
  };
  const formattedDate = new Intl.DateTimeFormat("en-US", options).format(date);
  return `Edited ${formattedDate}`;
}

const FILE_TYPE_ICONS: Record<string, string> = {
  pdf: "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/48_1.5x/pdf.svg",
  docx: "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/48_1.5x/docx.svg",
  xlsx: "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/40_1.5x/xlsx.svg",
  pptx: "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/48_1.5x/pptx.svg",
  png: "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/20/photo.svg",
  onetoc:
    "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/20/onetoc.svg",
  mp4: "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/20/video.svg",
  onetoc2:
    "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/20/onetoc.svg",
  default:
    "https://res-1.cdn.office.net/files/fabric-cdn-prod_20240610.001/assets/item-types/20/genericfile.svg",
};

export const getFileIcon = (fileType: string): string => {
  return FILE_TYPE_ICONS[fileType] || FILE_TYPE_ICONS.default;
};

export const getFolderName = (
  fileRef: string,
  getSubFolderName: boolean
): string => {
  const urlWithoutProtocol = fileRef.replace(/^https?:\/\/[^/]+/, "");
  const parts = urlWithoutProtocol.split("/");
  if (!getSubFolderName) {
    if (parts.length >= 4) {
      return parts[3];
    }
    return "";
  } else {
    return parts[parts.length - 2];
  }
};

export function friendlyDateFormat(dateString: string): string {
  if (!dateString) return "";

  const date = new Date(dateString);
  if (isNaN(date.getTime())) return "Invalid date";

  const now = new Date();
  const secondsDiff = Math.floor((now.getTime() - date.getTime()) / 1000);

  if (secondsDiff < 60) {
    return "a few seconds ago";
  } else if (secondsDiff < 3600) {
    const minutes = Math.floor(secondsDiff / 60);
    return `${minutes} minute${minutes > 1 ? "s" : ""} ago`;
  } else if (secondsDiff < 86400) {
    const hours = Math.floor(secondsDiff / 3600);
    return `${hours} hour${hours > 1 ? "s" : ""} ago`;
  }

  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);

  if (
    date.getDate() === yesterday.getDate() &&
    date.getMonth() === yesterday.getMonth() &&
    date.getFullYear() === yesterday.getFullYear()
  ) {
    return "yesterday";
  }

  const options: Intl.DateTimeFormatOptions = {
    year: "numeric",
    month: "short",
    day: "numeric",
  };

  return date.toLocaleDateString(undefined, options);
}

export const parseProperties = (
  properties: string | undefined
): ICustomCSSProperties => {
  return properties
    ? JSON.parse(properties)
    : {
        shiftLogo: false,
        hideTenantLogo: false,
        fullWidth: false,
        spacing: 10,
        alignment: "center",
      };
};

export const setWidth = (fullWidth: boolean): void => {
  document
    .querySelectorAll('[data-automation-id*="CanvasZone-SectionContainer"]')
    .forEach((section: HTMLElement) => {
      section.style.maxWidth = fullWidth ? "100%" : "revert-layer";
    });
};

export const setShiftLogo = (shiftLogo: boolean): void => {
  const headerLogos = document.querySelectorAll("[class*='logoCell-']");
  if (headerLogos.length > 0) {
    headerLogos.forEach((headerLogo) => {
      if (shiftLogo) {
        headerLogo.setAttribute("style", "display: none");
      } else {
        headerLogo.removeAttribute("style");
      }
    });
  } else {
    setTimeout(() => setShiftLogo(shiftLogo), 2000);
  }
};

export const hideTenantLogo = (isHidden: boolean): void => {
  const mainTenantLogo = document.getElementById("O365_MainLink_TenantLogo");
  const suiteBrandingContainer = document.getElementById(
    "O365_SuiteBranding_container"
  );
  if (!mainTenantLogo || !suiteBrandingContainer) {
    setTimeout(() => hideTenantLogo(isHidden), 2000);
    return;
  }
  mainTenantLogo.style.display = isHidden ? "none" : "block";
  suiteBrandingContainer.style.display = isHidden ? "none" : "block";
};

export const setSpacing = (spacing: number): void => {
  document
    .querySelectorAll('[data-automation-id="CanvasControl"]')
    .forEach((container: HTMLElement) => {
      container.style.margin = `${spacing ?? 24}px 0`;
    });
};

export const setFooterAlignment = (alignment: string): void => {
  ["SimpleFooter", "MegaFooter"].forEach((footerType) => {
    document
      .querySelectorAll(`[data-automationid="${footerType}"]`)
      .forEach((section: HTMLElement) => {
        section.style.justifyContent = alignment;
        section.style.alignItems = "center";
      });
  });
};

export const applyAllCustomCss = (properties: ICustomCSSProperties): void => {
  setWidth(properties.fullWidth);
  hideTenantLogo(properties.hideTenantLogo);
  setShiftLogo(properties.shiftLogo);
  setSpacing(properties.spacing);
  setFooterAlignment(properties.alignment);
};
