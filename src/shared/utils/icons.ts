export const ICONS = [
  "AddHome",
  "ChatBot",
  "AddEvent",
  "AddOnlineMeeting",
  "ChangeEntitlements",
  "Certificate",
  "CannedChat",
  "CityNext",
  "ColumnOptions",
  "CustomEntity",
  "CustomEntity",
  "EntryView",
  "Ferry",
  "GitGraph",
  "GIF",
  "GitGraph",
  "HeadsetSolid",
  "LightningSecure",
];

// Function to get a random icon
export const getRandomIcon = (): string => {
  const randomIndex = Math.floor(Math.random() * ICONS.length);
  return ICONS[randomIndex];
};
