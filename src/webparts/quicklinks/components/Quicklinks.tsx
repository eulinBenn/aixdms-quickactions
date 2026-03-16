import React from "react";
import LayoutRouter from "./layouts/LayoutRouter";
import { IQuicklinksProps } from "./IQuicklinksProps";

const Quicklinks: React.FC<IQuicklinksProps> = (props) => (
  <LayoutRouter {...props} />
);

export default Quicklinks;