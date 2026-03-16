import * as React from "react";
import { IQuicklinksProps } from "../IQuicklinksProps";

const QuickLinks02Layout = React.lazy(
  () => import(/* webpackChunkName: "News04Layout" */ "./QuickLinks02")
);

const LayoutRouter: React.FC<IQuicklinksProps> = (props) => {
  // const { ...childProps } = props;

  return (
    <React.Suspense fallback={<div>Loading...</div>}>
      {QuickLinks02Layout && <QuickLinks02Layout {...props} />}
    </React.Suspense>
  );
};
export default LayoutRouter;
