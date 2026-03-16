import * as React from "react";
import { IPropertyFieldGroupOrPerson } from "@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker";
import { PageContext } from "@microsoft/sp-page-context";
import { IServiceProvider } from "../services/IServiceProvider";

export interface ITargetAudienceProps {
  pageContext: PageContext;
  groupIds: IPropertyFieldGroupOrPerson[];
  provider: IServiceProvider;
  children?: React.ReactNode;
}

// Move this function above the component
const checkUserCanViewWebpart = async (
  pageContext: PageContext,
  groupIds: IPropertyFieldGroupOrPerson[],
  provider: IServiceProvider,
  setCanView: React.Dispatch<React.SetStateAction<boolean>>
): Promise<void> => {
  try {
    const userEmail = pageContext?.legacyPageContext?.userEmail;
    const proms =
      groupIds && groupIds.length > 0
        ? groupIds.map((item) =>
            item.email
              ? item.email === userEmail
              : provider.isMember(item.id ?? "", userEmail)
          )
        : [];

    const results = await Promise.all(proms);

    if (results.some((result) => result)) {
      setCanView(true);
    } else {
      setCanView(false);
    }
  } catch (errors) {
    console.error("Error checking user view permissions:", errors);
  }
};

const TargetAudience: React.FC<ITargetAudienceProps> = ({
  pageContext,
  groupIds,
  provider,
  children,
}) => {
  const [canView, setCanView] = React.useState<boolean>(false);

  React.useEffect(() => {
    // Setting the state whether user has permission to view webpart
    checkUserCanViewWebpart(pageContext, groupIds, provider, setCanView).catch(
      console.error
    );
    return () => {};
  }, [groupIds]);

  return (
    <div>
      {groupIds && groupIds.length > 0 ? (canView ? children : ``) : children}
    </div>
  );
};

export default TargetAudience;
