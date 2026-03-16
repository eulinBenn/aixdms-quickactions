import * as React from "react";
import { useState, useEffect } from "react";
import { IServiceProvider } from "../services/IServiceProvider";

interface ISvgImageProps {
  filePath: string;
  provider?: IServiceProvider;
}
/**
 * SvgImage component
 * @param filePath - The path to the SVG file.
 * @param provider - The service provider to fetch the SVG content.
 * @param props
 * @returns
 */
const SvgImage: React.FC<ISvgImageProps> = (props) => {
  const [svgData, setSvgData] = useState<string>("");
  const [error, setError] = useState<boolean>(false);

  useEffect(() => {
    setError(false);
    props.provider
      ?.getFileContent(props.filePath)
      .then((data) => {
        setSvgData(data);
      })
      .catch((error) => {
        console.error("Error fetching SVG content:", error);
        setError(true);
      });
  }, [props.filePath, props.provider]);

  if (error) return <div>Error fetching SVG content.</div>;
  if (!svgData) return <div>Loading...</div>;

  return (
    <>
      <div
        className="svg-container"
        dangerouslySetInnerHTML={{ __html: svgData }}
      />
    </>
  );
};
export default SvgImage;
