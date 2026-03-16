import { graphfi, GraphFI } from "@pnp/graph";
import { SPFx } from "@pnp/graph";
import { WebPartContext } from "@microsoft/sp-webpart-base";

let graphInstance: GraphFI | undefined = undefined;

export const getGraph = (context?: WebPartContext): GraphFI => {
  if (context) {
    graphInstance = graphfi().using(SPFx(context));
  }
  return graphInstance as GraphFI;
};
