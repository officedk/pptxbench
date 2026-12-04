import { openProject } from "./project.ts";
import { makeSdkDeck } from "./sdk-deck.ts";

const project = process.env.PPTXBENCH_PROJECT;
if (!project) throw new Error("Missing the workflow project path");

export default await makeSdkDeck(openProject(project));
