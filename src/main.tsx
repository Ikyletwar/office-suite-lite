import { render } from "preact";
import { App } from "./App";
import "./styles/office-ribbon.css";

const mount = document.getElementById("app");
if (mount) render(<App />, mount);
