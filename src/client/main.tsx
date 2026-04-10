import ReactDOM from "react-dom/client";
import App from "./App";

// No StrictMode — prevents Daily.co duplicate instance error
// biome-ignore lint/style/noNonNullAssertion: <explanation>
ReactDOM.createRoot(document.getElementById("root")!).render(<App />);