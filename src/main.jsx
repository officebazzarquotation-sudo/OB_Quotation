import React from "react";
import { createRoot } from "react-dom/client";
import QuotationBuilder from "../App.jsx";

createRoot(document.getElementById("root")).render(
  <React.StrictMode>
    <QuotationBuilder />
  </React.StrictMode>
);
