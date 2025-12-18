import React from "react";
import Navbar from "./components/Navbar";
import Footer from "./components/Footer";
import SpiceSearch from "./SpiceSearch";

function App() {
  return (
    <div className="app">
      
      <SpiceSearch />
      <Footer />
    </div>
  );
}

export default App;