import React from 'react';
import { BrowserRouter as Router, Routes, Route } from 'react-router-dom';
import QuoteManagementSystem from './pages/QuoteManagementSystem';

function App() {
  return (
    <Router>
      <Routes>
        <Route path="/" element={<QuoteManagementSystem />} />
        {/* You can add more routes here later */}
      </Routes>
    </Router>
  );
}

export default App;
