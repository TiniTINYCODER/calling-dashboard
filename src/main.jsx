import React from 'react';
import ReactDOM from 'react-dom/client';
import { BrowserRouter, Routes, Route } from 'react-router-dom';
import HomePage from './HomePage.jsx';
import Dashboard from './Dashboard.jsx';
import MomAnalysis from './MomAnalysis.jsx';

ReactDOM.createRoot(document.getElementById('root')).render(
    <React.StrictMode>
        <BrowserRouter>
            <Routes>
                <Route path="/" element={<HomePage />} />
                <Route path="/dashboard" element={<Dashboard />} />
                <Route path="/mom-analysis" element={<MomAnalysis />} />
            </Routes>
        </BrowserRouter>
    </React.StrictMode>
);
