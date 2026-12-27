import React from 'react';
import ReactDOM from 'react-dom/client';
import './index.css';
import App from './App';
import { FluentProvider, teamsLightTheme } from "@fluentui/react-components";
import { MsalProvider } from '@azure/msal-react';
import { createMsalInstance } from './auth';

const root = ReactDOM.createRoot(document.getElementById('root'));
root.render(
    <FluentProvider theme={teamsLightTheme}>
        <MsalProvider instance={createMsalInstance()}>
            <App />
        </MsalProvider>
    </FluentProvider>
);
