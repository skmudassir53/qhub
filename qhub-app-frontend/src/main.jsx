import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.jsx'
import { ProductDataProvider } from './contexts/ProductDataContext'

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <ProductDataProvider>
      <App />
    </ProductDataProvider>
  </StrictMode>,
)
