// Use environment variable for API base URL, default to current origin
const getAPIBaseURL = () => {
  return import.meta.env.VITE_API_BASE_URL || window.location.origin;
};

// Function to write data to Google Sheets
export const writeDataToGoogleSheets = async (formData) => {
  try {
    const API_BASE_URL = getAPIBaseURL();
    const url = `${API_BASE_URL}/write`;
    
    const response = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ formData }),
    });

    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }

    const data = await response.json();
    return data;
  } catch (error) {
    console.error("Error writing data:", error?.message || error);
    throw error;
  }
};

// Function to read data from Google Sheets
export const readDataFromGoogleSheets = async () => {
  try {
    const API_BASE_URL = getAPIBaseURL();
    const url = `${API_BASE_URL}/read`;
    
    const response = await fetch(url);
    
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }
    
    const data = await response.json();
    return data;
  } catch (error) {
    console.error("Error reading data:", error?.message || error);
    throw error;
  }
};
