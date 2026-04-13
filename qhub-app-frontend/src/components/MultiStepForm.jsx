import React, { useState } from "react";
import CommonInformationForm from "./CommonInformationForm";
import Form1PartDetails from "./Form1PartDetails";
import Form2BOMInformation from "./Form2BOMInformation";
import Form3OtherHAInformation from "./Form3OtherHAInformation";
import Form4CMIRInformation from "./Form4CMIRInformation";
import Form5QuoteInformation from "./Form5QuoteInformation";
import { writeDataToGoogleSheets } from "../services/api";



const MultiStepForm = () => {
  const [commonDetails, setCommonDetails] = useState(null); // Store common details
  const [lineData, setLineData] = useState([]); // Store line-specific data
  const [currentLine, setCurrentLine] = useState(1); // Track current line
  const [totalLines, setTotalLines] = useState(0); // Total number of lines

  // Handle common details submission
  const handleCommonSubmit = (data) => {
    setCommonDetails(data);
    setTotalLines(Number(data.lines)); // Set total lines
  };
  

  // Handle form submission for the current line
  const handleLineSubmit = async (data) => {
    const updatedLineData = [...lineData];
    updatedLineData[currentLine - 1] = data; // Save data for the current line
    setLineData(updatedLineData);
  
    if (currentLine < totalLines) {
      setCurrentLine((prev) => prev + 1); // Move to the next line
    } else {
      // Combine common details with all line data
      const formDataToSubmit = [ 
        ...Object.values(commonDetails), 
        ...updatedLineData.flatMap((line) => Object.values(line))
      ];
  
      // Send to Google Sheets
      try {
        const response = await writeDataToGoogleSheets(formDataToSubmit);
        alert("Data successfully submitted!");
      } catch (error) {
        console.error("Error submitting data:", error);
        alert("Failed to submit data.");
      }
    }
  };

  // Render all forms for the current line
  const renderLineForms = () => {
    const currentLineData = lineData[currentLine - 1] || {};

    return (
      <div>
        <h2 className="text-xl font-bold mb-4">Forms for Line {currentLine}</h2>
        <Form1PartDetails
          data={currentLineData.form1 || {}}
          onSubmit={(formData) => {
            currentLineData.form1 = formData;
            setLineData([...lineData]);
          }}
        />
        <Form2BOMInformation
          data={currentLineData.form2 || {}}
          onSubmit={(formData) => {
            currentLineData.form2 = formData;
            setLineData([...lineData]);
          }}
        />
        <Form3OtherHAInformation
          data={currentLineData.form3 || {}}
          onSubmit={(formData) => {
            currentLineData.form3 = formData;
            setLineData([...lineData]);
          }}
        />
        <Form4CMIRInformation
          data={currentLineData.form4 || {}}
          onSubmit={(formData) => {
            currentLineData.form4 = formData;
            setLineData([...lineData]);
          }}
        />
        <Form5QuoteInformation
          data={currentLineData.form5 || {}}
          onSubmit={(formData) => {
            currentLineData.form5 = formData;
            setLineData([...lineData]);
          }}
        />
        <button
          onClick={() => handleLineSubmit(currentLineData)}
          className="bg-blue-500 text-white px-4 py-2 rounded mt-4"
        >
          {currentLine < totalLines ? "Next Line" : "Finish"}
        </button>
      </div>
    );
  };

  return (
    <div className="p-6 max-w-4xl mx-auto bg-gray-100 rounded-lg shadow-lg">
      {!commonDetails ? (
        <CommonInformationForm onSubmit={handleCommonSubmit} />
      ) : (
        renderLineForms()
      )}
    </div>
  );
};

export default MultiStepForm;
