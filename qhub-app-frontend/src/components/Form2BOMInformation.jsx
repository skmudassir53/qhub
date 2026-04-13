import React, { useState, useEffect } from "react";

const Form2BOMInformation = ({ data, onSubmit }) => {
  // Default structure for BOM details
  const defaultBOMData = [
    { part: "Hose", danfossPN: "", quantity: "", cost: "" },
    { part: "Socket", danfossPN: "", quantity: "", cost: "" },
    { part: "Fitting 1", danfossPN: "", quantity: "", cost: "" },
    { part: "Fitting 2", danfossPN: "", quantity: "", cost: "" },
    { part: "Sleeve", danfossPN: "", quantity: "", cost: "" },
    { part: "O'ring 1", danfossPN: "", quantity: "", cost: "" },
    { part: "O'ring 2", danfossPN: "", quantity: "", cost: "" },
    { part: "Clamp", danfossPN: "", quantity: "", cost: "" },
    { part: "Zip Tie", danfossPN: "", quantity: "", cost: "" },
    { part: "ID Tape", danfossPN: "", quantity: "", cost: "" },
    { part: "Other", danfossPN: "", quantity: "", cost: "" },
    {part: "Flange", danfossPN: "", quantity: "", cost: "" },
  ];

  // Ensure `formData` is initialized as an array
  const [formData, setFormData] = useState(() => (Array.isArray(data) ? data : defaultBOMData));

  useEffect(() => {
    if (Array.isArray(data)) {
      setFormData(data);
    }
  }, [data]);

  // Handle input changes for each row
  const handleChange = (index, field, value) => {
    const updatedFormData = [...formData];
    updatedFormData[index][field] = value;
    setFormData(updatedFormData);
  };

  // Validate the form before submission
  const validateForm = () => {
    for (let row of formData) {
      if (!row.danfossPN || !row.quantity || !row.cost) {
        alert(`All fields are required for ${row.part}`);
        return false;
      }
    }
    return true;
  };

  // Handle form submission
  const handleSubmit = (e) => {
    e.preventDefault();
    if (validateForm()) {
      onSubmit(formData); // Pass BOM data to the parent component
    }
  };

  return (
    <div className="w-full min-h-screen bg-gray-50 flex flex-col p-8">
      <h2 className="text-xl font-bold mb-4">BOM Information</h2>
      <form onSubmit={handleSubmit}>
        <table className="w-full border-collapse border border-gray-300">
          <thead>
            <tr className="bg-gray-100">
              <th className="border border-gray-300 p-2">Part</th>
              <th className="border border-gray-300 p-2">Danfoss PN</th>
              <th className="border border-gray-300 p-2">Qty.</th>
              <th className="border border-gray-300 p-2">Cost</th>
            </tr>
          </thead>
          <tbody>
            {formData.map((row, index) => (
              <tr key={index}>
                <td className="border border-gray-300 p-2">{row.part}</td>
                <td className="border border-gray-300 p-2">
                  <input
                    type="text"
                    value={row.danfossPN}
                    onChange={(e) => handleChange(index, "danfossPN", e.target.value)}
                    className="w-full border p-1"
                  />
                </td>
                <td className="border border-gray-300 p-2">
                  <input
                    type="number"
                    min="1"
                    value={row.quantity}
                    onChange={(e) => handleChange(index, "quantity", e.target.value)}
                    className="w-full border p-1"
                  />
                </td>
                <td className="border border-gray-300 p-2">
                  <input
                    type="number"
                    step="0.01"
                    min="0"
                    value={row.cost}
                    onChange={(e) => handleChange(index, "cost", e.target.value)}
                    className="w-full border p-1"
                  />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
       
      </form>
    </div>
  );
};

export default Form2BOMInformation;
