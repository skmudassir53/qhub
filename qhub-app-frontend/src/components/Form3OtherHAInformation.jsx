import React, { useState, useEffect } from "react";

const Form3OtherHAInformation = ({ data, onSubmit }) => {
  // Form state for Other H/A Information
  const [formData, setFormData] = useState({
    hoseOAL: "",
    phaseAngle: "",
    hoseSpec: "",
    fitting1Dim: "",
    fitting2Dim: "",
    haLabour: "",
    cleanlinessCost: "",
    accessoriesLabourCost: "",
    totalAccessoriesCost: "",
    totalHACost: "",
  });

  const [error, setError] = useState(""); // For validation error messages

  // Populate form data if `data` is provided (edit scenario)
  useEffect(() => {
    if (data) {
      setFormData(data);
    }
  }, [data]);

  // Handle input changes
  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData({ ...formData, [name]: value });
    setError(""); // Clear error when user modifies the form
  };

  // Validate the form before submission
  const validateForm = () => {
    if (
      !formData.hoseOAL ||
      !formData.phaseAngle ||
      !formData.hoseSpec ||
      !formData.fitting1Dim ||
      !formData.fitting2Dim
    ) {
      setError("Please fill in all required fields.");
      return false;
    }
    return true;
  };

  // Handle form submission
  const handleSubmit = (e) => {
    e.preventDefault();
    if (validateForm()) {
      onSubmit(formData); // Pass form data to the parent component
    }
  };

  return (
    <div className="w-full min-h-screen bg-gray-50 flex flex-col p-8">
      <h2 className="text-xl font-bold mb-4">Other H/A Information</h2>
      {error && (
        <div className="text-red-500 bg-red-100 p-2 rounded mb-4">{error}</div>
      )}
      <form onSubmit={handleSubmit} className="space-y-4">
        <div>
          <label className="block text-sm font-medium">Hose Assy. OAL</label>
          <input
            type="text"
            name="hoseOAL"
            value={formData.hoseOAL}
            onChange={handleChange}
            className="border p-2 w-full"
            required
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Phase Angle</label>
          <input
            type="text"
            name="phaseAngle"
            value={formData.phaseAngle}
            onChange={handleChange}
            className="border p-2 w-full"
            required
          />
        </div>
        <div>
          <label className="block text-sm font-medium">
            Cust. Hose Spec/SAE/Equiv.
          </label>
          <input
            type="text"
            name="hoseSpec"
            value={formData.hoseSpec}
            onChange={handleChange}
            className="border p-2 w-full"
            required
          />
        </div>
        <div>
          <label className="block text-sm font-medium">
            Fitting 1 D' Dim (Inch)
          </label>
          <input
            type="text"
            name="fitting1Dim"
            value={formData.fitting1Dim}
            onChange={handleChange}
            className="border p-2 w-full"
            required
          />
        </div>
        <div>
          <label className="block text-sm font-medium">
            Fitting 2 D' Dim (Inch)
          </label>
          <input
            type="text"
            name="fitting2Dim"
            value={formData.fitting2Dim}
            onChange={handleChange}
            className="border p-2 w-full"
            required
          />
        </div>
        <div>
          <label className="block text-sm font-medium">H/A Labour ($)</label>
          <input
            type="number"
            name="haLabour"
            value={formData.haLabour}
            onChange={handleChange}
            className="border p-2 w-full"
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">
            Cleanliness Cost ($)
          </label>
          <input
            type="number"
            name="cleanlinessCost"
            value={formData.cleanlinessCost}
            onChange={handleChange}
            className="border p-2 w-full"
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">
            Accessories Labour Cost ($)
          </label>
          <input
            type="number"
            name="accessoriesLabourCost"
            value={formData.accessoriesLabourCost}
            onChange={handleChange}
            className="border p-2 w-full"
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">
            Total Accessories Cost ($)
          </label>
          <input
            type="number"
            name="totalAccessoriesCost"
            value={formData.totalAccessoriesCost}
            onChange={handleChange}
            className="border p-2 w-full"
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Total H/A Cost ($)</label>
          <input
            type="number"
            name="totalHACost"
            value={formData.totalHACost}
            onChange={handleChange}
            className="border p-2 w-full"
            min="0"
          />
        </div>

      </form>
    </div>
  );
};

export default Form3OtherHAInformation;
