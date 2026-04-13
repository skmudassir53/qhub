import React, { useState, useEffect } from "react";

const Form5QuoteInformation = ({ data, onSubmit }) => {
  // Form state for Quote Information
  const [formData, setFormData] = useState({
    totalCost: "",
    margin: "",
    totalPrice: "",
    activationLT: "",
    leadTime: "",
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
    if (!formData.totalCost || !formData.margin || !formData.totalPrice) {
      setError("Total Cost, Margin, and Total Price are required fields.");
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
      <h2 className="text-xl font-bold mb-4">Quote Information</h2>
      {error && (
        <div className="text-red-500 bg-red-100 p-2 rounded mb-4">{error}</div>
      )}
      <form onSubmit={handleSubmit} className="space-y-4">
        <div>
          <label className="block text-sm font-medium">Total Cost ($)</label>
          <input
            type="number"
            name="totalCost"
            value={formData.totalCost}
            onChange={handleChange}
            className="border p-2 w-full"
            required
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Margin %</label>
          <input
            type="number"
            name="margin"
            value={formData.margin}
            onChange={handleChange}
            className="border p-2 w-full"
            required
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Total Price ($)</label>
          <input
            type="number"
            name="totalPrice"
            value={formData.totalPrice}
            onChange={handleChange}
            className="border p-2 w-full"
            required
            min="0"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Activation LT</label>
          <input
            type="text"
            name="activationLT"
            value={formData.activationLT}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Lead Time</label>
          <input
            type="text"
            name="leadTime"
            value={formData.leadTime}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>

      </form>
    </div>
  );
};

export default Form5QuoteInformation;
