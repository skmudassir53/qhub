import React, { useState, useEffect } from "react";

const Form1PartDetails = ({ commonDetails, data, onSubmit }) => {
  // Form state for part-specific details
  const [formData, setFormData] = useState({
    custMaterialNo: "",
    customerRev: "",
    chart: "",
    chartRev: "",
    materialNumber: "",
    platform: "",
    application: "",
    eau: "",
    danfossMOQ: "",
    sellingPlant: "",
    paeName: "",
  });

  // Prepopulate the form if `data` is provided (edit scenario)
  useEffect(() => {
    if (data) {
      setFormData(data);
    }
  }, [data]);

  // Handle input changes
  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData({ ...formData, [name]: value });
  };

  // Handle form submission
  const handleSubmit = (e) => {
    e.preventDefault();
    onSubmit(formData); // Pass form data back to the parent component
  };

  return (
    <div className="w-full min-h-screen bg-gray-50 flex flex-col p-8">
      <h2 className="text-xl font-bold mb-4">Part Specific Information</h2>
      {commonDetails && (
        <div className="mb-4">
          <h3 className="text-lg font-semibold">Common Details:</h3>
          <ul className="text-sm text-gray-600">
            <li>
              <strong>Case No:</strong> {commonDetails.caseNo}
            </li>
            <li>
              <strong>Quote No:</strong> {commonDetails.quoteNo}
            </li>
            <li>
              <strong>Account Name:</strong> {commonDetails.accountName}
            </li>
          </ul>
        </div>
      )}
      <form onSubmit={handleSubmit} className="space-y-4">
        <div>
          <label className="block text-sm font-medium">Cust. Material No.</label>
          <input
            type="text"
            name="custMaterialNo"
            value={formData.custMaterialNo}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Customer Rev</label>
          <input
            type="text"
            name="customerRev"
            value={formData.customerRev}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Chart</label>
          <input
            type="text"
            name="chart"
            value={formData.chart}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Chart Rev</label>
          <input
            type="text"
            name="chartRev"
            value={formData.chartRev}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Material Number</label>
          <input
            type="text"
            name="materialNumber"
            value={formData.materialNumber}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Platform</label>
          <input
            type="text"
            name="platform"
            value={formData.platform}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Application</label>
          <input
            type="text"
            name="application"
            value={formData.application}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">EAU</label>
          <input
            type="text"
            name="eau"
            value={formData.eau}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Danfoss MOQ</label>
          <input
            type="text"
            name="danfossMOQ"
            value={formData.danfossMOQ}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Selling Plant</label>
          <input
            type="text"
            name="sellingPlant"
            value={formData.sellingPlant}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
        <div>
          <label className="block text-sm font-medium">PAE Name</label>
          <input
            type="text"
            name="paeName"
            value={formData.paeName}
            onChange={handleChange}
            className="border p-2 w-full"
          />
        </div>
       
      </form>
    </div>
  );
};

export default Form1PartDetails;
