import React, { useState, useEffect } from "react";

const CommonInformationForm = ({ data, onSubmit }) => {
  const [formData, setFormData] = useState({
    caseNo: "",
    quoteNo: "",
    accountName: "",
    customerID: "",
    customerRFQ: "",
    quoteType: "",
    caseReceivedDate: "",
    customerDueDate: "",
    aeCompletionDate: "",
    lines: 1,
  });

  const [error, setError] = useState("");

  useEffect(() => {
    if (data) {
      setFormData(data);
    }
  }, [data]);

  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData({ ...formData, [name]: value });
    setError("");
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    if (!formData.lines || formData.lines <= 0) {
      setError("Please enter a valid number of line items (minimum 1).");
      return;
    }
    if (!formData.caseNo || !formData.quoteNo || !formData.accountName) {
      setError("Case No., Quote No., and Account Name are required fields.");
      return;
    }
    onSubmit(formData);
  };

  const inputBaseClasses = "w-full px-4 py-3.5 border border-gray-300 rounded-lg text-gray-900 text-base transition-all duration-200 ease-in-out focus:border-blue-500 focus:ring-2 focus:ring-blue-500 focus:ring-opacity-50 focus:outline-none";

  return (
    <div className="min-h-screen bg-gradient-to-b from-gray-50 to-white flex items-center justify-center py-8 px-4">
      <div className="w-full max-w-3xl mx-auto bg-white rounded-2xl shadow-xl p-8">
        <div className="mb-10 text-center">
          <h1 className="text-3xl font-bold text-gray-900">Common Information</h1>
          <p className="mt-2 text-gray-600">Please fill in the required information</p>
        </div>

        <form onSubmit={handleSubmit} className="space-y-8">
          {error && (
            <div className="bg-red-50 border-l-4 border-red-500 p-4 rounded-lg mb-6">
              <div className="flex items-center">
                <div className="flex-shrink-0">
                  <svg className="h-5 w-5 text-red-500" viewBox="0 0 20 20" fill="currentColor">
                    <path fillRule="evenodd" d="M10 18a8 8 0 100-16 8 8 0 000 16zM8.707 7.293a1 1 0 00-1.414 1.414L8.586 10l-1.293 1.293a1 1 0 101.414 1.414L10 11.414l1.293 1.293a1 1 0 001.414-1.414L11.414 10l1.293-1.293a1 1 0 00-1.414-1.414L10 8.586 8.707 7.293z" clipRule="evenodd" />
                  </svg>
                </div>
                <p className="ml-3 text-sm text-red-700">{error}</p>
              </div>
            </div>
          )}

          <div className="grid grid-cols-1 md:grid-cols-2 gap-x-8 gap-y-6">
            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Case No. <span className="text-red-500">*</span>
              </label>
              <input
                type="text"
                name="caseNo"
                value={formData.caseNo}
                onChange={handleChange}
                className={inputBaseClasses}
                required
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Quote No. <span className="text-red-500">*</span>
              </label>
              <input
                type="text"
                name="quoteNo"
                value={formData.quoteNo}
                onChange={handleChange}
                className={inputBaseClasses}
                required
              />
            </div>

            <div className="col-span-2">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Account Name <span className="text-red-500">*</span>
              </label>
              <input
                type="text"
                name="accountName"
                value={formData.accountName}
                onChange={handleChange}
                className={inputBaseClasses}
                required
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Customer ID
              </label>
              <input
                type="text"
                name="customerID"
                value={formData.customerID}
                onChange={handleChange}
                className={inputBaseClasses}
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Customer RFQ
              </label>
              <input
                type="text"
                name="customerRFQ"
                value={formData.customerRFQ}
                onChange={handleChange}
                className={inputBaseClasses}
              />
            </div>

            <div className="col-span-2">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Quote Type
              </label>
              <input
                type="text"
                name="quoteType"
                value={formData.quoteType}
                onChange={handleChange}
                className={inputBaseClasses}
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Case Received Date
              </label>
              <input
                type="date"
                name="caseReceivedDate"
                value={formData.caseReceivedDate}
                onChange={handleChange}
                className={inputBaseClasses}
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                Customer Due Date
              </label>
              <input
                type="date"
                name="customerDueDate"
                value={formData.customerDueDate}
                onChange={handleChange}
                className={inputBaseClasses}
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                AE Completion Date
              </label>
              <input
                type="date"
                name="aeCompletionDate"
                value={formData.aeCompletionDate}
                onChange={handleChange}
                className={inputBaseClasses}
              />
            </div>

            <div className="col-span-1">
              <label className="block text-sm font-semibold text-gray-700 mb-2">
                No. of Line Items <span className="text-red-500">*</span>
              </label>
              <input
                type="number"
                name="lines"
                value={formData.lines}
                onChange={handleChange}
                className={inputBaseClasses}
                min="1"
                required
              />
            </div>
          </div>

          <div className="pt-6">
            <button
              type="submit"
              className="w-full bg-blue-600 text-white py-4 px-6 rounded-lg text-base font-semibold hover:bg-blue-700 transition-colors duration-200 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:ring-offset-2"
            >
              Next
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};

export default CommonInformationForm;