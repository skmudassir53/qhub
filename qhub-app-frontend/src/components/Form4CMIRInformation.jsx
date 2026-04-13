import React, { useState, useEffect } from "react";

const Form4CMIRInformation = ({ data, onSubmit }) => {
  // Form state for CMIR Information
  const [formData, setFormData] = useState({
    idSheetRev: "",
    deviations: "",
    externalComments: "",
    mfgComment: "",
    mfgCommentContd: "",
    identificationComments: "",
    micEsCoc: "",
    engineeringNotes: "",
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
    if (!formData.idSheetRev || !formData.deviations) {
      setError("ID Sheet Rev and Deviations are required fields.");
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
      <h2 className="text-xl font-bold mb-4">CMIR Information</h2>
      {error && (
        <div className="text-red-500 bg-red-100 p-2 rounded mb-4">{error}</div>
      )}
      <form onSubmit={handleSubmit} className="space-y-4">
        <div>
          <label className="block text-sm font-medium">ID Sheet Rev</label>
          <input
            type="text"
            name="idSheetRev"
            value={formData.idSheetRev}
            onChange={handleChange}
            className="border p-2 w-full"
            required
          />
        </div>
        <div>
          <label className="block text-sm font-medium">Deviations</label>
          <textarea
            name="deviations"
            value={formData.deviations}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
            required
          ></textarea>
        </div>
        <div>
          <label className="block text-sm font-medium">External Comments</label>
          <textarea
            name="externalComments"
            value={formData.externalComments}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
          ></textarea>
        </div>
        <div>
          <label className="block text-sm font-medium">Mfg. Comment</label>
          <textarea
            name="mfgComment"
            value={formData.mfgComment}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
          ></textarea>
        </div>
        <div>
          <label className="block text-sm font-medium">Mfg. Comment Contd.</label>
          <textarea
            name="mfgCommentContd"
            value={formData.mfgCommentContd}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
          ></textarea>
        </div>
        <div>
          <label className="block text-sm font-medium">
            Identification Comments
          </label>
          <textarea
            name="identificationComments"
            value={formData.identificationComments}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
          ></textarea>
        </div>
        <div>
          <label className="block text-sm font-medium">MIC/ES/COC</label>
          <textarea
            name="micEsCoc"
            value={formData.micEsCoc}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
          ></textarea>
        </div>
        <div>
          <label className="block text-sm font-medium">Engineering Notes</label>
          <textarea
            name="engineeringNotes"
            value={formData.engineeringNotes}
            onChange={handleChange}
            className="border p-2 w-full h-24 resize-none"
          ></textarea>
        </div>

      </form>
    </div>
  );
};

export default Form4CMIRInformation;
