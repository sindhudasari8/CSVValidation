function FileValidator() {
  return (
    <div className="p-6 max-w-xl mx-auto bg-white shadow-lg rounded-xl mt-10">
      <h1 className="text-2xl font-bold mb-4 text-center">
        Data Quality Validator
      </h1>
      <input type="file" accept=".csv" className="border p-2 rounded w-full" />
      <button className="mt-4 bg-blue-600 text-white px-4 py-2 rounded hover:bg-blue-700">
        Validate File
      </button>
    </div>
  );
}

export default FileValidator;
