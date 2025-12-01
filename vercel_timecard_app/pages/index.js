import { useState } from "react";

export default function Home() {
  const [transaction, setTransaction] = useState(null);
  const [template, setTemplate] = useState(null);
  const [loading, setLoading] = useState(false);

  async function handleSubmit(e) {
    e.preventDefault();
    if (!transaction || !template) {
      alert("Please select both files.");
      return;
    }
    setLoading(true);
    try {
      const form = new FormData();
      form.append("transaction", transaction);
      form.append("template", template);

      const res = await fetch("/api/encode-timecard", {
        method: "POST",
        body: form,
      });

      if (!res.ok) throw new Error("Encoding failed");

      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "Total_Timecard_encoded.xlsx";
      a.click();
    } catch (err) {
      alert("Error: " + err);
    }
    setLoading(false);
  }

  return (
    <main style={{ padding: 20 }}>
      <h1>Timecard Encoder (Vercel)</h1>
      <form onSubmit={handleSubmit}>
        <label>Transaction file: <input type="file" onChange={e=>setTransaction(e.target.files[0])} required/></label><br/><br/>
        <label>Template file: <input type="file" onChange={e=>setTemplate(e.target.files[0])} required/></label><br/><br/>
        <button type="submit">{loading ? "Encoding..." : "Encode"}</button>
      </form>
    </main>
  );
}
