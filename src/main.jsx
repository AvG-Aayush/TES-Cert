import React, { useMemo, useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import { jsPDF } from "jspdf";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import "./style.css";

const REQUIRED_FIELDS = ["name", "email", "year", "branch"];

const INITIAL_POSITIONS = {
  name: { x: 50, y: 54, size: 32, color: "#202020", align: "center" },
  email: { x: 50, y: 68, size: 12, color: "#202020", align: "center" },
  year: { x: 50, y: 73, size: 12, color: "#202020", align: "center" },
  branch: { x: 50, y: 78, size: 12, color: "#202020", align: "center" },
};

function cleanText(value) {
  return String(value ?? "").trim();
}

function matchText(value) {
  return cleanText(value).toLowerCase().replace(/\s+/g, " ");
}

function pdfName(value) {
  return (
    cleanText(value)
      .replace(/[^\p{L}\p{N}\s_-]/gu, "")
      .replace(/\s+/g, "-")
      .slice(0, 65) || "participant"
  );
}

function fieldTitle(field) {
  return field[0].toUpperCase() + field.slice(1);
}

function readPeople(rows) {
  if (!rows.length) throw new Error("The spreadsheet is empty.");

  const headers = rows[0].map((value) => matchText(value));
  const missing = REQUIRED_FIELDS.filter((field) => !headers.includes(field));

  if (missing.length) {
    throw new Error(
      `Missing column${missing.length > 1 ? "s" : ""}: ${missing.join(
        ", ",
      )}. Use the headers name, email, year, branch.`,
    );
  }

  const indexes = Object.fromEntries(
    REQUIRED_FIELDS.map((field) => [field, headers.indexOf(field)]),
  );

  return rows
    .slice(1)
    .map((cells, index) => ({
      id: index,
      rowNumber: index + 2,
      name: cleanText(cells[indexes.name]),
      email: cleanText(cells[indexes.email]),
      year: cleanText(cells[indexes.year]),
      branch: cleanText(cells[indexes.branch]),
      duplicate: false,
      included: true,
    }))
    .filter((person) => REQUIRED_FIELDS.some((field) => person[field]));
}

function flagDupes(people) {
  const seen = new Set();

  return people.map((person) => {
    const key =
      matchText(person.email) ||
      [person.name, person.year, person.branch].map(matchText).join("|");
    const duplicate = Boolean(key && seen.has(key));

    if (key) seen.add(key);

    return { ...person, duplicate, included: !duplicate };
  });
}

function openImage(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = () => {
      const image = new Image();
      image.onload = () =>
        resolve({
          data: reader.result,
          width: image.naturalWidth,
          height: image.naturalHeight,
          mime: file.type === "image/png" ? "PNG" : "JPEG",
        });
      image.onerror = () => reject(new Error("That image could not be opened."));
      image.src = reader.result;
    };

    reader.onerror = () => reject(new Error("Could not read the selected file."));
    reader.readAsDataURL(file);
  });
}

function CertificateMaker() {
  const [people, setPeople] = useState([]);
  const [spreadsheetName, setSpreadsheetName] = useState("");
  const [template, setTemplate] = useState(null);
  const [templateName, setTemplateName] = useState("");
  const [field, setField] = useState("name");
  const [positions, setPositions] = useState(INITIAL_POSITIONS);
  const [selectedFields, setSelectedFields] = useState({
    name: true,
    email: false,
    year: false,
    branch: false,
  });
  const [status, setStatus] = useState("");
  const [busy, setBusy] = useState(false);

  const csvRef = useRef(null);
  const templateRef = useRef(null);
  const previewRef = useRef(null);
  const draggingRef = useRef(null);

  const includedPeople = useMemo(
    () => people.filter((person) => person.included),
    [people],
  );
  const duplicates = people.filter((person) => person.duplicate).length;
  const activePosition = positions[field];

  async function bringInSheet(file) {
    if (!file) return;

    try {
      setStatus("");
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: "array" });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, {
        header: 1,
        defval: "",
        raw: false,
      });

      setPeople(flagDupes(readPeople(rows)));
      setSpreadsheetName(file.name);
    } catch (error) {
      setPeople([]);
      setStatus(error.message || "Could not read that spreadsheet.");
    }
  }

  async function pickTemp(file) {
    if (!file) return;

    if (!["image/png", "image/jpeg"].includes(file.type)) {
      setStatus("Upload the certificate design as a PNG or JPG image.");
      return;
    }

    try {
      const loaded = await openImage(file);
      setTemplate(loaded);
      setTemplateName(file.name);
      setStatus("");
    } catch (error) {
      setStatus(error.message);
    }
  }

  function moveField(key, property, value) {
    setPositions((previous) => ({
      ...previous,
      [key]: { ...previous[key], [property]: value },
    }));
  }

  function startDragging(event, key) {
    event.preventDefault();
    event.stopPropagation();
    setField(key);
    draggingRef.current = {
      key,
      pointerId: event.pointerId,
    };
    event.currentTarget.setPointerCapture?.(event.pointerId);
  }

  function dragField(event) {
    if (!draggingRef.current || !previewRef.current) return;

    const bounds = previewRef.current.getBoundingClientRect();
    const x = Math.max(2, Math.min(98, ((event.clientX - bounds.left) / bounds.width) * 100));
    const y = Math.max(2, Math.min(98, ((event.clientY - bounds.top) / bounds.height) * 100));

    moveField(draggingRef.current.key, "x", x);
    moveField(draggingRef.current.key, "y", y);
  }

  function stopDragging() {
    draggingRef.current = null;
  }

  function flipIncluded(id) {
    setPeople((previous) =>
      previous.map((person) =>
        person.id === id ? { ...person, included: !person.included } : person,
      ),
    );
  }

  function setDupesIncluded(include) {
    setPeople((previous) =>
      previous.map((person) =>
        person.duplicate ? { ...person, included: include } : person,
      ),
    );
  }

  async function makeZip() {
    if (!template) {
      setStatus("Upload a certificate design image first.");
      return;
    }
    if (!includedPeople.length) {
      setStatus("Import a registration list with at least one participant.");
      return;
    }

    setBusy(true);
    setStatus("");

    try {
      const zip = new JSZip();
      const orientation = template.width >= template.height ? "landscape" : "portrait";
      const format = orientation === "landscape" ? [297, 210] : [210, 297];
      const fields = REQUIRED_FIELDS.filter((key) => selectedFields[key]);

      for (let index = 0; index < includedPeople.length; index += 1) {
        const person = includedPeople[index];
        const pdf = new jsPDF({ orientation, unit: "mm", format });
        const pageWidth = pdf.internal.pageSize.getWidth();
        const pageHeight = pdf.internal.pageSize.getHeight();

        pdf.addImage(template.data, template.mime, 0, 0, pageWidth, pageHeight, undefined, "FAST");

        for (const key of fields) {
          const value = cleanText(person[key]);
          if (!value) continue;

          const position = positions[key];
          pdf.setFont("helvetica", key === "name" ? "bold" : "normal");
          pdf.setFontSize(Number(position.size));
          pdf.setTextColor(position.color);
          pdf.text(
            value,
            (pageWidth * position.x) / 100,
            (pageHeight * position.y) / 100,
            {
              align: position.align,
              maxWidth: pageWidth * 0.82,
            },
          );
        }

        zip.file(
          `${String(index + 1).padStart(3, "0")}-${pdfName(person.name)}.pdf`,
          pdf.output("blob"),
        );
      }

      const blob = await zip.generateAsync({ type: "blob" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = "certificates.zip";
      link.click();
      URL.revokeObjectURL(url);

      setStatus(`Created ${includedPeople.length} certificate${includedPeople.length === 1 ? "" : "s"}.`);
    } catch (error) {
      setStatus(error.message || "Something went wrong while creating certificates.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <main className="mx-auto max-w-[1060px] px-6 pt-[42px] pb-[30px] max-[720px]:px-[14px] max-[720px]:pt-[26px]">
      <header className="mb-7">
        <h1 className="m-0 text-[32px] font-[650] tracking-[-0.04em] max-[720px]:text-[27px]">
          Certificate maker
        </h1>
        <p className="mt-2 text-[13px] text-[#a1a1aa]">
          Upload a registration list and a certificate design, then create certificates in one ZIP.
        </p>
      </header>

      <section className="mb-0 grid grid-cols-2 gap-4 max-[720px]:grid-cols-1">
        <section className="mb-4 rounded-[9px] border border-[#3f3f46] bg-[#18181b] p-5">
          <div className="mb-[18px] flex items-start gap-3">
            <span className="grid h-[27px] w-[27px] flex-none place-items-center rounded-full border border-[#52525b] text-[13px] text-[#a1a1aa]">1</span>
            <div>
              <h2 className="m-0 text-[17px] font-semibold">Registration list</h2>
              <p className="mt-[5px] text-[12px] leading-[1.45] text-[#a1a1aa]">Upload a CSV or Excel file.</p>
            </div>
          </div>

          <button
            className="flex w-full cursor-pointer items-center gap-3 rounded-[7px] border border-dashed border-[#52525b] bg-[#09090b] p-[14px] text-left text-[#e4e4e7] hover:border-[#a1a1aa] hover:bg-[#27272a]"
            onClick={() => csvRef.current?.click()}
          >
            <span className="grid h-[34px] w-[34px] flex-none place-items-center rounded-md bg-[#27272a] text-[20px]">↑</span>
            <span>
              <b className="block text-[13px] font-semibold [overflow-wrap:anywhere]">{spreadsheetName || "Choose registration file"}</b>
              <small className="mt-1 block text-[11px] text-[#71717a]">Columns: name, email, year, branch</small>
            </span>
          </button>
          <input ref={csvRef} type="file" accept=".csv,.xlsx,.xls" hidden onChange={(event) => bringInSheet(event.target.files?.[0])} />

          {people.length > 0 && (
            <div className="mt-3 flex flex-wrap gap-3 text-[12px] text-[#a1a1aa]">
              <span>{includedPeople.length} included</span>
              {duplicates > 0 && <span className="text-[#fbbf24]">{duplicates} possible duplicates</span>}
            </div>
          )}
        </section>

        <section className="mb-4 rounded-[9px] border border-[#3f3f46] bg-[#18181b] p-5">
          <div className="mb-[18px] flex items-start gap-3">
            <span className="grid h-[27px] w-[27px] flex-none place-items-center rounded-full border border-[#52525b] text-[13px] text-[#a1a1aa]">2</span>
            <div>
              <h2 className="m-0 text-[17px] font-semibold">Certificate design</h2>
              <p className="mt-[5px] text-[12px] leading-[1.45] text-[#a1a1aa]">Upload your design as a PNG or JPG image.</p>
            </div>
          </div>

          <button
            className="flex w-full cursor-pointer items-center gap-3 rounded-[7px] border border-dashed border-[#52525b] bg-[#09090b] p-[14px] text-left text-[#e4e4e7] hover:border-[#a1a1aa] hover:bg-[#27272a]"
            onClick={() => templateRef.current?.click()}
          >
            <span className="grid h-[34px] w-[34px] flex-none place-items-center rounded-md bg-[#27272a] text-[20px]">↑</span>
            <span>
              <b className="block text-[13px] font-semibold [overflow-wrap:anywhere]">{templateName || "Choose certificate design"}</b>
              <small className="mt-1 block text-[11px] text-[#71717a]">PNG or JPG image</small>
            </span>
          </button>
          <input ref={templateRef} type="file" accept="image/png,image/jpeg,.png,.jpg,.jpeg" hidden onChange={(event) => pickTemp(event.target.files?.[0])} />
        </section>
      </section>

      {people.length > 0 && (
        <section className="mb-4 rounded-[9px] border border-[#3f3f46] bg-[#18181b] px-5 pt-5 pb-3">
          <div className="mb-[15px] flex items-center justify-between gap-[14px]">
            <div>
              <h2 className="m-0 text-[17px] font-semibold">Participant list</h2>
            </div>
            <span className="whitespace-nowrap rounded-[20px] bg-[#27272a] px-[10px] py-[6px] text-[11px] text-[#d4d4d8]">{includedPeople.length} selected</span>
          </div>

          {duplicates > 0 && (
            <div className="mb-[10px] flex flex-wrap items-center gap-3 rounded-md bg-[#332b19] px-[11px] py-[9px] text-[12px] text-[#fcd34d]">
              <span>{duplicates} possible duplicate rows</span>
              <button className="cursor-pointer border-0 bg-transparent p-0 text-[12px] text-[#fbbf24] underline" onClick={() => setDupesIncluded(false)}>Exclude duplicates</button>
              <button className="cursor-pointer border-0 bg-transparent p-0 text-[12px] text-[#fbbf24] underline" onClick={() => setDupesIncluded(true)}>Include all</button>
            </div>
          )}

          <div className="max-h-[360px] overflow-auto">
            <table className="w-full border-collapse whitespace-nowrap text-[12px]">
              <thead>
                <tr>
                  {["", "Row", "Name", "Email", "Year", "Branch", "Note"].map((heading) => (
                    <th key={heading} className="sticky top-0 border-b border-[#3f3f46] bg-[#27272a] px-[10px] py-[9px] text-left font-semibold text-[#d4d4d8]">{heading}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {people.map((person) => (
                  <tr key={person.id} className={!person.included ? "bg-[#27272a] text-[#71717a]" : ""}>
                    <td className="border-b border-[#3f3f46] py-[9px] px-[10px]"><input className="accent-[#a1a1aa]" aria-label={`Include ${person.name}`} type="checkbox" checked={person.included} onChange={() => flipIncluded(person.id)} /></td>
                    <td className="border-b border-[#3f3f46] px-[10px] py-[9px]">{person.rowNumber}</td>
                    <td className="border-b border-[#3f3f46] px-[10px] py-[9px]">{person.name || "—"}</td>
                    <td className="border-b border-[#3f3f46] px-[10px] py-[9px]">{person.email || "—"}</td>
                    <td className="border-b border-[#3f3f46] px-[10px] py-[9px]">{person.year || "—"}</td>
                    <td className="border-b border-[#3f3f46] px-[10px] py-[9px]">{person.branch || "—"}</td>
                    <td className="border-b border-[#3f3f46] px-[10px] py-[9px]">{person.duplicate ? "Possible duplicate" : ""}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {template && (
        <section className="mb-4 rounded-[9px] border border-[#3f3f46] bg-[#18181b] p-5">
          <div className="mb-[15px]">
            <h2 className="m-0 text-[17px] font-semibold">Position the certificate details</h2>
            <p className="mt-[5px] text-[12px] leading-[1.45] text-[#a1a1aa]">
              Drag the text directly on the certificate to place it. Choose a field below to edit its appearance.
            </p>
          </div>

          <div className="grid grid-cols-[minmax(0,1.7fr)_minmax(220px,0.8fr)] items-start gap-[22px] max-[720px]:grid-cols-1">
            <div className="min-w-0">
              <div
                ref={previewRef}
                className="relative w-full overflow-hidden border border-[#52525b] bg-center bg-no-repeat [background-size:100%_100%] touch-none select-none"
                style={{
                  aspectRatio: `${template.width}/${template.height}`,
                  backgroundImage: `url(${template.data})`,
                  containerType: "inline-size",
                }}
                onPointerMove={dragField}
                onPointerUp={stopDragging}
                onPointerCancel={stopDragging}
                onPointerLeave={stopDragging}
              >
                {REQUIRED_FIELDS.filter((key) => selectedFields[key]).map((key) => (
                  <div
                    key={key}
                    className={`absolute cursor-grab whitespace-nowrap rounded px-2 py-1 active:cursor-grabbing [font-family:Arial,sans-serif] ${
                      field === key ? "outline outline-1 outline-dashed outline-[#2563eb] bg-white/30" : "hover:bg-white/20"
                    }`}
                    style={{
                      left: `${positions[key].x}%`,
                      top: `${positions[key].y}%`,
                      // Match the PDF's point size to the preview's actual width.
                      // A4 landscape is 841.89pt wide; portrait is 595.28pt wide.
                      fontSize: `calc(${positions[key].size * (template.width >= template.height ? 100 / 841.89 : 100 / 595.28)}cqw)`,
                      color: positions[key].color,
                      textAlign: positions[key].align,
                      transform: "translate(-50%, -50%)",
                      touchAction: "none",
                    }}
                    onPointerDown={(event) => startDragging(event, key)}
                  >
                    Sample {key}
                  </div>
                ))}
              </div>
              <small className="mt-2 block text-[11px] text-[#a1a1aa]">
                Tip: Click and drag each visible field to its desired position.
              </small>
            </div>

            <div className="rounded-[7px] border border-[#3f3f46] p-[14px]">
              <h3 className="mb-3 mt-0 text-[13px]">Fields to include</h3>
              {REQUIRED_FIELDS.map((key) => (
                <label className="my-[9px] flex items-center gap-2 text-[12px]" key={key}>
                  <input
                    className="accent-[#a1a1aa]"
                    type="checkbox"
                    checked={selectedFields[key]}
                    onChange={(event) => setSelectedFields((previous) => ({ ...previous, [key]: event.target.checked }))}
                  />
                  {fieldTitle(key)}
                </label>
              ))}

              <hr className="my-[14px] border-0 border-t border-[#3f3f46]" />

              <label className="mb-[5px] mt-[11px] block text-[11px] text-[#a1a1aa]">Edit field appearance</label>
              <select
                className="w-full rounded-[5px] border border-[#52525b] bg-[#09090b] px-2 py-[7px] text-[12px] text-[#e4e4e7]"
                value={field}
                onChange={(event) => setField(event.target.value)}
              >
                {REQUIRED_FIELDS.map((key) => <option value={key} key={key}>{fieldTitle(key)}</option>)}
              </select>

              <div className="mb-[5px] mt-[14px] flex items-center justify-between gap-2">
                <label className="block text-[11px] text-[#a1a1aa]" htmlFor="text-size">Text size</label>
                <output className="rounded bg-[#27272a] px-2 py-1 text-[11px] font-semibold tabular-nums text-[#e4e4e7]">
                  {activePosition.size} pt
                </output>
              </div>
              <input
                id="text-size"
                className="w-full accent-[#a1a1aa]"
                type="range"
                min="8"
                max="48"
                step="1"
                value={activePosition.size}
                onInput={(event) => moveField(field, "size", Number(event.currentTarget.value))}
                onChange={(event) => moveField(field, "size", Number(event.currentTarget.value))}
              />

              <label className="mb-[5px] mt-[14px] block text-[11px] text-[#a1a1aa]">Text alignment</label>
              <select
                className="w-full rounded-[5px] border border-[#52525b] bg-[#09090b] px-2 py-[7px] text-[12px] text-[#e4e4e7]"
                value={activePosition.align}
                onChange={(event) => moveField(field, "align", event.target.value)}
              >
                <option value="left">Left</option>
                <option value="center">Center</option>
                <option value="right">Right</option>
              </select>

              <label className="mb-[5px] mt-[14px] block text-[11px] text-[#a1a1aa]">Text colour</label>
              <input className="h-[30px] w-12 rounded border border-[#52525b] bg-[#09090b] p-[2px]" type="color" value={activePosition.color} onChange={(event) => moveField(field, "color", event.target.value)} />
            </div>
          </div>
        </section>
      )}

      <section className="mt-[3px] flex items-center justify-between gap-[18px] rounded-[9px] border border-[#3f3f46] bg-[#18181b] px-[19px] py-[17px] max-[720px]:flex-col max-[720px]:items-stretch">
        <div>
          <b className="text-[14px]">Create certificates</b>
          <p className="mt-1 text-[12px] text-[#a1a1aa]">
            {includedPeople.length} participant{includedPeople.length === 1 ? "" : "s"} selected · {template ? "Design uploaded" : "No design uploaded yet"}
          </p>
        </div>
        <button
          className="cursor-pointer rounded-md border-0 bg-[#e4e4e7] px-4 py-[11px] text-[13px] font-semibold text-[#18181b] hover:bg-[#d4d4d8] disabled:cursor-not-allowed disabled:bg-[#3f3f46] disabled:text-[#a1a1aa] max-[720px]:w-full"
          disabled={busy || !people.length || !template}
          onClick={makeZip}
        >
          {busy ? "Creating…" : "Create certificates"}
        </button>
      </section>

      {status && (
        <p className={`mt-3 text-[13px] ${status.startsWith("Created") ? "text-[#d4d4d8]" : "text-[#fbbf24]"}`} role="status">
          {status}
        </p>
      )}
    </main>
  );
}

createRoot(document.getElementById("root")).render(<CertificateMaker />);
