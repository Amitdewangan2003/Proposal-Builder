import { useState, useRef, useEffect } from "react";
import jspreadsheet from "jspreadsheet-ce";
import {
  Packer,
  Document,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  WidthType,
  AlignmentType,
  ShadingType,
  VerticalAlign,
} from "docx";
import html2canvas from "html2canvas";
import { jsPDF } from "jspdf";
import "jspreadsheet-ce/dist/jspreadsheet.css";

function TextColorPicker({
  type,
  onApply,
  editorRef,
  savedSelection,
  setSavedSelection,
}) {
  const [isOpen, setIsOpen] = useState(false);
  const pickerRef = useRef(null);
  const colors = [
    "#000000",
    "#434343",
    "#666666",
    "#999999",
    "#b7b7b7",
    "#cccccc",
    "#d9d9d9",
    "#efefef",
    "#f3f3f3",
    "#ffffff",
    "#980000",
    "#ff0000",
    "#ff9900",
    "#ffff00",
    "#00ff00",
    "#00ffff",
    "#4a86e8",
    "#0000ff",
    "#9900ff",
    "#ff00ff",
    "#e6b8af",
    "#f4cccc",
    "#fce5cd",
    "#fff2cc",
    "#d9ead3",
    "#d0e0e3",
    "#c9daf8",
    "#cfe2f3",
    "#d9d2e9",
    "#ead1dc",
    "#dd7e6b",
    "#ea9999",
    "#f9cb9c",
    "#ffe599",
    "#b6d7a8",
    "#a2c4c9",
    "#a4c2f4",
    "#9fc5e8",
    "#b4a7d6",
    "#d5a6bd",
  ];
  useEffect(() => {
    const h = (e) => {
      if (pickerRef.current && !pickerRef.current.contains(e.target))
        setIsOpen(false);
    };
    document.addEventListener("mousedown", h);
    return () => document.removeEventListener("mousedown", h);
  }, []);
  const applyColor = (color) => {
    if (editorRef.current) {
      editorRef.current.focus();
      const sel = window.getSelection();
      sel.removeAllRanges();
      if (savedSelection) {
        try {
          sel.addRange(savedSelection);
        } catch (e) {}
      }
      document.execCommand(
        type === "bg" ? "hiliteColor" : "foreColor",
        false,
        color,
      );
      if (sel.rangeCount > 0) setSavedSelection(sel.getRangeAt(0).cloneRange());
      if (onApply) onApply();
    }
    setIsOpen(false);
  };
  return (
    <div className="color-picker-wrapper" ref={pickerRef}>
      <button
        type="button"
        className="toolbar-btn"
        onMouseDown={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setIsOpen(!isOpen);
        }}
        title={type === "bg" ? "Background Color" : "Text Color"}
      >
        {type === "bg" ? "🎨" : "🔤"}
      </button>
      {isOpen && (
        <div className="color-dropdown">
          {colors.map((c) => (
            <button
              key={c}
              type="button"
              className="color-swatch"
              style={{ backgroundColor: c }}
              onMouseDown={(e) => {
                e.preventDefault();
                e.stopPropagation();
                applyColor(c);
              }}
            />
          ))}
        </div>
      )}
    </div>
  );
}

function TableColorPicker({ type, onApply }) {
  const [isOpen, setIsOpen] = useState(false);
  const pickerRef = useRef(null);
  const colors = [
    "#000000",
    "#434343",
    "#666666",
    "#999999",
    "#b7b7b7",
    "#cccccc",
    "#d9d9d9",
    "#efefef",
    "#f3f3f3",
    "#ffffff",
    "#980000",
    "#ff0000",
    "#ff9900",
    "#ffff00",
    "#00ff00",
    "#00ffff",
    "#4a86e8",
    "#0000ff",
    "#9900ff",
    "#ff00ff",
    "#e6b8af",
    "#f4cccc",
    "#fce5cd",
    "#fff2cc",
    "#d9ead3",
    "#d0e0e3",
    "#c9daf8",
    "#cfe2f3",
    "#d9d2e9",
    "#ead1dc",
    "#dd7e6b",
    "#ea9999",
    "#f9cb9c",
    "#ffe599",
    "#b6d7a8",
    "#a2c4c9",
    "#a4c2f4",
    "#9fc5e8",
    "#b4a7d6",
    "#d5a6bd",
  ];
  useEffect(() => {
    const h = (e) => {
      if (pickerRef.current && !pickerRef.current.contains(e.target))
        setIsOpen(false);
    };
    document.addEventListener("mousedown", h);
    return () => document.removeEventListener("mousedown", h);
  }, []);
  return (
    <div className="color-picker-wrapper" ref={pickerRef}>
      <button
        type="button"
        className="toolbar-btn"
        onClick={() => setIsOpen(!isOpen)}
        title={type === "bg" ? "Background Color" : "Text Color"}
      >
        {type === "bg" ? "🎨" : "🔤"}
      </button>
      {isOpen && (
        <div className="color-dropdown">
          {colors.map((c) => (
            <button
              key={c}
              type="button"
              className="color-swatch"
              style={{ backgroundColor: c }}
              onClick={() => {
                onApply(c);
                setIsOpen(false);
              }}
            />
          ))}
        </div>
      )}
    </div>
  );
}

function TextSection({
  section,
  onUpdate,
  onDelete,
  onMoveUp,
  onMoveDown,
  isFirst,
  isLast,
}) {
  const editorRef = useRef(null);
  const [savedSelection, setSavedSelection] = useState(null);
  const [isEditingTitle, setIsEditingTitle] = useState(false);

  useEffect(() => {
    if (
      editorRef.current &&
      editorRef.current.innerHTML !== (section.content || "")
    ) {
      editorRef.current.innerHTML = section.content || "";
    }
  }, [section.content]);

  const saveSelection = () => {
    const sel = window.getSelection();
    if (
      sel &&
      sel.rangeCount > 0 &&
      editorRef.current &&
      editorRef.current.contains(sel.anchorNode)
    ) {
      setSavedSelection(sel.getRangeAt(0).cloneRange());
    }
  };
  const restoreSelection = () => {
    if (!editorRef.current) return;
    editorRef.current.focus();
    if (savedSelection) {
      const sel = window.getSelection();
      sel.removeAllRanges();
      try {
        sel.addRange(savedSelection);
      } catch (e) {}
    }
  };
  const handleContentChange = () => {
    if (!editorRef.current) return;
    onUpdate({ ...section, content: editorRef.current.innerHTML });
  };
  const execCommand = (cmd, val = null) => {
    restoreSelection();
    document.execCommand(cmd, false, val);
    saveSelection();
    handleContentChange();
  };

  const exportSectionPDF = async () => {
    try {
      const sc = editorRef.current.closest(".section-card");
      const ctrl = sc.querySelectorAll(".section-controls, .toolbar");
      ctrl.forEach((el) => (el.style.display = "none"));
      const canvas = await html2canvas(sc, { scale: 2, useCORS: true });
      ctrl.forEach((el) => (el.style.display = ""));
      const pdf = new jsPDF("p", "mm", "a4");
      const pw = pdf.internal.pageSize.getWidth();
      const imgW = pw - 20,
        imgH = (canvas.height * imgW) / canvas.width;
      pdf.addImage(canvas.toDataURL("image/png"), "PNG", 10, 10, imgW, imgH);
      let h = imgH - (pdf.internal.pageSize.getHeight() - 10),
        pos = 10;
      while (h > 0) {
        pos = h - imgH;
        pdf.addPage();
        pdf.addImage(canvas.toDataURL("image/png"), "PNG", 10, pos, imgW, imgH);
        h -= pdf.internal.pageSize.getHeight() - 10;
      }
      pdf.save(`${section.title.replace(/[^a-z0-9]/gi, "_")}.pdf`);
    } catch (e) {
      console.error(e);
      alert("PDF export failed: " + e.message);
    }
  };
  const exportSectionWord = async () => {
    try {
      const ch = [
        new Paragraph({
          children: [
            new TextRun({ text: section.title, bold: true, size: 32 }),
          ],
          spacing: { after: 200 },
        }),
      ];
      const tmp = document.createElement("div");
      tmp.innerHTML = section.content || "";
      const txt = tmp.innerText || tmp.textContent || "";
      if (txt.trim())
        txt.split("\n").forEach((l) => {
          if (l.trim())
            ch.push(
              new Paragraph({ children: [new TextRun({ text: l, size: 22 })] }),
            );
        });
      const doc = new Document({
        sections: [{ properties: {}, children: ch }],
      });
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${section.title.replace(/[^a-z0-9]/gi, "_")}.docx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e) {
      console.error(e);
      alert("Word export failed: " + e.message);
    }
  };

  return (
    <div className="section-card">
      <div className="section-header">
        {isEditingTitle ? (
          <input
            type="text"
            className="title-input"
            value={section.title}
            onChange={(e) => onUpdate({ ...section, title: e.target.value })}
            onBlur={() => setIsEditingTitle(false)}
            onKeyDown={(e) => e.key === "Enter" && setIsEditingTitle(false)}
            autoFocus
          />
        ) : (
          <h3 className="section-title" onClick={() => setIsEditingTitle(true)}>
            {section.title}
          </h3>
        )}
        <div className="section-controls">
          <button
            onClick={exportSectionPDF}
            className="export-btn pdf-btn"
            title="Download as PDF"
          >
            📄 PDF
          </button>
          <button
            onClick={exportSectionWord}
            className="export-btn word-btn"
            title="Download as Word"
          >
            📝 Word
          </button>
          <button onClick={onMoveUp} disabled={isFirst} className="move-btn">
            ↑
          </button>
          <button onClick={onMoveDown} disabled={isLast} className="move-btn">
            ↓
          </button>
          <button onClick={onDelete} className="delete-btn">
            ✕
          </button>
        </div>
      </div>
      <div className="toolbar">
        <button
          type="button"
          className="toolbar-btn"
          onMouseDown={(e) => {
            e.preventDefault();
            execCommand("bold");
          }}
          title="Bold"
        >
          <b>B</b>
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onMouseDown={(e) => {
            e.preventDefault();
            execCommand("italic");
          }}
          title="Italic"
        >
          <i>I</i>
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onMouseDown={(e) => {
            e.preventDefault();
            execCommand("underline");
          }}
          title="Underline"
        >
          <u>U</u>
        </button>
        <span className="toolbar-divider">|</span>
        <button
          type="button"
          className="toolbar-btn"
          onMouseDown={(e) => {
            e.preventDefault();
            execCommand("justifyLeft");
          }}
          title="Align Left"
        >
          ⬅
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onMouseDown={(e) => {
            e.preventDefault();
            execCommand("justifyCenter");
          }}
          title="Align Center"
        >
          ⬌
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onMouseDown={(e) => {
            e.preventDefault();
            execCommand("justifyRight");
          }}
          title="Align Right"
        >
          ➡
        </button>
        <span className="toolbar-divider">|</span>
        <TextColorPicker
          type="bg"
          onApply={handleContentChange}
          editorRef={editorRef}
          savedSelection={savedSelection}
          setSavedSelection={setSavedSelection}
        />
        <TextColorPicker
          type="text"
          onApply={handleContentChange}
          editorRef={editorRef}
          savedSelection={savedSelection}
          setSavedSelection={setSavedSelection}
        />
      </div>
      <div
        ref={editorRef}
        className="text-editor"
        contentEditable
        suppressContentEditableWarning
        onInput={handleContentChange}
        onMouseUp={saveSelection}
        onKeyUp={saveSelection}
        data-placeholder="Start typing here..."
      />
    </div>
  );
}

function hideAllHeaders(container) {
  if (!container) return;

  container.querySelectorAll("thead").forEach((el) => {
    el.style.display = "none";
  });

  container.querySelectorAll("table colgroup col:first-child").forEach((el) => {
    el.style.display = "none";
    el.style.width = "0";
  });

  container.querySelectorAll("tbody tr td:first-child").forEach((el) => {
    el.style.display = "none";
    el.style.width = "0";
    el.style.minWidth = "0";
    el.style.maxWidth = "0";
    el.style.padding = "0";
    el.style.border = "none";
  });
}

function TableSection({
  section,
  onUpdate,
  onDelete,
  onMoveUp,
  onMoveDown,
  isFirst,
  isLast,
}) {
  const containerRef = useRef(null);
  const spreadsheetRef = useRef(null);
  const resizeCleanupRef = useRef(null);
  const [selectedCells, setSelectedCells] = useState(null);
  const [isEditingTitle, setIsEditingTitle] = useState(false);

  const buildOptions = (cols, data) => ({
    data,
    columns: Array(cols)
      .fill(null)
      .map(() => ({
        title: "",
        width: 120,
        wordWrap: true,
      })),
    minDimensions: [cols, section.rows],
    wordWrap: true,
    allowInsertColumn: false,
    allowDeleteColumn: false,
    columnDrag: false,
    columnResize: true,
    defaultColWidth: 120,
    columnSorting: false,
    tableOverflow: true,
    tableWidth: "100%",
    onchange: () => {
      if (spreadsheetRef.current) {
        const currentData = spreadsheetRef.current.getData();
        const cleanData = currentData.map((row) => {
          const trimmedRow = row.slice(0, cols);
          while (trimmedRow.length < cols) {
            trimmedRow.push("");
          }
          return trimmedRow;
        });
        onUpdate({ ...section, data: cleanData });
      }
    },
    onselection: (_inst, x1, y1, x2, y2) => {
      if (x1 < cols && x2 < cols) {
        setSelectedCells({ x1, y1, x2, y2 });
      } else {
        setSelectedCells(null);
      }
    },
  });

  const getSelectedCells = () => {
    if (!containerRef.current || !spreadsheetRef.current) return [];

    const cells = [];

    // Method 1: Use jspreadsheet's selection highlighting
    const highlighted = containerRef.current.querySelectorAll(
      "td.highlight, td.selected",
    );
    if (highlighted.length > 0) {
      highlighted.forEach((td) => {
        const x = parseInt(td.getAttribute("data-x") || "0");
        const y = parseInt(td.getAttribute("data-y") || "0");
        if (!isNaN(x) && x < section.cols && !isNaN(y)) {
          cells.push({
            td,
            cellName: `${String.fromCharCode(65 + x)}${y + 1}`,
          });
        }
      });
    }
    // Method 2: Fallback to selectedCells state
    else if (selectedCells) {
      for (let y = selectedCells.y1; y <= selectedCells.y2; y++) {
        for (
          let x = selectedCells.x1;
          x <= selectedCells.x2 && x < section.cols;
          x++
        ) {
          const td = containerRef.current.querySelector(
            `td[data-x="${x}"][data-y="${y}"]`,
          );
          if (td) {
            cells.push({
              td,
              cellName: `${String.fromCharCode(65 + x)}${y + 1}`,
            });
          }
        }
      }
    }

    return cells;
  };

  const applyStyle = (prop, val, toggle = false) => {
    const cells = getSelectedCells();
    if (cells.length === 0) {
      // If no cells selected, style the currently focused cell
      const activeCell = containerRef.current?.querySelector(
        "td.edition, td[contenteditable='true']",
      );
      if (activeCell) {
        const x = parseInt(activeCell.getAttribute("data-x") || "0");
        if (!isNaN(x) && x < section.cols) {
          activeCell.style[prop] = toggle
            ? activeCell.style[prop] === val
              ? ""
              : val
            : val;
        }
      }
      return;
    }

    cells.forEach(({ td }) => {
      if (td) {
        td.style[prop] = toggle ? (td.style[prop] === val ? "" : val) : val;
      }
    });
  };

  const setupColumnResize = () => {
    if (!containerRef.current) return;
    const container = containerRef.current;
    let resizing = false,
      startX = 0,
      startW = 0,
      resizerTd = null,
      colIndex = -1;

    const onMouseMove = (e) => {
      if (!resizing || !resizerTd || colIndex === -1) return;
      e.preventDefault();
      const dx = e.clientX - startX;
      const nw = Math.max(40, startW + dx);

      const allCells = container.querySelectorAll(`td[data-x="${colIndex}"]`);
      allCells.forEach((cell) => {
        cell.style.width = `${nw}px`;
        cell.style.minWidth = `${nw}px`;
        cell.style.maxWidth = `${nw}px`;
      });

      const cols = container.querySelectorAll("colgroup col");
      if (cols[colIndex + 1]) {
        cols[colIndex + 1].style.width = `${nw}px`;
      }
    };

    const onMouseUp = () => {
      if (resizing && resizerTd) {
        resizerTd.classList.remove("col-resizing");
      }
      resizing = false;
      resizerTd = null;
      colIndex = -1;
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
    };

    const handleMouseMove = (td, e) => {
      if (resizing) return;
      const r = td.getBoundingClientRect();
      const isNearRightEdge = e.clientX > r.right - 8;
      td.style.cursor = isNearRightEdge ? "col-resize" : "";
    };

    const handleMouseDown = (td, e) => {
      const r = td.getBoundingClientRect();
      const isNearRightEdge = e.clientX > r.right - 8;

      if (isNearRightEdge) {
        const dataX = parseInt(td.getAttribute("data-x") || "0");
        if (!isNaN(dataX) && dataX < section.cols) {
          resizing = true;
          resizerTd = td;
          colIndex = dataX;
          startX = e.clientX;
          startW = td.getBoundingClientRect().width;
          td.classList.add("col-resizing");
          document.body.style.cursor = "col-resize";
          document.body.style.userSelect = "none";
          e.preventDefault();
          e.stopPropagation();
        }
      }
    };

    document.addEventListener("mousemove", onMouseMove);
    document.addEventListener("mouseup", onMouseUp);

    const attach = () => {
      const cells = container.querySelectorAll("tbody td");
      cells.forEach((td) => {
        const dataX = parseInt(td.getAttribute("data-x") || "0");
        if (
          !isNaN(dataX) &&
          dataX < section.cols &&
          !td.classList.contains("jexcel_row")
        ) {
          td._handleMove = (e) => handleMouseMove(td, e);
          td._handleDown = (e) => handleMouseDown(td, e);
          td.addEventListener("mousemove", td._handleMove);
          td.addEventListener("mousedown", td._handleDown);
        }
      });
    };

    attach();

    const mo = new MutationObserver(attach);
    mo.observe(container, { childList: true, subtree: true });

    return () => {
      document.removeEventListener("mousemove", onMouseMove);
      document.removeEventListener("mouseup", onMouseUp);
      mo.disconnect();
      const cells = container.querySelectorAll("tbody td");
      cells.forEach((td) => {
        if (td._handleMove) td.removeEventListener("mousemove", td._handleMove);
        if (td._handleDown) td.removeEventListener("mousedown", td._handleDown);
      });
    };
  };

  const setupRowResize = () => {
    if (!containerRef.current) return;
    const container = containerRef.current;
    let resizing = false,
      startY = 0,
      startH = 0,
      resizerTr = null;

    const onMouseMove = (e) => {
      if (!resizing || !resizerTr) return;
      e.preventDefault();
      const dy = e.clientY - startY;
      const nh = Math.max(25, startH + dy);
      resizerTr.style.height = `${nh}px`;
    };

    const onMouseUp = () => {
      resizing = false;
      resizerTr = null;
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
    };

    const handleMouseMove = (td, e) => {
      if (resizing) return;
      const r = td.getBoundingClientRect();
      const isNearBottom = e.clientY > r.bottom - 8;
      const isNearRight = e.clientX > r.right - 8;

      if (isNearBottom && !isNearRight) {
        td.style.cursor = "row-resize";
      } else if (!isNearRight) {
        td.style.cursor = "";
      }
    };

    const handleMouseDown = (td, e) => {
      const r = td.getBoundingClientRect();
      const isNearBottom = e.clientY > r.bottom - 8;
      const isNearRight = e.clientX > r.right - 8;

      if (isNearBottom && !isNearRight) {
        resizing = true;
        resizerTr = td.closest("tr");
        startY = e.clientY;
        startH = resizerTr.getBoundingClientRect().height;
        document.body.style.cursor = "row-resize";
        document.body.style.userSelect = "none";
        e.preventDefault();
        e.stopPropagation();
      }
    };

    document.addEventListener("mousemove", onMouseMove);
    document.addEventListener("mouseup", onMouseUp);

    const attach = () => {
      const cells = container.querySelectorAll("tbody td");
      cells.forEach((td) => {
        const dataX = parseInt(td.getAttribute("data-x") || "0");
        if (!isNaN(dataX) && dataX < section.cols) {
          td._rowMove = (e) => handleMouseMove(td, e);
          td._rowDown = (e) => handleMouseDown(td, e);
          td.addEventListener("mousemove", td._rowMove);
          td.addEventListener("mousedown", td._rowDown);
        }
      });
    };

    attach();

    const mo = new MutationObserver(attach);
    mo.observe(container, { childList: true, subtree: true });

    return () => {
      document.removeEventListener("mousemove", onMouseMove);
      document.removeEventListener("mouseup", onMouseUp);
      mo.disconnect();
      const cells = container.querySelectorAll("tbody td");
      cells.forEach((td) => {
        if (td._rowMove) td.removeEventListener("mousemove", td._rowMove);
        if (td._rowDown) td.removeEventListener("mousedown", td._rowDown);
      });
    };
  };

  const destroySheet = () => {
    if (resizeCleanupRef.current) {
      resizeCleanupRef.current();
      resizeCleanupRef.current = null;
    }
    if (spreadsheetRef.current?.destroy) {
      try {
        spreadsheetRef.current.destroy();
      } catch (e) {
        console.error("Destroy error:", e);
      }
      spreadsheetRef.current = null;
    }
    if (containerRef.current) {
      containerRef.current.innerHTML = "";
    }
  };

  const createSheet = (cols, data) => {
    destroySheet();
    if (!containerRef.current) return;

    const cleanData = data.map((row) => {
      const newRow = (row || []).slice(0, cols);
      while (newRow.length < cols) {
        newRow.push("");
      }
      return newRow;
    });

    spreadsheetRef.current = jspreadsheet(
      containerRef.current,
      buildOptions(cols, cleanData),
    );

    setTimeout(() => {
      hideAllHeaders(containerRef.current);
      resizeCleanupRef.current = setupColumnResize();
      setupRowResize();
    }, 100);
  };

  useEffect(() => {
    const data =
      section.data ||
      Array(section.rows)
        .fill(null)
        .map(() => Array(section.cols).fill(""));
    createSheet(section.cols, data);
    return destroySheet;
  }, [section.cols, section.rows]);

  const handleMerge = () => {
    if (!spreadsheetRef.current || !selectedCells) {
      alert("Please select cells to merge");
      return;
    }

    const { x1, y1, x2, y2 } = selectedCells;

    if (x2 >= section.cols) {
      alert("Cannot merge beyond table columns");
      return;
    }

    if (x1 === x2 && y1 === y2) {
      alert("Please select more than one cell to merge");
      return;
    }

    try {
      const allValues = [];
      for (let row = y1; row <= y2; row++) {
        for (let col = x1; col <= x2; col++) {
          const cellValue = spreadsheetRef.current.getValueFromCoords(col, row);
          if (cellValue && cellValue.toString().trim()) {
            allValues.push(cellValue.toString().trim());
          }
        }
      }

      const mergedValue = allValues.join(" ");

      const mainCell = `${String.fromCharCode(65 + x1)}${y1 + 1}`;
      spreadsheetRef.current.setValueFromCoords(x1, y1, mergedValue);

      const colSpan = x2 - x1 + 1;
      const rowSpan = y2 - y1 + 1;
      spreadsheetRef.current.setMerge(mainCell, colSpan, rowSpan);

      if (spreadsheetRef.current) {
        const currentData = spreadsheetRef.current.getData();
        onUpdate({ ...section, data: currentData });
      }
    } catch (e) {
      console.error("Merge failed:", e);
      alert("Failed to merge cells. Please try again.");
    }
  };

  const handleUnmerge = () => {
    if (!spreadsheetRef.current || !selectedCells) {
      alert("Please select merged cells to unmerge");
      return;
    }

    try {
      const { x1, y1, x2, y2 } = selectedCells;

      const mergedValue = spreadsheetRef.current.getValueFromCoords(x1, y1);

      let unmergedAny = false;

      for (let row = y1; row <= y2; row++) {
        for (let col = x1; col <= x2; col++) {
          const cellName = `${String.fromCharCode(65 + col)}${row + 1}`;
          try {
            spreadsheetRef.current.removeMerge(cellName);
            unmergedAny = true;

            if (col === x1 && row === y1 && mergedValue) {
              spreadsheetRef.current.setValueFromCoords(col, row, mergedValue);
            }
          } catch (e) {}
        }
      }

      if (!unmergedAny) {
        alert("No merged cells found in selection");
      }

      if (spreadsheetRef.current) {
        const currentData = spreadsheetRef.current.getData();
        onUpdate({ ...section, data: currentData });
      }
    } catch (e) {
      console.error("Unmerge failed:", e);
      alert("Failed to unmerge cells. Please try again.");
    }
  };

  const handleAddRow = () => {
    if (!spreadsheetRef.current) return;
    try {
      selectedCells
        ? spreadsheetRef.current.insertRow(1, selectedCells.y2)
        : spreadsheetRef.current.insertRow();
      setTimeout(() => hideAllHeaders(containerRef.current), 100);
    } catch (e) {
      console.error("Add row failed:", e);
    }
  };

  const handleRemoveRow = () => {
    if (!spreadsheetRef.current) return;
    try {
      if (selectedCells) {
        spreadsheetRef.current.deleteRow(
          selectedCells.y1,
          selectedCells.y2 - selectedCells.y1 + 1,
        );
        setSelectedCells(null);
      } else {
        const d = spreadsheetRef.current.getData();
        if (d?.length > 0) spreadsheetRef.current.deleteRow(d.length - 1, 1);
      }
      setTimeout(() => hideAllHeaders(containerRef.current), 100);
    } catch (e) {
      console.error("Remove row failed:", e);
    }
  };

  const handleAddColumn = () => {
    if (section.cols >= 6) return;
    const data = spreadsheetRef.current?.getData() || section.data;
    const newData = data.map((row) => [
      ...(row.slice(0, section.cols) || []),
      "",
    ]);
    const newCols = section.cols + 1;
    onUpdate({ ...section, cols: newCols, data: newData });
  };

  const handleRemoveColumn = () => {
    if (section.cols <= 1) return;
    const data = spreadsheetRef.current?.getData() || section.data;
    const newData = data.map((row) => row.slice(0, section.cols - 1));
    const newCols = section.cols - 1;
    setSelectedCells(null);
    onUpdate({ ...section, cols: newCols, data: newData });
  };

  const exportSectionPDF = async () => {
    try {
      const sc = containerRef.current.closest(".section-card");
      const ctrl = sc.querySelectorAll(".section-controls, .toolbar");
      ctrl.forEach((el) => (el.style.display = "none"));
      const canvas = await html2canvas(sc, { scale: 2, useCORS: true });
      ctrl.forEach((el) => (el.style.display = ""));
      const pdf = new jsPDF("p", "mm", "a4");
      const pw = pdf.internal.pageSize.getWidth();
      const imgW = pw - 20,
        imgH = (canvas.height * imgW) / canvas.width;
      pdf.addImage(canvas.toDataURL("image/png"), "PNG", 10, 10, imgW, imgH);
      let h = imgH - (pdf.internal.pageSize.getHeight() - 10),
        pos = 10;
      while (h > 0) {
        pos = h - imgH;
        pdf.addPage();
        pdf.addImage(canvas.toDataURL("image/png"), "PNG", 10, pos, imgW, imgH);
        h -= pdf.internal.pageSize.getHeight() - 10;
      }
      pdf.save(`${section.title.replace(/[^a-z0-9]/gi, "_")}.pdf`);
    } catch (e) {
      console.error(e);
      alert("PDF export failed: " + e.message);
    }
  };

  const exportSectionWord = async () => {
    try {
      if (!spreadsheetRef.current) {
        alert("No data");
        return;
      }
      const data = spreadsheetRef.current.getData(),
        cols = section.cols;
      const ch = (h) =>
        new TableCell({
          children: [
            new Paragraph({
              children: [
                new TextRun({ text: h, bold: true, color: "FFFFFF", size: 22 }),
              ],
              alignment: AlignmentType.CENTER,
            }),
          ],
          shading: { fill: "4285F4", type: ShadingType.SOLID, color: "4285F4" },
          width: { size: 100 / cols, type: WidthType.PERCENTAGE },
        });
      const hc = Array.from({ length: cols }, (_, i) =>
        ch(String.fromCharCode(65 + i)),
      );
      const dr = data.map(
        (row, ri) =>
          new TableRow({
            children: Array.from(
              { length: cols },
              (_, c) =>
                new TableCell({
                  children: [
                    new Paragraph({
                      children: [
                        new TextRun({ text: String(row[c] || ""), size: 22 }),
                      ],
                    }),
                  ],
                  shading:
                    ri % 2 === 0
                      ? {
                          fill: "F5F5F5",
                          type: ShadingType.SOLID,
                          color: "F5F5F5",
                        }
                      : {
                          fill: "FFFFFF",
                          type: ShadingType.SOLID,
                          color: "FFFFFF",
                        },
                  width: { size: 100 / cols, type: WidthType.PERCENTAGE },
                }),
            ),
          }),
      );
      const doc = new Document({
        sections: [
          {
            properties: {},
            children: [
              new Paragraph({
                children: [
                  new TextRun({ text: section.title, bold: true, size: 32 }),
                ],
                spacing: { after: 200 },
              }),
              new Table({
                rows: [new TableRow({ children: hc }), ...dr],
                width: { size: 100, type: WidthType.PERCENTAGE },
              }),
            ],
          },
        ],
      });
      const blob = await Packer.toBlob(doc),
        url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${section.title.replace(/[^a-z0-9]/gi, "_")}.docx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e) {
      console.error(e);
      alert("Word export failed: " + e.message);
    }
  };

  return (
    <div className="section-card">
      <div className="section-header">
        {isEditingTitle ? (
          <input
            type="text"
            className="title-input"
            value={section.title}
            onChange={(e) => onUpdate({ ...section, title: e.target.value })}
            onBlur={() => setIsEditingTitle(false)}
            onKeyDown={(e) => e.key === "Enter" && setIsEditingTitle(false)}
            autoFocus
          />
        ) : (
          <h3 className="section-title" onClick={() => setIsEditingTitle(true)}>
            {section.title}
          </h3>
        )}
        <div className="section-controls">
          <button
            onClick={exportSectionPDF}
            className="export-btn pdf-btn"
            title="Download as PDF"
          >
            📄 PDF
          </button>
          <button
            onClick={exportSectionWord}
            className="export-btn word-btn"
            title="Download as Word"
          >
            📝 Word
          </button>
          <button onClick={onMoveUp} disabled={isFirst} className="move-btn">
            ↑
          </button>
          <button onClick={onMoveDown} disabled={isLast} className="move-btn">
            ↓
          </button>
          <button onClick={onDelete} className="delete-btn">
            ✕
          </button>
        </div>
      </div>

      <div className="toolbar">
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("fontWeight", "bold", true)}
          title="Bold"
        >
          <b>B</b>
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("fontStyle", "italic", true)}
          title="Italic"
        >
          <i>I</i>
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("textDecoration", "underline", true)}
          title="Underline"
        >
          <u>U</u>
        </button>
        <span className="toolbar-divider">|</span>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("textAlign", "left")}
          title="Align Left"
        >
          ⬅
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("textAlign", "center")}
          title="Align Center"
        >
          ⬌
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("textAlign", "right")}
          title="Align Right"
        >
          ➡
        </button>
        <span className="toolbar-divider">|</span>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("verticalAlign", "top")}
          title="Align Top"
        >
          ⬆
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("verticalAlign", "middle")}
          title="Align Middle"
        >
          ↕
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={() => applyStyle("verticalAlign", "bottom")}
          title="Align Bottom"
        >
          ⬇
        </button>
        <span className="toolbar-divider">|</span>
        <TableColorPicker
          type="bg"
          onApply={(c) => applyStyle("backgroundColor", c)}
        />
        <TableColorPicker type="text" onApply={(c) => applyStyle("color", c)} />
        <span className="toolbar-divider">|</span>
        <button
          type="button"
          className="toolbar-btn"
          onClick={handleMerge}
          title="Merge Cells"
        >
          ⧉ Merge
        </button>
        <button
          type="button"
          className="toolbar-btn"
          onClick={handleUnmerge}
          title="Unmerge Cells"
        >
          ⊞ Unmerge
        </button>
        <span className="toolbar-divider">|</span>
        <button className="toolbar-btn" onClick={handleAddRow} title="Add Row">
          ➕ Row
        </button>
        <button
          className="toolbar-btn"
          onClick={handleRemoveRow}
          title="Remove Row"
        >
          ➖ Row
        </button>
        <button
          type="button"
          className={`toolbar-btn ${section.cols >= 6 ? "disabled" : ""}`}
          onClick={handleAddColumn}
          disabled={section.cols >= 6}
          title={section.cols >= 6 ? "Max 6 columns" : "Add Column"}
        >
          ➕ Column
        </button>
        <button
          type="button"
          className={`toolbar-btn ${section.cols <= 1 ? "disabled" : ""}`}
          onClick={handleRemoveColumn}
          disabled={section.cols <= 1}
          title={section.cols <= 1 ? "Need at least 1 column" : "Remove Column"}
        >
          ➖ Column
        </button>
      </div>

      <div ref={containerRef} className="spreadsheet-container" />
    </div>
  );
}

function TableSetupModal({ onClose, onCreate }) {
  const [cols, setCols] = useState(3);
  const [rows, setRows] = useState(5);
  const handleCreate = () => {
    onCreate({ cols: Math.min(cols, 6), rows });
    onClose();
  };
  const pc = Math.min(cols, 6);
  const ch = Array.from({ length: pc }, (_, i) => String.fromCharCode(65 + i));
  return (
    <div className="modal-overlay">
      <div className="modal">
        <h2>Create Table</h2>
        <div className="form-group">
          <label>Columns (max 6):</label>
          <input
            type="number"
            min="1"
            max="6"
            value={cols}
            onChange={(e) =>
              setCols(Math.min(6, Math.max(1, parseInt(e.target.value) || 1)))
            }
          />
        </div>
        <div className="form-group">
          <label>Rows:</label>
          <input
            type="number"
            min="1"
            max="100"
            value={rows}
            onChange={(e) =>
              setRows(Math.max(1, parseInt(e.target.value) || 1))
            }
          />
        </div>
        <div className="preview-section">
          <h4>Preview:</h4>
          <div className="preview-table-wrapper">
            <table className="preview-table">
              <thead>
                <tr>
                  {ch.map((h) => (
                    <th key={h}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {Array.from({ length: Math.min(rows, 5) }, (_, r) => (
                  <tr key={r}>
                    {ch.map((_, c) => (
                      <td key={c}></td>
                    ))}
                  </tr>
                ))}
                {rows > 5 && (
                  <tr>
                    <td
                      colSpan={pc}
                      style={{ textAlign: "center", color: "#888" }}
                    >
                      ... {rows - 5} more rows
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose} className="btn-cancel">
            Cancel
          </button>
          <button onClick={handleCreate} className="btn-create">
            Create Table
          </button>
        </div>
      </div>
    </div>
  );
}

export default function App() {
  const [sections, setSections] = useState([]);
  const [proposalTitle, setProposalTitle] = useState("");
  const [showTableModal, setShowTableModal] = useState(false);
  const [isEditingTitle, setIsEditingTitle] = useState(false);

  const addTextSection = () =>
    setSections((p) => [
      ...p,
      { id: Date.now(), type: "text", title: "Text Section", content: "" },
    ]);
  const addTableSection = ({ cols, rows }) =>
    setSections((p) => [
      ...p,
      {
        id: Date.now(),
        type: "table",
        title: "Table Section",
        cols,
        rows,
        data: Array(rows)
          .fill(null)
          .map(() => Array(cols).fill("")),
      },
    ]);
  const updateSection = (u) =>
    setSections((p) => p.map((s) => (s.id === u.id ? u : s)));
  const deleteSection = (id) =>
    setSections((p) => p.filter((s) => s.id !== id));
  const moveSection = (i, d) => {
    setSections((p) => {
      const n = [...p];
      const ni = i + d;
      if (ni >= 0 && ni < n.length) [n[i], n[ni]] = [n[ni], n[i]];
      return n;
    });
  };

  const exportAllPDF = async () => {
    try {
      document
        .querySelectorAll(".header-right, .section-controls, .toolbar")
        .forEach((el) => (el.style.display = "none"));
      const app = document.querySelector(".app"),
        op = app.style.padding;
      app.style.padding = "20px";
      const canvas = await html2canvas(app, { scale: 2, useCORS: true });
      app.style.padding = op;
      document
        .querySelectorAll(".header-right, .section-controls, .toolbar")
        .forEach((el) => (el.style.display = ""));
      const pdf = new jsPDF("p", "mm", "a4"),
        pw = pdf.internal.pageSize.getWidth();
      const imgW = pw,
        imgH = (canvas.height * imgW) / canvas.width;
      pdf.addImage(canvas.toDataURL("image/png"), "PNG", 0, 0, imgW, imgH);
      let h = imgH - pdf.internal.pageSize.getHeight(),
        pos = 0;
      while (h > 0) {
        pos = h - imgH;
        pdf.addPage();
        pdf.addImage(canvas.toDataURL("image/png"), "PNG", 0, pos, imgW, imgH);
        h -= pdf.internal.pageSize.getHeight();
      }
      pdf.save(`${proposalTitle.replace(/[^a-z0-9]/gi, "_")}.pdf`);
    } catch (e) {
      console.error(e);
      alert(e.message);
    }
  };

  const exportAllWord = async () => {
    try {
      const ch = [
        new Paragraph({
          children: [
            new TextRun({ text: proposalTitle, bold: true, size: 48 }),
          ],
          spacing: { after: 400 },
        }),
      ];
      for (const sec of sections) {
        ch.push(
          new Paragraph({
            children: [new TextRun({ text: sec.title, bold: true, size: 32 })],
            spacing: { before: 300, after: 200 },
          }),
        );
        if (sec.type === "text") {
          const tmp = document.createElement("div");
          tmp.innerHTML = sec.content || "";
          const txt = tmp.innerText || tmp.textContent || "";
          if (txt.trim())
            txt.split("\n").forEach((l) => {
              if (l.trim())
                ch.push(
                  new Paragraph({
                    children: [new TextRun({ text: l, size: 22 })],
                  }),
                );
            });
        } else {
          const data = sec.data || [],
            cols = sec.cols;
          const hc = Array.from(
            { length: cols },
            (_, i) =>
              new TableCell({
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: String.fromCharCode(65 + i),
                        bold: true,
                        color: "FFFFFF",
                        size: 22,
                      }),
                    ],
                    alignment: AlignmentType.CENTER,
                  }),
                ],
                shading: {
                  fill: "4285F4",
                  type: ShadingType.SOLID,
                  color: "4285F4",
                },
                width: { size: 100 / cols, type: WidthType.PERCENTAGE },
              }),
          );
          const dr = data.map(
            (row, ri) =>
              new TableRow({
                children: Array.from(
                  { length: cols },
                  (_, c) =>
                    new TableCell({
                      children: [
                        new Paragraph({
                          children: [
                            new TextRun({
                              text: String(row[c] || ""),
                              size: 22,
                            }),
                          ],
                        }),
                      ],
                      shading:
                        ri % 2 === 0
                          ? {
                              fill: "F5F5F5",
                              type: ShadingType.SOLID,
                              color: "F5F5F5",
                            }
                          : {
                              fill: "FFFFFF",
                              type: ShadingType.SOLID,
                              color: "FFFFFF",
                            },
                      width: { size: 100 / cols, type: WidthType.PERCENTAGE },
                    }),
                ),
              }),
          );
          ch.push(
            new Table({
              rows: [new TableRow({ children: hc }), ...dr],
              width: { size: 100, type: WidthType.PERCENTAGE },
            }),
          );
        }
      }
      const doc = new Document({
        sections: [{ properties: {}, children: ch }],
      });
      const blob = await Packer.toBlob(doc),
        url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${proposalTitle.replace(/[^a-z0-9]/gi, "_")}.docx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e) {
      console.error(e);
      alert(e.message);
    }
  };

  return (
    <div className="app">
      <header className="header">
        <div className="header-left">
          {isEditingTitle ? (
            <input
              type="text"
              className="proposal-title-input"
              value={proposalTitle}
              onChange={(e) => setProposalTitle(e.target.value)}
              onBlur={() => setIsEditingTitle(false)}
              onKeyDown={(e) => e.key === "Enter" && setIsEditingTitle(false)}
              autoFocus
            />
          ) : (
            <h1
              className="proposal-title"
              onClick={() => setIsEditingTitle(true)}
            >
              {proposalTitle}
            </h1>
          )}
        </div>
        <div className="header-right">
          <button onClick={addTextSection} className="btn-add">
            + Add Text
          </button>
          <button onClick={() => setShowTableModal(true)} className="btn-add">
            + Add Table
          </button>
          <button onClick={exportAllPDF} className="btn-export">
            📄 Export All PDF
          </button>
          <button onClick={exportAllWord} className="btn-export">
            📝 Export All Word
          </button>
        </div>
      </header>
      <main className="main">
        {sections.length === 0 ? (
          <div className="empty-state">
            <h2>No sections yet</h2>
            <p>
              Click "Add Text" or "Add Table" to start building your proposal.
            </p>
          </div>
        ) : (
          sections.map((sec, i) =>
            sec.type === "text" ? (
              <TextSection
                key={sec.id}
                section={sec}
                onUpdate={updateSection}
                onDelete={() => deleteSection(sec.id)}
                onMoveUp={() => moveSection(i, -1)}
                onMoveDown={() => moveSection(i, 1)}
                isFirst={i === 0}
                isLast={i === sections.length - 1}
              />
            ) : (
              <TableSection
                key={sec.id}
                section={sec}
                onUpdate={updateSection}
                onDelete={() => deleteSection(sec.id)}
                onMoveUp={() => moveSection(i, -1)}
                onMoveDown={() => moveSection(i, 1)}
                isFirst={i === 0}
                isLast={i === sections.length - 1}
              />
            ),
          )
        )}
      </main>
      {showTableModal && (
        <TableSetupModal
          onClose={() => setShowTableModal(false)}
          onCreate={addTableSection}
        />
      )}
    </div>
  );
}
