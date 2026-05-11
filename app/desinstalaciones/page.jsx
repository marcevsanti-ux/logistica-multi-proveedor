"use client";

import { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import { createClient } from "@supabase/supabase-js";

const VERSION = "v1.2.2-FULL-LOAD-SELECT-EXPORT";

const supabase = createClient(
  process.env.NEXT_PUBLIC_SUPABASE_URL,
  process.env.NEXT_PUBLIC_SUPABASE_ANON_KEY
);

export default function Page() {
  const [rows, setRows] = useState([]);
  const [estado, setEstado] = useState("Todos");
  const [provincia, setProvincia] = useState("Todas");
  const [ciudad, setCiudad] = useState("Todas");
  const [selected, setSelected] = useState([]);

  useEffect(() => {
    cargar();
  }, []);

  async function cargar() {
    try {
      let allData = [];
      let from = 0;
      const batch = 1000;
      let keepLoading = true;

      while (keepLoading) {
        const { data, error } = await supabase
          .from("desinstalaciones_dashboard")
          .select("*")
          .order("ot")
          .range(from, from + batch - 1);

        if (error) {
          console.error(error);
          alert("Error cargando datos");
          return;
        }

        if (data && data.length > 0) {
          allData = [...allData, ...data];
          from += batch;

          if (data.length < batch) {
            keepLoading = false;
          }
        } else {
          keepLoading = false;
        }
      }

      setRows(allData);
    } catch (err) {
      console.error(err);
      alert("Error general cargando datos");
    }
  }

  function txt(v) {
    if (v === null || v === undefined) return "";
    return String(v).trim();
  }

  function get(row, names) {
    for (const n of names) {
      if (row[n] !== undefined) return row[n];
    }
    return "";
  }

  async function importarExcel(e) {
    try {
      const file = e.target.files[0];
      if (!file) return;

      const buffer = await file.arrayBuffer();

      const workbook = XLSX.read(buffer, {
        type: "array",
        cellDates: false,
      });

      const sheet = workbook.Sheets[workbook.SheetNames[0]];

      const matrix = XLSX.utils.sheet_to_json(sheet, {
        defval: "",
      });

      const registros = matrix.map((row) => ({
        ot: txt(
          get(row, [
            "Número de orden de trabajo",
            "Numero de orden de trabajo",
            "OT",
          ])
        ),

        estado:
          txt(
            get(row, [
              "Estado",
            ])
          ) || "Pendiente",

        comercio: txt(
          get(row, [
            "Nombre del comercio",
            "Comercio",
          ])
        ),

        cuenta: txt(
          get(row, [
            "Cuenta",
            "Nombre de la cuenta",
          ])
        ),

        cuit: txt(
          get(row, [
            "CUIT",
            "Cuit",
          ])
        ),

        contacto: txt(
          get(row, [
            "Contacto",
          ])
        ),

        direccion: txt(
          get(row, [
            "Dirección de envío",
            "Direccion de envio",
            "direccion_envio_calle",
            "Dirección",
            "Direccion",
          ])
        ),

        ciudad: txt(
          get(row, [
            "Dirección de envío (Ciudad)",
            "direccion_envio_ciudad",
            "Ciudad",
          ])
        ),

        provincia: txt(
          get(row, [
            "Dirección de envío (Estado/Provincia)",
            "direccion_envio_provincia",
            "Provincia",
          ])
        ),

        cp: txt(
          get(row, [
            "Dirección de envío (Código postal/ZIP)",
            "direccion_envio_cp",
            "CP",
          ])
        ),

        motivo: txt(
          get(row, [
            "Motivo de desinstalación",
          ])
        ),

        logistica: txt(
          get(row, [
            "Logística",
            "Logistica",
          ])
        ),
      }));

      const chunks = [];

      for (let i = 0; i < registros.length; i += 500) {
        chunks.push(registros.slice(i, i + 500));
      }

      for (const chunk of chunks) {
        const { error } = await supabase
          .from("desinstalaciones_dashboard")
          .upsert(chunk);

        if (error) {
          console.error(error);
          alert(`Error importando: ${error.message}`);
          return;
        }
      }

      await cargar();

      alert("Importación OK");
    } catch (err) {
      console.error(err);
      alert("Error importando. Revisá consola.");
    }
  }

  const estados = useMemo(() => {
    return [
      "Todos",
      ...new Set(
        rows.map((x) =>
          x.estado && String(x.estado).trim() !== ""
            ? x.estado
            : "Pendiente"
        )
      ),
    ];
  }, [rows]);

  const provincias = useMemo(() => {
    return [
      "Todas",
      ...new Set(
        rows
          .map((x) => x.provincia)
          .filter(Boolean)
      ),
    ];
  }, [rows]);

  const ciudades = useMemo(() => {
    return [
      "Todas",
      ...new Set(
        rows
          .filter((x) =>
            provincia === "Todas"
              ? true
              : x.provincia === provincia
          )
          .map((x) => x.ciudad)
          .filter(Boolean)
      ),
    ];
  }, [rows, provincia]);

  const filtradas = useMemo(() => {
    return rows.filter((x) => {
      const estadoRow =
        x.estado && String(x.estado).trim() !== ""
          ? x.estado
          : "Pendiente";

      const okEstado =
        estado === "Todos"
          ? true
          : estadoRow === estado;

      const okProvincia =
        provincia === "Todas"
          ? true
          : x.provincia === provincia;

      const okCiudad =
        ciudad === "Todas"
          ? true
          : x.ciudad === ciudad;

      return okEstado && okProvincia && okCiudad;
    });
  }, [rows, estado, provincia, ciudad]);

  const allVisibleSelected =
    filtradas.length > 0 &&
    filtradas.every((x) => selected.includes(x.ot));

  useEffect(() => {
    setSelected((prev) =>
      prev.filter((id) =>
        rows.some((r) => r.ot === id)
      )
    );
  }, [rows]);

  const topProvincias = useMemo(() => {
    const map = {};

    filtradas.forEach((x) => {
      const p = x.provincia || "Sin provincia";
      if (!map[p]) map[p] = 0;
      map[p]++;
    });

    return Object.entries(map)
      .map(([provincia, cantidad]) => ({
        provincia,
        cantidad,
      }))
      .sort((a, b) => b.cantidad - a.cantidad)
      .slice(0, 5);
  }, [filtradas]);

  const provinciaRanking =
    provincia !== "Todas"
      ? provincia
      : topProvincias[0]?.provincia;

  const topCiudades = useMemo(() => {
    const map = {};

    filtradas
      .filter(
        (x) =>
          (x.provincia || "Sin provincia") === provinciaRanking
      )
      .forEach((x) => {
        const c = x.ciudad || "Sin ciudad";
        if (!map[c]) map[c] = 0;
        map[c]++;
      });

    return Object.entries(map)
      .map(([ciudad, cantidad]) => ({
        ciudad,
        cantidad,
      }))
      .sort((a, b) => b.cantidad - a.cantidad)
      .slice(0, 20);
  }, [filtradas, provinciaRanking]);

  function toggle(id) {
    if (selected.includes(id)) {
      setSelected(selected.filter((x) => x !== id));
    } else {
      setSelected([...selected, id]);
    }
  }

  function toggleTodosVisibles() {
    const visibles = filtradas.map((x) => x.ot);

    if (allVisibleSelected) {
      setSelected((prev) =>
        prev.filter((x) => !visibles.includes(x))
      );
    } else {
      setSelected((prev) => [
        ...new Set([...prev, ...visibles]),
      ]);
    }
  }

  function seleccionarVisibles() {
    const visibles = filtradas.map((x) => x.ot);

    setSelected((prev) => [
      ...new Set([...prev, ...visibles]),
    ]);
  }

  function deseleccionarVisibles() {
    const visibles = filtradas.map((x) => x.ot);

    setSelected((prev) =>
      prev.filter((x) => !visibles.includes(x))
    );
  }

  function limpiarSeleccionTotal() {
    setSelected([]);
    setEstado("Todos");
    setProvincia("Todas");
    setCiudad("Todas");
  }

  const seleccionadas = useMemo(() => {
    return filtradas.filter((x) =>
      selected.includes(x.ot)
    );
  }, [filtradas, selected]);

  function exportarPDF() {
    if (seleccionadas.length === 0) {
      alert("No hay OT seleccionadas");
      return;
    }

    const pdf = new jsPDF("landscape");

    pdf.setFontSize(18);
    pdf.text("ALLEATA - DESINSTALACIONES", 14, 20);

    pdf.setFontSize(10);
    pdf.text(
      `Estado: ${estado} | Provincia: ${provincia} | Ciudad: ${ciudad}`,
      14,
      28
    );

    autoTable(pdf, {
      startY: 35,
      styles: {
        fontSize: 7,
      },
      head: [[
        "OT",
        "Comercio",
        "Cuenta",
        "CUIT",
        "Contacto",
        "Dirección",
        "Ciudad",
        "Provincia",
        "Estado",
        "Motivo",
      ]],
      body: seleccionadas.map((x) => [
        x.ot,
        x.comercio || "",
        x.cuenta || "",
        x.cuit || "",
        x.contacto || "",
        x.calle || x.direccion || "",
        x.ciudad || "",
        x.provincia || "",
        x.estado || "Pendiente",
        x.motivo || "",
      ]),
    });

    pdf.save(
      `desinstalaciones_${estado}_${provincia}.pdf`
    );
  }

  function exportarXLSX() {
    if (seleccionadas.length === 0) {
      alert("No hay OT seleccionadas");
      return;
    }

    const data = seleccionadas.map((x) => ({
      OT: x.ot,
      Comercio: x.comercio || "",
      Cuenta: x.cuenta || "",
      CUIT: x.cuit || "",
      Contacto: x.contacto || "",
      Direccion: x.calle || x.direccion || "",
      Ciudad: x.ciudad || "",
      CP: x.cp || "",
      Provincia: x.provincia || "",
      Estado: x.estado || "Pendiente",
      Motivo: x.motivo || "",
      Logistica: x.logistica || "",
    }));

    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      wb,
      ws,
      "Desinstalaciones"
    );

    XLSX.writeFile(
      wb,
      `desinstalaciones_${estado}_${provincia}.xlsx`
    );
  }

  return (
    <div className="p-6 space-y-6">
      <div>
        <h1 className="text-4xl font-bold">
          Dashboard Desinstalaciones Alleata
        </h1>

        <div className="text-gray-500 mt-2">
          {VERSION}
        </div>
      </div>

      <div className="flex gap-3">
        <label className="bg-black text-white px-5 py-3 rounded cursor-pointer">
          Importar Excel
          <input
            type="file"
            className="hidden"
            onChange={importarExcel}
          />
        </label>

        <button
          onClick={exportarPDF}
          disabled={selected.length === 0}
          className={`px-5 py-3 rounded text-white ${
            selected.length === 0
              ? "bg-gray-400 cursor-not-allowed"
              : "bg-blue-600"
          }`}
        >
          Exportar PDF
        </button>

        <button
          onClick={exportarXLSX}
          disabled={selected.length === 0}
          className={`px-5 py-3 rounded text-white ${
            selected.length === 0
              ? "bg-gray-400 cursor-not-allowed"
              : "bg-emerald-700"
          }`}
        >
          Exportar XLSX
        </button>

        <button
          onClick={cargar}
          className="bg-green-600 text-white px-5 py-3 rounded"
        >
          Recargar
        </button>
      </div>

      <div className="grid grid-cols-4 gap-4">
        <Card title="Total OT" value={rows.length} />
        <Card title="Filtradas" value={filtradas.length} />
        <Card title="Seleccionadas" value={selected.length} />
        <Card
          title="CUIT cargados"
          value={rows.filter((x) => x.cuit).length}
        />
      </div>

      <div className="grid grid-cols-3 gap-4">
        <Select
          label="Estado"
          value={estado}
          onChange={(v) => {
            setEstado(v);
          }}
          options={estados}
        />

        <Select
          label="Provincia"
          value={provincia}
          onChange={(v) => {
            setProvincia(v);
            setCiudad("Todas");
          }}
          options={provincias}
        />

        <Select
          label="Ciudad"
          value={ciudad}
          onChange={setCiudad}
          options={ciudades}
        />
      </div>

      <div className="flex gap-3 flex-wrap">
        <button
          onClick={seleccionarVisibles}
          className="border px-5 py-3 rounded"
        >
          Seleccionar visibles
        </button>

        <button
          onClick={deseleccionarVisibles}
          className="border px-5 py-3 rounded"
        >
          Deseleccionar visibles
        </button>

        <button
          onClick={limpiarSeleccionTotal}
          className="border px-5 py-3 rounded"
        >
          Limpiar selección total
        </button>

        <button
          onClick={exportarPDF}
          disabled={selected.length === 0}
          className={`px-5 py-3 rounded text-white ${
            selected.length === 0
              ? "bg-gray-400 cursor-not-allowed"
              : "bg-green-600"
          }`}
        >
          Exportar PDF seleccionadas ({selected.length})
        </button>

        <button
          onClick={exportarXLSX}
          disabled={selected.length === 0}
          className={`px-5 py-3 rounded text-white ${
            selected.length === 0
              ? "bg-gray-400 cursor-not-allowed"
              : "bg-emerald-700"
          }`}
        >
          Exportar XLSX seleccionadas ({selected.length})
        </button>
      </div>

      <div className="border rounded p-4">
        <h2 className="text-2xl mb-4">
          Top 5 provincias con mayor volumen de OT - {estado}
        </h2>

        <div className="grid grid-cols-5 gap-4">
          {topProvincias.map((x, i) => (
            <div
              key={x.provincia}
              className="border rounded p-4 cursor-pointer hover:bg-gray-100"
              onClick={() => {
                setProvincia(x.provincia);
                setCiudad("Todas");
              }}
            >
              <div>#{i + 1}</div>

              <div className="font-bold text-2xl mt-3">
                {x.provincia}
              </div>

              <div className="mt-3 text-xl">
                {x.cantidad} OT
              </div>
            </div>
          ))}
        </div>
      </div>

      <div className="border rounded p-4">
        <h2 className="text-2xl mb-4">
          Ranking de OT por ciudad - {provinciaRanking} - {estado}
        </h2>

        <div className="grid grid-cols-4 gap-4">
          {topCiudades.map((x, i) => (
            <div
              key={x.ciudad}
              className="border rounded p-4 cursor-pointer hover:bg-gray-100"
              onClick={() => {
                setProvincia(provinciaRanking);
                setCiudad(x.ciudad);
              }}
            >
              <div>#{i + 1}</div>

              <div className="font-bold text-xl mt-3">
                {x.ciudad}
              </div>

              <div className="mt-3">
                {x.cantidad} OT
              </div>
            </div>
          ))}
        </div>
      </div>

      <div className="overflow-auto border max-h-[700px]">
        <table className="w-full text-sm">
          <thead className="bg-black text-white sticky top-0">
            <tr>
              <th className="p-2">
                <input
                  type="checkbox"
                  checked={allVisibleSelected}
                  onChange={toggleTodosVisibles}
                />
              </th>
              <th>OT</th>
              <th>Comercio</th>
              <th>Cuenta</th>
              <th>CUIT</th>
              <th>Contacto</th>
              <th>Dirección</th>
              <th>Ciudad</th>
              <th>CP</th>
              <th>Provincia</th>
              <th>Estado</th>
              <th>Motivo</th>
              <th>Logística</th>
            </tr>
          </thead>

          <tbody>
            {filtradas.map((x) => (
              <tr
                key={x.ot}
                className={`border-b hover:bg-gray-50 ${
                  selected.includes(x.ot)
                    ? "bg-green-50"
                    : ""
                }`}
              >
                <td className="p-2">
                  <input
                    type="checkbox"
                    checked={selected.includes(x.ot)}
                    onChange={() => toggle(x.ot)}
                  />
                </td>

                <td className="p-2">{x.ot}</td>
                <td className="p-2">{x.comercio}</td>
                <td className="p-2">{x.cuenta || "-"}</td>
                <td className="p-2">{x.cuit || "-"}</td>
                <td className="p-2">{x.contacto}</td>
                <td className="p-2">
                  {x.calle || x.direccion || "-"}
                </td>
                <td className="p-2">{x.ciudad}</td>
                <td className="p-2">{x.cp}</td>
                <td className="p-2">{x.provincia}</td>
                <td className="p-2">
                  {x.estado || "Pendiente"}
                </td>
                <td className="p-2">{x.motivo}</td>
                <td className="p-2">{x.logistica}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function Card({ title, value }) {
  return (
    <div className="border rounded p-5">
      <div className="text-xl">{title}</div>

      <div className="text-5xl font-bold mt-6">
        {value}
      </div>
    </div>
  );
}

function Select({
  label,
  value,
  onChange,
  options,
}) {
  return (
    <div>
      <div className="mb-2 text-lg">{label}</div>

      <select
        value={value}
        onChange={(e) => onChange(e.target.value)}
        className="border rounded w-full p-3"
      >
        {options.map((x) => (
          <option key={x}>
            {x}
          </option>
        ))}
      </select>
    </div>
  );
}