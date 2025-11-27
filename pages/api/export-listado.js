import PocketBase from "pocketbase";
import ExcelJS from "exceljs";

export default async function handler(req, res) {
  try {
    const pb = new PocketBase(process.env.POCKETBASE_URL);

    // Descargar listado completo
    const records = await pb.collection("listado").getFullList({
      sort: "-created",
    });

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Listado");

    sheet.columns = [
      { header: "ID", key: "id", width: 20 },
      { header: "Nombre", key: "nombre", width: 20 },
      { header: "Apellido", key: "apellido", width: 20 },
      { header: "Cédula", key: "cedula", width: 20 },
      { header: "Ciudad", key: "ciudad", width: 20 },
      { header: "Localidad", key: "localidad", width: 20 },
      { header: "Municipio", key: "municipio", width: 20 },
      { header: "Celular", key: "celular", width: 20 },
      { header: "Correo", key: "correo", width: 30 },
      { header: "Lugar Votación", key: "lugarVotacion", width: 30 },
      { header: "Usuario LR", key: "usuarioLR", width: 20 },
    ];

    records.forEach((r) => sheet.addRow(r));

    res.setHeader(
      "Content-Disposition",
      "attachment; filename=listado.xlsx"
    );
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );

    await workbook.xlsx.write(res);
    res.end();
  } catch (error) {
    console.error("ERROR:", error);
    res.status(500).json({ error: "Error generando Excel" });
  }
}
