import PocketBase from "pocketbase";
import ExcelJS from "exceljs";

export default async function handler(req, res) {
  try {
    const pb = new PocketBase(process.env.POCKETBASE_URL);

    // Descargar todos los usuarios
    const records = await pb.collection("users").getFullList({
      sort: "-created",
    });

    // Crear archivo Excel
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Usuarios");

    sheet.columns = [
      { header: "ID", key: "id", width: 20 },
      { header: "Nombre", key: "nombre", width: 20 },
      { header: "Apellido", key: "apellido", width: 20 },
      { header: "Cédula", key: "cedula", width: 20 },
      { header: "Usuario", key: "username", width: 20 },
      { header: "Rol", key: "rol", width: 15 },
      { header: "Ciudad", key: "ciudad", width: 20 },
      { header: "Localidad", key: "localidad", width: 20 },
      { header: "Municipio", key: "municipio", width: 20 },
      { header: "Celular", key: "celular", width: 20 },
      { header: "Correo", key: "email", width: 30 },
      { header: "Lugar Votación", key: "lugarVotacion", width: 30 },
      { header: "Referido Por", key: "referidoPor", width: 20 },
      { header: "Código Autorización", key: "codigoAutorizacion", width: 20 },
      { header: "Total Referidos", key: "totalReferidos", width: 15 },
    ];

    records.forEach((r) => {
      sheet.addRow({
        ...r,
        username: r.username ?? "",
        email: r.email ?? "",
      });
    });

    res.setHeader(
      "Content-Disposition",
      "attachment; filename=usuarios.xlsx"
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
