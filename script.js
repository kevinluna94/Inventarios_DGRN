// Carga y lectura del archivo Excel
async function cargarExcel() {
  console.log("⏳ Cargando datos...");
  try {
    const response = await fetch('public/Bienes.xlsx');
    const data = await response.arrayBuffer();
    const workbook = XLSX.read(data, { type: 'array' });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    console.log(`✅ Archivo cargado: ${jsonData.length} registros`);
    console.log("🔍 Encabezados detectados:", Object.keys(jsonData[0]));
    return jsonData;
  } catch (error) {
    console.error("❌ Error al cargar el archivo Excel:", error);
    return [];
  }
}

// Normaliza texto (mayúsculas y sin acentos)
function normalizar(texto) {
  return texto
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .trim();
}

// Carga denominaciones únicas en el select
function cargarDenominaciones(datos) {
  const select = document.getElementById('denominacion');
  const denominacionesUnicas = [...new Set(datos.map(item => item["Denominacion"] || '').filter(Boolean))].sort();
  
  // Opción "Todas" para no filtrar por denominación
  const todas = document.createElement('option');
  todas.value = '';
  todas.textContent = 'Todas';
  select.appendChild(todas);

  denominacionesUnicas.forEach(den => {
    const option = document.createElement('option');
    option.value = den;
    option.textContent = den;
    select.appendChild(option);
  });
}

// Filtra por Número o Descripción dentro de la Denominación seleccionada
function filtrarDatos(datos, numero, descripcion, denominacion) {
  const numeroInput = (numero || '').trim();
  const descripcionInput = normalizar(descripcion || '');
  const denominacionInput = (denominacion || '').trim();

  let datosFiltrados = datos;

  // Filtrar por denominación solo si se selecciona una específica
  if (denominacionInput) {
    datosFiltrados = datosFiltrados.filter(item => item["Denominacion"] === denominacionInput);
  }

  // Filtrar por número o descripción
  if (numeroInput || descripcionInput) {
    datosFiltrados = datosFiltrados.filter(item => {
      const num = (item["Numero"] || '').toString().trim();
      const desc = normalizar(item["Descripcion"] || '');
      const coincideNumero = numeroInput ? num.includes(numeroInput) : false;
      const coincideDescripcion = descripcionInput ? desc.includes(descripcionInput) : false;
      return coincideNumero || coincideDescripcion;
    });
  }

  return datosFiltrados;
}

// Muestra los datos en la tabla
function mostrarDatos(datos) {
  const tbody = document.querySelector('#tablaBienes tbody');
  tbody.innerHTML = '';

  if (!datos.length) {
    tbody.innerHTML = `<tr><td colspan="6" class="text-center text-danger">No se encontraron resultados</td></tr>`;
    return;
  }

  let html = '';
  datos.forEach(item => {
    html += `
      <tr>
        <td>${item["Numero"] || ''}</td>
        <td>${item["Descripcion"] || ''}</td>
        <td>${item["Cuenta"] || ''}</td>
        <td>${item["F. Alta"] || ''}</td>
        <td>${item["Nro Serie"] || ''}</td>
        <td>${item["Denominacion"] || ''}</td>
      </tr>`;
  });
  tbody.innerHTML = html;
}

// Inicializa eventos
document.addEventListener('DOMContentLoaded', async () => {
  const datos = await cargarExcel();
  console.log("✅ Sistema listo para consultas");

  cargarDenominaciones(datos);

  document.getElementById('btnBuscar').addEventListener('click', () => {
    const numero = document.getElementById('numero').value;
    const descripcion = document.getElementById('descripcion').value;
    const denominacion = document.getElementById('denominacion').value;
    const filtrados = filtrarDatos(datos, numero, descripcion, denominacion);
    mostrarDatos(filtrados);
  });
});
