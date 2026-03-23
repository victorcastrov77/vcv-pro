require('dotenv').config();

const express = require('express');
const cors = require('cors');
const path = require('path');
const axios = require('axios');
const ExcelJS = require('exceljs');
const PDFDocument = require('pdfkit');
const { createClient } = require('@supabase/supabase-js');

const app = express();
const PORT = process.env.PORT || 3000;

const supabase = createClient(
  process.env.SUPABASE_URL,
  process.env.SUPABASE_KEY
);

app.use(cors());
app.use(express.json({ limit: '4mb' }));
app.use(express.urlencoded({ extended: true }));

app.use('/icons', express.static(path.join(__dirname, 'icons')));
app.use('/manifest.json', express.static(path.join(__dirname, 'manifest.json')));
app.use('/service-worker.js', express.static(path.join(__dirname, 'service-worker.js')));

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'test.html'));
});

function hoyChile() {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Santiago',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit'
  }).format(new Date());
}

function horaChile() {
  return new Intl.DateTimeFormat('es-CL', {
    timeZone: 'America/Santiago',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false
  }).format(new Date());
}

function normalizarPatente(valor = '') {
  return String(valor)
    .replace(/\s+/g, '')
    .replace(/-/g, '')
    .toUpperCase()
    .trim();
}

function escapeHtml(str = '') {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function textoPlano(valor) {
  if (valor === null || valor === undefined) return '';
  if (typeof valor === 'string') return valor.trim();
  if (typeof valor === 'number' || typeof valor === 'boolean') return String(valor).trim();
  return '';
}

function extraerNombreSeguro(valor) {
  if (!valor) return '';
  if (typeof valor === 'string') return valor.trim();
  if (typeof valor === 'number' || typeof valor === 'boolean') return String(valor).trim();
  if (typeof valor === 'object') {
    if (typeof valor.name === 'string') return valor.name.trim();
    if (typeof valor.nombre === 'string') return valor.nombre.trim();
    if (typeof valor.label === 'string') return valor.label.trim();
  }
  return '';
}

async function registrarAuditoria(usuario_id, usuario_nombre, accion, detalle = '') {
  try {
    await supabase.from('auditoria').insert([
      { usuario_id, usuario_nombre, accion, detalle }
    ]);
  } catch (error) {
    console.log('Error auditoría:', error.message);
  }
}

async function obtenerVehiculoDesdeApi(patente) {
  try {
    if (!process.env.GETAPI_KEY) {
      return {
        marca: '',
        modelo: '',
        ano: '',
        color: '',
        tipo: ''
      };
    }

    const url = `https://chile.getapi.cl/v1/vehicles/plate/${encodeURIComponent(patente)}`;

    const respuesta = await axios.get(url, {
      headers: {
        'X-Api-Key': process.env.GETAPI_KEY
      },
      timeout: 12000
    });

    console.log('PATENTE API:', patente);
    console.log('API respuesta completa:', JSON.stringify(respuesta.data, null, 2));

    const d = respuesta.data || {};
    const vehicle = d.vehicle || d.data || d.result || d;

    const modelObj = vehicle?.model && typeof vehicle.model === 'object' ? vehicle.model : null;
    const brandObj = vehicle?.brand && typeof vehicle.brand === 'object' ? vehicle.brand : null;
    const typeVehicleObj = vehicle?.typeVehicle && typeof vehicle.typeVehicle === 'object' ? vehicle.typeVehicle : null;

    const marca =
      textoPlano(vehicle.marca) ||
      extraerNombreSeguro(brandObj) ||
      extraerNombreSeguro(modelObj?.brand) ||
      textoPlano(vehicle.make) ||
      textoPlano(vehicle.brand);

    const modelo =
      textoPlano(vehicle.modelo) ||
      extraerNombreSeguro(modelObj) ||
      textoPlano(vehicle.name) ||
      textoPlano(vehicle.model);

    const ano = String(
      textoPlano(vehicle.ano) ||
      textoPlano(vehicle.year) ||
      textoPlano(modelObj?.year) ||
      ''
    );

    const color =
      textoPlano(vehicle.color) ||
      textoPlano(vehicle.colour) ||
      '';

    const tipo =
      textoPlano(vehicle.tipo) ||
      extraerNombreSeguro(typeVehicleObj) ||
      extraerNombreSeguro(modelObj?.typeVehicle) ||
      textoPlano(vehicle.type) ||
      textoPlano(vehicle.combustible);

    return {
      marca,
      modelo,
      ano,
      color,
      tipo
    };
  } catch (error) {
    console.log('Error API vehículo:', error.response?.data || error.message);
    return {
      marca: '',
      modelo: '',
      ano: '',
      color: '',
      tipo: ''
    };
  }
}

async function obtenerControlesParaExportacion(query = {}) {
  let q = supabase
    .from('controles')
    .select('*')
    .order('creado_en', { ascending: false });

  if (query.funcionario_id) {
    q = q.eq('funcionario_id', query.funcionario_id);
  }

  if (query.fecha_desde) {
    q = q.gte('fecha', query.fecha_desde);
  }

  if (query.fecha_hasta) {
    q = q.lte('fecha', query.fecha_hasta);
  }

  if (query.patente) {
    q = q.eq('patente', normalizarPatente(query.patente));
  }

  const { data, error } = await q;

  if (error) {
    throw new Error(error.message);
  }

  return data || [];
}

async function obtenerControlesTurno(funcionarioId, fecha) {
  const { data, error } = await supabase
    .from('controles')
    .select('*')
    .eq('funcionario_id', funcionarioId)
    .eq('fecha', fecha)
    .order('creado_en', { ascending: true });

  if (error) {
    throw new Error(error.message);
  }

  return data || [];
}

async function generarPlanillaExcelBuffer({
  funcionarioId,
  fecha,
  jefePatrulla = '',
  acompanante = ''
}) {
  const controles = await obtenerControlesTurno(funcionarioId, fecha);

  if (!controles.length) {
    throw new Error('No hay controles para ese funcionario en la fecha indicada');
  }

  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Controles Vehiculares');

  worksheet.pageSetup = {
    paperSize: 9,
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: {
      left: 0.3,
      right: 0.3,
      top: 0.5,
      bottom: 0.5,
      header: 0.2,
      footer: 0.2
    }
  };

  worksheet.properties.defaultRowHeight = 20;

  worksheet.columns = [
    { key: 'n', width: 6 },
    { key: 'hora', width: 12 },
    { key: 'lugar', width: 30 },
    { key: 'ci', width: 18 },
    { key: 'patente', width: 14 },
    { key: 'tipo', width: 18 },
    { key: 'marca', width: 18 },
    { key: 'modelo', width: 20 }
  ];

  worksheet.mergeCells('A1:H1');
  worksheet.getCell('A1').value = 'CONTROL VEHICULAR';
  worksheet.getCell('A1').font = { bold: true, size: 16 };
  worksheet.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

  worksheet.mergeCells('A2:H2');
  worksheet.getCell('A2').value = `Fecha: ${fecha}`;
  worksheet.getCell('A2').font = { bold: true, size: 11 };

  worksheet.mergeCells('A3:H3');
  worksheet.getCell('A3').value = `Jefe de Patrulla: ${jefePatrulla || '______________________________'}`;
  worksheet.getCell('A3').font = { bold: true, size: 11 };

  worksheet.mergeCells('A4:H4');
  worksheet.getCell('A4').value = `Acompañante: ${acompanante || '______________________________'}`;
  worksheet.getCell('A4').font = { bold: true, size: 11 };

  const headerRowNumber = 6;
  const headers = ['N°', 'HORA', 'LUGAR', 'C/I', 'PATENTE', 'TIPO', 'MARCA', 'MODELO'];

  headers.forEach((text, index) => {
    const cell = worksheet.getRow(headerRowNumber).getCell(index + 1);
    cell.value = text;
    cell.font = { bold: true };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = {
      top: { style: 'thin' },
      left: { style: 'thin' },
      bottom: { style: 'thin' },
      right: { style: 'thin' }
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFD9E2F3' }
    };
  });

  controles.forEach((item, index) => {
    const rowNumber = headerRowNumber + 1 + index;
    const row = worksheet.getRow(rowNumber);

    row.getCell(1).value = index + 1;
    row.getCell(2).value = textoPlano(item.hora);
    row.getCell(3).value = textoPlano(item.lugar);
    row.getCell(4).value = textoPlano(item.ci_conductor);
    row.getCell(5).value = textoPlano(item.patente);
    row.getCell(6).value = textoPlano(item.tipo);
    row.getCell(7).value = textoPlano(item.marca);
    row.getCell(8).value = textoPlano(item.modelo);

    for (let c = 1; c <= 8; c++) {
      const cell = row.getCell(c);
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      if (c === 3) {
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      }
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
      };
    }
  });

  const firmaBase = Math.max(headerRowNumber + 3 + controles.length, 14);

  worksheet.mergeCells(`A${firmaBase}:D${firmaBase}`);
  worksheet.getCell(`A${firmaBase}`).value = `Jefe de Patrulla: ${jefePatrulla || '______________________________'}`;
  worksheet.getCell(`A${firmaBase}`).font = { bold: true };

  worksheet.mergeCells(`E${firmaBase}:H${firmaBase}`);
  worksheet.getCell(`E${firmaBase}`).value = `Acompañante: ${acompanante || '______________________________'}`;
  worksheet.getCell(`E${firmaBase}`).font = { bold: true };

  const buffer = await workbook.xlsx.writeBuffer();
  return buffer;
}

app.post('/register', async (req, res) => {
  try {
    const { nombre, apellido, clave } = req.body;

    if (!nombre || !apellido || !clave) {
      return res.status(400).json({ error: 'Faltan datos para registrar.' });
    }

    const nombreLimpio = String(nombre).trim();
    const apellidoLimpio = String(apellido).trim();
    const claveLimpia = String(clave).trim();

    const { data: existente, error: errorExistente } = await supabase
      .from('usuarios')
      .select('*')
      .ilike('nombre', nombreLimpio)
      .ilike('apellido', apellidoLimpio)
      .limit(1);

    if (errorExistente) {
      return res.status(500).json({ error: errorExistente.message });
    }

    if (existente && existente.length > 0) {
      return res.status(400).json({ error: 'Ese usuario ya existe.' });
    }

    const { data, error } = await supabase
      .from('usuarios')
      .insert([{
        nombre: nombreLimpio,
        apellido: apellidoLimpio,
        clave: claveLimpia,
        rol: 'funcionario',
        estado: 'pendiente'
      }])
      .select()
      .single();

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    await registrarAuditoria(
      data.id,
      `${data.nombre} ${data.apellido}`,
      'registro_usuario',
      'Usuario creado en estado pendiente'
    );

    return res.json({
      ok: true,
      mensaje: 'Usuario registrado. Queda pendiente de aprobación.',
      usuario: data
    });
  } catch (error) {
    return res.status(500).json({ error: 'Error interno del servidor.' });
  }
});

app.post('/login', async (req, res) => {
  try {
    const { nombre, clave } = req.body;

    if (!nombre || !clave) {
      return res.status(400).json({ error: 'Debes ingresar nombre y clave.' });
    }

    const nombreLimpio = String(nombre).trim();
    const claveLimpia = String(clave).trim();

    const { data, error } = await supabase
      .from('usuarios')
      .select('*')
      .ilike('nombre', nombreLimpio)
      .eq('clave', claveLimpia)
      .limit(1);

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    if (!data || data.length === 0) {
      return res.status(401).json({ error: 'Credenciales inválidas.' });
    }

    const usuario = data[0];

    if (usuario.estado === 'pendiente') {
      return res.status(403).json({ error: 'Tu cuenta aún no ha sido aprobada.' });
    }

    if (usuario.estado === 'bloqueado') {
      return res.status(403).json({ error: 'Tu cuenta está bloqueada.' });
    }

    await supabase
      .from('usuarios')
      .update({ ultimo_login: new Date().toISOString() })
      .eq('id', usuario.id);

    await registrarAuditoria(
      usuario.id,
      `${usuario.nombre} ${usuario.apellido}`,
      'login',
      `Ingreso al sistema con rol ${usuario.rol}`
    );

    return res.json({
      ok: true,
      funcionario: {
        id: usuario.id,
        nombre: usuario.nombre,
        apellido: usuario.apellido,
        rol: usuario.rol,
        estado: usuario.estado
      }
    });
  } catch (error) {
    return res.status(500).json({ error: 'Error interno del servidor.' });
  }
});

app.post('/control', async (req, res) => {
  try {
    const {
      patente,
      lugar,
      funcionario,
      funcionario_id,
      latitud,
      longitud,
      mapa_link,
      ci_conductor
    } = req.body;

    const patenteNormalizada = normalizarPatente(patente);

    if (!patenteNormalizada || !lugar || !funcionario) {
      return res.status(400).json({ error: 'Faltan datos obligatorios del control.' });
    }

    const vehiculo = await obtenerVehiculoDesdeApi(patenteNormalizada);

    const payload = {
      patente: patenteNormalizada,
      marca: textoPlano(vehiculo.marca),
      modelo: textoPlano(vehiculo.modelo),
      ano: textoPlano(vehiculo.ano),
      color: textoPlano(vehiculo.color),
      tipo: textoPlano(vehiculo.tipo),
      lugar: String(lugar).trim(),
      latitud: latitud || '',
      longitud: longitud || '',
      mapa_link: mapa_link || '',
      funcionario_id: funcionario_id || null,
      funcionario_nombre: String(funcionario).trim(),
      ci_conductor: textoPlano(ci_conductor),
      fecha: hoyChile(),
      hora: horaChile()
    };

    const { data, error } = await supabase
      .from('controles')
      .insert([payload])
      .select()
      .single();

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    await registrarAuditoria(
      funcionario_id || null,
      String(funcionario).trim(),
      'nuevo_control',
      `Patente ${patenteNormalizada} registrada`
    );

    return res.json(data);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo guardar el control.' });
  }
});

app.get('/historial', async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('controles')
      .select('*')
      .order('creado_en', { ascending: false });

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    return res.json(data || []);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo cargar el historial.' });
  }
});

app.get('/mis-controles/:funcionarioId', async (req, res) => {
  try {
    const { funcionarioId } = req.params;

    const { data, error } = await supabase
      .from('controles')
      .select('*')
      .eq('funcionario_id', funcionarioId)
      .order('creado_en', { ascending: false });

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    return res.json(data || []);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudieron cargar tus controles.' });
  }
});

app.get('/buscar/:patente', async (req, res) => {
  try {
    const patente = normalizarPatente(req.params.patente);

    const { data, error } = await supabase
      .from('controles')
      .select('*')
      .eq('patente', patente)
      .order('creado_en', { ascending: false });

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    return res.json(data || []);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo buscar la patente.' });
  }
});

app.get('/stats/me/:funcionarioId', async (req, res) => {
  try {
    const { funcionarioId } = req.params;
    const hoy = hoyChile();
    const mesActual = hoy.slice(0, 7);

    const { data, error } = await supabase
      .from('controles')
      .select('*')
      .eq('funcionario_id', funcionarioId);

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    const controles = data || [];
    const hoyCount = controles.filter(x => x.fecha === hoy).length;
    const mesCount = controles.filter(x => String(x.fecha || '').startsWith(mesActual)).length;
    const ultimaPatente =
      controles.slice().sort((a, b) => new Date(b.creado_en) - new Date(a.creado_en))[0]?.patente || '-';

    return res.json({
      hoy: hoyCount,
      mes: mesCount,
      total: controles.length,
      ultimaPatente
    });
  } catch (error) {
    return res.status(500).json({ error: 'No se pudieron cargar tus estadísticas.' });
  }
});

app.get('/stats/global', async (req, res) => {
  try {
    const hoy = hoyChile();
    const mesActual = hoy.slice(0, 7);

    const [{ data: controles, error: e1 }, { data: usuarios, error: e2 }] = await Promise.all([
      supabase.from('controles').select('*'),
      supabase.from('usuarios').select('*')
    ]);

    if (e1) return res.status(500).json({ error: e1.message });
    if (e2) return res.status(500).json({ error: e2.message });

    const listaControles = controles || [];
    const listaUsuarios = usuarios || [];

    const usuariosPendientes = listaUsuarios.filter(x => x.estado === 'pendiente').length;
    const usuariosActivos = listaUsuarios.filter(x => x.estado === 'aprobado').length;

    const ranking = {};
    for (const c of listaControles) {
      const nombre = c.funcionario_nombre || 'Sin nombre';
      ranking[nombre] = (ranking[nombre] || 0) + 1;
    }

    const topFuncionarios = Object.entries(ranking)
      .map(([nombre, total]) => ({ nombre, total }))
      .sort((a, b) => b.total - a.total)
      .slice(0, 5);

    return res.json({
      controlesHoy: listaControles.filter(x => x.fecha === hoy).length,
      controlesMes: listaControles.filter(x => String(x.fecha || '').startsWith(mesActual)).length,
      totalControles: listaControles.length,
      usuariosPendientes,
      usuariosActivos,
      topFuncionarios
    });
  } catch (error) {
    return res.status(500).json({ error: 'No se pudieron cargar las estadísticas globales.' });
  }
});

app.get('/admin/users', async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('usuarios')
      .select('*')
      .order('creado_en', { ascending: false });

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    return res.json(data || []);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudieron cargar los usuarios.' });
  }
});

app.put('/admin/users/:id/estado', async (req, res) => {
  try {
    const { id } = req.params;
    const { estado, actor_nombre } = req.body;

    if (!['pendiente', 'aprobado', 'bloqueado'].includes(estado)) {
      return res.status(400).json({ error: 'Estado inválido.' });
    }

    const { data, error } = await supabase
      .from('usuarios')
      .update({ estado })
      .eq('id', id)
      .select()
      .single();

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    await registrarAuditoria(
      null,
      actor_nombre || 'Administrador',
      'cambio_estado_usuario',
      `Usuario ${data.nombre} ${data.apellido} -> ${estado}`
    );

    return res.json(data);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo actualizar el estado.' });
  }
});

app.put('/admin/users/:id/rol', async (req, res) => {
  try {
    const { id } = req.params;
    const { rol, actor_nombre } = req.body;

    if (!['superadmin', 'jefe', 'funcionario'].includes(rol)) {
      return res.status(400).json({ error: 'Rol inválido.' });
    }

    const { data, error } = await supabase
      .from('usuarios')
      .update({ rol })
      .eq('id', id)
      .select()
      .single();

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    await registrarAuditoria(
      null,
      actor_nombre || 'Administrador',
      'cambio_rol_usuario',
      `Usuario ${data.nombre} ${data.apellido} -> ${rol}`
    );

    return res.json(data);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo actualizar el rol.' });
  }
});

app.get('/auditoria', async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('auditoria')
      .select('*')
      .order('creado_en', { ascending: false })
      .limit(100);

    if (error) {
      return res.status(500).json({ error: error.message });
    }

    return res.json(data || []);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo cargar la auditoría.' });
  }
});

app.get('/export/excel', async (req, res) => {
  try {
    const rows = await obtenerControlesParaExportacion(req.query);

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Controles');

    worksheet.columns = [
      { header: 'Patente', key: 'patente', width: 15 },
      { header: 'Marca', key: 'marca', width: 18 },
      { header: 'Modelo', key: 'modelo', width: 18 },
      { header: 'Año', key: 'ano', width: 10 },
      { header: 'Color', key: 'color', width: 14 },
      { header: 'Tipo', key: 'tipo', width: 14 },
      { header: 'Lugar', key: 'lugar', width: 28 },
      { header: 'C/I conductor', key: 'ci_conductor', width: 18 },
      { header: 'Funcionario', key: 'funcionario_nombre', width: 24 },
      { header: 'Fecha', key: 'fecha', width: 14 },
      { header: 'Hora', key: 'hora', width: 12 },
      { header: 'Latitud', key: 'latitud', width: 14 },
      { header: 'Longitud', key: 'longitud', width: 14 },
      { header: 'Mapa', key: 'mapa_link', width: 40 }
    ];

    rows.forEach(item => {
      worksheet.addRow({
        patente: item.patente || '',
        marca: item.marca || '',
        modelo: item.modelo || '',
        ano: item.ano || '',
        color: item.color || '',
        tipo: item.tipo || '',
        lugar: item.lugar || '',
        ci_conductor: item.ci_conductor || '',
        funcionario_nombre: item.funcionario_nombre || '',
        fecha: item.fecha || '',
        hora: item.hora || '',
        latitud: item.latitud || '',
        longitud: item.longitud || '',
        mapa_link: item.mapa_link || ''
      });
    });

    worksheet.getRow(1).font = { bold: true };
    worksheet.views = [{ state: 'frozen', ySplit: 1 }];

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      'attachment; filename=controles.xlsx'
    );

    await workbook.xlsx.write(res);
    res.end();
  } catch (error) {
    return res.status(500).json({ error: `Error exportando Excel: ${error.message}` });
  }
});

app.get('/export/pdf', async (req, res) => {
  try {
    const rows = await obtenerControlesParaExportacion(req.query);

    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', 'attachment; filename=controles.pdf');

    const doc = new PDFDocument({ margin: 40, size: 'A4' });
    doc.pipe(res);

    doc.fontSize(18).text('VCV Pro - Reporte de Controles', { align: 'center' });
    doc.moveDown();
    doc.fontSize(10).text(`Fecha de generación: ${hoyChile()} ${horaChile()}`);
    doc.text(`Total de controles: ${rows.length}`);
    doc.moveDown();

    rows.forEach((item, i) => {
      doc
        .fontSize(11)
        .text(
          `${i + 1}. ${item.patente || '-'} | ${item.marca || '-'} ${item.modelo || '-'} | ${item.fecha || '-'} ${item.hora || '-'}`
        );
      doc
        .fontSize(9)
        .text(`Lugar: ${item.lugar || '-'} | C/I: ${item.ci_conductor || '-'} | Funcionario: ${item.funcionario_nombre || '-'} | Año: ${item.ano || '-'} | Color: ${item.color || '-'} | Tipo: ${item.tipo || '-'}`);
      doc.moveDown(0.5);

      if (doc.y > 730) {
        doc.addPage();
      }
    });

    doc.end();
  } catch (error) {
    return res.status(500).json({ error: `Error exportando PDF: ${error.message}` });
  }
});

app.get('/export/word', async (req, res) => {
  try {
    const rows = await obtenerControlesParaExportacion(req.query);

    let html = `
      <html>
      <head>
        <meta charset="utf-8" />
        <title>VCV Pro - Reporte</title>
        <style>
          body { font-family: Arial, sans-serif; font-size: 12px; }
          h1 { text-align: center; }
          table { border-collapse: collapse; width: 100%; }
          th, td { border: 1px solid #000; padding: 6px; text-align: left; }
          th { background: #ddd; }
        </style>
      </head>
      <body>
        <h1>VCV Pro - Reporte de Controles</h1>
        <p><b>Fecha de generación:</b> ${escapeHtml(hoyChile())} ${escapeHtml(horaChile())}</p>
        <p><b>Total de controles:</b> ${rows.length}</p>
        <table>
          <thead>
            <tr>
              <th>Patente</th>
              <th>Marca</th>
              <th>Modelo</th>
              <th>Año</th>
              <th>Lugar</th>
              <th>C/I conductor</th>
              <th>Funcionario</th>
              <th>Fecha</th>
              <th>Hora</th>
            </tr>
          </thead>
          <tbody>
    `;

    rows.forEach(item => {
      html += `
        <tr>
          <td>${escapeHtml(item.patente || '')}</td>
          <td>${escapeHtml(item.marca || '')}</td>
          <td>${escapeHtml(item.modelo || '')}</td>
          <td>${escapeHtml(item.ano || '')}</td>
          <td>${escapeHtml(item.lugar || '')}</td>
          <td>${escapeHtml(item.ci_conductor || '')}</td>
          <td>${escapeHtml(item.funcionario_nombre || '')}</td>
          <td>${escapeHtml(item.fecha || '')}</td>
          <td>${escapeHtml(item.hora || '')}</td>
        </tr>
      `;
    });

    html += `
          </tbody>
        </table>
      </body>
      </html>
    `;

    res.setHeader('Content-Type', 'application/msword');
    res.setHeader('Content-Disposition', 'attachment; filename=controles.doc');
    return res.send(html);
  } catch (error) {
    return res.status(500).json({ error: `Error exportando Word: ${error.message}` });
  }
});

app.get('/shift/planilla/:funcionarioId', async (req, res) => {
  try {
    const { funcionarioId } = req.params;
    const fecha = req.query.fecha || hoyChile();
    const jefePatrulla = textoPlano(req.query.jefe_patrulla);
    const acompanante = textoPlano(req.query.acompanante);

    const buffer = await generarPlanillaExcelBuffer({
      funcionarioId,
      fecha,
      jefePatrulla,
      acompanante
    });

    const fileName = `planilla_control_vehicular_${fecha}_${funcionarioId}.xlsx`;

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${fileName}"`
    );

    return res.end(buffer);
  } catch (error) {
    console.log('Error generando planilla:', error.message);
    return res.status(500).json({
      error: `No se pudo generar la planilla: ${error.message}`
    });
  }
});

app.post('/shift/close', async (req, res) => {
  try {
    const {
      funcionario_id,
      funcionario_nombre,
      observaciones,
      jefe_patrulla,
      acompanante
    } = req.body;

    if (!funcionario_id || !funcionario_nombre) {
      return res.status(400).json({ error: 'Faltan datos del funcionario.' });
    }

    const fecha = hoyChile();

    const { data: controles, error: controlesError } = await supabase
      .from('controles')
      .select('*')
      .eq('funcionario_id', funcionario_id)
      .eq('fecha', fecha)
      .order('creado_en', { ascending: false });

    if (controlesError) {
      return res.status(500).json({ error: controlesError.message });
    }

    const total_controles = (controles || []).length;

    const payload = {
      funcionario_id,
      funcionario_nombre,
      fecha,
      total_controles,
      observaciones: observaciones || '',
      creado_en: new Date().toISOString()
    };

    const { data, error } = await supabase
      .from('cierres_turno')
      .insert([payload])
      .select()
      .single();

    if (error) {
      return res.status(500).json({
        error: `No se pudo cerrar turno. Detalle: ${error.message}`
      });
    }

    await registrarAuditoria(
      funcionario_id,
      funcionario_nombre,
      'cierre_turno',
      `Cierre del día ${fecha} con ${total_controles} controles`
    );

    const qs = new URLSearchParams({
      fecha,
      jefe_patrulla: textoPlano(jefe_patrulla),
      acompanante: textoPlano(acompanante)
    }).toString();

    const planilla_url = `/shift/planilla/${funcionario_id}?${qs}`;

    return res.json({
      ok: true,
      cierre: data,
      total_controles,
      planilla_url
    });
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo cerrar el turno.' });
  }
});

app.get('/shift/history/:funcionarioId', async (req, res) => {
  try {
    const { funcionarioId } = req.params;

    const { data, error } = await supabase
      .from('cierres_turno')
      .select('*')
      .eq('funcionario_id', funcionarioId)
      .order('creado_en', { ascending: false });

    if (error) {
      return res.status(500).json({ error: `No se pudo cargar cierres de turno. Detalle: ${error.message}` });
    }

    return res.json(data || []);
  } catch (error) {
    return res.status(500).json({ error: 'No se pudo cargar cierres de turno.' });
  }
});

app.listen(PORT, '0.0.0.0', () => {
  console.log(`VCV Pro corriendo en http://0.0.0.0:${PORT}`);
});