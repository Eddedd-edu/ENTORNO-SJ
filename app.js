// =================================================
// app.js - Módulo principal
// =================================================

// ---------- DATOS GLOBALES (HEAD) ----------
window.listaPreguntas = [
    "Presenta los temas con mucha claridad",
    "Comunica claramente los objetivos de cada clase",
    "Responde las dudas de los estudiantes en clase",
    "Expresa expectativas positivas de los estudiantes",
    "Explica los criterios de evaluación de la materia",
    "Evalúa adecuadamente la materia",
    "Programa y coordina salidas pedagógicas",
    "Atiende dudas académicas fuera de clase",
    "Realiza actividades de recuperación y refuerzo",
    "Indica normas de comportamiento claras",
    "Es respetado por todos los estudiantes",
    "Realiza clases activas y dinámicas",
    "Informa a padres sobre el desempeño",
    "Sus orientaciones son seguidas por todos",
    "Las clases son interesantes y llamativas",
    "Empiezan y terminan a la hora indicada",
    "Desarrollan los temas en el tiempo indicado",
    "Tratan temas importantes para la comunidad"
];
window.estudiantesData = [];
const URL_ARCHIVO_GITHUB =
    "https://raw.githubusercontent.com/Eddedd-edu/ENTORNOVIRTUAL/main/students-6.xlsx";

async function cargarEstudiantesDesdeGitHub() {
    try {
        const respuesta = await fetch(URL_ARCHIVO_GITHUB);
        if (!respuesta.ok) throw new Error("Error HTTP al descargar: " + respuesta.status);
        const arrayBuffer = await respuesta.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        const nombrePrimeraHoja = workbook.SheetNames[0];
        const hoja = workbook.Sheets[nombrePrimeraHoja];
        const datosConvertidos = XLSX.utils.sheet_to_json(hoja);
        if (datosConvertidos && datosConvertidos.length > 0) {
            window.estudiantesData = datosConvertidos;
            console.log("✅ ¡Datos de estudiantes cargados exitosamente desde GitHub! Total:", datosConvertidos.length);
        } else {
            console.warn("⚠️ El archivo se descargó, pero parece estar vacío.");
        }
    } catch (error) {
        console.error("❌ Error al cargar los datos desde GitHub:", error);
        throw error;
    }
}
window.cargarEstudiantesDesdeGitHub = cargarEstudiantesDesdeGitHub;

// ---------- MÓDULO FIREBASE ----------
import { initializeApp } from "https://www.gstatic.com/firebasejs/12.9.0/firebase-app.js";
import { getFirestore, collection, getDocs, addDoc } from "https://www.gstatic.com/firebasejs/12.9.0/firebase-firestore.js";
import { getAuth, signInWithEmailAndPassword, signOut, onAuthStateChanged } from "https://www.gstatic.com/firebasejs/12.9.0/firebase-auth.js";

const firebaseConfig = {
    apiKey: "AIzaSyCw4JnCCFHVogAEXncodxi9jnwigO7qUIA",
    authDomain: "quimicaquest.firebaseapp.com",
    projectId: "quimicaquest",
    storageBucket: "quimicaquest.firebasestorage.app",
    messagingSenderId: "796534851347",
    appId: "1:796534851347:web:ae85716a8b612d889b3ce6"
};
const app = initializeApp(firebaseConfig);
const db = getFirestore(app);
const auth = getAuth(app);

// Variables de estado
let datosGlobal = [];
window.datosFiltrados = [];
let chart;

// ---------- MANEJO DE LA ENCUESTA ----------
const formEncuesta = document.getElementById("formEncuesta");
formEncuesta.addEventListener("submit", async (e) => {
    e.preventDefault();
    const jornada = document.getElementById("jornada").value.trim();
    const grado = document.getElementById("grado").value.trim();
    const fecha = document.getElementById("fecha").value;
    const asignatura = document.getElementById("asignatura").value.trim();
    const establecimiento = document.getElementById("establecimiento").value.trim();
    const q1 = document.querySelector('input[name="q1"]:checked');
    if (!q1) { alert("Por favor responda la pregunta 1."); return; }
    const respuestas = {};
    for (let i = 2; i <= 19; i++) {
        const sel = document.querySelector(`input[name="q${i}"]:checked`);
        if (!sel) { alert(`Por favor responda la pregunta ${i}.`); return; }
        respuestas[`q${i}`] = sel.value;
    }
    respuestas["q1"] = q1.value;
    const recursos = [];
    document.querySelectorAll(".recursos:checked").forEach(cb => recursos.push(cb.value));
    const data = { establecimiento, jornada, grado, fecha, asignatura, respuestas, recursos, timestamp: new Date() };
    const btnSubmit = document.querySelector(".submit");
    const originalHTML = btnSubmit.innerHTML;
    btnSubmit.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Guardando...';
    btnSubmit.disabled = true;
    try {
        await addDoc(collection(db, "encuestas_estudiantes"), data);
        alert("✅ Encuesta guardada correctamente en la nube.");
        formEncuesta.reset();
        cerrarEncuesta();
    } catch (err) {
        console.error(err);
        alert("❌ Error al guardar la encuesta. Intente nuevamente.");
    } finally {
        btnSubmit.innerHTML = originalHTML;
        btnSubmit.disabled = false;
    }
});

// ---------- AUTENTICACIÓN Y CARGA DE DATOS ----------
window.login = async function () {
    const email = document.getElementById("email").value;
    const password = document.getElementById("password").value;
    const btn = document.querySelector('#modalLogin button');
    const originalText = btn.innerHTML;
    btn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Cargando...';
    try {
        await signInWithEmailAndPassword(auth, email, password);
        cerrarLogin();
        await window.cargarDatos();
        document.getElementById("modalPanel").style.display = "flex";
    } catch (err) {
        console.error(err);
        alert("Credenciales incorrectas o error de conexión.");
    } finally {
        btn.innerHTML = originalText;
    }
};

window.cargarDatos = async function () {
    try {
        const snapshot = await getDocs(collection(db, "encuestas_estudiantes"));
        datosGlobal = [];
        snapshot.forEach(doc => datosGlobal.push(doc.data()));
        poblarFiltros();
        aplicarFiltros();
    } catch (e) {
        console.error("Error leyendo encuestas:", e);
        alert("Error de permisos. Revisa la consola (Presiona F12).");
    }
};

window.aplicarFiltros = function () {
    const gradoFiltro = document.getElementById("filtroGrado").value;
    const asignaturaFiltro = document.getElementById("filtroAsignatura").value;
    window.datosFiltrados = datosGlobal.filter(d => {
        return (gradoFiltro === "" || d.grado === gradoFiltro) &&
               (asignaturaFiltro === "" || d.asignatura === asignaturaFiltro);
    });
    document.getElementById("totalEncuestas").innerText = window.datosFiltrados.length;
    let conteo = { Nunca: 0, "Algunas veces": 0, "Casi siempre": 0, Siempre: 0 };
    let suma = 0, totalRespuestas = 0;
    window.datosFiltrados.forEach(d => {
        const respObj = d.respuestas || {};
        Object.values(respObj).forEach(r => {
            if (conteo.hasOwnProperty(r)) conteo[r]++;
            suma += (r === "Nunca" ? 1 : r === "Algunas veces" ? 2 : r === "Casi siempre" ? 3 : r === "Siempre" ? 4 : 0);
            if (r !== "Sí" && r !== "No") totalRespuestas++;
        });
    });
    const promedio = totalRespuestas > 0 ? (suma / totalRespuestas).toFixed(2) : "0.00";
    document.getElementById("promedioGeneral").innerText = promedio;
    generarGrafico(conteo);
};

function generarGrafico(conteo) {
    const ctx = document.getElementById("graficoGeneral");
    if (chart) chart.destroy();
    Chart.defaults.color = '#ffffff';
    Chart.defaults.font.family = "'Poppins', sans-serif";
    chart = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: Object.keys(conteo),
            datasets: [{
                label: 'Frecuencia de Respuestas',
                data: Object.values(conteo),
                backgroundColor: ['#ff4757', '#ffa502', '#2ed573', '#1e90ff'],
                borderRadius: 8,
                borderWidth: 0
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { display: false } },
            scales: {
                y: { beginAtZero: true, grid: { color: 'rgba(255,255,255,0.1)' } },
                x: { grid: { display: false } }
            }
        }
    });
}

function poblarFiltros() {
    const selGrado = document.getElementById("filtroGrado");
    const selAsig = document.getElementById("filtroAsignatura");
    selGrado.innerHTML = '<option value="">Todos</option>';
    selAsig.innerHTML = '<option value="">Todas</option>';
    const grados = [...new Set(datosGlobal.map(d => d.grado).filter(Boolean))].sort();
    const asignaturas = [...new Set(datosGlobal.map(d => d.asignatura).filter(Boolean))].sort();
    grados.forEach(g => selGrado.innerHTML += `<option value="${g}">${g}</option>`);
    asignaturas.forEach(a => selAsig.innerHTML += `<option value="${a}">${a}</option>`);
}

window.exportarExcel = function () {
    if (!window.datosFiltrados || window.datosFiltrados.length === 0) { alert("No hay datos para exportar."); return; }
    const datosExcel = window.datosFiltrados.map(d => {
        let fila = { Establecimiento: d.establecimiento, Jornada: d.jornada, Grado: d.grado, Asignatura: d.asignatura, Fecha: d.fecha, "P1_Entregó_Programa": d.respuestas?.q1 || '' };
        for (let i = 2; i <= 19; i++) { fila[`Pregunta_${i}`] = d.respuestas?.[`q${i}`] || ''; }
        fila.Recursos_Usados = d.recursos ? d.recursos.join(', ') : '';
        return fila;
    });
    const hoja = XLSX.utils.json_to_sheet(datosExcel);
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Estadisticas");
    XLSX.writeFile(libro, "Reporte_SanJose.xlsx");
};

window.exportarPDF = async function () {
    if (!window.datosFiltrados || window.datosFiltrados.length === 0) { alert("No hay datos para generar el informe."); return; }
    const btnPdf = document.querySelector('.btn-pdf');
    const originalText = btnPdf.innerHTML;
    btnPdf.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Generando Informe...';
    btnPdf.disabled = true;
    try {
        const { jsPDF } = window.jspdf;
        const pdf = new jsPDF('p', 'mm', 'a4');
        const pageWidth = pdf.internal.pageSize.getWidth();
        let y = 20;
        let total = window.datosFiltrados.length;
        let q1Si = 0;
        let sumasPorPregunta = {};
        let conteoRecursos = {};
        for (let i = 2; i <= 19; i++) sumasPorPregunta[`q${i}`] = 0;
        window.datosFiltrados.forEach(d => {
            if (d.respuestas?.q1 === "Sí") q1Si++;
            for (let i = 2; i <= 19; i++) {
                let val = d.respuestas?.[`q${i}`];
                let num = val === "Nunca" ? 1 : val === "Algunas veces" ? 2 : val === "Casi siempre" ? 3 : val === "Siempre" ? 4 : 0;
                sumasPorPregunta[`q${i}`] += num;
            }
            if (d.recursos) { d.recursos.forEach(r => { conteoRecursos[r] = (conteoRecursos[r] || 0) + 1; }); }
        });
        let q1Porcentaje = ((q1Si / total) * 100).toFixed(1);
        let promediosPreguntas = [];
        for (let i = 2; i <= 19; i++) { promediosPreguntas.push({ num: i, texto: window.listaPreguntas[i - 2], promedio: total > 0 ? (sumasPorPregunta[`q${i}`] / total) : 0 }); }
        promediosPreguntas.sort((a, b) => b.promedio - a.promedio);
        let fortalezas = promediosPreguntas.slice(0, 2);
        let mejoras = promediosPreguntas.slice(-2).reverse();
        let recursosOrdenados = Object.entries(conteoRecursos).sort((a, b) => b[1] - a[1]);
        pdf.setFont("helvetica", "bold"); pdf.setFontSize(18); pdf.setTextColor(15, 61, 30);
        pdf.text("INFORME DE EVALUACIÓN DOCENTE", pageWidth / 2, y, { align: "center" }); y += 8;
        pdf.setFont("helvetica", "normal"); pdf.setFontSize(11); pdf.setTextColor(50, 50, 50);
        const grado = document.getElementById("filtroGrado").value || 'Todos los grados';
        const asig = document.getElementById("filtroAsignatura").value || 'Todas las asignaturas';
        pdf.text(`Institución Educativa Técnica San José`, pageWidth / 2, y, { align: "center" }); y += 6;
        pdf.text(`Filtro aplicado: ${grado} | ${asig}`, pageWidth / 2, y, { align: "center" }); y += 15;
        pdf.setFont("helvetica", "bold"); pdf.setFontSize(14); pdf.setTextColor(0, 0, 0);
        pdf.text("1. Resumen Cuantitativo", 15, y); y += 8;
        pdf.setFont("helvetica", "normal"); pdf.setFontSize(11);
        pdf.text(`• Total de encuestas analizadas: ${total}`, 15, y); y += 6;
        pdf.text(`• Promedio General (Escala 1 a 4): ${document.getElementById("promedioGeneral").innerText}`, 15, y); y += 6;
        pdf.text(`• El ${q1Porcentaje}% de los estudiantes afirma que se entregó el programa al inicio.`, 15, y); y += 12;
        pdf.setFont("helvetica", "bold"); pdf.setFontSize(14);
        pdf.text("2. Análisis Descriptivo", 15, y); y += 8;
        pdf.setFont("helvetica", "bold"); pdf.setFontSize(11); pdf.setTextColor(26, 107, 53);
        pdf.text("Principales Fortalezas (Mejores promedios):", 15, y); y += 6;
        pdf.setFont("helvetica", "normal"); pdf.setTextColor(50, 50, 50);
        fortalezas.forEach(f => { let texto = `• P${f.num}: ${f.texto} (Promedio: ${f.promedio.toFixed(2)})`; let lineas = pdf.splitTextToSize(texto, pageWidth - 30); pdf.text(lineas, 15, y); y += lineas.length * 5; }); y += 4;
        pdf.setFont("helvetica", "bold"); pdf.setTextColor(200, 50, 50);
        pdf.text("Oportunidades de Mejora (Promedios más bajos):", 15, y); y += 6;
        pdf.setFont("helvetica", "normal"); pdf.setTextColor(50, 50, 50);
        mejoras.forEach(m => { let texto = `• P${m.num}: ${m.texto} (Promedio: ${m.promedio.toFixed(2)})`; let lineas = pdf.splitTextToSize(texto, pageWidth - 30); pdf.text(lineas, 15, y); y += lineas.length * 5; }); y += 4;
        pdf.setFont("helvetica", "bold"); pdf.setTextColor(0, 0, 0);
        pdf.text("Recursos Didácticos más utilizados:", 15, y); y += 6;
        pdf.setFont("helvetica", "normal");
        if (recursosOrdenados.length > 0) { recursosOrdenados.slice(0, 3).forEach(r => { pdf.text(`• ${r[0]} (${r[1]} menciones)`, 15, y); y += 6; }); } else { pdf.text("• No se registraron recursos en estas encuestas.", 15, y); y += 6; } y += 10;
        pdf.setFont("helvetica", "bold"); pdf.setFontSize(14);
        pdf.text("3. Gráfico de Frecuencia de Respuestas", 15, y); y += 5;
        const elemento = document.getElementById("graficoGeneral");
        const canvas = await html2canvas(elemento, { scale: 2, backgroundColor: "#1a6b35" });
        const imgData = canvas.toDataURL('image/png');
        const imgWidth = pageWidth - 30;
        const imgHeight = (canvas.height * imgWidth) / canvas.width;
        if (y + imgHeight > pdf.internal.pageSize.getHeight() - 15) { pdf.addPage(); y = 20; }
        pdf.addImage(imgData, 'PNG', 15, y, imgWidth, imgHeight);
        let nombreArchivo = `Informe_Evaluacion_${grado}_${asig}.pdf`.replace(/ /g, "_");
        pdf.save(nombreArchivo);
    } catch (err) { console.error("Error al exportar PDF: ", err); alert("Ocurrió un error al generar el PDF."); }
    finally { btnPdf.innerHTML = originalText; btnPdf.disabled = false; }
};

// ---------- CONFIGURACIÓN DEL DASHBOARD ----------
const STORAGE_KEY = 'dashboard_config_sanjose_v3';

function getDefaultConfig() {
    return {
        header: {
            titulo: 'ENTORNO VIRTUAL SJ',
            subtitulo: 'I.E.T. San José - Fresno Tolima',
            logo: 'logo.png'
        },
        apariencia: {
            verde: '#0f3d1e',
            verdeClaro: '#1a6b35',
            amarillo: '#f2b705'
        },
        botones: [
            { id: 1, icono: 'fas fa-flask', titulo: 'Laboratorio Virtual SJ', descripcion: 'Haz click para elegir laboratorio', tipo: 'modal', modalId: 'modalLabs', link: '', customModalId: null, alerta: false },
            { id: 2, icono: 'fas fa-folder-open', titulo: 'Material de Apoyo', descripcion: 'Guías, talleres y documentos', tipo: 'link', modalId: '', link: 'https://sedtolimaedu-my.sharepoint.com/:f:/g/personal/edison_avendano_sedtolima_edu_co/IgDYigqdoVH1TZ2j4l1sqdAAAaDbR27cLJJhdXkSb4yQRKY?e=1c3Fdl', customModalId: null, alerta: false },
            { id: 3, icono: 'fas fa-globe', titulo: 'Recursos Externos', descripcion: 'Simulaciones y herramientas', tipo: 'modal', modalId: 'modalRecursosExternos', link: '', customModalId: null, alerta: false },
            { id: 4, icono: 'fas fa-bullhorn', titulo: 'Tablero de Anuncios', descripcion: 'Novedades y recordatorios', tipo: 'modal', modalId: 'modalAnuncios', link: '', customModalId: null, alerta: true },
            { id: 5, icono: 'fas fa-id-card', titulo: 'Consultar Credenciales', descripcion: 'Busca tu código y contraseña', tipo: 'modal', modalId: 'modalCredenciales', link: '', customModalId: null, alerta: false },
            { id: 6, icono: 'fas fa-tasks', titulo: 'Quizzes', descripcion: 'Plataforma de pruebas', tipo: 'link', modalId: '', link: 'https://eddedd-edu.github.io/quizzes/#', customModalId: null, alerta: false },
            { id: 7, icono: 'fas fa-check-circle', titulo: 'Evaluación Docente', descripcion: 'ZipGrade', tipo: 'link', modalId: '', link: 'https://www.zipgrade.com/s/', customModalId: null, alerta: false },
            { id: 8, icono: 'fas fa-clipboard-list', titulo: 'Encuesta Estudiantes', descripcion: 'Evaluación anual (MEN)', tipo: 'modal', modalId: 'modalEncuesta', link: '', customModalId: null, alerta: false },
            { id: 9, icono: 'fas fa-chart-pie', titulo: 'Panel Estadístico', descripcion: 'Acceso restringido', tipo: 'modal', modalId: 'modalLogin', link: '', customModalId: null, alerta: false }
        ],
        anuncios: [
            { id: 1, titulo: '¡Nuevo Laboratorio: CarbonoQuest PRO!', contenido: 'Ya puedes acceder al entorno virtual de Química Orgánica. Explora las propiedades del átomo de carbono, tipos de fórmulas y supera el reto de síntesis.', color: '#2ed573', link: 'https://eddedd-edu.github.io/Carbonquest/', btnTexto: 'Ingresar al Laboratorio', etiqueta: '¡Nuevo Recurso!' },
            { id: 2, titulo: '¡Bienvenidos al Entorno Virtual!', contenido: 'Ya pueden consultar sus contraseñas en la sección "Consultar Credenciales". Recuerden que necesitarán su Código ZipGrade y su Apellido para ingresar.', color: '#f2b705', link: '', btnTexto: '', etiqueta: 'Publicado recientemente' },
            { id: 3, titulo: 'Nuevo Material Disponible', contenido: 'Se ha subido la guía de estudio para esta semana en la carpeta de <strong>Material de Apoyo</strong>. Por favor, revísenla antes de la próxima clase.', color: '#20c997', link: '', btnTexto: '', etiqueta: 'Recordatorio' },
            { id: 4, titulo: '¡Nuevo Desafío: ScapeRoom!', contenido: 'Pon a prueba tus conocimientos químicos para lograr escapar de nuestro laboratorio secreto. ¿Aceptas el reto?', color: '#ff4757', link: 'https://eddedd-edu.github.io/scapeRoom/', btnTexto: 'Entrar al ScapeRoom', etiqueta: '¡Nuevo Evento!' }
        ],
        labs: [
            { id: 1, titulo: 'Tabla Periódica', descripcion: 'Explora los elementos químicos', icono: 'fas fa-table', link: 'https://eddedd-edu.github.io/TABLAPER/', colorIcono: '' },
            { id: 2, titulo: 'Leyes de los Gases', descripcion: '', icono: 'fas fa-wind', link: 'https://eddedd-edu.github.io/Lab-LeyesGas/', colorIcono: '' },
            { id: 3, titulo: 'Laboratorio del Átomo', descripcion: '', icono: 'fas fa-atom', link: 'https://eddedd-edu.github.io/Lab-Atomo/', colorIcono: '' },
            { id: 4, titulo: 'Laboratorio de Enlaces', descripcion: '', icono: 'fas fa-project-diagram', link: 'https://eddedd-edu.github.io/Lab-Enlaces/', colorIcono: '' },
            { id: 5, titulo: 'CarbonoQuest PRO', descripcion: 'Química Orgánica', icono: 'fas fa-flask', link: 'https://eddedd-edu.github.io/Carbonquest/', colorIcono: '#2ed573' },
            { id: 6, titulo: 'ScapeRoom', descripcion: 'Reto de Escape', icono: 'fas fa-door-closed', link: 'https://eddedd-edu.github.io/scapeRoom/', colorIcono: '#ff4757' }
        ],
        recursosExternos: [
            { id: 1, titulo: 'Simulaciones PhET', descripcion: 'Simulaciones interactivas de Química', icono: 'fas fa-laptop-code', link: 'https://phet.colorado.edu/es/simulations/filter?subjects=chemistry&type=html', colorIcono: '' },
            { id: 2, titulo: 'Tabla Periódica Dinámica', descripcion: 'Propiedades y elementos', icono: 'fas fa-table', link: 'https://script.google.com/macros/s/AKfycbxlKU0bDvQeNPebN6Cew_YbXfQQWpXMFId_pZqdh2zq3Umnx6iCPRI4pzXV0eoaNVmo/exec', colorIcono: '' }
        ],
        customModals: []
    };
}

function cargarConfiguracion() {
    try {
        const guardado = localStorage.getItem(STORAGE_KEY);
        if (guardado) {
            const parsed = JSON.parse(guardado);
            return mergeConfig(getDefaultConfig(), parsed);
        }
    } catch (e) { console.warn('Error al cargar configuración, usando predeterminada.', e); }
    return getDefaultConfig();
}

function mergeConfig(def, saved) {
    const merged = { ...def };
    if (saved.header) merged.header = { ...def.header, ...saved.header };
    if (saved.apariencia) merged.apariencia = { ...def.apariencia, ...saved.apariencia };
    if (saved.botones && Array.isArray(saved.botones)) merged.botones = saved.botones;
    if (saved.anuncios && Array.isArray(saved.anuncios)) merged.anuncios = saved.anuncios;
    if (saved.labs && Array.isArray(saved.labs)) merged.labs = saved.labs;
    if (saved.recursosExternos && Array.isArray(saved.recursosExternos)) merged.recursosExternos = saved.recursosExternos;
    if (saved.customModals && Array.isArray(saved.customModals)) merged.customModals = saved.customModals;
    return merged;
}

function guardarConfiguracion(config) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(config));
}

let dashboardConfig = cargarConfiguracion();
guardarConfiguracion(dashboardConfig);

// Aplicar apariencia
function aplicarApariencia() {
    const ap = dashboardConfig.apariencia;
    document.documentElement.style.setProperty('--verde', ap.verde);
    document.documentElement.style.setProperty('--verde-claro', ap.verdeClaro);
    document.documentElement.style.setProperty('--amarillo', ap.amarillo);
    document.getElementById('headerTitulo').textContent = dashboardConfig.header.titulo;
    document.getElementById('headerSubtitulo').textContent = dashboardConfig.header.subtitulo;
}

// ==================== RENDERIZADO DEL MENÚ PRINCIPAL ====================
function renderizarMenu() {
    const grid = document.getElementById('menuGrid');
    grid.innerHTML = '';
    dashboardConfig.botones.forEach(btn => {
        const card = document.createElement('div');
        card.className = 'menu-card';
        if (btn.alerta) card.classList.add('has-alert');
        card.setAttribute('data-id', btn.id);
        card.innerHTML = `<i class="${btn.icono}"></i><h3>${btn.titulo}</h3><p>${btn.descripcion}</p>`;
        card.addEventListener('click', () => ejecutarAccionBoton(btn));
        grid.appendChild(card);
    });
}

function ejecutarAccionBoton(btn) {
    if (btn.tipo === 'link' && btn.link) {
        window.open(btn.link, '_blank');
    } else if (btn.tipo === 'modal' && btn.modalId) {
        const modalMap = {
            'modalLabs': abrirLabs,
            'modalAnuncios': abrirAnuncios,
            'modalCredenciales': abrirCredenciales,
            'modalEncuesta': abrirEncuesta,
            'modalLogin': abrirLogin,
            'modalRecursosExternos': abrirRecursosExternos
        };
        if (modalMap[btn.modalId]) modalMap[btn.modalId]();
    } else if (btn.tipo === 'customModal' && btn.customModalId) {
        abrirModalPersonalizado(btn.customModalId);
    }
}

// ==================== RENDERIZADO DE ANUNCIOS ====================
function renderizarAnuncios() {
    const container = document.getElementById('anunciosContainer');
    container.innerHTML = '';
    dashboardConfig.anuncios.forEach(an => {
        const div = document.createElement('div');
        div.style.cssText = `background: rgba(0,0,0,0.2); border-left: 4px solid ${an.color}; padding: 15px; border-radius: 8px;`;
        let html = `<h4 style="color: ${an.color}; margin-bottom: 5px;">${an.titulo}</h4>`;
        html += `<p style="font-size: 0.95rem; margin-bottom: 5px;">${an.contenido}</p>`;
        if (an.link && an.btnTexto) html += `<a href="${an.link}" target="_blank" style="display:inline-block; margin-top:8px; padding:8px 15px; background:${an.color}; color:#000; text-decoration:none; border-radius:8px; font-weight:bold; font-size:0.9rem;">${an.btnTexto}</a><br>`;
        if (an.etiqueta) html += `<span style="font-size: 0.8rem; opacity: 0.6; margin-top:10px; display:inline-block;"><i class="far fa-calendar-alt"></i> ${an.etiqueta}</span>`;
        div.innerHTML = html;
        container.appendChild(div);
    });
}

// ==================== RENDERIZADO DE LABS ====================
function renderizarLabs() {
    const container = document.getElementById('labsContainer');
    container.innerHTML = '';
    dashboardConfig.labs.forEach(lab => {
        const card = document.createElement('div');
        card.className = 'menu-card';
        card.style.padding = '20px';
        if (lab.colorIcono) card.style.borderColor = lab.colorIcono;
        card.innerHTML = `<i class="${lab.icono}" style="${lab.colorIcono ? 'color:' + lab.colorIcono : ''}"></i><h3 style="${lab.colorIcono ? 'color:' + lab.colorIcono : ''}">${lab.titulo}</h3>${lab.descripcion ? '<p>' + lab.descripcion + '</p>' : ''}`;
        card.addEventListener('click', () => window.open(lab.link, '_blank'));
        container.appendChild(card);
    });
}

// ==================== RENDERIZADO DE RECURSOS EXTERNOS ====================
function renderizarRecursosExternos() {
    const container = document.getElementById('recursosExternosContainer');
    container.innerHTML = '';
    dashboardConfig.recursosExternos.forEach(rec => {
        const card = document.createElement('div');
        card.className = 'menu-card';
        card.style.padding = '20px';
        card.innerHTML = `<i class="${rec.icono}"></i><h3>${rec.titulo}</h3>${rec.descripcion ? '<p>' + rec.descripcion + '</p>' : ''}`;
        card.addEventListener('click', () => window.open(rec.link, '_blank'));
        container.appendChild(card);
    });
}

// ==================== RENDERIZADO DE MODALES PERSONALIZADOS ====================
function renderizarCustomModals() {
    document.querySelectorAll('.modal-custom').forEach(el => el.remove());
    dashboardConfig.customModals.forEach(modal => {
        const modalDiv = document.createElement('div');
        modalDiv.className = 'modal modal-custom';
        modalDiv.id = `modalCustom_${modal.id}`;
        modalDiv.innerHTML = `
            <div class="modal-content" style="max-width:600px; border-top: 5px solid ${modal.color || '#f2b705'};">
                <div class="close-btn" onclick="cerrarModalPersonalizado(${modal.id})"><i class="fas fa-times"></i></div>
                <h2>${modal.titulo}</h2>
                <div>${modal.contenido}</div>
            </div>`;
        document.body.appendChild(modalDiv);
    });
}

function abrirModalPersonalizado(id) {
    const modal = document.getElementById(`modalCustom_${id}`);
    if (modal) modal.style.display = 'flex';
    else alert('Modal personalizado no encontrado.');
}
function cerrarModalPersonalizado(id) {
    const modal = document.getElementById(`modalCustom_${id}`);
    if (modal) modal.style.display = 'none';
}

// ---------- ADMIN: ABRIR/CERRAR ----------
window.abrirAdminDashboard = function () {
    document.getElementById('modalAdmin').style.display = 'flex';
    refrescarListaBotonesAdmin();
    refrescarListaAnunciosAdmin();
    refrescarListaLabsAdmin();
    refrescarListaRecursosExternosAdmin();
    refrescarListaModalesPersonalizadosAdmin();
    cargarCamposApariencia();
    switchAdminTab('botones');
};
window.cerrarAdminDashboard = function () {
    document.getElementById('modalAdmin').style.display = 'none';
};

window.switchAdminTab = function (tab) {
    document.querySelectorAll('.admin-tab').forEach(t => t.classList.remove('active'));
    document.querySelectorAll('.admin-tab-content').forEach(c => c.classList.remove('active'));
    const tabBtn = document.querySelector(`.admin-tab[onclick*="${tab}"]`);
    if (tabBtn) tabBtn.classList.add('active');
    const tabContent = document.getElementById('tab-' + tab);
    if (tabContent) tabContent.classList.add('active');
    if (tab === 'botones') { refrescarListaBotonesAdmin(); refrescarPreviewMini(); }
    if (tab === 'anuncios') refrescarListaAnunciosAdmin();
    if (tab === 'labs') { refrescarListaLabsAdmin(); refrescarListaRecursosExternosAdmin(); }
    if (tab === 'modales') refrescarListaModalesPersonalizadosAdmin();
    if (tab === 'apariencia') cargarCamposApariencia();
};

// ---------- ADMIN: BOTONES ----------
function refrescarListaBotonesAdmin() {
    const lista = document.getElementById('listaBotonesAdmin');
    document.getElementById('contadorBotones').textContent = dashboardConfig.botones.length;
    lista.innerHTML = dashboardConfig.botones.map((btn, index) => `
        <div class="btn-list-item">
            <div class="btn-icon-preview"><i class="${btn.icono}"></i></div>
            <div class="btn-info">
                <strong>${btn.titulo}</strong>
                <small>${btn.descripcion} &nbsp;|&nbsp; <span class="badge ${btn.tipo === 'modal' ? 'badge-modal' : btn.tipo === 'link' ? 'badge-link' : 'badge-alert'}">${btn.tipo === 'modal' ? 'Modal: ' + btn.modalId : btn.tipo === 'link' ? 'Enlace' : 'Modal Personalizado'}</span> ${btn.alerta ? '<span class="badge badge-alert">Alerta</span>' : ''}</small>
            </div>
            <div class="btn-actions">
                <button class="btn-sm btn-outline" onclick="editarBoton(${btn.id})"><i class="fas fa-edit"></i></button>
                <button class="btn-sm btn-outline" onclick="moverBoton(${index}, -1)" ${index === 0 ? 'disabled' : ''}><i class="fas fa-arrow-up"></i></button>
                <button class="btn-sm btn-outline" onclick="moverBoton(${index}, 1)" ${index === dashboardConfig.botones.length - 1 ? 'disabled' : ''}><i class="fas fa-arrow-down"></i></button>
                <button class="btn-sm btn-danger" onclick="eliminarBoton(${btn.id})"><i class="fas fa-trash"></i></button>
            </div>
        </div>
    `).join('');
    refrescarPreviewMini();
}

function refrescarPreviewMini() {
    const preview = document.getElementById('previewMiniMenu');
    preview.innerHTML = dashboardConfig.botones.map(btn => `<div class="mini-card"><i class="${btn.icono}"></i><strong>${btn.titulo.substring(0, 20)}</strong></div>`).join('');
}

window.moverBoton = function (index, direccion) {
    const newIndex = index + direccion;
    if (newIndex < 0 || newIndex >= dashboardConfig.botones.length) return;
    [dashboardConfig.botones[index], dashboardConfig.botones[newIndex]] = [dashboardConfig.botones[newIndex], dashboardConfig.botones[index]];
    guardarConfiguracion(dashboardConfig);
    refrescarListaBotonesAdmin();
    renderizarMenu();
    mostrarToast('Orden actualizado ✅');
};

window.eliminarBoton = function (id) {
    if (!confirm('¿Eliminar este botón del menú?')) return;
    dashboardConfig.botones = dashboardConfig.botones.filter(b => b.id !== id);
    guardarConfiguracion(dashboardConfig);
    refrescarListaBotonesAdmin();
    renderizarMenu();
    mostrarToast('Botón eliminado 🗑️');
};

window.agregarNuevoBoton = function () {
    const nuevoId = Math.max(0, ...dashboardConfig.botones.map(b => b.id)) + 1;
    document.getElementById('editorBotonId').value = nuevoId;
    document.getElementById('editorBotonTitulo').textContent = 'Agregar Nuevo Botón';
    document.getElementById('editorBotonTituloInput').value = '';
    document.getElementById('editorBotonDesc').value = '';
    document.getElementById('editorBotonIcono').value = 'fas fa-circle';
    document.getElementById('editorBotonTipo').value = 'modal';
    document.getElementById('editorBotonModalId').value = 'modalLabs';
    document.getElementById('editorBotonLink').value = '';
    document.getElementById('editorBotonAlerta').checked = false;
    toggleEditorBotonCampos();
    document.getElementById('modalEditorBoton').style.display = 'flex';
};

window.editarBoton = function (id) {
    const btn = dashboardConfig.botones.find(b => b.id === id);
    if (!btn) return;
    document.getElementById('editorBotonId').value = btn.id;
    document.getElementById('editorBotonTitulo').textContent = 'Editar Botón';
    document.getElementById('editorBotonTituloInput').value = btn.titulo;
    document.getElementById('editorBotonDesc').value = btn.descripcion;
    document.getElementById('editorBotonIcono').value = btn.icono;
    document.getElementById('editorBotonTipo').value = btn.tipo || 'modal';
    document.getElementById('editorBotonModalId').value = btn.modalId || 'modalLabs';
    document.getElementById('editorBotonLink').value = btn.link || '';
    document.getElementById('editorBotonAlerta').checked = btn.alerta || false;
    toggleEditorBotonCampos();
    if (btn.tipo === 'customModal') cargarOpcionesCustomModalsBotonEditor(btn.customModalId);
    document.getElementById('modalEditorBoton').style.display = 'flex';
};

window.toggleEditorBotonCampos = function () {
    const tipo = document.getElementById('editorBotonTipo').value;
    document.getElementById('editorBotonModalSelect').style.display = tipo === 'modal' ? 'block' : 'none';
    document.getElementById('editorBotonLinkDiv').style.display = tipo === 'link' ? 'block' : 'none';
    document.getElementById('editorBotonCustomModalDiv').style.display = tipo === 'customModal' ? 'block' : 'none';
    if (tipo === 'customModal') cargarOpcionesCustomModalsBotonEditor();
};

function cargarOpcionesCustomModalsBotonEditor(preseleccionado) {
    const select = document.getElementById('editorBotonCustomModalId');
    select.innerHTML = dashboardConfig.customModals.map(m => `<option value="${m.id}" ${preseleccionado == m.id ? 'selected' : ''}>${m.titulo}</option>`).join('');
}

window.guardarEdicionBoton = function () {
    const id = parseInt(document.getElementById('editorBotonId').value);
    const titulo = document.getElementById('editorBotonTituloInput').value.trim();
    const descripcion = document.getElementById('editorBotonDesc').value.trim();
    const icono = document.getElementById('editorBotonIcono').value.trim();
    const tipo = document.getElementById('editorBotonTipo').value;
    const modalId = document.getElementById('editorBotonModalId').value;
    const link = document.getElementById('editorBotonLink').value.trim();
    const alerta = document.getElementById('editorBotonAlerta').checked;
    let customModalId = null;
    if (tipo === 'customModal') {
        customModalId = parseInt(document.getElementById('editorBotonCustomModalId').value);
        if (!customModalId) { alert('Debes seleccionar un modal personalizado.'); return; }
    }
    if (!titulo || !icono) { alert('Título e Icono son obligatorios.'); return; }
    if (tipo === 'link' && !link) { alert('Debes ingresar un enlace para botones de tipo "link".'); return; }
    const existente = dashboardConfig.botones.find(b => b.id === id);
    const nuevoBoton = { id, icono, titulo, descripcion, tipo, modalId: tipo === 'modal' ? modalId : '', link: tipo === 'link' ? link : '', customModalId: tipo === 'customModal' ? customModalId : null, alerta };
    if (existente) Object.assign(existente, nuevoBoton);
    else dashboardConfig.botones.push(nuevoBoton);
    guardarConfiguracion(dashboardConfig);
    cerrarEditorBoton();
    refrescarListaBotonesAdmin();
    renderizarMenu();
    mostrarToast('Botón guardado ✅');
};

window.cerrarEditorBoton = function () { document.getElementById('modalEditorBoton').style.display = 'none'; };

window.resetearBotones = function () {
    if (!confirm('¿Restaurar todos los botones del menú a sus valores predeterminados?')) return;
    dashboardConfig.botones = getDefaultConfig().botones;
    guardarConfiguracion(dashboardConfig);
    refrescarListaBotonesAdmin();
    renderizarMenu();
    mostrarToast('Botones restaurados 🔄');
};

// ---------- ADMIN: ANUNCIOS ----------
function refrescarListaAnunciosAdmin() {
    const lista = document.getElementById('listaAnunciosAdmin');
    lista.innerHTML = dashboardConfig.anuncios.map((an, index) => `
        <div class="btn-list-item">
            <div style="width:6px; height:40px; background:${an.color}; border-radius:3px; flex-shrink:0;"></div>
            <div class="btn-info"><strong>${an.titulo}</strong><small>${an.contenido.substring(0, 60)}...</small></div>
            <div class="btn-actions">
                <button class="btn-sm btn-outline" onclick="editarAnuncio(${an.id})"><i class="fas fa-edit"></i></button>
                <button class="btn-sm btn-outline" onclick="moverAnuncio(${index}, -1)" ${index === 0 ? 'disabled' : ''}><i class="fas fa-arrow-up"></i></button>
                <button class="btn-sm btn-outline" onclick="moverAnuncio(${index}, 1)" ${index === dashboardConfig.anuncios.length - 1 ? 'disabled' : ''}><i class="fas fa-arrow-down"></i></button>
                <button class="btn-sm btn-danger" onclick="eliminarAnuncio(${an.id})"><i class="fas fa-trash"></i></button>
            </div>
        </div>
    `).join('');
}

window.agregarNuevoAnuncio = function () {
    const nuevoId = Math.max(0, ...dashboardConfig.anuncios.map(a => a.id)) + 1;
    document.getElementById('editorAnuncioId').value = nuevoId;
    document.getElementById('editorAnuncioTitulo').textContent = 'Agregar Nuevo Anuncio';
    document.getElementById('editorAnuncioTituloInput').value = '';
    document.getElementById('editorAnuncioContenido').value = '';
    document.getElementById('editorAnuncioColor').value = '#2ed573';
    document.getElementById('editorAnuncioLink').value = '';
    document.getElementById('editorAnuncioBtnTexto').value = '';
    document.getElementById('editorAnuncioEtiqueta').value = '';
    document.getElementById('modalEditorAnuncio').style.display = 'flex';
};

window.editarAnuncio = function (id) {
    const an = dashboardConfig.anuncios.find(a => a.id === id);
    if (!an) return;
    document.getElementById('editorAnuncioId').value = an.id;
    document.getElementById('editorAnuncioTitulo').textContent = 'Editar Anuncio';
    document.getElementById('editorAnuncioTituloInput').value = an.titulo;
    document.getElementById('editorAnuncioContenido').value = an.contenido;
    document.getElementById('editorAnuncioColor').value = an.color;
    document.getElementById('editorAnuncioLink').value = an.link || '';
    document.getElementById('editorAnuncioBtnTexto').value = an.btnTexto || '';
    document.getElementById('editorAnuncioEtiqueta').value = an.etiqueta || '';
    document.getElementById('modalEditorAnuncio').style.display = 'flex';
};

window.guardarEdicionAnuncio = function () {
    const id = parseInt(document.getElementById('editorAnuncioId').value);
    const titulo = document.getElementById('editorAnuncioTituloInput').value.trim();
    const contenido = document.getElementById('editorAnuncioContenido').value.trim();
    const color = document.getElementById('editorAnuncioColor').value;
    const link = document.getElementById('editorAnuncioLink').value.trim();
    const btnTexto = document.getElementById('editorAnuncioBtnTexto').value.trim();
    const etiqueta = document.getElementById('editorAnuncioEtiqueta').value.trim();
    if (!titulo || !contenido) { alert('Título y Contenido son obligatorios.'); return; }
    const existente = dashboardConfig.anuncios.find(a => a.id === id);
    const nuevoAnuncio = { id, titulo, contenido, color, link, btnTexto, etiqueta };
    if (existente) Object.assign(existente, nuevoAnuncio);
    else dashboardConfig.anuncios.push(nuevoAnuncio);
    guardarConfiguracion(dashboardConfig);
    cerrarEditorAnuncio();
    refrescarListaAnunciosAdmin();
    renderizarAnuncios();
    mostrarToast('Anuncio guardado ✅');
};

window.cerrarEditorAnuncio = function () { document.getElementById('modalEditorAnuncio').style.display = 'none'; };

window.moverAnuncio = function (index, direccion) {
    const newIndex = index + direccion;
    if (newIndex < 0 || newIndex >= dashboardConfig.anuncios.length) return;
    [dashboardConfig.anuncios[index], dashboardConfig.anuncios[newIndex]] = [dashboardConfig.anuncios[newIndex], dashboardConfig.anuncios[index]];
    guardarConfiguracion(dashboardConfig);
    refrescarListaAnunciosAdmin();
    renderizarAnuncios();
    mostrarToast('Orden actualizado ✅');
};

window.eliminarAnuncio = function (id) {
    if (!confirm('¿Eliminar este anuncio?')) return;
    dashboardConfig.anuncios = dashboardConfig.anuncios.filter(a => a.id !== id);
    guardarConfiguracion(dashboardConfig);
    refrescarListaAnunciosAdmin();
    renderizarAnuncios();
    mostrarToast('Anuncio eliminado 🗑️');
};

window.resetearAnuncios = function () {
    if (!confirm('¿Restaurar anuncios predeterminados?')) return;
    dashboardConfig.anuncios = getDefaultConfig().anuncios;
    guardarConfiguracion(dashboardConfig);
    refrescarListaAnunciosAdmin();
    renderizarAnuncios();
    mostrarToast('Anuncios restaurados 🔄');
};

// ---------- ADMIN: LABS Y RECURSOS EXTERNOS ----------
function refrescarListaLabsAdmin() {
    const lista = document.getElementById('listaLabsAdmin');
    lista.innerHTML = dashboardConfig.labs.map((lab, index) => `
        <div class="btn-list-item">
            <div class="btn-icon-preview"><i class="${lab.icono}" style="${lab.colorIcono ? 'color:' + lab.colorIcono : ''}"></i></div>
            <div class="btn-info"><strong>${lab.titulo}</strong><small>${lab.descripcion || lab.link}</small></div>
            <div class="btn-actions">
                <button class="btn-sm btn-outline" onclick="editarLabRecurso('lab', ${lab.id})"><i class="fas fa-edit"></i></button>
                <button class="btn-sm btn-outline" onclick="moverLabRecurso('lab', ${index}, -1)" ${index === 0 ? 'disabled' : ''}><i class="fas fa-arrow-up"></i></button>
                <button class="btn-sm btn-outline" onclick="moverLabRecurso('lab', ${index}, 1)" ${index === dashboardConfig.labs.length - 1 ? 'disabled' : ''}><i class="fas fa-arrow-down"></i></button>
                <button class="btn-sm btn-danger" onclick="eliminarLabRecurso('lab', ${lab.id})"><i class="fas fa-trash"></i></button>
            </div>
        </div>
    `).join('');
}

function refrescarListaRecursosExternosAdmin() {
    const lista = document.getElementById('listaRecursosExternosAdmin');
    lista.innerHTML = dashboardConfig.recursosExternos.map((rec, index) => `
        <div class="btn-list-item">
            <div class="btn-icon-preview"><i class="${rec.icono}"></i></div>
            <div class="btn-info"><strong>${rec.titulo}</strong><small>${rec.descripcion || rec.link}</small></div>
            <div class="btn-actions">
                <button class="btn-sm btn-outline" onclick="editarLabRecurso('recurso', ${rec.id})"><i class="fas fa-edit"></i></button>
                <button class="btn-sm btn-outline" onclick="moverLabRecurso('recurso', ${index}, -1)" ${index === 0 ? 'disabled' : ''}><i class="fas fa-arrow-up"></i></button>
                <button class="btn-sm btn-outline" onclick="moverLabRecurso('recurso', ${index}, 1)" ${index === dashboardConfig.recursosExternos.length - 1 ? 'disabled' : ''}><i class="fas fa-arrow-down"></i></button>
                <button class="btn-sm btn-danger" onclick="eliminarLabRecurso('recurso', ${rec.id})"><i class="fas fa-trash"></i></button>
            </div>
        </div>
    `).join('');
}

window.agregarNuevoLab = function () {
    const nuevoId = Math.max(0, ...dashboardConfig.labs.map(l => l.id)) + 1;
    document.getElementById('editorLabRecursoId').value = nuevoId;
    document.getElementById('editorLabRecursoTipo').value = 'lab';
    document.getElementById('editorLabRecursoTitulo').textContent = 'Agregar Nuevo Laboratorio';
    document.getElementById('editorLabRecursoTituloInput').value = '';
    document.getElementById('editorLabRecursoDesc').value = '';
    document.getElementById('editorLabRecursoIcono').value = 'fas fa-flask';
    document.getElementById('editorLabRecursoLink').value = '';
    document.getElementById('editorLabRecursoColorIcono').value = '';
    document.getElementById('modalEditorLabRecurso').style.display = 'flex';
};

window.agregarNuevoRecursoExterno = function () {
    const nuevoId = Math.max(0, ...dashboardConfig.recursosExternos.map(r => r.id)) + 1;
    document.getElementById('editorLabRecursoId').value = nuevoId;
    document.getElementById('editorLabRecursoTipo').value = 'recurso';
    document.getElementById('editorLabRecursoTitulo').textContent = 'Agregar Nuevo Recurso Externo';
    document.getElementById('editorLabRecursoTituloInput').value = '';
    document.getElementById('editorLabRecursoDesc').value = '';
    document.getElementById('editorLabRecursoIcono').value = 'fas fa-globe';
    document.getElementById('editorLabRecursoLink').value = '';
    document.getElementById('editorLabRecursoColorIcono').value = '';
    document.getElementById('modalEditorLabRecurso').style.display = 'flex';
};

window.editarLabRecurso = function (tipo, id) {
    const arr = tipo === 'lab' ? dashboardConfig.labs : dashboardConfig.recursosExternos;
    const elem = arr.find(e => e.id === id);
    if (!elem) return;
    document.getElementById('editorLabRecursoId').value = elem.id;
    document.getElementById('editorLabRecursoTipo').value = tipo;
    document.getElementById('editorLabRecursoTitulo').textContent = 'Editar ' + (tipo === 'lab' ? 'Laboratorio' : 'Recurso Externo');
    document.getElementById('editorLabRecursoTituloInput').value = elem.titulo;
    document.getElementById('editorLabRecursoDesc').value = elem.descripcion || '';
    document.getElementById('editorLabRecursoIcono').value = elem.icono;
    document.getElementById('editorLabRecursoLink').value = elem.link;
    document.getElementById('editorLabRecursoColorIcono').value = elem.colorIcono || '';
    document.getElementById('modalEditorLabRecurso').style.display = 'flex';
};

window.guardarEdicionLabRecurso = function () {
    const id = parseInt(document.getElementById('editorLabRecursoId').value);
    const tipo = document.getElementById('editorLabRecursoTipo').value;
    const titulo = document.getElementById('editorLabRecursoTituloInput').value.trim();
    const descripcion = document.getElementById('editorLabRecursoDesc').value.trim();
    const icono = document.getElementById('editorLabRecursoIcono').value.trim();
    const link = document.getElementById('editorLabRecursoLink').value.trim();
    const colorIcono = document.getElementById('editorLabRecursoColorIcono').value.trim();
    if (!titulo || !icono || !link) { alert('Título, Icono y Enlace son obligatorios.'); return; }
    const arr = tipo === 'lab' ? dashboardConfig.labs : dashboardConfig.recursosExternos;
    const existente = arr.find(e => e.id === id);
    const nuevoElem = { id, titulo, descripcion, icono, link, colorIcono };
    if (existente) Object.assign(existente, nuevoElem);
    else arr.push(nuevoElem);
    guardarConfiguracion(dashboardConfig);
    cerrarEditorLabRecurso();
    refrescarListaLabsAdmin();
    refrescarListaRecursosExternosAdmin();
    renderizarLabs();
    renderizarRecursosExternos();
    mostrarToast('Elemento guardado ✅');
};

window.cerrarEditorLabRecurso = function () { document.getElementById('modalEditorLabRecurso').style.display = 'none'; };

window.moverLabRecurso = function (tipo, index, direccion) {
    const arr = tipo === 'lab' ? dashboardConfig.labs : dashboardConfig.recursosExternos;
    const newIndex = index + direccion;
    if (newIndex < 0 || newIndex >= arr.length) return;
    [arr[index], arr[newIndex]] = [arr[newIndex], arr[index]];
    guardarConfiguracion(dashboardConfig);
    refrescarListaLabsAdmin();
    refrescarListaRecursosExternosAdmin();
    if (tipo === 'lab') renderizarLabs();
    else renderizarRecursosExternos();
    mostrarToast('Orden actualizado ✅');
};

window.eliminarLabRecurso = function (tipo, id) {
    if (!confirm('¿Eliminar este elemento?')) return;
    if (tipo === 'lab') {
        dashboardConfig.labs = dashboardConfig.labs.filter(l => l.id !== id);
        refrescarListaLabsAdmin();
        renderizarLabs();
    } else {
        dashboardConfig.recursosExternos = dashboardConfig.recursosExternos.filter(r => r.id !== id);
        refrescarListaRecursosExternosAdmin();
        renderizarRecursosExternos();
    }
    guardarConfiguracion(dashboardConfig);
    mostrarToast('Elemento eliminado 🗑️');
};

window.resetearLabs = function () {
    if (!confirm('¿Restaurar laboratorios predeterminados?')) return;
    dashboardConfig.labs = getDefaultConfig().labs;
    guardarConfiguracion(dashboardConfig);
    refrescarListaLabsAdmin();
    renderizarLabs();
    mostrarToast('Labs restaurados 🔄');
};

window.resetearRecursosExternos = function () {
    if (!confirm('¿Restaurar recursos externos predeterminados?')) return;
    dashboardConfig.recursosExternos = getDefaultConfig().recursosExternos;
    guardarConfiguracion(dashboardConfig);
    refrescarListaRecursosExternosAdmin();
    renderizarRecursosExternos();
    mostrarToast('Recursos restaurados 🔄');
};

// ---------- ADMIN: MODALES PERSONALIZADOS ----------
function refrescarListaModalesPersonalizadosAdmin() {
    const lista = document.getElementById('listaModalesPersonalizadosAdmin');
    lista.innerHTML = dashboardConfig.customModals.length === 0 ?
        '<p class="small-note">No hay modales personalizados creados aún.</p>' :
        dashboardConfig.customModals.map(m => `
        <div class="btn-list-item">
            <div style="width:6px; height:40px; background:${m.color || '#f2b705'}; border-radius:3px; flex-shrink:0;"></div>
            <div class="btn-info"><strong>${m.titulo}</strong><small>${m.contenido.replace(/<[^>]*>/g, '').substring(0, 60)}...</small></div>
            <div class="btn-actions">
                <button class="btn-sm btn-outline" onclick="editarModalPersonalizado(${m.id})"><i class="fas fa-edit"></i></button>
                <button class="btn-sm btn-danger" onclick="eliminarModalPersonalizado(${m.id})"><i class="fas fa-trash"></i></button>
            </div>
        </div>
    `).join('');
}

window.agregarNuevoModalPersonalizado = function () {
    const nuevoId = Math.max(0, ...dashboardConfig.customModals.map(m => m.id), 0) + 1;
    document.getElementById('editorModalPersonalizadoId').value = nuevoId;
    document.getElementById('editorModalPersonalizadoTitulo').textContent = 'Crear Nuevo Modal Personalizado';
    document.getElementById('editorModalPersonalizadoTituloInput').value = '';
    document.getElementById('editorModalPersonalizadoContenido').value = '';
    document.getElementById('editorModalPersonalizadoColor').value = '#f2b705';
    document.getElementById('modalEditorModalPersonalizado').style.display = 'flex';
};

window.editarModalPersonalizado = function (id) {
    const modal = dashboardConfig.customModals.find(m => m.id === id);
    if (!modal) return;
    document.getElementById('editorModalPersonalizadoId').value = modal.id;
    document.getElementById('editorModalPersonalizadoTitulo').textContent = 'Editar Modal Personalizado';
    document.getElementById('editorModalPersonalizadoTituloInput').value = modal.titulo;
    document.getElementById('editorModalPersonalizadoContenido').value = modal.contenido;
    document.getElementById('editorModalPersonalizadoColor').value = modal.color || '#f2b705';
    document.getElementById('modalEditorModalPersonalizado').style.display = 'flex';
};

window.guardarEdicionModalPersonalizado = function () {
    const id = parseInt(document.getElementById('editorModalPersonalizadoId').value);
    const titulo = document.getElementById('editorModalPersonalizadoTituloInput').value.trim();
    const contenido = document.getElementById('editorModalPersonalizadoContenido').value.trim();
    const color = document.getElementById('editorModalPersonalizadoColor').value;
    if (!titulo || !contenido) { alert('Título y Contenido son obligatorios.'); return; }
    const existente = dashboardConfig.customModals.find(m => m.id === id);
    const nuevoModal = { id, titulo, contenido, color };
    if (existente) Object.assign(existente, nuevoModal);
    else dashboardConfig.customModals.push(nuevoModal);
    guardarConfiguracion(dashboardConfig);
    cerrarEditorModalPersonalizado();
    refrescarListaModalesPersonalizadosAdmin();
    renderizarCustomModals();
    mostrarToast('Modal personalizado guardado ✅');
};

window.cerrarEditorModalPersonalizado = function () { document.getElementById('modalEditorModalPersonalizado').style.display = 'none'; };

window.eliminarModalPersonalizado = function (id) {
    if (!confirm('¿Eliminar este modal personalizado? Los botones que lo usan dejarán de funcionar.')) return;
    dashboardConfig.customModals = dashboardConfig.customModals.filter(m => m.id !== id);
    dashboardConfig.botones.forEach(b => {
        if (b.tipo === 'customModal' && b.customModalId === id) {
            b.tipo = 'modal';
            b.customModalId = null;
            b.modalId = 'modalLabs';
        }
    });
    guardarConfiguracion(dashboardConfig);
    refrescarListaModalesPersonalizadosAdmin();
    refrescarListaBotonesAdmin();
    renderizarCustomModals();
    renderizarMenu();
    mostrarToast('Modal personalizado eliminado 🗑️');
};

window.resetearModalesPersonalizados = function () {
    if (!confirm('¿Eliminar TODOS los modales personalizados?')) return;
    dashboardConfig.customModals = [];
    dashboardConfig.botones.forEach(b => {
        if (b.tipo === 'customModal') {
            b.tipo = 'modal';
            b.customModalId = null;
            b.modalId = 'modalLabs';
        }
    });
    guardarConfiguracion(dashboardConfig);
    refrescarListaModalesPersonalizadosAdmin();
    refrescarListaBotonesAdmin();
    renderizarCustomModals();
    renderizarMenu();
    mostrarToast('Modales personalizados eliminados 🔄');
};

// ---------- ADMIN: APARIENCIA ----------
function cargarCamposApariencia() {
    document.getElementById('cfgHeaderTitulo').value = dashboardConfig.header.titulo;
    document.getElementById('cfgHeaderSubtitulo').value = dashboardConfig.header.subtitulo;
    document.getElementById('cfgColorVerde').value = dashboardConfig.apariencia.verde;
    document.getElementById('cfgColorAmarillo').value = dashboardConfig.apariencia.amarillo;
    document.getElementById('cfgColorVerdeClaro').value = dashboardConfig.apariencia.verdeClaro;
}

window.guardarApariencia = function () {
    dashboardConfig.header.titulo = document.getElementById('cfgHeaderTitulo').value.trim() || 'ENTORNO VIRTUAL SJ';
    dashboardConfig.header.subtitulo = document.getElementById('cfgHeaderSubtitulo').value.trim() || 'I.E.T. San José - Fresno Tolima';
    dashboardConfig.apariencia.verde = document.getElementById('cfgColorVerde').value;
    dashboardConfig.apariencia.amarillo = document.getElementById('cfgColorAmarillo').value;
    dashboardConfig.apariencia.verdeClaro = document.getElementById('cfgColorVerdeClaro').value;
    guardarConfiguracion(dashboardConfig);
    aplicarApariencia();
    mostrarToast('Apariencia guardada 🎨');
};

window.resetearApariencia = function () {
    if (!confirm('¿Restaurar apariencia predeterminada?')) return;
    dashboardConfig.apariencia = getDefaultConfig().apariencia;
    dashboardConfig.header = getDefaultConfig().header;
    guardarConfiguracion(dashboardConfig);
    aplicarApariencia();
    cargarCamposApariencia();
    mostrarToast('Apariencia restaurada 🔄');
};

// ---------- GUARDADO GLOBAL Y EXPORTACIÓN ----------
window.guardarTodoYRefrescar = function () {
    guardarConfiguracion(dashboardConfig);
    aplicarApariencia();
    renderizarMenu();
    renderizarAnuncios();
    renderizarLabs();
    renderizarRecursosExternos();
    renderizarCustomModals();
    mostrarToast('✅ Todo guardado. Refrescando...');
    setTimeout(() => location.reload(), 800);
};

window.exportarConfiguracion = function () {
    const dataStr = JSON.stringify(dashboardConfig, null, 2);
    const blob = new Blob([dataStr], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'dashboard_config_sanjose.json';
    a.click();
    URL.revokeObjectURL(url);
    mostrarToast('📥 Configuración exportada');
};

window.importarConfiguracion = function () {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.json';
    input.onchange = (e) => {
        const file = e.target.files[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = (ev) => {
            try {
                const imported = JSON.parse(ev.target.result);
                dashboardConfig = mergeConfig(getDefaultConfig(), imported);
                guardarConfiguracion(dashboardConfig);
                aplicarApariencia();
                renderizarMenu();
                renderizarAnuncios();
                renderizarLabs();
                renderizarRecursosExternos();
                renderizarCustomModals();
                refrescarListaBotonesAdmin();
                refrescarListaAnunciosAdmin();
                refrescarListaLabsAdmin();
                refrescarListaRecursosExternosAdmin();
                refrescarListaModalesPersonalizadosAdmin();
                cargarCamposApariencia();
                mostrarToast('📥 Configuración importada correctamente');
            } catch (err) {
                alert('❌ Error al leer el archivo. Asegúrate de que sea un JSON válido.');
                console.error(err);
            }
        };
        reader.readAsText(file);
    };
    input.click();
};

// ==================== TOAST ====================
function mostrarToast(mensaje) {
    const toast = document.createElement('div');
    toast.className = 'toast';
    toast.textContent = mensaje;
    document.body.appendChild(toast);
    setTimeout(() => toast.remove(), 2500);
}

// ==================== FUNCIONES DE APERTURA/CIERRE DE MODALES ====================
window.abrirLabs = function () { document.getElementById("modalLabs").style.display = "flex"; renderizarLabs(); };
window.cerrarLabs = function () { document.getElementById("modalLabs").style.display = "none"; };
window.abrirRecursosExternos = function () { document.getElementById("modalRecursosExternos").style.display = "flex"; renderizarRecursosExternos(); };
window.cerrarRecursosExternos = function () { document.getElementById("modalRecursosExternos").style.display = "none"; };
window.abrirEncuesta = function () { document.getElementById("modalEncuesta").style.display = "flex"; };
window.cerrarEncuesta = function () { document.getElementById("modalEncuesta").style.display = "none"; };
window.abrirLogin = function () { document.getElementById("modalLogin").style.display = "flex"; };
window.cerrarLogin = function () { document.getElementById("modalLogin").style.display = "none"; };
window.cerrarPanel = function () { document.getElementById("modalPanel").style.display = "none"; };
window.abrirCredenciales = function () {
    document.getElementById("modalCredenciales").style.display = "flex";
    document.getElementById("inputBuscarApellidos").value = "";
    document.getElementById("inputZipGrade").value = "";
    document.getElementById("inputApellido").value = "";
    document.getElementById("resultadosCredenciales").innerHTML = '';
};
window.cerrarCredenciales = function () { document.getElementById("modalCredenciales").style.display = "none"; };
window.abrirAnuncios = function () {
    document.getElementById("modalAnuncios").style.display = "flex";
    renderizarAnuncios();
    const cardAnuncios = document.querySelector('[data-id="4"]');
    if (cardAnuncios) cardAnuncios.classList.remove("has-alert");
};
window.cerrarAnuncios = function () { document.getElementById("modalAnuncios").style.display = "none"; };

// ---------- BÚSQUEDA DE CREDENCIALES ----------
function normalizarTexto(texto) {
    if (!texto) return '';
    return texto.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
}

window.buscarSoloZipGrade = async function () {
    const resultadosDiv = document.getElementById("resultadosCredenciales");
    const botones = document.querySelectorAll('#modalCredenciales button');

    if (window.estudiantesData.length === 0) {
        botones.forEach(b => b.disabled = true);
        resultadosDiv.innerHTML = `
            <div style="text-align:center; padding:20px;">
                <i class="fas fa-spinner fa-spin fa-2x"></i>
                <p style="margin-top:10px;">Conectando con la base de datos de matrículas... Por favor espera.</p>
            </div>`;
        try {
            await cargarEstudiantesDesdeGitHub();
        } catch (error) {
            resultadosDiv.innerHTML = `
                <p class='small-note' style='text-align: center; color: #ff4757;'>
                    ❌ No se pudo conectar con el servidor de matrículas. Revisa tu conexión a internet e inténtalo de nuevo.
                </p>`;
            botones.forEach(b => b.disabled = false);
            return;
        }
        botones.forEach(b => b.disabled = false);
    }

    const inputRaw = document.getElementById("inputBuscarApellidos").value;
    const inputApellidos = normalizarTexto(inputRaw);
    if (!inputApellidos) {
        resultadosDiv.innerHTML = "<p class='small-note' style='text-align: center; color: #ffc926;'>⚠️ Por favor, ingresa tu apellido.</p>";
        return;
    }
    const filtrados = window.estudiantesData.filter(est => {
        if (!est["Last Name"]) return false;
        const apellidoDB = normalizarTexto(est["Last Name"].toString());
        return apellidoDB.includes(inputApellidos);
    });
    if (filtrados.length === 0) {
        resultadosDiv.innerHTML = "<p class='small-note' style='text-align: center; color: #ff4757;'>❌ No se encontraron estudiantes con esos apellidos en nuestra base de datos.</p>";
        return;
    }
    let html = '<div class="stats-grid" style="gap:10px; margin-top:15px; grid-template-columns: 1fr;">';
    filtrados.forEach(est => {
        html += `<div class="stat-box" style="text-align:left; background:rgba(0,0,0,0.3); padding: 15px; border-left: 4px solid #1e90ff;">
            <h4 style="color:#1e90ff; margin-bottom:5px; font-size:1.1rem;">${est["First Name"] || ''} ${est["Last Name"] || ''}</h4>
            <p style="font-size:0.9rem; margin-bottom:4px;"><strong>Clase:</strong> ${est["Classes"] || 'No asignada'}</p>
            <p style="font-size:0.9rem; margin-bottom:4px;"><strong>Tu Código ZipGrade ID es:</strong> <span style="background:rgba(255,255,255,0.1); padding:3px 8px; border-radius:5px; font-family: monospace; font-size: 1.1rem; color: #fff;">${est["ZipGrade ID"]}</span></p>
        </div>`;
    });
    html += '</div>';
    document.getElementById("inputBuscarApellidos").value = "";
    resultadosDiv.innerHTML = html;
};

window.buscarContrasena = async function () {
    const resultadosDiv = document.getElementById("resultadosCredenciales");
    const botones = document.querySelectorAll('#modalCredenciales button');
    if (window.estudiantesData.length === 0) {
        botones.forEach(b => b.disabled = true);
        resultadosDiv.innerHTML = `
            <div style="text-align:center; padding:20px;">
                <i class="fas fa-spinner fa-spin fa-2x"></i>
                <p style="margin-top:10px;">Conectando con la base de datos de matrículas... Por favor espera.</p>
            </div>`;
        try {
            await cargarEstudiantesDesdeGitHub();
        } catch (error) {
            resultadosDiv.innerHTML = `
                <p class='small-note' style='text-align: center; color: #ff4757;'>
                    ❌ No se pudo conectar con el servidor de matrículas. Revisa tu conexión a internet e inténtalo de nuevo.
                </p>`;
            botones.forEach(b => b.disabled = false);
            return;
        }
        botones.forEach(b => b.disabled = false);
    }
    const inputZip = document.getElementById("inputZipGrade").value.trim();
    const inputRawApellido = document.getElementById("inputApellido").value;
    const inputApellido = normalizarTexto(inputRawApellido);
    if (!inputZip || !inputApellido) {
        resultadosDiv.innerHTML = "<p class='small-note' style='text-align: center; color: #ffc926;'>⚠️ Por favor, ingresa tu Código ZipGrade y tu Apellido para ver la contraseña.</p>";
        return;
    }
    const filtrados = window.estudiantesData.filter(est => {
        const idCoincide = est["ZipGrade ID"] && est["ZipGrade ID"].toString().trim() === inputZip;
        if (!est["Last Name"]) return false;
        const apellidoDB = normalizarTexto(est["Last Name"].toString());
        return idCoincide && apellidoDB.includes(inputApellido);
    });
    if (filtrados.length === 0) {
        resultadosDiv.innerHTML = "<p class='small-note' style='text-align: center; color: #ff4757;'>❌ Datos incorrectos. Verifica tu Código ZipGrade y que hayas escrito bien tu apellido.</p>";
        return;
    }
    let html = '<div class="stats-grid" style="gap:10px; margin-top:15px; grid-template-columns: 1fr;">';
    filtrados.forEach(est => {
        html += `<div class="stat-box" style="text-align:left; background:rgba(0,0,0,0.3); padding: 15px; border-left: 4px solid var(--amarillo);">
            <h4 style="color:var(--amarillo); margin-bottom:5px; font-size:1.1rem;">${est["First Name"] || ''} ${est["Last Name"] || ''}</h4>
            <p style="font-size:0.9rem; margin-bottom:4px;"><strong>Contraseña de Acceso:</strong> <span style="background:var(--verde-claro); padding:3px 8px; border-radius:5px; font-family: monospace; font-size: 1.1rem; color: white;">${est["Access Code"]}</span></p>
        </div>`;
    });
    html += '</div>';
    document.getElementById("inputZipGrade").value = "";
    document.getElementById("inputApellido").value = "";
    resultadosDiv.innerHTML = html;
};

// ---------- LOGOUT ----------
window.logout = function () {
    import("https://www.gstatic.com/firebasejs/12.9.0/firebase-auth.js").then(({ getAuth, signOut }) => {
        const auth2 = getAuth();
        signOut(auth2).then(() => {
            cerrarPanel();
            document.getElementById("email").value = '';
            document.getElementById("password").value = '';
        }).catch(err => console.error(err));
    });
};

// ==================== GENERAR PREGUNTAS DINÁMICAS DE LA ENCUESTA ====================
function generarPreguntasEncuesta() {
    const container = document.getElementById("preguntasEncuesta");
    if (!container) return;
    let html = '';
    window.listaPreguntas.forEach((pregunta, index) => {
        const qNum = index + 2;
        if (qNum === 16) html += '<h3>LAS CLASES</h3>';
        html += `
            <div class="question">
                <h4>${qNum}. ${pregunta}</h4>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 10px;">
                    <label><input type="radio" name="q${qNum}" value="Nunca" required> Nunca</label>
                    <label><input type="radio" name="q${qNum}" value="Algunas veces"> Algunas veces</label>
                    <label><input type="radio" name="q${qNum}" value="Casi siempre"> Casi siempre</label>
                    <label><input type="radio" name="q${qNum}" value="Siempre"> Siempre</label>
                </div>
            </div>`;
    });
    container.innerHTML = html;
}

// ==================== INICIALIZACIÓN ====================
aplicarApariencia();
renderizarMenu();
renderizarAnuncios();
renderizarLabs();
renderizarRecursosExternos();
renderizarCustomModals();
generarPreguntasEncuesta();
