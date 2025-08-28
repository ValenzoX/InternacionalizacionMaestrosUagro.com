// ---------------- CONFIGURACIÓN FIREBASE ----------------
const firebaseConfig = {
    apiKey: "AIzaSyDUJoaaQx8vSEIGWOE1ha-PtrAN7UUs-GU",
    authDomain: "internacionalizacionuagro25.firebaseapp.com",
    projectId: "internacionalizacionuagro25",
};
firebase.initializeApp(firebaseConfig);
const db = firebase.firestore();
const auth = firebase.auth();

// ---------------- CONTENEDOR PRINCIPAL ----------------
const perfilContainer = document.getElementById("perfilContent");

// ================= MENÚ HAMBURGUESA =================
function mostrarMenu() {
    const menu = document.getElementById("menuHamburguesa");
    menu.classList.toggle("menu-visible");
    if (!menu.classList.contains("menu-visible")) return;

    const correo = localStorage.getItem("correoMaestro");
    let password = localStorage.getItem("passwordMaestro");
    let contenido = `<p><strong>Correo:</strong> ${correo}</p>`;

    if (password) {
        contenido += `
        <div class="campo-password">
            <label for="passInput"><strong>Contraseña:</strong></label>
            <input type="password" id="passInput" value="${password}" disabled>
            <div class="botones-pass">
                <button onclick="togglePassword()">👁️</button>
                <button onclick="activarEdicion()">Editar contraseña</button>
            </div>
            <div id="editarSeccion" style="display:none; margin-top: 10px;">
                <input type="password" id="nuevaPass" placeholder="Nueva contraseña">
                <button onclick="guardarNuevaPass()">Guardar nueva contraseña</button>
            </div>
        </div>`;
    }

    contenido += `
    <div style="margin-top: 20px;">
        <button onclick="cerrarSesion()" style="background-color: #cc0000; color: white; padding: 8px 16px; border: none; border-radius: 6px; cursor: pointer;">
            Cerrar sesión
        </button>
    </div>`;

    menu.innerHTML = contenido;
}

function togglePassword() {
    const input = document.getElementById("passInput");
    input.type = input.type === "password" ? "text" : "password";
}

function activarEdicion() {
    document.getElementById("editarSeccion").style.display = "block";
}

function guardarNuevaPass() {
    const nuevaPass = document.getElementById("nuevaPass").value.trim();
    if (nuevaPass.length < 6) {
        alert("La contraseña debe tener al menos 6 caracteres.");
        return;
    }
    const user = auth.currentUser;
    if (user) {
        user.updatePassword(nuevaPass)
            .then(() => {
                localStorage.setItem("passwordMaestro", nuevaPass);
                alert("¡Contraseña actualizada correctamente!");
                mostrarMenu();
            })
            .catch(err => {
                console.error(err);
                alert("Error al actualizar la contraseña. Debes haber iniciado sesión recientemente.");
            });
    } else {
        alert("No se detectó sesión activa. Por favor inicia sesión nuevamente.");
    }
}

// ================= MOSTRAR PERFIL =================
function mostrarPerfil(data, perfilCorreo, esMismoUsuario = false) {
    const container = perfilContainer;
    const crearCampo = (label, valor) => `<p><strong>${label}:</strong> ${valor || "-"}</p>`;
    let html = "";

    // Foto + nombre
    if (data.fotoPerfil) {
        html += `<div class="contenedor-imagen">
            <img src="${data.fotoPerfil}" alt="Foto de perfil" class="foto-perfil">
        </div>`;
    }
    if (data.nombreCompleto) {
        html += `<div class="nombre-perfil" style="text-align:center; font-weight:bold; font-size:1.2em; margin-bottom:20px;">
            ${data.nombreCompleto}
        </div>`;
    }

    // Datos Personales
    html += `<div class="perfil-section">
        <h3>Datos Personales</h3>
        ${crearCampo("Grado académico", data.grado)}
        ${crearCampo("Sexo", data.sexo)}
        ${crearCampo("Correo", data.contactoCorreo)}
        ${crearCampo("Teléfono", data.contactoTelefono)}
        ${crearCampo("Redes sociales", data.contactoRedes)}
    </div>`;

    // Datos Laborales
    html += `<div class="perfil-section">
        <h3>Datos Laborales</h3>
        ${crearCampo("Institución educativa", data.institucion)}
        ${crearCampo("Escuela / Facultad", data.escuelaAdscripcion)}
        ${crearCampo("Programa(s)", Array.isArray(data.programa) ? data.programa.join(", ") : data.programa)}
        ${crearCampo("Formación académica", data.formacionAcademica)}
    </div>`;

    // Colaboración Internacional
    html += `<div class="perfil-section">
        <h3>Colaboración Internacional</h3>
        ${crearCampo("¿Colabora con extranjero?", data.colaboraExtranjero === "si" ? "Sí" : "No")}`;
    if (data.colaboraExtranjero === "si") {
        html += `
        ${crearCampo("Nombre contacto extranjero", data.nombreContactoExtranjero)}
        ${crearCampo("Correo contacto extranjero", data.correoContactoExtranjero)}
        ${crearCampo("Actividad internacional", data.detalleActividad)}
        `;
    }
    html += `</div>`;

    // Asignaturas
    if (Array.isArray(data.asignaturasUAP) && data.asignaturasUAP.length > 0) {
        html += `<div class="perfil-section"><h4>Asignaturas</h4>`;
        data.asignaturasUAP.forEach((asig, i) => {
            html += `<p class="asignatura-view">📘 <strong>${i + 1}:</strong> ${asig.nombre} <br> 
                <strong>Descripción:</strong> ${asig.descripcion} <br> 
                <strong>Periodo:</strong> ${asig.periodo} <br> 
                <strong>Modalidad:</strong> ${asig.modalidad}
            </p>`;
        });
        html += `</div>`;
    }

    // Botón Editar
    if (esMismoUsuario) {
        html += `<div style="margin-top: 30px; text-align: center;">
            <button class="btn-editar" id="btnEditarPerfil" onclick="activarEdicionPerfil()">✏️ Editar</button>
        </div>`;
    }

    container.innerHTML = html;
}

// ================= CARGAR EXCEL =================
async function cargarExcelUAGRO() {
    try {
        const response = await fetch("Oferta_Educativa_UAGro_2025.xlsx");
        const data = await response.arrayBuffer();
        const workbook = XLSX.read(data, { type: "array" });
        const hoja = workbook.Sheets[workbook.SheetNames[0]];
        return XLSX.utils.sheet_to_json(hoja);
    } catch (error) {
        console.error("Error cargando Excel:", error);
        return [];
    }
}

// ================= ACTIVAR EDICIÓN =================
async function activarEdicionPerfil() {
    const container = perfilContainer;
    const datosPerfil = {}; // Si quieres, podrías extraer del HTML previo

    // Mapear etiquetas a inputs
    const inputsHTML = {
        "Grado académico": (valor) => `<input type="text" id="grado" value="${valor}" style="width:80%">`,
        "Sexo": (valor) => `
            <select id="sexo">
                <option value="">Seleccione</option>
                <option value="Hombre" ${valor==="Hombre"?"selected":""}>Hombre</option>
                <option value="Mujer" ${valor==="Mujer"?"selected":""}>Mujer</option>
                <option value="Prefiero no decirlo" ${valor==="Prefiero no decirlo"?"selected":""}>Prefiero no decirlo</option>
            </select>
        `,
        "Correo": (valor) => `<input type="email" id="contactoCorreo" value="${valor}" style="width:80%">`,
        "Teléfono": (valor) => `<input type="tel" id="contactoTelefono" value="${valor}" style="width:80%">`,
        "Redes sociales": (valor) => `<input type="text" id="contactoRedes" value="${valor}" style="width:80%">`,
        "Institución educativa": (valor) => `<input type="text" id="institucion" value="${valor}" style="width:80%">`,
        "Escuela / Facultad": (valor) => `<select id="escuela" style="width:80%"></select>`,
        "Programa(s)": (valor) => `<select id="programa" multiple style="width:80%"></select>`,
        "Formación académica": (valor) => `<input type="text" id="formacionAcademica" value="${valor}" style="width:80%">`,
        "¿Colabora con extranjero?": (valor) => `
            <select id="colaboraExtranjero" onchange="toggleColaboraExtranjero()">
                <option value="no" ${valor==="No"?"selected":""}>No</option>
                <option value="si" ${valor==="Sí"?"selected":""}>Sí</option>
            </select>
        `,
        "Nombre contacto extranjero": (valor) => `<input type="text" id="nombreContactoExtranjero" value="${valor}" style="width:80%">`,
        "Correo contacto extranjero": (valor) => `<input type="email" id="correoContactoExtranjero" value="${valor}" style="width:80%">`,
        "Actividad internacional": (valor) => `<input type="text" id="detalleActividad" value="${valor}" style="width:80%">`
    };

    const campos = container.querySelectorAll("p");
    campos.forEach(p => {
        const label = p.querySelector("strong")?.innerText.replace(":", "");
        if (!label) return;
        let valor = p.innerText.replace(/^.+:\s*/, "");
        if (label==="Programa(s)" && valor.includes(",")) valor = valor.split(",").map(v => v.trim());
        if (inputsHTML[label]) p.innerHTML = `<strong>${label}:</strong> ${inputsHTML[label](valor)}`;
    });

    // Asignaturas editables
    const asignaturasView = container.querySelectorAll(".asignatura-view");
    asignaturasView.forEach((p, index) => {
        const nombre = p.querySelector("strong")?.nextSibling?.textContent.trim() || "";
        const detalles = p.innerHTML.split("<br>").slice(1); 
        let descripcion = detalles[0]?.replace("<strong>Descripción:</strong>", "").trim() || "";
        let periodo = detalles[1]?.replace("<strong>Periodo:</strong>", "").trim() || "";
        let modalidad = detalles[2]?.replace("<strong>Modalidad:</strong>", "").trim() || "";
        p.innerHTML = `
            <label>Nombre:</label><input type="text" class="asig-nombre" value="${nombre}" style="width:70%"><br>
            <label>Descripción:</label><input type="text" class="asig-desc" value="${descripcion}" style="width:70%"><br>
            <label>Periodo:</label><input type="text" class="asig-per" value="${periodo}" style="width:70%"><br>
            <label>Modalidad:</label><input type="text" class="asig-mod" value="${modalidad}" style="width:70%"><br>
        `;
    });

    // Cargar Excel y poblar selects
    const datosExcel = await cargarExcelUAGRO();

    const escuelaSelect = container.querySelector("#escuela");
    const programaSelect = container.querySelector("#programa");

    // Poblar select de escuelas
    escuelaSelect.innerHTML = '<option value="">Seleccione una opción</option>';
    const escuelas = [...new Set(datosExcel.map(d => d["Escuela o Facultad"]))];
    escuelas.forEach(e => {
        const selected = (e === datosPerfil.escuelaAdscripcion) ? "selected" : "";
        escuelaSelect.innerHTML += `<option value="${e}" ${selected}>${e}</option>`;
    });

    // Poblar programas según escuela seleccionada
    function actualizarProgramas() {
        const selEscuela = escuelaSelect.value;
        programaSelect.innerHTML = '';
        const programas = [...new Set(datosExcel
            .filter(d => d["Escuela o Facultad"] === selEscuela)
            .map(d => d["Programa Educativo"]))]
        programas.forEach(p => {
            const selected = (Array.isArray(datosPerfil.programa) && datosPerfil.programa.includes(p)) ? "selected" : "";
            programaSelect.innerHTML += `<option value="${p}" ${selected}>${p}</option>`;
        });
    }

    actualizarProgramas();
    escuelaSelect.addEventListener("change", actualizarProgramas);

    // Cambiar botón a Guardar
    const btnEditar = document.getElementById("btnEditarPerfil");
    btnEditar.innerText = "💾 Guardar";
    btnEditar.onclick = guardarEdicionPerfil;

    toggleColaboraExtranjero(); // inicializa visibilidad
}

// ================= OCULTAR/MOSTRAR CAMPOS EXTRANJERO =================
function toggleColaboraExtranjero() {
    const valor = document.getElementById("colaboraExtranjero")?.value;
    const nombres = ["nombreContactoExtranjero", "correoContactoExtranjero", "detalleActividad"];
    nombres.forEach(id => {
        const campo = document.getElementById(id);
        if (campo) campo.parentElement.style.display = (valor==="si") ? "block" : "none";
    });
}

// ================= GUARDAR CAMBIOS EN FIRESTORE =================
function guardarEdicionPerfil() {
    const user = auth.currentUser;
    if (!user) { alert("No hay sesión activa."); return; }
    const docId = user.email.replace(/[.#$[\]@]/g, "_");
    const docRef = db.collection("maestros").doc(docId).collection("fichaIdentificacion");

    // Asignaturas
    const asignaturas = [];
    const container = perfilContainer;
    const asigns = container.querySelectorAll(".asignatura-view");
    asigns.forEach(p => {
        asignaturas.push({
            nombre: p.querySelector(".asig-nombre")?.value || "",
            descripcion: p.querySelector(".asig-desc")?.value || "",
            periodo: p.querySelector(".asig-per")?.value || "",
            modalidad: p.querySelector(".asig-mod")?.value || ""
        });
    });

    const datosActualizados = {
        grado: document.getElementById("grado")?.value || "",
        sexo: document.getElementById("sexo")?.value || "",
        contactoCorreo: document.getElementById("contactoCorreo")?.value || "",
        contactoTelefono: document.getElementById("contactoTelefono")?.value || "",
        contactoRedes: document.getElementById("contactoRedes")?.value || "",
        institucion: document.getElementById("institucion")?.value || "",
        escuelaAdscripcion: document.getElementById("escuela")?.value || "",
        programa: Array.from(document.getElementById("programa").selectedOptions).map(o=>o.value),
        formacionAcademica: document.getElementById("formacionAcademica")?.value || "",
        colaboraExtranjero: document.getElementById("colaboraExtranjero")?.value || "no",
        nombreContactoExtranjero: document.getElementById("nombreContactoExtranjero")?.value || "",
        correoContactoExtranjero: document.getElementById("correoContactoExtranjero")?.value || "",
        detalleActividad: document.getElementById("detalleActividad")?.value || "",
        asignaturasUAP: asignaturas
    };

    docRef.get().then(snapshot => {
        const batch = db.batch();
        snapshot.docs.forEach(doc => batch.update(docRef.doc(doc.id), datosActualizados));
        return batch.commit();
    }).then(() => {
        mostrarToast("Perfil actualizado correctamente!");
        cargarPerfil();
    }).catch(err => {
        console.error(err);
        alert("Error al actualizar perfil.");
    });
}

// ================= TOAST =================
function mostrarToast(mensaje) {
    let toast = document.createElement("div");
    toast.innerText = mensaje;
    toast.style.position = "fixed";
    toast.style.top = "20px";
    toast.style.left = "50%";
    toast.style.transform = "translateX(-50%)";
    toast.style.background = "#003366";
    toast.style.color = "white";
    toast.style.padding = "12px 20px";
    toast.style.borderRadius = "8px";
    toast.style.boxShadow = "0 4px 12px rgba(0,0,0,0.2)";
    toast.style.zIndex = "2000";
    document.body.appendChild(toast);
    setTimeout(() => toast.remove(), 4000);
}

// ================= OBTENER DOC DE URL =================
function getDocFromURL() {
    const params = new URLSearchParams(window.location.search);
    return params.get("doc");
}

// ================= CARGAR PERFIL =================
function cargarPerfil() {
    const docParam = getDocFromURL();

    auth.onAuthStateChanged(user => {
        const correoUsuarioLogueado = user ? user.email.replace(/[.#$[\]@]/g, "_") : null;
        let docId = docParam || correoUsuarioLogueado;
        if (!docId) {
            perfilContainer.innerText = "No se encontró el perfil. Inicia sesión.";
            return;
        }

        const docRef = db.collection("maestros").doc(docId);
        docRef.collection("fichaIdentificacion").get()
        .then(snapshot => {
            if (snapshot.empty) {
                perfilContainer.innerText = "No se encontró ninguna ficha.";
                return;
            }
            let datosPerfil = {};
            snapshot.docs.forEach(doc => datosPerfil = { ...datosPerfil, ...doc.data() });
            const esMismoUsuario = correoUsuarioLogueado && (correoUsuarioLogueado === docId);
            mostrarPerfil(datosPerfil, docId, esMismoUsuario);
        })
        .catch(err => {
            perfilContainer.innerText = "Error al obtener la ficha.";
            console.error(err);
        });
    });
}

cargarPerfil();

// ================= CERRAR SESIÓN =================
function cerrarSesion() {
    auth.signOut().then(() => {
        localStorage.clear();
        window.location.href = "index.html";
    }).catch(err => console.error(err));
}
