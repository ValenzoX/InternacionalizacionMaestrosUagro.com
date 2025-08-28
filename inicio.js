// Configuración Firebase
const firebaseConfig = {
    apiKey: "AIzaSyDUJoaaQx8vSEIGWOE1ha-PtrAN7UUs-GU",
    authDomain: "internacionalizacionuagro25.firebaseapp.com",
    projectId: "internacionalizacionuagro25",
};
firebase.initializeApp(firebaseConfig);
const db = firebase.firestore();

document.addEventListener("DOMContentLoaded", function() {
    const contenedorMaestros = document.getElementById("listaMaestros");

    if (!contenedorMaestros) {
        console.error("No se encontró el contenedor #listaMaestros en el HTML.");
        return;
    }

    db.collection("maestros").get().then(snapshot => {
        if (snapshot.empty) {
            contenedorMaestros.innerText = "No se encontraron maestros.";
            return;
        }

        snapshot.docs.forEach(doc => {
            const correoDoc = doc.id;

            doc.ref.collection("fichaIdentificacion").get().then(sub => {
                if (sub.empty) return;

                let datos = {};
                sub.docs.forEach(d => datos = { ...datos, ...d.data() });

                const div = document.createElement("div");
                div.classList.add("perfil-card"); // usamos tu clase existente

                div.innerHTML = `
                    <div class="contenedor-foto-card">
                        <img src="${datos.fotoPerfil || 'default.jpg'}" alt="Foto de ${datos.nombreCompleto || 'Maestro'}" class="foto-perfil-card">
                    </div>
                    <div class="info-maestro">
                        <p><strong>${datos.nombreCompleto || "-"}</strong></p>
                        <p>Grado: ${datos.grado || "-"}</p>
                        <p>Idiomas: ${Array.isArray(datos.idiomas) ? datos.idiomas.join(", ") : datos.idiomas || "-"}</p>
                        <p>Institución: ${datos.institucion || "-"}</p>
                        <p>Programa(s): ${Array.isArray(datos.programa) ? datos.programa.join(", ") : datos.programa || "-"}</p>
                        <button class="btn-ver-perfil">Ver perfil</button>
                    </div>
                `;

                // Evento para redirigir al perfil
                div.querySelector(".btn-ver-perfil").addEventListener("click", () => {
                    window.location.href = `miPerfil.html?doc=${correoDoc}`;
                });

                contenedorMaestros.appendChild(div);
            }).catch(err => console.error("Error al obtener fichaIdentificacion:", err));
        });
    }).catch(err => console.error("Error al obtener maestros:", err));
});
