window.addEventListener("load", () => {
  document.getElementById("pantalla-carga")
    .classList.add("oculto");
});




function actualizarReloj() {

    // Obtener fecha y hora de Colombia
    const ahora = new Date();

    const opciones = {
        timeZone: "America/Bogota",
        hour: "2-digit",
        minute: "2-digit",
        hour12: true
    };

    const horaColombia = new Intl.DateTimeFormat(
        "en-US",
        opciones
    ).formatToParts(ahora);

    const horas = horaColombia.find(
        parte => parte.type === "hour"
    ).value;

    const minutos = horaColombia.find(
        parte => parte.type === "minute"
    ).value;

    const periodo = horaColombia.find(
        parte => parte.type === "dayPeriod"
    ).value.toLowerCase();

    // Mostrar reloj
    document.getElementById("hora").textContent =
        `${horas}:${minutos}`;

    document.getElementById("am-pm").textContent = periodo;


    // --------------------------------
    // COMPROBAR HORARIO DEL NEGOCIO
    // --------------------------------

    const dia = new Intl.DateTimeFormat("en-US", {
        timeZone: "America/Bogota",
        weekday: "long"
    }).format(ahora);

    // Obtener la hora en formato 24 horas
    const hora24 = Number(new Intl.DateTimeFormat("en-US", {
        timeZone: "America/Bogota",
        hour: "2-digit",
        hourCycle: "h23"
    }).format(ahora));

    const minutoActual = Number(minutos);

    // Convertir hora y minutos a minutos totales
    const tiempoActual = hora24 * 60 + minutoActual;

    // Horarios comerciales
    let abierto = false;

    if (
        dia === "Monday" ||
        dia === "Tuesday" ||
        dia === "Wednesday" ||
        dia === "Thursday" ||
        dia === "Friday"
    ) {
        // Lunes a viernes: 7:00 AM - 8:00 PM
        abierto = tiempoActual >= 420 && tiempoActual < 1200;

    } else if (dia === "Saturday") {

        // Sábados: 8:00 AM - 6:00 PM
        abierto = tiempoActual >= 480 && tiempoActual < 1080;

    } else {

        // Domingos: cerrado todo el día
        abierto = false;
    }


    // --------------------------------
    // ACTUALIZAR ANUNCIO
    // --------------------------------

    const anuncio = document.getElementById("horario");
    const circulo = document.getElementById("circulo-horario");

    if (abierto) {

        anuncio.textContent = "Abierto";

        // Aplicar clase CSS de abierto
        anuncio.classList.add("abierto");
        circulo.classList.add("abierto");

        anuncio.classList.remove("cerrado");
        circulo.classList.remove("cerrado");

    } else {

        anuncio.textContent = "Cerrado";

        // Aplicar clase CSS de cerrado
        anuncio.classList.add("cerrado");
        circulo.classList.add("cerrado");

        anuncio.classList.remove("abierto");
        circulo.classList.remove("abierto");
    }

}

// Ejecutar inmediatamente
actualizarReloj();

// Actualizar cada segundo
setInterval(actualizarReloj, 1000);



const URL_CATALOGO = "https://docs.google.com/spreadsheets/d/e/2PACX-1vQzQhxeH16fGky6EVaWV0tQvhhvh1EEqJjWkqPmxTa1Qo0C8I0z3Wj83vsbVIVL-z3tB7cwD2t_4YE2/pub?gid=0&single=true&output=csv";

const formulario = document.getElementById("formulario-busqueda");
const campoBusqueda = document.getElementById("busqueda");
const resultados = document.querySelector(".resultados");;
const estado = document.getElementById("estado");

let productos = [];
let cargando = false;
let ultimaCargaCorrecta = false;

// Normaliza texto para buscar sin distinguir mayúsculas ni tildes.
function normalizar(texto) {
  return String(texto ?? "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");
}

// Convierte valores numéricos del catálogo.
function leerNumero(valor) {
  if (valor == null || String(valor).trim() === "") {
    return null;
  }

  const texto = String(valor).trim();

  if (normalizar(texto) === "no") {
    return null;
  }

  // Admite valores como 15000, 15.000 y $15.000.
  const limpio = texto
    .replace(/\$/g, "")
    .replace(/\s/g, "")
    .replace(/\.(?=\d{3}(?:\D|$))/g, "")
    .replace(",", ".");

  const numero = Number(limpio);

  return Number.isFinite(numero) ? numero : null;
}

// Convierte una fila del CSV en un producto.

function convertirProducto(fila) {
  const datos = {};

  for (const [clave, valor] of Object.entries(fila)) {
    datos[normalizar(clave)] = valor;
  }

  return {
    producto: String(datos.producto ?? "").trim(),
    categoria: String(datos.categoria ?? "").trim(),
    marca: String(datos.marca ?? "").trim(),
    precio: leerNumero(datos.precio),
    paquete: leerNumero(datos.paquete),
    stock: leerNumero(datos.stock),
    imagen: convertirLinkImagen(datos.imagen)
  };
}

// Carga los productos publicados en Google Sheets.
async function cargarCatalogo() {
  if (cargando) return;

  cargando = true;

  try {
    const separador = URL_CATALOGO.includes("?") ? "&" : "?";
    const url = `${URL_CATALOGO}${separador}_=${Date.now()}`;

    const respuesta = await fetch(url, { cache: "no-store" });

    if (!respuesta.ok) {
      throw new Error(`Google respondió con HTTP ${respuesta.status}`);
    }

    const csv = await respuesta.text();
    const contenido = csv.trim();

    if (
      !contenido ||
      /^<!doctype html/i.test(contenido) ||
      /^<html/i.test(contenido)
    ) {
      throw new Error("Google no devolvió un catálogo CSV válido.");
    }

    const libro = XLSX.read(csv, { type: "string" });
    const hoja = libro.Sheets[libro.SheetNames[0]];

    if (!hoja) {
      throw new Error("No se encontró la hoja del catálogo.");
    }

    const filas = XLSX.utils.sheet_to_json(hoja, {
      defval: "",
      raw: false
    });

    const nuevosProductos = filas
      .map(convertirProducto)
      .filter(producto => producto.producto !== "");

    if (nuevosProductos.length === 0) {
      throw new Error("No se encontraron productos en el catálogo.");
    }

    productos = nuevosProductos;
    ultimaCargaCorrecta = true;

    buscarProductos();
  } catch (error) {
    console.error("Error al cargar el catálogo:", error);

    if (!ultimaCargaCorrecta) {
      estado.textContent =
        `Error al cargar el catálogo: ${error.message}`;
    } else {
      console.warn(
        "Se conservarán los datos de la última carga correcta."
      );
    }
  } finally {
    cargando = false;
  }

}


function convertirLinkImagen(url) {
  if (!url) return "";

  const coincidencia = url.match(/\/file\/d\/([^/]+)/);

  if (coincidencia) {
    return `https://drive.google.com/thumbnail?id=${coincidencia[1]}&sz=w600`;
  }

  return url;
}

// Crea una línea de información con su etiqueta en negrita.
function agregarDato(tarjeta, etiqueta, valor) {
  if (!valor) return;

  const linea = document.createElement("p");
  const titulo = document.createElement("strong");

  titulo.textContent = `${etiqueta}: `;

  linea.append(titulo, document.createTextNode(valor));
  tarjeta.appendChild(linea);
}

// Formatea el precio en pesos colombianos.
function formatearPrecio(precio) {
  if (precio === null || precio < 0) {
    return "Por consultar";
  }

  return `$${precio.toLocaleString("es-CO", {
    maximumFractionDigits: 0
  })}`;
}

// Construye la tarjeta visual de cada producto.
function crearTarjeta(producto) {
    console.log("URL COMPLETA:", JSON.stringify(producto.imagen));
console.log("LONGITUD URL:", producto.imagen.length);

  const tarjeta = document.createElement("article");
  
  tarjeta.className = "producto";

  // Encabezado: nombre a la izquierda y precio a la derecha.
  const encabezado = document.createElement("div");
  encabezado.className = "producto-encabezado";

  const nombre = document.createElement("h2");
  nombre.textContent = producto.producto;

  // Precio por unidad con la etiqueta debajo.
  const precio = document.createElement("p");
  precio.className = "precio";

  const valorUnidad = document.createElement("span");
  valorUnidad.className = "precio-valor";
  valorUnidad.textContent = formatearPrecio(producto.precio);

  const etiquetaUnidad = document.createElement("span");
  etiquetaUnidad.className = "etiqueta-unidad";
  etiquetaUnidad.textContent = "Und.";

  precio.append(valorUnidad, etiquetaUnidad);
  encabezado.append(nombre, precio);
  tarjeta.appendChild(encabezado);

  // Categoría y marca.
  agregarDato(tarjeta, "Categoría", producto.categoria);
  agregarDato(tarjeta, "Marca", producto.marca);

  // Precio por paquete o aviso de venta por unidad.
  const infoPaquete = document.createElement("p");

  if (producto.paquete !== null && producto.paquete > 0) {
    infoPaquete.className = "precio-paquete";

    const valorPaquete = document.createElement("span");
    valorPaquete.className = "valor-paquete";
    valorPaquete.textContent = formatearPrecio(producto.paquete);

    const etiquetaPaquete = document.createElement("span");
    etiquetaPaquete.className = "etiqueta-paquete";
    etiquetaPaquete.textContent = " Paq.";

    infoPaquete.append(valorPaquete, etiquetaPaquete);
  } else {
    infoPaquete.className = "solo-unidad";

    const icono = document.createElement("span");
    icono.className = "icono-informacion";
    icono.textContent = "ⓘ";
    icono.setAttribute("aria-hidden", "true");

    const mensaje = document.createElement("span");
    mensaje.textContent = "Solo venta por unidad";

    infoPaquete.append(icono, mensaje);
  }

  tarjeta.appendChild(infoPaquete);

// Disponibilidad según el inventario.
const stock = document.createElement("img");

if (producto.stock === null || producto.stock < 0) {

    stock.className = "agotado";
    stock.textContent = "Por confirmar";


} else if (producto.stock > 0) {

    stock.src = "Imagenes/Inicio/Disponible2.svg";
    stock.alt = "Disponible";

    stock.className = "disponible";

} else {

    stock.src = "Imagenes/Inicio/Agotado2.svg";
    stock.alt = "Agotado";

    stock.className = "agotado";
}

stock.classList.add("indicador-disponibilidad");

tarjeta.appendChild(stock);

// Imagen del producto.
if (producto.imagen) {
  const imagen = document.createElement("img");

  imagen.src = producto.imagen;
  imagen.alt = producto.producto;
  imagen.className = "imagen-producto";

  imagen.onload = () => {
    console.log("Imagen cargada:", producto.producto);
  };

  imagen.onerror = () => {
    console.error("No se pudo cargar:", producto.imagen);
  };

  tarjeta.appendChild(imagen);
}

return tarjeta;
}

// Busca por nombre, marca o categoría y ordena por relevancia.
function buscarProductos() {
  resultados.replaceChildren();

  if (!productos.length) {
    if (ultimaCargaCorrecta) {
      estado.textContent = "No hay productos registrados.";
    }
    return;
  }

  const consulta = normalizar(campoBusqueda.value);

  if (!consulta) {
    estado.textContent =
      `Catálogo disponible: ${productos.length} productos.`;
    return;
  }

  const encontrados = productos
    .map(producto => {
      const nombre = normalizar(producto.producto);
      const marca = normalizar(producto.marca);
      const categoria = normalizar(producto.categoria);

      let prioridad = 99;

      if (nombre.startsWith(consulta)) {
        prioridad = 1;
      } else if (nombre.includes(consulta)) {
        prioridad = 2;
      } else if (marca.startsWith(consulta)) {
        prioridad = 3;
      } else if (categoria.startsWith(consulta)) {
        prioridad = 4;
      } else if (
        marca.includes(consulta) ||
        categoria.includes(consulta)
      ) {
        prioridad = 5;
      }

      return { producto, prioridad };
    })
    .filter(resultado => resultado.prioridad < 99)
    .sort((a, b) => a.prioridad - b.prioridad);

  estado.textContent = encontrados.length
    ? `Encontramos ${encontrados.length} resultado(s).`
    : "No encontramos ese producto.";

  // Mostrar máximo 3 productos por búsqueda.
  const productosLimitados = encontrados.slice(0, 3);

  const tarjetas = productosLimitados.map(({ producto }) =>
    crearTarjeta(producto)
  );

  resultados.append(...tarjetas);
}

// Eventos del buscador.
formulario.addEventListener("submit", evento => {
  evento.preventDefault();
  buscarProductos();
});

campoBusqueda.addEventListener("input", buscarProductos);

// Carga inicial y actualización periódica.
cargarCatalogo();
setInterval(cargarCatalogo, 60_000);





function actualizarEnlaces() {

    // Detectar el ancho de la pantalla
    const esMovil = window.matchMedia("(max-width: 768px)").matches;

    // Obtener los botones
    const catalogo = document.getElementById("catalogo-boton");
    const indice = document.getElementById("indice-boton");

    if (esMovil) {

        // ENLACES PARA CELULAR
        catalogo.href = "https://flamingo-pw36rg.my.canva.site/manacacias-catalogo-cel/papeles";
        indice.href = "https://flamingo-pw36rg.my.canva.site/manacacias-catalogo-cel";

    } else {

        // ENLACES PARA COMPUTADOR
        catalogo.href = "https://flamingo-pw36rg.my.canva.site/catalogo-compu/papel";
        indice.href = "https://flamingo-pw36rg.my.canva.site/catalogo-compu";

    }

}

// Ejecutar al cargar la página
actualizarEnlaces();

// Detectar cambios en el tamaño de la ventana
window.addEventListener("resize", actualizarEnlaces);
