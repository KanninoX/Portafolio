# Portafolio — Ramón Osorio

Portafolio personal: la intersección entre mi experiencia en Remuneraciones y RR.HH.
y mi formación en Ingeniería en Informática.

**Sitio publicado → <https://kanninox.github.io/Portafolio/>**

Reúne los proyectos con los que automatizo procesos reales de RR.HH. en Invermar
(carga de documentos a BUK, finiquitos, turnos, bots de Previred), proyectos
independientes y trabajos de DUOC UC como MusselApp y el módulo de evaluaciones
psicolaborales de AquaChile.

## Estructura

```
docs/                     ← lo que publica GitHub Pages
├── index.html            página única del portafolio
├── css/styles.css        estilos
├── js/script.js          barra, contadores, fichas de proyecto y sección activa
├── assets/img/           foto
├── assets/cv/            CV en PDF descargable, con su HTML fuente para regenerarlo
└── .nojekyll             evita que Pages procese el sitio con Jekyll
```

Sitio estático: HTML, CSS y JavaScript puro, sin frameworks ni compilación.

## Verlo localmente

Basta con abrir `docs/index.html` en el navegador. Para que las rutas relativas se
comporten igual que en producción:

```bash
cd docs
python3 -m http.server 8000
```

Y visitar <http://localhost:8000>.

## Publicación

GitHub Pages sirve la carpeta `/docs` de la rama `main`
(*Settings → Pages → Deploy from a branch*). Cada push a `main` que toque `docs/`
actualiza el sitio en menos de un minuto.
