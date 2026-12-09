const canvas = document.querySelector("canvas.webgl");
const SEPARATION = 40;
const AMOUNTX = 130;
const AMOUNTY = 35;

let camera;
let scene;
let renderer;
let particles;
let count = 0;
let isVisible = true;

init();
animate();

function init() {
    const container = document.createElement("div");
    const header = document.getElementById("header_id");
    header.appendChild(container);

    const visibilityObserver = new IntersectionObserver(
        (entries) => {
            isVisible = entries[0].isIntersecting;
        },
        { threshold: 0 }
    );
    visibilityObserver.observe(header);

    camera = new THREE.PerspectiveCamera(
        120,
        window.innerWidth / window.innerHeight,
        1,
        10000
    );
    camera.position.y = 150;
    camera.position.z = 300;

    scene = new THREE.Scene();
    scene.background = new THREE.Color(0x101117);

    const numParticles = AMOUNTX * AMOUNTY;
    const positions = new Float32Array(numParticles * 3);
    const scales = new Float32Array(numParticles);

    let i = 0;
    let j = 0;

    for (let ix = 0; ix < AMOUNTX; ix++) {
        for (let iy = 0; iy < AMOUNTY; iy++) {
            positions[i] = ix * SEPARATION - (AMOUNTX * SEPARATION) / 2;
            positions[i + 1] = 0;
            positions[i + 2] = iy * SEPARATION - (AMOUNTY * SEPARATION - 10);
            scales[j] = 8;
            i += 3;
            j++;
        }
    }

    const geometry = new THREE.BufferGeometry();
    geometry.setAttribute("position", new THREE.BufferAttribute(positions, 3));
    geometry.setAttribute("scale", new THREE.BufferAttribute(scales, 1));

    const material = new THREE.ShaderMaterial({
        uniforms: {
            color: { value: new THREE.Color(0xf5f5f5) },
        },
        vertexShader: document.getElementById("vertexshader").textContent,
        fragmentShader: document.getElementById("fragmentshader").textContent,
    });

    particles = new THREE.Points(geometry, material);
    scene.add(particles);

    renderer = new THREE.WebGLRenderer({ canvas, antialias: true });
    renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));
    renderer.setSize(window.innerWidth, window.innerHeight);
    container.appendChild(renderer.domElement);

    window.addEventListener("resize", onWindowResize);
}

function onWindowResize() {
    camera.aspect = window.innerWidth / window.innerHeight;
    camera.updateProjectionMatrix();
    renderer.setSize(window.innerWidth, window.innerHeight);
    renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));
}

function animate() {
    requestAnimationFrame(animate);

    if (!isVisible) {
        return;
    }

    render();
}

function render() {
    const positions = particles.geometry.attributes.position.array;

    let i = 0;

    for (let ix = 0; ix < AMOUNTX; ix++) {
        for (let iy = 0; iy < AMOUNTY; iy++) {
            positions[i + 1] =
                Math.sin((ix + count) * 0.3) * 50 + Math.sin((iy + count) * 0.5) * 50;
            i += 3;
        }
    }

    particles.geometry.attributes.position.needsUpdate = true;
    renderer.render(scene, camera);
    count += 0.06;
}
