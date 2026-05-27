const form = document.getElementById("formAluno");
const tabela = document.getElementById("tabelaAlunos");
const buscarAluno = document.getElementById("buscarAluno");

const inputCPF = document.getElementById("cpf");
const inputTelefone = document.getElementById("telefone");
const inputTelefoneMae = document.getElementById("telefoneMae");
const inputTelefonePai = document.getElementById("telefonePai");

let editandoIndex = null;

function obterAlunos() {
  return JSON.parse(localStorage.getItem("alunos")) || [];
}

function salvarAlunos(alunos) {
  localStorage.setItem("alunos", JSON.stringify(alunos));
}

window.addEventListener("load", () => {
  carregarAlunos();
});

window.addEventListener("focus", () => {
  carregarAlunos();
});

window.addEventListener("storage", () => {
  carregarAlunos();
});

buscarAluno.addEventListener("input", function () {
  carregarAlunos(this.value);
});

inputCPF.addEventListener("input", function () {

  let valor = this.value.replace(/\D/g, "").slice(0, 11);

  valor = valor.replace(/(\d{3})(\d)/, "$1.$2");
  valor = valor.replace(/(\d{3})(\d)/, "$1.$2");
  valor = valor.replace(/(\d{3})(\d{1,2})$/, "$1-$2");

  this.value = valor;
});


function mascaraTelefone(campo) {

  campo.addEventListener("input", function () {

    let valor = this.value.replace(/\D/g, "").slice(0, 11);

    valor = valor.replace(/^(\d{2})(\d)/g, "($1) $2");
    valor = valor.replace(/(\d{5})(\d)/, "$1-$2");

    this.value = valor;
  });
}

mascaraTelefone(inputTelefone);
mascaraTelefone(inputTelefoneMae);
mascaraTelefone(inputTelefonePai);

form.addEventListener("submit", function (e) {

  e.preventDefault();

  const aluno = {
    nome: document.getElementById("nome").value,
    cpf: document.getElementById("cpf").value,
    matricula: document.getElementById("matricula").value,
    email: document.getElementById("email").value,
    telefone: document.getElementById("telefone").value,
    responsaveis: `${document.getElementById("mae").value} / ${document.getElementById("pai").value}`,
    telefoneResponsaveis: `${document.getElementById("telefoneMae").value} / ${document.getElementById("telefonePai").value}`,
    bairro: document.getElementById("bairro").value,
    rua: document.getElementById("rua").value,
    numeroCasa: document.getElementById("numeroCasa").value
  };

  let alunos = obterAlunos();

  if (editandoIndex !== null) {

    alunos[editandoIndex] = aluno;
    editandoIndex = null;

  } else {

    alunos.push(aluno);
  }

  salvarAlunos(alunos);

  form.reset();

  carregarAlunos();
});

function carregarAlunos(filtro = "") {

  let alunos = obterAlunos();

  tabela.innerHTML = "";

  alunos.forEach((aluno, index) => {

    if (
      aluno.nome.toLowerCase().includes(filtro.toLowerCase())
    ) {

      tabela.innerHTML += `
        <tr>

          <td>${aluno.nome}</td>
          <td>${aluno.cpf}</td>
          <td>${aluno.matricula}</td>
          <td>${aluno.email}</td>
          <td>${aluno.telefone}</td>
          <td>${aluno.responsaveis}</td>
          <td>${aluno.telefoneResponsaveis}</td>
          <td>${aluno.bairro}</td>
          <td>${aluno.rua}</td>
          <td>${aluno.numeroCasa}</td>

          <td>

            <button
              class="btn btn-warning btn-sm"
              onclick="editarAluno(${index})"
            >
              Editar
            </button>

            <button
              class="btn btn-danger btn-sm"
              onclick="excluirAluno(${index})"
            >
              Excluir
            </button>

          </td>

        </tr>
      `;
    }
  });
}

function excluirAluno(index) {

  let alunos = obterAlunos();

  alunos.splice(index, 1);

  salvarAlunos(alunos);

  carregarAlunos();
}

function editarAluno(index) {

  let alunos = obterAlunos();

  let aluno = alunos[index];

  document.getElementById("nome").value = aluno.nome;
  document.getElementById("cpf").value = aluno.cpf;
  document.getElementById("matricula").value = aluno.matricula;
  document.getElementById("email").value = aluno.email;
  document.getElementById("telefone").value = aluno.telefone;
  const nomes = aluno.responsaveis.split(" / ");
  const telefones = aluno.telefoneResponsaveis.split(" / ");

  document.getElementById("mae").value = nomes[0] || "";
  document.getElementById("pai").value = nomes[1] || "";

  document.getElementById("telefoneMae").value = telefones[0] || "";
  document.getElementById("telefonePai").value = telefones[1] || "";
  document.getElementById("bairro").value = aluno.bairro;
  document.getElementById("rua").value = aluno.rua;
  document.getElementById("numeroCasa").value = aluno.numeroCasa;

  editandoIndex = index;
}

function toggleTheme() {

  $("body").toggleClass("dark-mode");

  const darkAtivo = $("body").hasClass("dark-mode");

  localStorage.setItem("darkMode", darkAtivo);

  const botao = document.getElementById("themeBtn");

  if (darkAtivo) {

    botao.classList.remove("btn-dark");
    botao.classList.add("btn-light");

    botao.innerHTML = `
      <i class="bi bi-sun-fill text-warning"></i>
      Tema Claro
    `;

  } else {

    botao.classList.remove("btn-light");
    botao.classList.add("btn-dark");

    botao.innerHTML = `
      <i class="bi bi-moon-stars-fill"></i>
      Tema Escuro
    `;
  }
}

if (localStorage.getItem("darkMode") === "true") {

  $("body").addClass("dark-mode");

  document.getElementById("themeBtn").classList.remove("btn-dark");
  document.getElementById("themeBtn").classList.add("btn-light");

  document.getElementById("themeBtn").innerHTML = `
    <i class="bi bi-sun-fill text-warning"></i>
    Tema Claro
  `;
}

function exportarExcel() {

  let alunos = JSON.parse(localStorage.getItem("alunos")) || [];

  const worksheet = XLSX.utils.json_to_sheet(alunos);

  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(workbook, worksheet, "Alunos");

  XLSX.writeFile(workbook, "alunos.xlsx");
}

async function exportarPDF() {

  const { jsPDF } = window.jspdf;

  const doc = new jsPDF();

  let alunos = JSON.parse(localStorage.getItem("alunos")) || [];

  doc.setFontSize(18);
  doc.text("Lista de Alunos", 14, 20);

  let y = 40;

  alunos.forEach((aluno, i) => {

    doc.setFontSize(11);

    doc.text(`${i + 1}. ${aluno.nome}`, 14, y);
    doc.text(`CPF: ${aluno.cpf}`, 14, y + 6);
    doc.text(`Matrícula: ${aluno.matricula}`, 14, y + 12);
    doc.text(`Telefone: ${aluno.telefone}`, 14, y + 18);

    y += 32;

    if (y > 270) {
      doc.addPage();
      y = 20;
    }
  });

  doc.save("alunos.pdf");
}

let ordemAZ = true;

function ordenarAlunos() {

  let alunos = obterAlunos();

  alunos.sort((a, b) => {

    return ordemAZ
      ? a.nome.localeCompare(b.nome, 'pt-BR')
      : b.nome.localeCompare(a.nome, 'pt-BR');

  });

  salvarAlunos(alunos);

  carregarAlunos();

  const botao = document.getElementById("btnOrdenar");

  if (ordemAZ) {

    botao.innerHTML = `
      <i class="bi bi-sort-alpha-up"></i>
      Ordem Z → A
    `;

  } else {

    botao.innerHTML = `
      <i class="bi bi-sort-alpha-down"></i>
      Ordem A → Z
    `;
  }

  ordemAZ = !ordemAZ;
}