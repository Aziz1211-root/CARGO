function filterTable() {
    const input = document.getElementById("myInput");
    const filter = input.value.toUpperCase();
    const table = document.querySelector("#myTable");
    const tr = table.getElementsByTagName("tr");
    
    for (let i = 1; i < tr.length; i++) {
        let found = false;
        for (let j = 0; j < tr[i].getElementsByTagName("td").length; j++) {
            const td = tr[i].getElementsByTagName("td")[j];
            if (td) {
                if (td.innerHTML.toUpperCase().indexOf(filter) > -1) {
                    found = true;
                    break;
                }
            }
        }
        tr[i].style.display = found ? "" : "none";
    }
}

function sortTable(columnIndex) {
    const table = document.getElementById("myTable");
    const rows = Array.from(table.rows).slice(1);
    const isAsc = table.getAttribute("data-order") === "asc";

    rows.sort((a, b) => {
        const aColText = a.cells[columnIndex].textContent.trim();
        const bColText = b.cells[columnIndex].textContent.trim();
        
        return isAsc
            ? aColText.localeCompare(bColText)
            : bColText.localeCompare(aColText);
    });

    while (table.rows.length > 1) {
        table.deleteRow(1);
    }

    rows.forEach(row => table.appendChild(row));
    table.setAttribute("data-order", isAsc ? "desc" : "asc");
}







 const toggleButton = document.getElementById("toggleButton");
    const hiddenElements = document.querySelectorAll("th[id='hidden'], td[id='hidden']");

    let showAll = false;

    toggleButton.addEventListener("click", () => {
      showAll = !showAll;

      hiddenElements.forEach(element => {
        if (showAll) {
          element.style.display = "table-cell"; // Отображаем
        } else {
          element.style.display = "none"; // Скрываем
        }
      });

      toggleButton.textContent = showAll ? "Скрыть" : "Показать";
    });

function validateInput(input) {
  // Заменяем точку на запятую
  input.value = input.value.replace(".", ","); 
}
