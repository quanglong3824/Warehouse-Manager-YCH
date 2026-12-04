export class TableRenderer {

    static render(tableId,data){

        const table =
            document.getElementById(tableId);

        table.innerHTML = "";

        if(!data.length) return;

        const headers =
            Object.keys(data[0]);

        let html = "<thead><tr>";

        headers.forEach(header=>{

            html += `<th>${header}</th>`;

        });

        html += "</tr></thead>";

        html += "<tbody>";

        data.forEach(row=>{

            html += "<tr>";

            headers.forEach(header=>{

                html += `
                    <td>
                        ${row[header]}
                    </td>
                `;

            });

            html += "</tr>";

        });

        html += "</tbody>";

        table.innerHTML = html;

    }

}   