import { ExcelReader }
from "./excel-reader.js";

import { TableRenderer }
from "./table-renderer.js";

const btnLoad =
    document.getElementById("btnLoad");

btnLoad.addEventListener(
    "click",
    async ()=>{

        const file =
            document.getElementById("excelFile")
            .files[0];

        if(!file){

            alert("Choose Excel File");

            return;
        }

        const data =
            await ExcelReader.read(file);

        console.log(data);

        TableRenderer.render(
            "dataTable",
            data
        );

    }
);  