export class ExcelReader {

    static async read(file){

        return new Promise((resolve,reject)=>{

            const reader = new FileReader();

            reader.onload = e => {

                const data = e.target.result;

                const workbook =
                    XLSX.read(data,{
                        type:"binary"
                    });

                const sheetName =
                    workbook.SheetNames[0];

                const sheet =
                    workbook.Sheets[sheetName];

                const json =
                    XLSX.utils.sheet_to_json(sheet, {
                        defval:""
                    });

                resolve(json);
            };

            reader.onerror = reject;

            reader.readAsBinaryString(file);

        });

    }

}