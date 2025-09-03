const XLSX = require("xlsx");
const fs=require("fs");
var doc=XLSX.readFile("notariosToSend.xlsx",{cellDates:true});

//for a simple message
// let book=doc.Sheets["Hoja1"];
// let dataFromExcel=XLSX.utils.sheet_to_json(book);
// const dataToSend = 'notariosData.txt';
// let dataDocument = {
//     sms:'',
//     names:[],
//     cellPhones:[]
// };
// for (let i=0;i<dataFromExcel.length;i++)
// {
//     let name = dataFromExcel[i].Notario;
//     let phoneNumber="591"+dataFromExcel[i].Celular;
//     dataDocument.names.push(name);
//     dataDocument.cellPhones.push(phoneNumber);
// }
// const dataJson = JSON.stringify(dataDocument);

///
//for a message for multiple personal data
let book=doc.Sheets["Hoja2"];
let dataFromExcel=XLSX.utils.sheet_to_json(book);
const dataToSend = 'notariosData.txt';
let dataDocument = {
    sms:'',
    names:[],
    cellPhones:[],
    notifications:[],
    capacitations:[],
    estipendios:[]
};
for (let i=0;i<dataFromExcel.length;i++)
{
    let name = dataFromExcel[i].Notario;
    let phoneNumber="591"+dataFromExcel[i].Celular;
    let notificacion = dataFromExcel[i].Notificaciones;
    let capacitation = dataFromExcel[i].Capacitaciones;
    let estipendio = dataFromExcel[i].Estipendios
    dataDocument.names.push(name);
    dataDocument.cellPhones.push(phoneNumber);
    dataDocument.notifications.push(notificacion);
    dataDocument.capacitations.push(capacitation);
    dataDocument.estipendios.push(estipendio);
}
const dataJson = JSON.stringify(dataDocument);
fs.writeFile(dataToSend,dataJson,(err)=>{
    if(err){
        console.error('error al escribir al guardar el archivo', err);
        return;
    }
    console.log(`archivo ${dataToSend} creado correctamente` );

})

console.log(dataJson);
