import express from "express";
import cors from "cors";
import  XLSX from "xlsx";
import path from "path";
import { fileURLToPath } from "url";

const app = express();

app.use(cors());
app.use(express.json());

const fileName = fileURLToPath(import.meta.url);

const dirname = path.dirname(fileName);

const filePath = path.join(dirname, "students.xlsx");

const workbook = XLSX.readFile(filePath);

const sheet = workbook.Sheets["students"];

let data = XLSX.utils.sheet_to_json(sheet);

 app.get('/students',(req,res)=>{
  res.send(data);
})

app.post('/CreateStudents',(req,res)=>{
    console.log(req.body);
    data.push(req.body);
 console.log(data.length)
    const newSheet = XLSX.utils.json_to_sheet(data);

    workbook.Sheets["students"] = newSheet;

    XLSX.writeFile(workbook, filePath);

    res.send("ok");

});
  




app.listen(process.env.PORT ||3000, () => {
  console.log('Server is running on http://localhost:3000')
})