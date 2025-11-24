import ExcelJS from "npm:exceljs";
import { createClient } from "https://esm.sh/@supabase/supabase-js@2";

const supabase = createClient(
  Deno.env.get("SUPABASE_URL")!,
  Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!
);

const VALID_COLUMNS = [
  "DPdeniro","S_FA","S_SP","S_Total","Com_Date",
  "DP_NAP_LAT","DP_NAP_LONG","BRGY_NAME","Tech",
  "Location_Type","coordinates","layer_name"
];

const validClusters = ["DAVAO NORTH", "DAVAO SOUTH", "TAGUM 1", "TAGUM 2"];

const groupMapping: Record<string, string[]> = {
  South: ["Agdao", "Bago Gallera", "Baliok", "Bangkas Heights", "Barangay 1-A", "Barangay 2-A",
        "Barangay 3-A", "Barangay 4-A", "Barangay 5-A", "Barangay 6-A", "Barangay 7-A",
        "Barangay 8-A", "Barangay 9-A", "Barangay 10-A", "Barangay 11-B", "Barangay 12-B",
        "Barangay 13-B", "Barangay 14-B", "Barangay 15-B", "Barangay 16-B", "Barangay 17-B",
        "Barangay 18-B", "Barangay 19-B", "Barangay 20-B", "Barangay 21-C", "Barangay 22-C",
        "Barangay 23-C", "Barangay 24-C", "Barangay 26-C", "Barangay 27-C", "Barangay 28-C",
        "Barangay 29-C", "Barangay 30-C", "Barangay 31-D", "Barangay 32-D", "Barangay 33-D",
        "Barangay 34-D", "Barangay 35-D", "Barangay 36-D", "Barangay 37-D", "Barangay 38-D",
        "Barangay 39-D", "Barangay 40-D", "Bucana", "Centro", "Gov. Vicente Duterte",
        "Gov. Paciano Bangoy", "Lapu-lapu", "Leon Garcia Sr.", "San Antonio", "Tres De Mayo",
        "Zone 1", "Matina Crossing", "Kap. Tomas Monteverde Sr."],
  Central: ["Rafael Castillo", "Sasa", "Vicente Hizon Sr.", "Ubalde",
        "Wilfredo Aquino", "Pampanga", "Buhangin", "Alfonso Angliongto Sr."],
  North: ["Cabantian", "Mandug", "Panacan", "Bunawan", "Indangan",
        "Alejandra Navarro", "Tagpore", "Tibungco", "Communal",
        "San Isidro", "Acacia", "Tigatto", "Ilang"]
};

const RENAME_MAP: Record<string,string> = {
  "Com Date":"Com_Date",
  "DP/NAP LAT":"DP_NAP_LAT",
  "DP/NAP LONG":"DP_NAP_LONG",
  "Location Type":"Location_Type"
};

const REMOVE_TECH = new Set(["VDSL","ADSL","ADSL/VDSL"]);

function cleanBarangayName(name: string | null): string | null {
  if (!name) return null;
  let s = name.trim();
  if (s.includes("(")) s = s.split("(")[0].trim();
  return s.replace(/[.)]+$/, "").trim();
}

function matchBarangay(actual: string | null, targets: string[]): boolean {
  if (!actual) return false;
  const actualClean = cleanBarangayName(actual)!.toLowerCase();
  return targets.some(t =>
    cleanBarangayName(t)!.toLowerCase() === actualClean ||
    actualClean.includes(cleanBarangayName(t)!.toLowerCase())
  );
}

async function safeInsert(table: string, rows: any[]) {
  const batchSize = 300;
  for (let i = 0; i < rows.length; i += batchSize) {
    const batch = rows.slice(i, i + batchSize);
    try { await supabase.from(table).insert(batch); } 
    catch (e) { console.error(`Insert error for ${table}:`, e); }
  }
}

Deno.serve(async (req) => {
  try {
    const secret = req.headers.get("x-edge-secret");
    if (secret !== Deno.env.get("EDGE_SECRET")) return Response.json({error:"Unauthorized"}, {status:401});

    const arrayBuffer = await req.arrayBuffer();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(arrayBuffer);

    const results: Record<string, number> = { South: 0, Central: 0, North: 0 };

    for (const sheet of workbook.worksheets) {
      const rows = sheet.getSheetValues().slice(1);
      const headerRow = rows.shift();
      if (!headerRow) continue;
      const headers: string[] = headerRow.map((h:any)=>RENAME_MAP[h]||h);

      for (const groupName of Object.keys(groupMapping)) {
        const brgyList = groupMapping[groupName];

        const filteredRows = rows
          .map(row => { const obj:any={}; headers.forEach((h,idx)=>obj[h]=row[idx+1]??null); return obj; })
          .filter(r => {
            if (r["CFS Cluster"] && !validClusters.includes(r["CFS Cluster"])) return false;
            if (!r["Tech"]||r["Tech"].trim()==="") r["Tech"]="GPON";
            if (REMOVE_TECH.has(r["Tech"])) return false;
            if (!matchBarangay(r["BRGY_NAME"], brgyList)) return false;
            return true;
          })
          .map(r=>{
            r["coordinates"]=`${r["DP_NAP_LAT"]??""}, ${r["DP_NAP_LONG"]??""}`;
            r["layer_name"]=r["layer_name"]??"";
            const cleanObj:any={}; VALID_COLUMNS.forEach(c=>cleanObj[c]=r[c]??null); return cleanObj;
          });

        if (filteredRows.length===0) continue;
        const tableName=`markers_${groupName.toLowerCase()}_spare`;
        try { await supabase.from(tableName).delete().neq("id",0); } catch(e){console.warn(`Failed to clear ${tableName}`,e);}
        await safeInsert(tableName, filteredRows);
        results[groupName]=filteredRows.length;
      }
    }

    return Response.json({status:"success", inserted_rows:results});
  } catch(err) { return Response.json({error:err.toString()},{status:500}); }
});
