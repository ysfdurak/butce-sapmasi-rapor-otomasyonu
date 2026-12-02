// Kullanım: dotnet run --project tools/pbi/TmdlDogrula -- <SemanticModel/definition klasörü> <powerpivot/model.json>
// 1. TMDL klasörü TOM ile okunur (sözdizimi, girinti, ilişki ve sıralama sütunu başvuruları burada çözülür).
// 2. Tablo, ilişki ve ölçü sayıları ile ölçü adları model.json ile aynı olmalı (Excel ve Power BI aynı tanım).
// 3. Model yeniden TMDL'e yazılıp tekrar okunur (gidiş-dönüş): Power BI Desktop'un kaydedeceği biçimle uyum.
using System.Text.Json;
using Microsoft.AnalysisServices.Tabular;

var klasor = args[0];
var tanim = JsonDocument.Parse(File.ReadAllText(args[1])).RootElement;
var hatalar = new List<string>();

var db = TmdlSerializer.DeserializeDatabaseFromFolder(klasor);
var m = db.Model;
var olculer = m.Tables.SelectMany(t => t.Measures.Select(o => (Tablo: t.Name, o.Name, o.Expression))).ToList();
Console.WriteLine($"TMDL okundu: {m.Tables.Count} tablo, {m.Relationships.Count} ilişki, {olculer.Count} ölçü, {m.Expressions.Count} ifade");

void Esit(string ne, int a, int b) { if (a != b) hatalar.Add($"{ne}: TMDL {a}, model.json {b}"); }
Esit("tablo", m.Tables.Count, tanim.GetProperty("tablolar").GetArrayLength());
Esit("ilişki", m.Relationships.Count, tanim.GetProperty("iliskiler").GetArrayLength());
Esit("ölçü", olculer.Count, tanim.GetProperty("olculer").GetArrayLength());
foreach (var o in tanim.GetProperty("olculer").EnumerateArray())
{
    var ad = o.GetProperty("ad").GetString();
    var tablo = o.GetProperty("tablo").GetString();
    var bulunan = olculer.FirstOrDefault(x => x.Name == ad);
    if (bulunan.Name == null) { hatalar.Add($"ölçü yok: {ad}"); continue; }
    if (bulunan.Tablo != tablo) hatalar.Add($"ölçü {ad}: tablo {bulunan.Tablo}, beklenen {tablo}");
    // Girinti TMDL'de kaydırılır; karşılaştırma boşluklardan bağımsızdır.
    string Sade(string x) => System.Text.RegularExpressions.Regex.Replace(x, @"\s+", " ").Trim();
    if (Sade(bulunan.Expression) != Sade(o.GetProperty("dax").GetString()))
        hatalar.Add($"ölçü {ad}: DAX metni model.json'dan farklı\n--- TMDL:\n{bulunan.Expression}");
}
foreach (var t in m.Tables)
{
    if (t.Partitions.Count != 1) hatalar.Add($"{t.Name}: bölüm (partition) sayısı {t.Partitions.Count}");
    foreach (var c in t.Columns.OfType<DataColumn>())
        if (string.IsNullOrEmpty(c.SourceColumn)) hatalar.Add($"{t.Name}[{c.Name}]: sourceColumn boş");
}
foreach (SingleColumnRelationship r in m.Relationships)
    Console.WriteLine($"  ilişki {r.FromTable.Name}[{r.FromColumn.Name}] → {r.ToTable.Name}[{r.ToColumn.Name}]");

var gecici = Path.Combine(Path.GetTempPath(), "tmdl-gidis-donus");
if (Directory.Exists(gecici)) Directory.Delete(gecici, true);
TmdlSerializer.SerializeDatabaseToFolder(db, gecici);
var ikinci = TmdlSerializer.DeserializeDatabaseFromFolder(gecici);
Esit("gidiş-dönüş ölçü", ikinci.Model.Tables.Sum(t => t.Measures.Count), olculer.Count);

foreach (var h in hatalar) Console.WriteLine("HATA " + h);
Console.WriteLine(hatalar.Count == 0 ? "TMDL denetimi tamam" : $"{hatalar.Count} hata");
return hatalar.Count == 0 ? 0 : 1;
