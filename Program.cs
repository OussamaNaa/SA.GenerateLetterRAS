using System;
using System.Data;
using System.IO;
using System.Globalization;
using iText.IO.Font.Constants;
using iText.IO.Font.Otf;
using iText.Kernel.Font;
using iText.Kernel.Pdf;
using iText.Kernel.Utils;
using iText.Layout;
using iText.Layout.Element;
using iText.Layout.Properties;
using OfficeOpenXml;
using iText.Kernel.Pdf.Canvas;
using iText.Kernel.Geom;

class Program
{
    static void Main()
    {

        Console.Write("-------------Bonjour-------------------\n");
        Console.Write("Merci de me donner le type de la generation PM ou PP \n");
        Console.Write("PM : ATTESTATION DE TVA RETENUE A LA SOURCE. \n");
        Console.Write("PP : ATTESTATION DE RETENUE A LA SOURCE SUR HONORAIRES, COMMISSIONS, COURTAGES ET AUTRES REMUNERATIONS SIMILAIRES. \n");
        string? type = Console.ReadLine();
        if (string.IsNullOrWhiteSpace(type))
        {

        }
        while (string.IsNullOrWhiteSpace(type) || (type != "PM" && type != "PP"))
        {
            Console.Write("Merci de me donner un type valid de géneration de lettre : \n");
            type = Console.ReadLine();
        }

        Console.Write("Merci de me donner le chemin du fichier .xlsx : \n");
        Console.Write("Le fichier doit être avec une canvas de : Mois | Nom et prénom | IF |  Somme de Montant Brut  | Taux |  Somme de Montant de la RAS  | Date du prélèvement | Référence | Séparation | Tiers | ICE\n");
        string? path = Console.ReadLine();

        if (string.IsNullOrWhiteSpace(path))
        {
            Console.WriteLine("Chemin vide.");
            return;
        }

        path = path.Trim('"'); // utile si l'utilisateur colle un chemin avec guillemets

        if (!File.Exists(path))
        {
            Console.WriteLine("Fichier introuvable.");
            return;
        }

        if (!string.Equals(System.IO.Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            Console.WriteLine("Le fichier n'est pas un .xlsx");
            return;
        }

        //DataTable dt = GetValueInDT("C:\\Users\\o.naanai\\Downloads\\Publi_Youss\\Canvas_Attestation_RAS TVA AVOCAT 2025 V2.xlsx");
        DataTable dt = GetValueInDT(path);

        HashSet<object> uniqueValues = new HashSet<object>();

        // Utilisation de foreach pour itérer sur les valeurs de la colonne
        
        foreach (DataRow row in dt.Rows)
        {
            object columnValue = row["Nom et prénom"];

            // Ajouter uniquement les valeurs non déjà présentes dans le HashSet
            if (!uniqueValues.Contains(columnValue))
            {
                if (columnValue != null && columnValue != "")
                {
                    uniqueValues.Add(columnValue);
                }

            }
        }
        // 1) Dossier racine de sortie (à côté du fichier source)
        string inputDir = System.IO.Path.GetDirectoryName(path)!;

        // Nom dossier: Output_20260128_113000
        string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
        string outputRoot = System.IO.Path.Combine(inputDir, $"Output_Lettre_{stamp}");

        // 2) Créer le dossier (si existe déjà, ne plante pas)
        Directory.CreateDirectory(outputRoot);

        string subFolder = System.IO.Path.Combine(outputRoot, "Fichier_global");
        Directory.CreateDirectory(subFolder);

        string filePath = null;
        int j = 1;
        string codesite = null;
        string ife = null;
        foreach (string element in uniqueValues)
        {
            double montant_brut = 0;
            int ji = 0;
            double taux = 0;
            double montant_retenue = 0;
            Table tableau = new Table(6);
            tableau.AddCell(new Cell().Add(new Paragraph("Mois de paiement")).SetWidth(80).SetTextAlignment(TextAlignment.CENTER).SetFontSize(10));
            tableau.AddCell(new Cell().Add(new Paragraph("Montant de la TVA")).SetWidth(80).SetTextAlignment(TextAlignment.CENTER).SetFontSize(10));
            tableau.AddCell(new Cell().Add(new Paragraph("Taux RAS")).SetWidth(80).SetTextAlignment(TextAlignment.CENTER).SetFontSize(10).SetMargin(100));
            tableau.AddCell(new Cell().Add(new Paragraph("Montant de la Retenue")).SetWidth(80).SetTextAlignment(TextAlignment.CENTER).SetFontSize(10));
            tableau.AddCell(new Cell().Add(new Paragraph("Date Retenue")).SetWidth(80).SetTextAlignment(TextAlignment.CENTER).SetFontSize(10));
            tableau.AddCell(new Cell().Add(new Paragraph("Réf. Versement DGI")).SetWidth(120).SetTextAlignment(TextAlignment.CENTER).SetFontSize(10));
            var resultats = from row in dt.AsEnumerable()
                            where row.Field<string>("Nom et prénom") == element
                            select row;

            foreach (DataRow ligne in resultats)//TrierDataRowParColonne(resultats,"mois"))////.OrderBy(m => formatInfo.MonthNames.ToList().IndexOf((string)m.ItemArray.GetValue(0))).ToArray())
            {

                codesite = ligne.ItemArray.GetValue(1).ToString();
                ife = ligne.ItemArray.GetValue(2).ToString();
                filePath = outputRoot + "\\" + ligne.ItemArray.GetValue(1).ToString() + ".pdf";

                int i = 0;

                foreach (object cellule in ligne.ItemArray)
                {
                    if (i < 8)
                    {
                        if (cellule != ife && cellule != codesite)
                        {

                            if (i == 3 || i == 5)
                            {
                                tableau.AddCell(new Cell().Add(new Paragraph(double.Parse((string)cellule).ToString("n2", CultureInfo.InvariantCulture).Replace(",", " "))).SetFontSize(10).SetWidth(80).SetTextAlignment(TextAlignment.RIGHT));
                            }
                            else if (i == 0)
                            {
                                tableau.AddCell(new Cell().Add(new Paragraph(char.ToUpper(cellule.ToString()[0]) + cellule.ToString().Substring(1).ToLower())).SetFontSize(10).SetWidth(80).SetTextAlignment(TextAlignment.LEFT));
                            }
                            else if (i == 7)
                            {
                                tableau.AddCell(new Cell().Add(new Paragraph(cellule.ToString())).SetFontSize(10).SetWidth(120).SetTextAlignment(TextAlignment.LEFT));
                            }
                            else
                            {
                                tableau.AddCell(new Cell().Add(new Paragraph(cellule.ToString())).SetFontSize(10).SetWidth(80).SetTextAlignment(TextAlignment.RIGHT));
                            }

                            if (i == 3)
                            {
                                montant_brut = montant_brut + Convert.ToDouble(cellule.ToString());
                            }
                            if (i == 5)
                            {
                                montant_retenue = montant_retenue + Convert.ToDouble(cellule.ToString());
                            }
                            if (i == 4)
                            {
                                taux = taux + Convert.ToDouble(cellule.ToString().Replace("%",""));
                                ji++;
                            }
                        }

                        i++;
                    }
                    else
                    {
                        break;
                    }

                }

            }
            taux = taux / ji;
            tableau.AddCell(new Cell().Add(new Paragraph("Total")).SetWidth(80).SetFontSize(10).SetBold());
            tableau.AddCell(new Cell().Add(new Paragraph(montant_brut.ToString("n2", CultureInfo.InvariantCulture).Replace(",", " "))).SetFontSize(10).SetWidth(80).SetTextAlignment(TextAlignment.RIGHT).SetBold());
            tableau.AddCell(new Cell().Add(new Paragraph(Math.Round(taux,2).ToString().Replace(",", ".") + "%")).SetFontSize(10).SetWidth(80).SetTextAlignment(TextAlignment.RIGHT).SetBold());
            //tableau.AddCell(new Cell().Add(new Paragraph("")).SetWidth(80));
            tableau.AddCell(new Cell().Add(new Paragraph(montant_retenue.ToString("n2", CultureInfo.InvariantCulture).Replace(",", " "))).SetFontSize(10).SetWidth(80).SetTextAlignment(TextAlignment.RIGHT).SetBold());
            tableau.AddCell(new Cell().Add(new Paragraph("")).SetWidth(80));
            tableau.AddCell(new Cell().Add(new Paragraph("")).SetWidth(120));
            CreateExcelFile(filePath, tableau, codesite.ToString(), ife.ToString(), type);
            Console.WriteLine("Le fichier est créé : " + codesite.ToString());
            j++;
        }
        string[] fichiersDansRepertoire = ObtenirFichiersDuRepertoire(outputRoot);
        FusionnerFichiersPDF(fichiersDansRepertoire, subFolder + "\\" + "Fichier_Global.pdf");
        Console.WriteLine("Le fichier global a été bien généré sous le rep : " + subFolder + "\\" + "Fichier_Global.pdf");
        Console.ReadLine();

        // Créez un objet PdfWriter pour écrire dans le fichier PDF


    }

    static IEnumerable<DataRow> TrierDataRowParColonne(IEnumerable<DataRow> dataRows, string nomColonneMois)
    {
        DateTimeFormatInfo formatInfo = new CultureInfo("fr-FR").DateTimeFormat;

        // Trie les DataRow par la valeur de la colonne des mois
        var dataRowsTriés = dataRows.OrderBy(row => formatInfo.MonthNames.ToList().IndexOf(row.Field<string>(nomColonneMois)));

        return dataRowsTriés;
    }
    static string[] TrierMoisParPosition(string[] mois)
    {
        // Obtient les informations culturelles pour la culture française
        DateTimeFormatInfo formatInfo = new CultureInfo("fr-FR").DateTimeFormat;

        // Trie les mois par leur position dans l'année
        var moisTriés = mois.OrderBy(m => formatInfo.MonthNames.ToList().IndexOf(m)).ToArray();

        return moisTriés;
    }
    static DateTime[] TrierParMois(DateTime[] dates)
    {
        // Trie les dates par mois
        var datesTriees = dates.OrderBy(d => d.Month).ThenBy(d => d.Day).ToArray();

        return datesTriees;
    }
 
        public static void CreateExcelFile(string filePath, Table tableau, string benificiaire, string ife, string type = "PM")
    {
        if (type == "PM")
        {
            using (PdfWriter writer = new PdfWriter(filePath))
            {
                // Créez un objet PdfDocument associé au writer
                using (PdfDocument pdf = new PdfDocument(writer))
                {
                    // Créez un objet Document pour ajouter du contenu au PDF
                    iText.Layout.Document document = new iText.Layout.Document(pdf);

                    // Ajoutez du texte au document
                    Paragraph paragraphe = new Paragraph();
                    Paragraph paragraphe_aligner_adroite = new Paragraph();
                    Paragraph paragraphe_Gras_souligne = new Paragraph();
                    Paragraph paragraphe_Corps = new Paragraph();
                    Paragraph paragraphe_Italique = new Paragraph();
                    Paragraph paragraphe_Saut_ligne = new Paragraph();
                    Paragraph paragraphe_Footer = new Paragraph();
                    Paragraph paragraphe_Footer1 = new Paragraph();
                    Paragraph paragraphe_Footer2 = new Paragraph();

                    //Table tableau = new Table(8);
                    PdfFont font = PdfFontFactory.CreateFont(StandardFonts.TIMES_ROMAN);
                    CultureInfo cultureFr = new CultureInfo("fr-FR");
                    string dateToday = $"Casablanca, le {DateTime.Now.ToString("dd MMMM yyyy", cultureFr)}";
                    paragraphe.Add(new Text("\n"));
                    paragraphe_aligner_adroite.Add(new Text(dateToday)); //+DateTime.Today.ToString("d MMMM yyyy")
                    paragraphe_aligner_adroite.Add(new Text("\n"));
                    paragraphe_aligner_adroite.Add(new Text("\n"));
                    paragraphe_aligner_adroite.SetTextAlignment(TextAlignment.RIGHT);
                    paragraphe_aligner_adroite.SetFont(font).SetFontSize(12);
                    paragraphe_Gras_souligne.Add(new Text("ATTESTATION DE TVA RETENUE A LA SOURCE.").SetBold()
                        .SetUnderline());
                    paragraphe_Gras_souligne.Add(new Text("\n"));
                    //paragraphe_Gras_souligne.Add(new Text("\n"));
                    paragraphe_Gras_souligne.Add(new Text("\n"));
                    paragraphe_Gras_souligne.SetTextAlignment(TextAlignment.CENTER);
                    paragraphe_Gras_souligne.SetFont(font).SetFontSize(12);
                    //paragraphe_Corps.Add(new Text("Nous soussignés : "));
                    //paragraphe_Corps.Add(new Text("\n"));
                    //paragraphe_Corps.Add(new Text("\n"));
                    paragraphe_Corps.Add(new Text("Nous soussigné, SANLAM Maroc, Société anonyme d’assurances et de réassurance, sise à Casablanca au 216 Boulevard Zerktouni, identifiée fiscalement sous le N°1084025 et ICE N° 000230054000034, attestons avoir retenu à la source la TVA sur les opérations effectuées par notre partenaire "));
                    paragraphe_Corps.Add(new Text(benificiaire).SetBold());
                    paragraphe_Corps.Add(new Text(" identifié fiscalement sous le numéro : "));
                    paragraphe_Corps.Add(new Text(ife).SetBold());
                    paragraphe_Corps.Add(new Text("\n\nLe détail des prélevements de la RAS se présente comme suit : "));
                    paragraphe_Corps.SetFont(font).SetFontSize(12);
                    paragraphe_Corps.Add(new Text("\n"));
                    paragraphe_Corps.Add(new Text("\n"));

                    paragraphe_Italique.Add(new Text("\n"));
                    paragraphe_Italique.Add(new Text("Conformément aux dispositions des Articles 117 (IV et V) du Code Général des Impôts.").SetItalic());
                    paragraphe_Italique.SetFont(font).SetFontSize(10).SetTextAlignment(TextAlignment.LEFT);
                    //paragraphe_Saut_ligne.Add(new Text("\n"));
                    //paragraphe_Saut_ligne.Add(new Text("\n"));
                    paragraphe_Footer.Add(new Text("Fait pour servir et valoir ce que de droit"));
                    paragraphe_Footer1.Add(new Text("\n"));
                    paragraphe_Footer1.Add(new Text("\n"));
                    paragraphe_Footer2.Add(new Text("\n"));
                    paragraphe_Footer1.Add(new Text("Signature       "));
                    paragraphe_Footer.SetFont(font).SetFontSize(12).SetTextAlignment(TextAlignment.LEFT);
                    paragraphe_Footer1.SetFont(font).SetFontSize(12).SetTextAlignment(TextAlignment.LEFT);
                    document.Add(paragraphe_aligner_adroite);
                    document.Add(paragraphe_Gras_souligne);
                    document.Add(paragraphe_Corps);
                    document.Add(tableau);
                    document.Add(paragraphe_Italique);
                    document.Add(paragraphe_Saut_ligne);
                    document.Add(paragraphe_Footer);
                    document.Add(paragraphe_Footer1);
                    document.Flush();

                    // Récupérer la dernière page créée
                    PdfPage lastPage = pdf.GetLastPage();
                    Rectangle pageSize = lastPage.GetPageSize();

                    // Préparer le canvas pour dessiner sur la dernière page
                    PdfCanvas pdfCanvas = new PdfCanvas(lastPage.NewContentStreamAfter(), lastPage.GetResources(), pdf);
                    Canvas canvas = new Canvas(pdfCanvas, pageSize);
                    canvas.Close();
                }

            }
            
        }
        else
        {
            using (PdfWriter writer = new PdfWriter(filePath))
            {
                // Créez un objet PdfDocument associé au writer
                using (PdfDocument pdf = new PdfDocument(writer))
                {
                    // Créez un objet Document pour ajouter du contenu au PDF
                    iText.Layout.Document document = new iText.Layout.Document(pdf);

                    // Ajoutez du texte au document
                    Paragraph paragraphe = new Paragraph();
                    Paragraph paragraphe_aligner_adroite = new Paragraph();
                    Paragraph paragraphe_Gras_souligne = new Paragraph();
                    Paragraph paragraphe_Corps = new Paragraph();
                    Paragraph paragraphe_Italique = new Paragraph();
                    Paragraph paragraphe_Saut_ligne = new Paragraph();
                    Paragraph paragraphe_Footer = new Paragraph();
                    Paragraph paragraphe_Footer1 = new Paragraph();
                    Paragraph paragraphe_Footer2 = new Paragraph();

                    //Table tableau = new Table(8);
                    PdfFont font = PdfFontFactory.CreateFont(StandardFonts.TIMES_ROMAN);
                    CultureInfo cultureFr = new CultureInfo("fr-FR");
                    string dateToday = $"Casablanca, le {DateTime.Now.ToString("dd MMMM yyyy", cultureFr)}";
                    paragraphe.Add(new Text("\n"));
                    paragraphe_aligner_adroite.Add(new Text(dateToday)); //+DateTime.Today.ToString("d MMMM yyyy")
                    paragraphe_aligner_adroite.Add(new Text("\n"));
                    paragraphe_aligner_adroite.Add(new Text("\n"));
                    paragraphe_aligner_adroite.SetTextAlignment(TextAlignment.RIGHT);
                    paragraphe_aligner_adroite.SetFont(font).SetFontSize(12);
                    paragraphe_Gras_souligne.Add(new Text("ATTESTATION DE RETENUE A LA SOURCE SUR HONORAIRES, COMMISSIONS, COURTAGES ET AUTRES REMUNERATIONS SIMILAIRES.").SetBold()
                        .SetUnderline());
                    paragraphe_Gras_souligne.Add(new Text("\n"));
                    paragraphe_Gras_souligne.Add(new Text("\n"));
                    paragraphe_Gras_souligne.SetTextAlignment(TextAlignment.CENTER);
                    paragraphe_Gras_souligne.SetFont(font).SetFontSize(12);
                    paragraphe_Corps.Add(new Text("Nous soussigné, SANLAM Maroc, Société anonyme d’assurances et de réassurance, sise à Casablanca au 216 Boulevard Zerktouni, identifiée fiscalement sous le N°1084025 et ICE N° 000230054000034, attestons avoir retenu à la source la TVA sur les opérations effectuées par notre partenaire "));
                    paragraphe_Corps.Add(new Text(benificiaire).SetBold());
                    paragraphe_Corps.Add(new Text(" identifié fiscalement sous le numéro : "));
                    paragraphe_Corps.Add(new Text(ife).SetBold());
                    paragraphe_Corps.Add(new Text("\n\nLe détail des prélevements de la RAS se présente comme suit : "));
                    paragraphe_Corps.SetFont(font).SetFontSize(12);
                    paragraphe_Corps.Add(new Text("\n"));
                    paragraphe_Corps.Add(new Text("\n"));

                    paragraphe_Italique.Add(new Text("\n"));
                    paragraphe_Italique.Add(new Text("Conformément aux dispositions des Articles 4, 15 bis, 45 bis, 19, 151, 157, 171, 174 et 241 bis du Code Général des Impôts.").SetItalic());
                    paragraphe_Italique.SetFont(font).SetFontSize(10).SetTextAlignment(TextAlignment.LEFT);
                    paragraphe_Footer.Add(new Text("Fait pour servir et valoir ce que de droit"));
                    paragraphe_Footer1.Add(new Text("\n"));
                    paragraphe_Footer1.Add(new Text("\n"));
                    paragraphe_Footer2.Add(new Text("\n"));
                    paragraphe_Footer1.Add(new Text("Signature       "));
                    paragraphe_Footer.SetFont(font).SetFontSize(12).SetTextAlignment(TextAlignment.LEFT);
                    paragraphe_Footer1.SetFont(font).SetFontSize(12).SetTextAlignment(TextAlignment.LEFT);
                    document.Add(paragraphe_aligner_adroite);
                    document.Add(paragraphe_Gras_souligne);
                    document.Add(paragraphe_Corps);
                    document.Add(tableau);
                    document.Add(paragraphe_Italique);
                    document.Add(paragraphe_Saut_ligne);
                    document.Add(paragraphe_Footer);
                    document.Add(paragraphe_Footer1);
                    document.Flush();

                    // Récupérer la dernière page créée
                    PdfPage lastPage = pdf.GetLastPage();
                    Rectangle pageSize = lastPage.GetPageSize();

                    // Préparer le canvas pour dessiner sur la dernière page
                    PdfCanvas pdfCanvas = new PdfCanvas(lastPage.NewContentStreamAfter(), lastPage.GetResources(), pdf);
                    Canvas canvas = new Canvas(pdfCanvas, pageSize);
                    canvas.Close();
                }

            }
        }

    }
    static void FusionnerFichiersPDF(string[] cheminsDesPDF, string cheminFichierResultat)
    {
        using (FileStream fichierResultatStream = new FileStream(cheminFichierResultat, FileMode.Create))
        {
            using (PdfWriter writer = new PdfWriter(fichierResultatStream))
            {
                using (PdfDocument pdfResultat = new PdfDocument(writer))
                {
                    PdfMerger merger = new PdfMerger(pdfResultat);

                    foreach (string cheminPDF in cheminsDesPDF)
                    {
                        using (PdfDocument pdfSource = new PdfDocument(new PdfReader(cheminPDF)))
                        {
                            merger.Merge(pdfSource, 1, pdfSource.GetNumberOfPages());
                        }
                    }
                }
            }
        }
    }
    static string[] ObtenirFichiersDuRepertoire(string cheminRepertoire)
    {
        // Obtient tous les fichiers du répertoire spécifié
        return Directory.GetFiles(cheminRepertoire);
    }
    static DataTable GetValueInDT(string excelfile)
    {
        //string excelFilePath = "Chemin_Vers_Votre_Fichier_Excel.xlsx";
        DataTable dt = null;
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        // Charger le fichier Excel dans un package ExcelPackage
        using (var package = new ExcelPackage(new FileInfo(excelfile)))
        {
            // Sélectionner la première feuille de calcul du fichier Excel
            ExcelWorksheet worksheet = package.Workbook.Worksheets[0];

            // Créer une DataTable pour stocker les données
            DataTable dataTable = new DataTable(worksheet.Name);

            // Lire les données de chaque cellule du fichier Excel
            foreach (var firstRowCell in worksheet.Cells[1, 1, 1, worksheet.Dimension.End.Column])
            {
                dataTable.Columns.Add(firstRowCell.Text);
            }

            for (int rowNumber = 2; rowNumber <= worksheet.Dimension.End.Row; rowNumber++)
            {
                var row = worksheet.Cells[rowNumber, 1, rowNumber, worksheet.Dimension.End.Column];
                var newRow = dataTable.NewRow();

                foreach (var cell in row)
                {
                    newRow[cell.Start.Column - 1] = cell.Text;
                }

                dataTable.Rows.Add(newRow);
            }

            // Maintenant, 'dataTable' contient les données du fichier Excel
            // Vous pouvez utiliser 'dataTable' comme bon vous semble
            dt = dataTable;
        }
        
        return dt;
    }
}

class ExcelToDataTableConverter
{
    static ExcelToDataTableConverter()
    {
        // Définir la propriété LicenseContext avant d'utiliser EPPlus
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial; // Assurez-vous de définir la licence appropriée selon votre cas d'utilisation
    }
    public void ConvertExcelToDataTable(string excelFilePath)
    {
        // Charger le fichier Excel dans un package ExcelPackage
        using (var package = new ExcelPackage(new FileInfo(excelFilePath)))
        {
            //Console.WriteLine($"Nombre de feuilles de calcul dans le classeur : {package.Workbook.Worksheets.Count}");
            //foreach (var worksheet1 in package.Workbook.Worksheets)
            //{
            //    Console.WriteLine($"Nom de la feuille de calcul : {worksheet1.Name}");
            //}
            // Sélectionner la première feuille de calcul du fichier Excel
            ExcelWorksheet worksheet = package.Workbook.Worksheets[0];
            //ExcelWorksheet worksheet = package.Workbook.Worksheets["Feuil1"];

            // Créer une DataTable pour stocker les données
            DataTable dataTable = new DataTable(worksheet.Name);

            // Lire les données de chaque cellule du fichier Excel
            foreach (var firstRowCell in worksheet.Cells[1, 1, 1, worksheet.Dimension.End.Column])
            {
                dataTable.Columns.Add(firstRowCell.Text);
            }

            for (int rowNumber = 2; rowNumber <= worksheet.Dimension.End.Row; rowNumber++)
            {
                var row = worksheet.Cells[rowNumber, 1, rowNumber, worksheet.Dimension.End.Column];
                var newRow = dataTable.NewRow();

                foreach (var cell in row)
                {
                    newRow[cell.Start.Column - 1] = cell.Text;
                }

                dataTable.Rows.Add(newRow);
            }

            // Maintenant, 'dataTable' contient les données du fichier Excel
            // Vous pouvez utiliser 'dataTable' comme bon vous semble
        }
    }

}
