using System;
using System.IO;
using Microsoft.Office.Interop.Word;

namespace EmailPoliceReport
{
    public class UseItemExporter
    {
        private const string FILE_NAME = "830-621_[DATE] _MEDIA MUSIQUE_controle.doc";
        private const string DATE_FORMAT = "yyyy-MM-dd";
        public static string Path { get; set; }

        /// <summary>
        ///     Permet d'ajouter un item dans le document word.
        /// </summary>
        /// <param name="useItem">L'item usagé qui a été saisie dans le formulaire</param>
        /// <param name="currentDate">la date courante.</param>
        public static void Add(UseItemDeclaration useItem, DateTime currentDate)
        {
            var currentFile = GetCurrentFileName(currentDate);
            var application = OpenApplication(currentFile);

            var document = application.Documents.Open(currentFile, Type.Missing, false, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            document.Activate();

            try
            {
                var found = false;
                for (var i = 0; i < 4 && !found; i++)
                {
                    var lineNumber = i + 1;
                    found = Find(application, "[NO_LOT_" + lineNumber + "]");
                    // On valide qu'il reste un espace pour écrire dans le fichier de déclaration.
                    if (found)
                    {
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.NO_LOT) + "_" +
                            lineNumber + "]", useItem.BundleNumber + lineNumber);
                        var time = useItem.Date.Hour + ":" + useItem.Date.Minute;
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.TIME) + "_" +
                            lineNumber + "]", time);

                        var date = useItem.Date.Year.ToString().Substring(2) + "-" + useItem.Date.Month + "-" +
                                   useItem.Date.Day;
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.DATE) + "_" +
                            lineNumber + "]", date);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.NAME) + "_" +
                            lineNumber + "]", useItem.LastName + " / " + useItem.FirstName);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.ADDRESS) + "_" +
                            lineNumber + "]", useItem.Address);

                        var birthDay = useItem.BirthDate.Year + "-" + useItem.BirthDate.Month + "-" +
                                       useItem.BirthDate.Day;
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.BIRTHDAY) + "_" +
                            lineNumber + "]", birthDay);
                        var gender = "F";
                        if ("Male".Equals(useItem.Gender))
                            gender = "M";
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.S) + "_" +
                            lineNumber + "]", gender);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.WEIGHT) + "_" +
                            lineNumber + "]", useItem.Weigth);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.HEIGHT) + "_" +
                            lineNumber + "]", useItem.Height);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.IDENTITY) + "_" +
                            lineNumber + "]", useItem.IdentityNumber);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.CODE) + "_" +
                            lineNumber + "]", useItem.ItemCode);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.ITEM) + "_" +
                            lineNumber + "]", useItem.ItemName);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.BRAND) + "_" +
                            lineNumber + "]", useItem.Brand);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.MODEL) + "_" +
                            lineNumber + "]", useItem.Model);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.SERIAL_NUMBER) +
                            "_" + lineNumber + "]", useItem.SerialNumber);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.COLOR) + "_" +
                            lineNumber + "]", useItem.Color);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.AMOUNT) + "_" +
                            lineNumber + "]", useItem.AmountPaid);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.COMMIS_NAME) +
                            "_" + lineNumber + "]", useItem.CommisName);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.DESCRIPTION) +
                            "_" + lineNumber + "]", useItem.Description);
                        FindAndReplace(application,
                            "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.NAME) +
                            "_" + lineNumber + "]", useItem.LastName + "/" + useItem.FirstName);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Write(ex.StackTrace);
            }
            finally
            {
                document.Save();
                application.Quit();
                application = null;
                GC.Collect();
            }
        }

        /// <summary>
        ///     Permet de mettre a jour dans le fichier la date du fichier
        /// </summary>
        /// <param name="currentDate">La date courante</param>
        public static void SetFileDate(DateTime currentDate)
        {
            var currentFile = GetCurrentFileName(currentDate);
            var application = OpenApplication(currentFile);
            var document = application.Documents.Open(currentFile, Type.Missing, false, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            document.Activate();

            try
            {
                FindAndReplace(application, "[date]", currentDate);
            }
            catch (Exception ex)
            {
                Console.Write(ex.StackTrace);
            }
            finally
            {
                document.Save();
                application.Quit();
                application = null;
                GC.Collect();
            }
        }

        /// <summary>
        ///     Permet de nettoyer le fichier de tous les Tag placé dedans
        /// </summary>
        /// <param name="currentDate">La date courante</param>
        public static void ClearUnfilled(DateTime currentDate)
        {
            var currentFile = GetCurrentFileName(currentDate);
            var application = OpenApplication(currentFile);

            var document = application.Documents.Open(currentFile, Type.Missing, false, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            document.Activate();
            try
            {
                var found = false;
                for (var i = 0; i < 4 && !found; i++)
                {
                    var lineNumber = i + 1;
                    if (Find(application, "[NO_LOT_" + lineNumber + "]"))
                    {
                        foreach (var name in Enum.GetNames(typeof (UseItemDeclarationField)))
                            FindAndReplace(application, "[" + name + "_" + lineNumber + "]", "");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Write(ex.StackTrace);
            }
            finally
            {
                document.Save();
                application.Quit();
                application = null;
                GC.Collect();
            }
        }

        public static int CountItem(DateTime currentDate)
        {
            int count = 4;
            var currentFile = GetCurrentFileName(currentDate);
            var application = OpenApplication(currentFile);

            var document = application.Documents.Open(currentFile, Type.Missing, false, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            document.Activate();
            try
            {
                for (var i = 0; i < 4 && count == 4; i++)
                {
                    var lineNumber = i + 1;
                    if (Find(application, "[NO_LOT_" + lineNumber + "]"))
                        count = lineNumber-1;
                }
            }
            catch (Exception ex)
            {
                Console.Write(ex.StackTrace);
            }
            finally
            {
                document.Save();
                application.Quit();
                application = null;
                GC.Collect();
            }

            return count;
        }

        /// <summary>
        ///     Valide si le document possède encore le premier tag
        /// </summary>
        /// <param name="currentDate">La date courante</param>
        /// <returns>Si oui ou non il possède le premier tag vide</returns>
        public static bool IsEmpty(DateTime currentDate)
        {
            var empty = true;
            var currentFile = GetCurrentFileName(currentDate);
            var application = OpenApplication(currentFile);

            var document = application.Documents.Open(currentFile, Type.Missing, false, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            document.Activate();

            try
            {
                empty = Find(application, "[NO_LOT_1]");
            }
            catch (Exception ex)
            {
                Console.Write(ex.StackTrace);
            }
            finally
            {
                document.Save();
                application.Quit();
                application = null;
                GC.Collect();
            }

            return empty;
        }

        /// <summary>
        ///     Permet d'initialiser l'application Excel
        /// </summary>
        /// <param name="currentFile">Le fichier à ouvrir</param>
        /// <returns>L'aplication excel qui permet d'utiliser le fichier Excel</returns>
        private static Application OpenApplication(string currentFile)
        {
            if (!File.Exists(currentFile))
            {
                // if the file don't exist, we take the template file
                File.Copy(Path + FILE_NAME, currentFile, true);
            }
            var attributes = File.GetAttributes(currentFile);
            File.SetAttributes(currentFile, attributes & ~FileAttributes.ReadOnly);

            var application = new Application();

            return application;
        }

        /// <summary>
        ///     Permet de setter la description vide
        /// </summary>
        /// <param name="currentDate">La date courante</param>
        public static void SetBlankDescription(DateTime currentDate)
        {
            var currentFile = GetCurrentFileName(currentDate);
            var application = OpenApplication(currentFile);
            var document = application.Documents.Open(currentFile, Type.Missing, false, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            document.Activate();

            try
            {
                FindAndReplace(application,
                    "[" + Enum.GetName(typeof (UseItemDeclarationField), UseItemDeclarationField.DESCRIPTION) +
                    "_1]", "Aucun échange");
            }
            catch (Exception ex)
            {
                Console.Write(ex.StackTrace);
            }
            finally
            {
                document.Save();
                application.Quit();
                application = null;
                GC.Collect();
            }
        }

        /// <summary>
        ///     Retourne le nom du fichier courant.
        /// </summary>
        /// <param name="currentDate">La date courante</param>
        /// <returns></returns>
        public static string GetCurrentFileName(DateTime currentDate)
        {
            return Path + FILE_NAME.Replace("[DATE]", currentDate.ToString(DATE_FORMAT));
        }

        private static void FindAndReplace(Application wordApp,
            object findText, object replaceText)
        {
            object matchCase = true;
            object matchWholeWord = true;
            object matchWildCards = false;
            object matchSoundsLike = false;
            object matchAllWordForms = false;
            object forward = true;
            object format = false;
            object matchKashida = false;
            object matchDiacritics = false;
            object matchAlefHamza = false;
            object matchControl = false;
            object read_only = false;
            object visible = true;
            object replace = WdReplace.wdReplaceAll;
            object wrap = 1;
            wordApp.Selection.Find.Execute(ref findText, ref matchCase,
                ref matchWholeWord, ref matchWildCards, ref matchSoundsLike,
                ref matchAllWordForms, ref forward, ref wrap, ref format,
                ref replaceText, ref replace, ref matchKashida,
                ref matchDiacritics,
                ref matchAlefHamza, ref matchControl);
        }

        private static bool Find(Application wordApp,
            object findText)
        {
            object matchCase = true;
            object matchWholeWord = true;
            object matchWildCards = false;
            object matchSoundsLike = false;
            object matchAllWordForms = false;
            object forward = true;
            object format = false;
            object matchKashida = false;
            object matchDiacritics = false;
            object matchAlefHamza = false;
            object replaceText = "";
            object matchControl = false;
            object read_only = false;
            object visible = true;
            object replace = WdReplace.wdReplaceNone;
            object wrap = 1;
            return wordApp.Selection.Find.Execute(ref findText, ref matchCase,
                ref matchWholeWord, ref matchWildCards, ref matchSoundsLike,
                ref matchAllWordForms, ref forward, ref wrap, ref format,
                ref replaceText, ref replace, ref matchKashida,
                ref matchDiacritics,
                ref matchAlefHamza, ref matchControl);
        }
    }
}