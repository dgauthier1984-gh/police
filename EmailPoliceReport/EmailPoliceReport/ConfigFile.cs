using System;
using System.IO;
using System.Linq;
using System.Text;

namespace EmailPoliceReport
{
    public class ConfigFile
    {
        private const string CONFIG_FILE_NAME = "config.txt";
        private const string DATE_FORMAT = "yyyy-MM-dd";
        public DateTime LastSentEmail { get; set; }
        public int BundleNumber { get; set; }
        public string Path { get; set; }

        /// <summary>
        ///     Permet de lire la config a partir du fichier.
        /// </summary>
        public void Read()
        {
            if (Path != null)
            {
                var filePath = Path + CONFIG_FILE_NAME;
                var lines = File.ReadAllLines(filePath);
                if (lines.Any())
                {
                    LastSentEmail = Convert.ToDateTime(lines[0]);
                    BundleNumber = Convert.ToInt32(lines[1]);
                }
            }
        }

        /// <summary>
        /// Permet de sauvegarder les configurations dans un fichier.
        /// </summary>
        public void Save()
        {
            var filePath = Path + CONFIG_FILE_NAME;
            var fileContent = new StringBuilder();
            if (LastSentEmail != null)
            {
                fileContent.Append(LastSentEmail.ToString(DATE_FORMAT));
                fileContent.Append("\r\n");
                fileContent.Append(BundleNumber);
            }

            File.WriteAllBytes(filePath, new UTF8Encoding().GetBytes(fileContent.ToString()));
        }
    }
}