using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Text;
using System.Threading;
using System.Windows.Forms;

//using System = Microsoft.Office.Interop.Word.System;

namespace EmailPoliceReport
{
    internal class Program
    {
        private const String PATH = "\\\\dellserver2012\\PriceList\\Police\\";
        //private const string PATH = "C:\\Temp\\";

        public static void Main(string[] args)
        {
            Thread.CurrentThread.CurrentCulture = new CultureInfo("en-US");
            UseItemExporter.Path = PATH;
            var modeEdition = false;
            var modeDebug = false;
            if (args.Length > 0)
            {
                foreach (var arg in args)
                {
                    if (arg.Equals("-E"))
                    {
                        modeEdition = true;
                    }
                    else if (arg.Equals("-D"))
                    {
                        modeDebug = true;
                    }
                }
            }


            if (modeEdition)
            {
                var form = new FormSendEmailPolice();
                form.Path = PATH;
                Application.Run(form);
            }
            else
            {
                try
                {
                    var dateNow = DateTime.Now;
                    var currentFileDate = dateNow.ToString("yyyy-MM-dd");
                    var lConfigFile = PATH + "config.txt";
                    var lLines = File.ReadAllLines(lConfigFile);

                    if ((CanSendEmail(dateNow) &&
                         (lLines.Length == 0 || !lLines[0].Equals(dateNow.ToString("yyyy-MM-dd")))) || modeDebug)
                    {
                        var config = new ConfigFile();
                        config.Path = PATH;
                        config.Read();


                        // Prépare le fichier pour qu'il soit pret à envoyer
                        UseItemExporter.SetFileDate(dateNow);
                        if (UseItemExporter.IsEmpty(dateNow))
                        {
                            UseItemExporter.SetBlankDescription(dateNow);
                            UseItemExporter.ClearUnfilled(dateNow);
                        }
                        else
                        {
                            var nbItem = UseItemExporter.CountItem(dateNow);
                            config.BundleNumber += nbItem;
                            UseItemExporter.ClearUnfilled(dateNow);
                        }


                        var toEmail = "brocanteur_nord@spvm.qc.ca";
                        if (modeDebug)
                            toEmail = "striker3131@hotmail.com";

                        // Ici on attend deux secondes pour laisser le temps a Word de fermer... sinon des fois ca faisait des bugs d'accès au fichier.
                        // TODO on aurait pu faire une boucle qui check a toutes les 100 ms pendant 20 fois...
                        Thread.Sleep(2000);
                        List<String> ccis = new List<string>();
                        ccis.Add("location@mediamusique.com"); 
                        ccis.Add("mario@mediamusique.com"); 
                            
                        SendEmail(toEmail, ccis, "info@mediamusique.com",
                            "Rapport Média Musique " + currentFileDate,
                            "Bonjour,<br><br>Voici le rapport pour la journée du " + currentFileDate +
                            "<br><br> Merci!<br><br>David Gauthier", UseItemExporter.GetCurrentFileName(dateNow));

                        config.Save();
                        Console.Write("Job Ended perfectly and Email Sent.");
                    }
                    else
                    {
                        if (!File.Exists(lConfigFile))
                        {
                            Console.Write(lConfigFile + " not exist \n");
                        }
                        if (lLines.Length == 0)
                        {
                            Console.Write("No lines found");
                        }
                        if (dateNow.ToString("ddd").Equals("Sun") || dateNow.ToString("ddd").Equals("Sat"))
                        {
                            Console.Write("Not a good day to send an email");
                        }

                        Console.Write("Job Ended perfectly and no Email Sent.");
                    }
                }
                catch (Exception ex)
                {
                    SendEmail("mobile.david@me.com", "support@mediamusique.com", "Probleme envoie rapport",
                        ex.Message + "<br><br>" + ex.StackTrace);
                    Console.Write("Error while running the job " + ex.StackTrace);
                }
            }
        }

        private static bool CanSendEmail(DateTime currentDate)
        {
            return !currentDate.ToString("ddd").Equals("Sat") &&
                   !currentDate.ToString("ddd").Equals("Sun");
        }

        private static void SendEmail(string to, string from, string subject, string body)
        {
            SendEmail(to, null, from, subject, body, null);
        }

        private static void SendEmail(string to, List<String> cci, string from, string subject, string body, string fileAtt)
        {
            var lMail = new MailMessage();
            lMail.To.Add(to);
            if (cci != null)
            {
                foreach (var emailCCi in cci)
                {
                    lMail.CC.Add(emailCCi);
                }   
            }
            lMail.From = new MailAddress(from);
            lMail.Subject = subject;
            lMail.Body = body;
            lMail.IsBodyHtml = true;
            if (fileAtt != null)
                lMail.Attachments.Add(new Attachment(fileAtt));
            var lSmtp = new SmtpClient("relais.videotron.ca");
            lSmtp.Port = 25;
            lSmtp.Send(lMail);
        }
    }
}