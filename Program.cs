using System;
using System.Collections.Generic;
using MailKit;
using MailKit.Net.Imap;
using System.Linq;
using System.Data;
using MimeKit;
using AmezonWebService.AmeZonWebServiceModel;
using System.Net.Http;
using Newtonsoft.Json;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;
using System.IO;
using MailKit.Search;

class Program
{

    //--------------------- web service url ---------------------------//
    static string apiUrl = "https://skuvelocity.com/api/CommonManagerData/";



    //------------------ create main function when create a new directory----------//
    static void Main(string[] args)
    {
        string currentDirectory = Directory.GetCurrentDirectory();

        string directoryPath = currentDirectory + "/" + "log";
        //------------------- when dirctory not exists then create a new directory ------------------//    
        if (!Directory.Exists(directoryPath))
        {
            Directory.CreateDirectory(directoryPath);
        }
        DateTime now = DateTime.Now;

        string dateFormatted = now.ToString("dd_MM_yyyy");


        string filePath = directoryPath + "/" + dateFormatted + ".txt";

        //------------------- when file not exists then create a new file ------------------//  

        if (!File.Exists(filePath))
        {
            File.Create(filePath);
        }
        string message = "Amazone service start time : " + now.ToString();
        Console.WriteLine("Amazone service start");
        WriteTextToFile(filePath, message);

        GetOutlookMessagesAsync(filePath);
    }

    //------------------ convert datetime specfic formet -------------------
    static string ConvertToString(DateTimeOffset dateTimeOffset)
    {
        return dateTimeOffset.ToString("yyyy-MM-dd HH:mm:ss");
    }
    //------------------ write log text file -------------------
    static void WriteTextToFile(string filePath, string message)

    {
        try
        {
            using (StreamWriter writer = new StreamWriter(filePath))
            {
                writer.WriteLine(message);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("error in write file : ", ex.Message.ToString());
        }
    }
    //------------------ insert email and password & server details ------------------- 
    static void GetOutlookMessagesAsync(string filePath)
    {
        List<OrdersInEmail> BodyFilterListM = new List<OrdersInEmail>();
        string email = "tagsweekly@outlook.com";
        string password = "Apple12##";
        string imapServer = "outlook.office365.com";
        int port = 993;
        Response<DateTime> response = GetMaxDates().Result;
        if (response.Status == 1)
        {
            using (var client = new ImapClient())
            {
                try
                {
                    client.ServerCertificateValidationCallback = (s, c, h, e) => true;

                    client.Connect(imapServer, port, true);
                    client.Authenticate(email, password);

                    var inbox = client.Inbox;
                    client.Inbox.Open(FolderAccess.ReadWrite);

                    var query = SearchQuery.And(
                    SearchQuery.SentSince(response.Data),
                    SearchQuery.NotSeen
                );

                    var uids = inbox.Search(query);
                    //----------------------------------loop for get all unseen email -------------------//
                    foreach (var notseen in uids)
                    //foreach (var message in inbox)
                    {
                        var message = inbox.GetMessage(notseen);
                        try
                        {
                            if (message.Body != null)
                            {
                                var orderInEmail = new OrdersInEmail();
                                if (message.HtmlBody != null)
                                {
                                    if (message.HtmlBody.Contains("Order ID: #"))
                                    {
                                        orderInEmail.OrderID = message.HtmlBody.Split("Order ID: #")[1].Split("<br>")[0];

                                        if (message.HtmlBody.Contains("Item:"))
                                            orderInEmail.Item = message.HtmlBody.Split("Item:")[1].Split("<br>")[0];
                                        if (message.HtmlBody.Contains("Quantity:"))
                                            orderInEmail.Quantity = message.HtmlBody.Split("Quantity:")[1].Split("<br>")[0];
                                        if (message.HtmlBody.Contains("Return reason:"))
                                            orderInEmail.Returnreason = message.HtmlBody.Split("Return reason:")[1].Split("<br>")[0];
                                        if (message.HtmlBody.Contains("Return Shipping Carrier:"))
                                            orderInEmail.ReturnShippingCarrier = message.HtmlBody.Split("Return Shipping Carrier:")[1].Split("<br>")[0];
                                        if (message.HtmlBody.Contains("Tracking ID:"))
                                            orderInEmail.TrackingID = message.HtmlBody.Split("Tracking ID:")[1].Split("<br>")[0];
                                        if (message.HtmlBody.Contains("Request received:"))
                                            orderInEmail.Requestreceived = message.HtmlBody.Split("Request received:")[1].Split("<br>")[0];

                                        if (message.HtmlBody.Contains("Contact the customer about the return request:"))
                                        {
                                            orderInEmail.Customercomments = message.HtmlBody.Split("Contact the customer about the return request:")[1];

                                            orderInEmail.Customercomments = orderInEmail.Customercomments.Split("<br>")[1];
                                            orderInEmail.Customercomments = orderInEmail.Customercomments.Split("href=")[1];
                                            var link = orderInEmail.Customercomments.Split(">");
                                            link[1] = link[1].Split("<")[0];
                                            orderInEmail.Customercomments = link[0];
                                        }
                                        else
                                        {
                                            orderInEmail.Customercomments = "";
                                        }
                                        string orderId = orderInEmail.OrderID.ToString();
                                        Console.WriteLine("OrderId :" + orderId);

                                        orderInEmail.MailReceivedDate = ConvertToString(message.Date);
                                    }
                                    else
                                    {
                                        if (message.HtmlBody.Contains("Order ID:"))
                                        {
                                            orderInEmail.OrderID = message.HtmlBody.Split("Order ID:")[1].Split("</b>")[1].Split("</li>")[0].Trim();

                                        }
                                        if (message.HtmlBody.Contains("Return Request Date:"))
                                        {
                                            orderInEmail.Requestreceived = message.HtmlBody.Split("Return Request Date:")[1].Split("</b>")[1].Split("</li>")[0].Trim();
                                        }
                                        if (message.HtmlBody.Contains("Return Policy Check:"))
                                        {
                                            orderInEmail.ReturnPolicyCheck = message.HtmlBody.Split("Return Policy Check:")[1].Split("</b>")[1].Split("</li>")[0].Trim();

                                        }

                                        if (message.HtmlBody.Contains("Authorization:"))
                                        {
                                            orderInEmail.Authorization = message.HtmlBody.Split("Authorization:")[1].Split("</b>")[1].Split("</li>")[0].Trim();

                                        }

                                        if (message.HtmlBody.Contains("Return Shipping Carrier:"))
                                        {
                                            orderInEmail.ReturnShippingCarrier = message.HtmlBody.Split("Return Shipping Carrier:")[1].Split("</li>")[0].Trim();

                                        }
                                        if (message.HtmlBody.Contains("Tracking ID:"))
                                        {
                                            orderInEmail.TrackingID = message.HtmlBody.Split("Tracking ID:")[1].Split("</li>")[0].Trim();

                                        }
                                        string orderId = orderInEmail.OrderID.ToString();
                                        Console.WriteLine("OrderId :" + orderId);

                                        orderInEmail.MailReceivedDate = ConvertToString(message.Date);

                                        var result = message.HtmlBody.Split("<table cellspacing").Last().Split("<td>").Skip(1).Take(10)
                                           .Where(x => x.Contains("<p"))
                                           .Select(x => x.ToString().Split("</p>")[0].Split(">")[1].Trim())
                                           .Where(x => !x.Contains("<")).ToList();
                                        orderInEmail.Item = result[0];
                                        orderInEmail.ASIN = result[1];
                                        orderInEmail.SKU = result[2];
                                        orderInEmail.Quantity = result[3];
                                        orderInEmail.Returnreason = result[4];
                                        orderInEmail.Customercomments = result[5];

                                        if (string.IsNullOrEmpty(orderInEmail.Quantity) || string.IsNullOrWhiteSpace(orderInEmail.Quantity))
                                        {
                                            orderInEmail.Quantity = "0";
                                        }
                                    }
                                }

                                BodyFilterListM = new List<OrdersInEmail>();
                                BodyFilterListM.Add(orderInEmail);
                                HitApi(BodyFilterListM, filePath);
                                client.Inbox.AddFlags(notseen, MessageFlags.Seen, true);
                                client.Inbox.SetFlagsAsync(notseen, MessageFlags.Seen, true).Wait();
                            }

                        }
                        catch (Exception ex)
                        {
                            var logErrorMessage = "Error in GetOutlookMessagesAsync : " + ex.Message.ToString();
                            WriteTextToFile(filePath, logErrorMessage);
                        }
                    }
                    string logMessage = "Amazone service end time : " + DateTime.Now.ToString();
                    Console.WriteLine("Amazone service end");
                    WriteTextToFile(filePath, logMessage);
                }
                catch (Exception exc)
                {
                    string logMessage = "Error in GetOutlookMessagesAsync2 : " + exc.Message.ToString();
                    WriteTextToFile(filePath, logMessage);
                }
                client.Disconnect(true);
            }
        }
    }


    private static bool HitApi(List<OrdersInEmail> ordersInEmails, string filePath)
    //private static void HitApi(List<OrdersInEmail> ordersInEmails)
    {
        try
        {
            using (var httpClient = new HttpClient())
            {
                OrderInEmailView orderInEmailView = new OrderInEmailView();
                orderInEmailView.OrdersInEmails = ordersInEmails;

                string jsonPayload = JsonConvert.SerializeObject(orderInEmailView);

                httpClient.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

                HttpContent content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");
                HttpResponseMessage response = httpClient.PostAsync(apiUrl + "SaveEmail", content).Result;
                if (response.IsSuccessStatusCode)
                {
                    string responseData = response.Content.ReadAsStringAsync().Result;
                    var responseVM = JsonConvert.DeserializeObject<Response<dynamic>>(responseData);
                    if (responseVM.Status != 200)
                    {
                        string logMessage = "Error in Api : " + responseVM.Message;
                        WriteTextToFile(filePath, logMessage);
                    }
                    else
                    {
                        string logMessage = "Data saved succesfully" + responseVM.Message;
                        WriteTextToFile(filePath, logMessage);
                        return true;
                    }
                }
                else
                {
                    string logMessage = "Error in hiting Api : " + response.RequestMessage.ToString();
                    WriteTextToFile(filePath, logMessage);
                    return false;
                }
            }
        }
        catch (Exception ex)
        {

            string logMessage = "Error in http client  : " + ex.Message.ToString();
            WriteTextToFile(filePath, logMessage);
            return false;
        }
        return false;
    }

    private static async Task<Response<DateTime>> GetMaxDates()
    {
        try
        {
            using (var httpClient = new HttpClient())
            {
                HttpResponseMessage response = httpClient.GetAsync(apiUrl + "GetDateForAmazon").Result;
                if (response.IsSuccessStatusCode)
                {
                    string responseData = response.Content.ReadAsStringAsync().Result;
                    Response<DateTime> result = JsonConvert.DeserializeObject<Response<DateTime>>(responseData);
                    return result;
                }
                else
                {
                    Console.WriteLine("API call failed with status code: " + response.StatusCode);
                    return new Response<DateTime>() { Status = (int)response.StatusCode };
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error occurred while making HTTP request: " + ex.Message);
            return new Response<DateTime>() { Status = 500, Message = ex.Message };
        }
    }
}





public class Response<T>
{
    public T Data { get; set; }
    public int Status { get; set; }
    public string Message { get; set; }

}







