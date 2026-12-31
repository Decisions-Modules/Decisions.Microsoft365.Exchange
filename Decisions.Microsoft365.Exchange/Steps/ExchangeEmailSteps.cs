using System.Net.Http.Json;
using Decisions.Microsoft365.Common;
using Decisions.Microsoft365.Common.API.Email;
using DecisionsFramework;
using DecisionsFramework.Data.DataTypes;
using DecisionsFramework.Design.Flow;
using DecisionsFramework.Design.Properties;


namespace Decisions.Microsoft365.Exchange.Steps;

[AutoRegisterMethodsOnClass(true, "Integration/Microsoft365/Exchange/Email")]
public class ExchangeEmailSteps
{
    public Microsoft365Message? GetEmail(string userIdentifier, string messageId,
            [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/messages/{messageId}";
        string result = GraphRest.Get(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension);
        
        return JsonHelper<Microsoft365Message?>.JsonDeserialize(result);
    }
    
    public Microsoft365Message?[] SearchEmails(string userIdentifier, string searchQuery, int? maxPageCount,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        if (string.IsNullOrEmpty(searchQuery))
        {
            throw new BusinessRuleException("searchQuery cannot be empty.");
        }
        
        int pageCount = (int)((maxPageCount > 0) ? maxPageCount : 1);
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/messages?$search={searchQuery}";
        string result = GraphRest.Get(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension);

        List<Microsoft365EmailList?> emailLists = new List<Microsoft365EmailList?>();
        emailLists?.Add(JsonHelper<Microsoft365EmailList?>.JsonDeserialize(result));
        
        Microsoft365EmailList? tempEmailList = emailLists.First();
        for (int i = 0; i <= pageCount - 1 && !string.IsNullOrEmpty(tempEmailList.OdataNextLink); i++)
        {
            tempEmailList = ODataHelper<Microsoft365EmailList?>.GetNextPage(Microsoft365Utility.GetExchangeSettings(settingsOverride), tempEmailList.OdataNextLink);
            emailLists.Add(tempEmailList);
        }

        List<Microsoft365Message>? messages = new List<Microsoft365Message>();
        foreach (Microsoft365EmailList? emailList in emailLists)
        {
            foreach (Microsoft365Message email in emailList?.Value!)
            {
                messages.Add(email);
            }
        }

        return messages.ToArray();
    }
    
    public Microsoft365Message?[] ListEmails(string userIdentifier, int? maxPageCount,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        int pageCount = (int)((maxPageCount > 0) ? maxPageCount : 1);
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/messages";
        string result = GraphRest.Get(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension);

        List<Microsoft365EmailList?> emailLists = new List<Microsoft365EmailList?>();
        emailLists?.Add(JsonHelper<Microsoft365EmailList?>.JsonDeserialize(result));
        
        Microsoft365EmailList? tempEmailList = emailLists.First();
        for (int i = 0; i <= pageCount - 1 && !string.IsNullOrEmpty(tempEmailList.OdataNextLink); i++)
        {
            tempEmailList = ODataHelper<Microsoft365EmailList?>.GetNextPage(Microsoft365Utility.GetExchangeSettings(settingsOverride), tempEmailList.OdataNextLink);
            emailLists.Add(tempEmailList);
        }
        
        List<Microsoft365Message>? messages = new List<Microsoft365Message>();
        foreach (Microsoft365EmailList? emailList in emailLists)
        {
            foreach (Microsoft365Message email in emailList?.Value!)
            {
                messages.Add(email);
            }
        }

        return messages.ToArray();
    }
    
    public Microsoft365Message?[] ListUnreadEmails(string userIdentifier, int? maxPageCount,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        int pageCount = (int)((maxPageCount > 0) ? maxPageCount : 1);
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/messages";
        string result = GraphRest.Get(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension);
        
        List<Microsoft365EmailList?> emailLists = new List<Microsoft365EmailList?>();
        emailLists?.Add(JsonHelper<Microsoft365EmailList?>.JsonDeserialize(result));
        
        Microsoft365EmailList? tempEmailList = emailLists.First();
        for (int i = 0; i <= pageCount - 1 && !string.IsNullOrEmpty(tempEmailList.OdataNextLink); i++)
        {
            tempEmailList = ODataHelper<Microsoft365EmailList?>.GetNextPage(Microsoft365Utility.GetExchangeSettings(settingsOverride), tempEmailList.OdataNextLink);
            emailLists.Add(tempEmailList);
        }

        List<Microsoft365Message>? messages = new List<Microsoft365Message>();
        foreach (Microsoft365EmailList? emailList in emailLists)
        {
            foreach (Microsoft365Message email in emailList?.Value!)
            {
                if (email.IsRead is false or null)
                {
                    messages.Add(email);
                }
            }
        }
        
        return messages.ToArray();
    }
    
    // mailFolderId accepts either a folder Id or a well-known folder name (e.g. "inbox").
    public Microsoft365Message[] ListEmailsInFolder(string userIdentifier, string mailFolderId, bool? unreadOnly, int? maxPageCount,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        if (string.IsNullOrEmpty(mailFolderId))
        {
            throw new BusinessRuleException("mailFolderId cannot be empty.");
        }
        
        ExchangeSettings? settings = Microsoft365Utility.GetExchangeSettings(settingsOverride);
        int pageCount = (maxPageCount > 0) ? maxPageCount.Value : 1;
        
        // Filtering in the request, rather than on the results, keeps read emails from using up the page limit.
        string filter = (unreadOnly == true) ? "?$filter=isRead%20eq%20false" : string.Empty;
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/mailFolders/{mailFolderId}/messages{filter}";
        string result = GraphRest.Get(settings, urlExtension);
        Microsoft365EmailList? emailList = JsonHelper<Microsoft365EmailList?>.JsonDeserialize(result);
        
        List<Microsoft365Message> messages = new List<Microsoft365Message>(emailList?.Value ?? Array.Empty<Microsoft365Message>());
        for (int page = 1; page < pageCount && !string.IsNullOrEmpty(emailList?.OdataNextLink); page++)
        {
            emailList = ODataHelper<Microsoft365EmailList?>.GetNextPage(settings, emailList.OdataNextLink);
            messages.AddRange(emailList?.Value ?? Array.Empty<Microsoft365Message>());
        }
        
        return messages.ToArray();
    }
    
    public string MarkEmailAsRead(string userIdentifier, string messageId,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/messages/{messageId}";
        
        JsonContent content = JsonContent.Create(new Microsoft365EmailIsReadRequest{IsRead = true});
        HttpResponseMessage response = GraphRest.HttpResponsePatch(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);

        return response.StatusCode.ToString();
    }
    
    [ExcludeMethodOnAutoRegister]
    public string SendEmail(string userIdentifier, string[] to, string[]? cc, string subject, string? body,
        Microsoft365BodyType? contentType, bool saveToSentItems,
        [PropertyClassification(0, "Settings Override", "Settings")]
        InputExchangeSettings? settingsOverride)
    {
        return SendEmailWithAttachments(userIdentifier, to, cc, subject, body, contentType, saveToSentItems, settingsOverride, null);
    }
    
    [AutoRegisterMethod("Send Email")]
    public string SendEmailWithAttachments(string userIdentifier, string[] to, string[]? cc, string subject, string? body,
        Microsoft365BodyType? contentType, bool saveToSentItems,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride, FileData[]? attachments)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/sendMail";
        
        Microsoft365Recipient[] recipients = GetRecipients(to) ?? Array.Empty<Microsoft365Recipient>();
        Microsoft365Recipient[]? ccRecipients = (cc != null) ? GetRecipients(cc) : Array.Empty<Microsoft365Recipient>();
        Microsoft365Attachment[] messageAttachments = attachments != null ? CreateAttachments(attachments) : Array.Empty<Microsoft365Attachment>();

        Microsoft365SendEmailRequest emailMessage = new()
        {
            Message = new()
            {
                Body = new Microsoft365EmailBody
                {
                    ContentType = contentType.ToString() ?? Microsoft365BodyType.Text.ToString(),
                    Content = body
                },
                Subject = subject,
                ToRecipients = recipients,
                CcRecipients = ccRecipients,
                Attachments = messageAttachments
            },
            SaveToSentItems = saveToSentItems,
        };
        
        JsonContent content = JsonContent.Create(emailMessage);
        HttpResponseMessage response = GraphRest.HttpResponsePost(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);

        return response.StatusCode.ToString();
    }
    
    public string SendReply(string userIdentifier, string? mailFolderId, string messageId, string[] to, string[]? cc,
        string subject, string? body, Microsoft365BodyType? contentType, bool saveToSentItems,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetEmailUrl(userIdentifier, messageId, mailFolderId)}/reply";
        
        Microsoft365Recipient[] recipients = GetRecipients(to) ?? Array.Empty<Microsoft365Recipient>();
        Microsoft365Recipient[]? ccRecipients = (cc != null) ? GetRecipients(cc) : Array.Empty<Microsoft365Recipient>();

        Microsoft365SendEmailRequest emailMessage = new()
        {
            Message = new()
            {
                Body = new Microsoft365EmailBody
                {
                    ContentType = contentType.ToString() ?? Microsoft365BodyType.Text.ToString(),
                    Content = body
                },
                Subject = subject,
                ToRecipients = recipients,
                CcRecipients = ccRecipients
            },
            SaveToSentItems = saveToSentItems
        };
        
        JsonContent content = JsonContent.Create(emailMessage);
        HttpResponseMessage response = GraphRest.HttpResponsePost(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);

        return response.StatusCode.ToString();
    }
    
    public string AddCategoriesToEmail(string userIdentifier, string messageId, string? mailFolderId, string[]? categories,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetEmailUrl(userIdentifier, messageId, mailFolderId)}";

        var addOrUpdateCategories = new
        {
            categories = categories
        };
        
        JsonContent content = JsonContent.Create(addOrUpdateCategories);
        
        HttpResponseMessage response = GraphRest.HttpResponsePatch(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);

        return response.StatusCode.ToString();
    }
    
    public string SendReplyToAll(string userIdentifier, string? mailFolderId, string messageId, string? comment,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetEmailUrl(userIdentifier, messageId, mailFolderId)}/replyAll";
        
        JsonContent content = JsonContent.Create(new Microsoft365EmailComment{Comment = comment});
        HttpResponseMessage response = GraphRest.HttpResponsePost(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);

        return response.StatusCode.ToString();
    }
    
    public string ForwardEmail(string userIdentifier, string messageId, string? mailFolderId, string[] to, string comment,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetEmailUrl(userIdentifier, messageId, mailFolderId)}/forward";

        Microsoft365Recipient[] recipients = GetRecipients(to)!;
        Microsoft365ForwardRequest microsoft365ForwardRequest = new()
        {
            Comment = comment,
            ToRecipients = recipients
        };
        
        JsonContent content = JsonContent.Create(microsoft365ForwardRequest);
        HttpResponseMessage response = GraphRest.HttpResponsePost(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);

        return response.StatusCode.ToString();
    }

    // Graph moves a message by copying it to the destination and removing the original, so the returned message has a new Id.
    public Microsoft365Message? MoveEmail(string userIdentifier, string messageId, string destinationFolderId,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        if (string.IsNullOrEmpty(messageId))
        {
            throw new BusinessRuleException("messageId cannot be empty.");
        }
        
        if (string.IsNullOrEmpty(destinationFolderId))
        {
            throw new BusinessRuleException("destinationFolderId cannot be empty.");
        }
        
        string urlExtension = $"{Microsoft365UrlHelper.GetEmailUrl(userIdentifier, messageId, null)}/move";
        
        // destinationId accepts either a folder Id or a well-known folder name (e.g. "archive", "deleteditems").
        JsonContent content = JsonContent.Create(new { destinationId = destinationFolderId });
        string result = GraphRest.Post(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension, content);
        
        return JsonHelper<Microsoft365Message?>.JsonDeserialize(result);
    }

    // Graph lists one level at a time: top-level folders by default, or the direct children of parentFolderId (a folder Id or well-known name, e.g. "inbox").
    public Microsoft365MailFolder[] ListMailFolders(string userIdentifier, string? parentFolderId,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        ExchangeSettings? settings = Microsoft365Utility.GetExchangeSettings(settingsOverride);
        string result = GraphRest.Get(settings, Microsoft365UrlHelper.GetMailFoldersUrl(userIdentifier, parentFolderId));
        Microsoft365MailFolderList? folderList = JsonHelper<Microsoft365MailFolderList?>.JsonDeserialize(result);
        
        List<Microsoft365MailFolder> folders = new List<Microsoft365MailFolder>(folderList?.Value ?? Array.Empty<Microsoft365MailFolder>());
        while (!string.IsNullOrEmpty(folderList?.OdataNextLink))
        {
            folderList = ODataHelper<Microsoft365MailFolderList?>.GetNextPage(settings, folderList.OdataNextLink);
            folders.AddRange(folderList?.Value ?? Array.Empty<Microsoft365MailFolder>());
        }
        
        return folders.ToArray();
    }

    private Microsoft365Recipient[]? GetRecipients(string[] emailAddresses)
    {
        List<Microsoft365Recipient> recipients = new List<Microsoft365Recipient>();
        if (emailAddresses.Length > 0)
        {
            foreach (string emailAddress in emailAddresses)
            {
                Microsoft365Recipient recipient = new()
                {
                    EmailAddress = new Microsoft365Address
                    {
                        Address = emailAddress
                    }
                };
                recipients.Add(recipient);
            }
            
            return recipients.ToArray();
        }

        recipients.Add(new Microsoft365Recipient
        {
            EmailAddress = new Microsoft365Address
            {
                Address = string.Empty
            }
        });

        return recipients.ToArray();
    }
    
    [AutoRegisterMethod("Get Email Attachments by Id")]
    public FileData[] GetEmailAttachmentsById(string userIdentifier, string messageId,
        [PropertyClassification(0, "Settings Override", "Settings")] InputExchangeSettings? settingsOverride)
    {
        string urlExtension = $"{Microsoft365UrlHelper.GetUserUrl(userIdentifier)}/messages/{messageId}/attachments";
        string result = GraphRest.Get(Microsoft365Utility.GetExchangeSettings(settingsOverride), urlExtension);
        var response = JsonHelper<Microsoft365AttachmentsResponse?>.JsonDeserialize(result);

        if (response is { Value.Length: 0 })
        {
            return Array.Empty<FileData>();   
        }
        
        List<FileData> attachmentList = new List<FileData>();

        foreach (var attachment in response?.Value)
        {
            string rawName = attachment.Name ?? "attachment";
            string safeName = SanitizeFileName(rawName);
            
            if (attachment.ODataType?.EndsWith("fileAttachment") == true && attachment.ContentBytes != null)
            {
                attachmentList.Add(new FileData
                {
                    FileName = safeName,
                    Contents = attachment.ContentBytes
                });
            }
            else if (attachment.ODataType?.EndsWith("itemAttachment") == true)
            {
                string mimeContent = GraphRest.Get(Microsoft365Utility.GetExchangeSettings(settingsOverride), $"{urlExtension}/{attachment.Id}/$value");

                if (!string.IsNullOrEmpty(mimeContent))
                {
                    attachmentList.Add(new FileData
                    {
                        FileName = $"{safeName}.eml",
                        Contents = System.Text.Encoding.UTF8.GetBytes(mimeContent)
                    });
                }
            }
        }
        
        return attachmentList.ToArray();
    }

    private static Microsoft365Attachment[] CreateAttachments(FileData[]? files)
    {
        List<Microsoft365Attachment> attachments = new();

        if (files is { Length: > 0 })
        {
            foreach (FileData file in files)
            {
                attachments.Add(new Microsoft365Attachment
                {
                    ODataType = "#microsoft.graph.fileAttachment",
                    Name = file.FileName,
                    ContentBytes = Convert.ToBase64String(file.Contents),
                });
            }
        }
        
        return attachments.ToArray();
    }
    
    private string SanitizeFileName(string fileName)
    {
        if (string.IsNullOrWhiteSpace(fileName)) return "attachment";
    
        // Remove invalid filesystem characters
        char[] invalidChars = Path.GetInvalidFileNameChars();
        foreach (char c in invalidChars)
        {
            fileName = fileName.Replace(c, '-');
        }
    
        return fileName.Trim();
    }
}