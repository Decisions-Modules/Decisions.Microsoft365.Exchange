using DecisionsFramework.Design.ConfigurationStorage.Attributes;
using Newtonsoft.Json;

namespace Decisions.Microsoft365.Exchange;

[Writable]
public class Microsoft365MailFolder
{
    [WritableValue]
    [JsonProperty("id")]
    public string? Id { get; set; }

    [WritableValue]
    [JsonProperty("displayName")]
    public string? DisplayName { get; set; }

    [WritableValue]
    [JsonProperty("parentFolderId")]
    public string? ParentFolderId { get; set; }

    [WritableValue]
    [JsonProperty("childFolderCount")]
    public int? ChildFolderCount { get; set; }

    [WritableValue]
    [JsonProperty("unreadItemCount")]
    public int? UnreadItemCount { get; set; }

    [WritableValue]
    [JsonProperty("totalItemCount")]
    public int? TotalItemCount { get; set; }

    [WritableValue]
    [JsonProperty("isHidden")]
    public bool? IsHidden { get; set; }
}

[Writable]
public class Microsoft365MailFolderList
{
    [WritableValue]
    [JsonProperty("@odata.context")]
    public string? OdataContext { get; set; }

    [WritableValue]
    [JsonProperty("value")]
    public Microsoft365MailFolder[]? Value { get; set; }

    [WritableValue]
    [JsonProperty("@odata.nextLink")]
    public string? OdataNextLink { get; set; }
}
