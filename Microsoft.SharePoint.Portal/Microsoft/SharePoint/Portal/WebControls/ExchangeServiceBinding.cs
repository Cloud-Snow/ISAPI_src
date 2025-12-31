using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Threading;
using System.Web.Services;
using System.Web.Services.Description;
using System.Web.Services.Protocols;
using System.Xml.Serialization;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Connects the component parts of the Outlook Web Access Web Part to matching elements in Microsoft Exchange Server 2007 by using Exchange 2007 Web services.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("System.Web.Services", "2.0.50727.42")]
[WebServiceBinding(Name = "ExchangeServiceBinding", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
[XmlInclude(typeof(AttachmentType))]
[XmlInclude(typeof(AttendeeConflictData))]
[XmlInclude(typeof(BaseEmailAddressType))]
[XmlInclude(typeof(BaseFolderIdType))]
[XmlInclude(typeof(BaseFolderType))]
[XmlInclude(typeof(BaseGroupByType))]
[XmlInclude(typeof(BaseItemIdType))]
[XmlInclude(typeof(BasePagingType))]
[XmlInclude(typeof(BaseRequestType))]
[XmlInclude(typeof(BaseResponseMessageType))]
[XmlInclude(typeof(BaseSubscriptionRequestType))]
[XmlInclude(typeof(ChangeDescriptionType))]
[XmlInclude(typeof(RecurrencePatternBaseType))]
[XmlInclude(typeof(RecurrenceRangeBaseType))]
public class ExchangeServiceBinding : SoapHttpClientProtocol
{
	private ExchangeImpersonationType exchangeImpersonationField;

	private SerializedSecurityContextType serializedSecurityContextField;

	private language mailboxCultureField;

	private ServerVersionInfo serverVersionInfoValueField;

	private SendOrPostCallback ResolveNamesOperationCompleted;

	private SendOrPostCallback ExpandDLOperationCompleted;

	private SendOrPostCallback FindFolderOperationCompleted;

	private SendOrPostCallback FindItemOperationCompleted;

	private SendOrPostCallback GetFolderOperationCompleted;

	private SendOrPostCallback CreateFolderOperationCompleted;

	private SendOrPostCallback DeleteFolderOperationCompleted;

	private SendOrPostCallback UpdateFolderOperationCompleted;

	private SendOrPostCallback MoveFolderOperationCompleted;

	private SendOrPostCallback CopyFolderOperationCompleted;

	private SendOrPostCallback SubscribeOperationCompleted;

	private SendOrPostCallback UnsubscribeOperationCompleted;

	private SendOrPostCallback GetEventsOperationCompleted;

	private SendOrPostCallback SyncFolderHierarchyOperationCompleted;

	private SendOrPostCallback SyncFolderItemsOperationCompleted;

	private SendOrPostCallback CreateManagedFolderOperationCompleted;

	private SendOrPostCallback GetItemOperationCompleted;

	private SendOrPostCallback CreateItemOperationCompleted;

	private SendOrPostCallback DeleteItemOperationCompleted;

	private SendOrPostCallback UpdateItemOperationCompleted;

	private SendOrPostCallback SendItemOperationCompleted;

	private SendOrPostCallback MoveItemOperationCompleted;

	private SendOrPostCallback CopyItemOperationCompleted;

	private SendOrPostCallback CreateAttachmentOperationCompleted;

	private SendOrPostCallback DeleteAttachmentOperationCompleted;

	private SendOrPostCallback GetAttachmentOperationCompleted;

	private AvailabilityProxyRequestType proxyRequestTypeHeaderField;

	private SendOrPostCallback GetUserAvailabilityOperationCompleted;

	private SendOrPostCallback GetUserOofSettingsOperationCompleted;

	private SendOrPostCallback SetUserOofSettingsOperationCompleted;

	private bool useDefaultCredentialsSetExplicitly;

	/// <summary>Gets or sets the account to include in the ExchangeImpersonation element in Microsoft Exchange Server 2007.</summary>
	/// <returns>String representing the account.</returns>
	public ExchangeImpersonationType ExchangeImpersonation
	{
		get
		{
			return exchangeImpersonationField;
		}
		set
		{
			exchangeImpersonationField = value;
		}
	}

	/// <summary>Gets or sets the context in which to serialize tokens in server-to-server authentication.</summary>
	/// <returns>A string representing the context in which to serialize tokens in server-to-server authentication.</returns>
	public SerializedSecurityContextType SerializedSecurityContext
	{
		get
		{
			return serializedSecurityContextField;
		}
		set
		{
			serializedSecurityContextField = value;
		}
	}

	/// <summary>Gets or sets a value representing the culture to use when opening a mailbox.</summary>
	public language MailboxCulture
	{
		get
		{
			return mailboxCultureField;
		}
		set
		{
			mailboxCultureField = value;
		}
	}

	/// <summary>Gets or sets the value that represents the version of the Microsoft Exchange Server 2007 server.</summary>
	public ServerVersionInfo ServerVersionInfoValue
	{
		get
		{
			return serverVersionInfoValueField;
		}
		set
		{
			serverVersionInfoValueField = value;
		}
	}

	/// <summary>Gets or sets whether a proxy request is cross-site or cross-forest.</summary>
	/// <returns>A string representing whether a proxy request is cross-site or cross-forest.</returns>
	public AvailabilityProxyRequestType ProxyRequestTypeHeader
	{
		get
		{
			return proxyRequestTypeHeaderField;
		}
		set
		{
			proxyRequestTypeHeaderField = value;
		}
	}

	/// <summary>Gets or sets a string that represents the current URL for the Outlook Web Access session.</summary>
	/// <returns>A string that represents the current URL for the Outlook Web Access session.</returns>
	public new string Url
	{
		get
		{
			return base.Url;
		}
		set
		{
			if (IsLocalFileSystemWebService(base.Url) && !useDefaultCredentialsSetExplicitly && !IsLocalFileSystemWebService(value))
			{
				base.UseDefaultCredentials = false;
			}
			base.Url = value;
		}
	}

	/// <summary>Gets or sets whether to use user-supplied or default credentials.</summary>
	/// <returns>A Boolean value that represents whether to user-supplied or default credentials.</returns>
	public new bool UseDefaultCredentials
	{
		get
		{
			return base.UseDefaultCredentials;
		}
		set
		{
			base.UseDefaultCredentials = value;
			useDefaultCredentialsSetExplicitly = true;
		}
	}

	/// <summary>Occurs when the ResolveNames operation is finished.</summary>
	public event ResolveNamesCompletedEventHandler ResolveNamesCompleted;

	/// <summary>Occurs when the ExpandDL operation is finished.</summary>
	public event ExpandDLCompletedEventHandler ExpandDLCompleted;

	/// <summary>Occurs when the FindFolder operation is finished.</summary>
	public event FindFolderCompletedEventHandler FindFolderCompleted;

	/// <summary>Occurs when the FindItem operation is finished.</summary>
	public event FindItemCompletedEventHandler FindItemCompleted;

	/// <summary>Occurs when the GetFolder operation is finished.</summary>
	public event GetFolderCompletedEventHandler GetFolderCompleted;

	/// <summary>Occurs when the CreateFolder operation is finished.</summary>
	public event CreateFolderCompletedEventHandler CreateFolderCompleted;

	/// <summary>Occurs when the DeleteFolder operation is finished.</summary>
	public event DeleteFolderCompletedEventHandler DeleteFolderCompleted;

	/// <summary>Occurs when the UpdateFolder operation is finished.</summary>
	public event UpdateFolderCompletedEventHandler UpdateFolderCompleted;

	/// <summary>Occurs when the MoveFolderCompleted operation is finished.</summary>
	public event MoveFolderCompletedEventHandler MoveFolderCompleted;

	/// <summary>Occurs when the CopyFolder operation is finished.</summary>
	public event CopyFolderCompletedEventHandler CopyFolderCompleted;

	/// <summary>Occurs when the Subscribe operation is finished.</summary>
	public event SubscribeCompletedEventHandler SubscribeCompleted;

	/// <summary>Occurs when the Unsubscribe operation is finished.</summary>
	public event UnsubscribeCompletedEventHandler UnsubscribeCompleted;

	/// <summary>Occurs when the GetEvents operation is finished.</summary>
	public event GetEventsCompletedEventHandler GetEventsCompleted;

	/// <summary>Occurs when the SyncFolderHierarchy operation is finished.</summary>
	public event SyncFolderHierarchyCompletedEventHandler SyncFolderHierarchyCompleted;

	/// <summary>Occurs when the SyncFolderItems operation is finished.</summary>
	public event SyncFolderItemsCompletedEventHandler SyncFolderItemsCompleted;

	/// <summary>Occurs when the CreateManagedFolder operation is finished.</summary>
	public event CreateManagedFolderCompletedEventHandler CreateManagedFolderCompleted;

	/// <summary>Occurs when the GetItem operation is finished.</summary>
	public event GetItemCompletedEventHandler GetItemCompleted;

	/// <summary>Occurs when the CreateItem operation is finished.</summary>
	public event CreateItemCompletedEventHandler CreateItemCompleted;

	/// <summary>Occurs when the DeleteItem operation is finished.</summary>
	public event DeleteItemCompletedEventHandler DeleteItemCompleted;

	/// <summary>Occurs when the UpdateItem operation is finished.</summary>
	public event UpdateItemCompletedEventHandler UpdateItemCompleted;

	/// <summary>Occurs when the SendItem operation is finished.</summary>
	public event SendItemCompletedEventHandler SendItemCompleted;

	/// <summary>Occurs when the MoveItem operation is finished.</summary>
	public event MoveItemCompletedEventHandler MoveItemCompleted;

	/// <summary>Occurs when the CopyItem operation is finished.</summary>
	public event CopyItemCompletedEventHandler CopyItemCompleted;

	/// <summary>Occurs when the CreateAttachment operation is finished.</summary>
	public event CreateAttachmentCompletedEventHandler CreateAttachmentCompleted;

	/// <summary>Occurs when the DeleteAttachment operation is finished.</summary>
	public event DeleteAttachmentCompletedEventHandler DeleteAttachmentCompleted;

	/// <summary>Occurs when the GetAttachment operation is finished.</summary>
	public event GetAttachmentCompletedEventHandler GetAttachmentCompleted;

	/// <summary>Occurs when the GetUserAvailability operation is finished.</summary>
	public event GetUserAvailabilityCompletedEventHandler GetUserAvailabilityCompleted;

	/// <summary>Occurs when the GetUserOofSettings operation is finished.</summary>
	public event GetUserOofSettingsCompletedEventHandler GetUserOofSettingsCompleted;

	/// <summary>Occurs when the SetUserOofSettings operation is finished.</summary>
	public event SetUserOofSettingsCompletedEventHandler SetUserOofSettingsCompleted;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.WebControls.ExchangeServiceBinding" /> class.</summary>
	/// <param name="uri">Uniform Resource Identifier (URI) that represents the URL of this Outlook Web Access session.</param>
	public ExchangeServiceBinding(Uri uri)
		: this(uri.AbsoluteUri)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.WebControls.ExchangeServiceBinding" /> class.</summary>
	/// <param name="url">String that represents the URL of this Outlook Web Access session.</param>
	public ExchangeServiceBinding(string url)
	{
		Url = url;
		if (IsLocalFileSystemWebService(Url))
		{
			UseDefaultCredentials = true;
			useDefaultCredentialsSetExplicitly = false;
		}
		else
		{
			useDefaultCredentialsSetExplicitly = true;
		}
	}

	/// <summary>Resolves ambiguous e-mail addresses and display names.</summary>
	/// <param name="ResolveNames1">E-mail address or display name to resolve.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/ResolveNames", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("ResolveNamesResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public ResolveNamesResponseType ResolveNames([XmlElement("ResolveNames", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] ResolveNamesType ResolveNames1)
	{
		object[] array = Invoke("ResolveNames", new object[1] { ResolveNames1 });
		return (ResolveNamesResponseType)array[0];
	}

	/// <summary>Asynchronously resolves ambiguous e-mail addresses and display names.</summary>
	/// <param name="ResolveNames1">E-mail address or display name to resolve.</param>
	public void ResolveNamesAsync(ResolveNamesType ResolveNames1)
	{
		ResolveNamesAsync(ResolveNames1, null);
	}

	/// <summary>Asynchronously resolves ambiguous e-mail addresses and display names.</summary>
	/// <param name="ResolveNames1">E-mail address or display name to resolve.</param>
	/// <param name="userState"></param>
	public void ResolveNamesAsync(ResolveNamesType ResolveNames1, object userState)
	{
		if (ResolveNamesOperationCompleted == null)
		{
			ResolveNamesOperationCompleted = OnResolveNamesOperationCompleted;
		}
		InvokeAsync("ResolveNames", new object[1] { ResolveNames1 }, ResolveNamesOperationCompleted, userState);
	}

	private void OnResolveNamesOperationCompleted(object arg)
	{
		if (this.ResolveNamesCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.ResolveNamesCompleted(this, new ResolveNamesCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Exposes the full membership of distribution lists.</summary>
	/// <param name="ExpandDL1">The distribution list to expose.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/ExpandDL", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("ExpandDLResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public ExpandDLResponseType ExpandDL([XmlElement("ExpandDL", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] ExpandDLType ExpandDL1)
	{
		object[] array = Invoke("ExpandDL", new object[1] { ExpandDL1 });
		return (ExpandDLResponseType)array[0];
	}

	/// <summary>Asynchronously exposes the full membership of distribution lists.</summary>
	/// <param name="ExpandDL1">The distribution list to expose.</param>
	public void ExpandDLAsync(ExpandDLType ExpandDL1)
	{
		ExpandDLAsync(ExpandDL1, null);
	}

	/// <summary>Asynchronously exposes the full membership of distribution lists.</summary>
	/// <param name="ExpandDL1">The distribution list to expose.</param>
	/// <param name="userState"></param>
	public void ExpandDLAsync(ExpandDLType ExpandDL1, object userState)
	{
		if (ExpandDLOperationCompleted == null)
		{
			ExpandDLOperationCompleted = OnExpandDLOperationCompleted;
		}
		InvokeAsync("ExpandDL", new object[1] { ExpandDL1 }, ExpandDLOperationCompleted, userState);
	}

	private void OnExpandDLOperationCompleted(object arg)
	{
		if (this.ExpandDLCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.ExpandDLCompleted(this, new ExpandDLCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Uses Exchange Web Services to find subfolders of an identified folder.</summary>
	/// <returns>A set of properties that describe the set of subfolders.</returns>
	/// <param name="FindFolder1">Folder for which to return subfolder data.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/FindFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("FindFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public FindFolderResponseType FindFolder([XmlElement("FindFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] FindFolderType FindFolder1)
	{
		object[] array = Invoke("FindFolder", new object[1] { FindFolder1 });
		return (FindFolderResponseType)array[0];
	}

	/// <summary>Uses Exchange Web Services to find subfolders of an identified folder asynchronously.</summary>
	/// <param name="FindFolder1">Folder for which to return subfolder data.</param>
	public void FindFolderAsync(FindFolderType FindFolder1)
	{
		FindFolderAsync(FindFolder1, null);
	}

	/// <summary>Uses Exchange Web Services to find subfolders of an identified folder asynchronously.</summary>
	/// <param name="FindFolder1">Folder for which to return subfolder data.</param>
	/// <param name="userState"></param>
	public void FindFolderAsync(FindFolderType FindFolder1, object userState)
	{
		if (FindFolderOperationCompleted == null)
		{
			FindFolderOperationCompleted = OnFindFolderOperationCompleted;
		}
		InvokeAsync("FindFolder", new object[1] { FindFolder1 }, FindFolderOperationCompleted, userState);
	}

	private void OnFindFolderOperationCompleted(object arg)
	{
		if (this.FindFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.FindFolderCompleted(this, new FindFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Identifies items that are located in a specified folder.</summary>
	/// <param name="FindItem1">Item to find in a specified folder.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/FindItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("FindItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public FindItemResponseType FindItem([XmlElement("FindItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] FindItemType FindItem1)
	{
		object[] array = Invoke("FindItem", new object[1] { FindItem1 });
		return (FindItemResponseType)array[0];
	}

	/// <summary>Identifies items to find asynchronously in a specified folder.</summary>
	/// <param name="FindItem1">Item to find in a specified folder.</param>
	public void FindItemAsync(FindItemType FindItem1)
	{
		FindItemAsync(FindItem1, null);
	}

	/// <summary>Identifies items to find asynchronously in a specified folder.</summary>
	/// <param name="FindItem1">Item to find in a specified folder.</param>
	/// <param name="userState"></param>
	public void FindItemAsync(FindItemType FindItem1, object userState)
	{
		if (FindItemOperationCompleted == null)
		{
			FindItemOperationCompleted = OnFindItemOperationCompleted;
		}
		InvokeAsync("FindItem", new object[1] { FindItem1 }, FindItemOperationCompleted, userState);
	}

	private void OnFindItemOperationCompleted(object arg)
	{
		if (this.FindItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.FindItemCompleted(this, new FindItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Retrieves folders from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="GetFolder1">A folder to retrieve.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/GetFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("GetFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public GetFolderResponseType GetFolder([XmlElement("GetFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] GetFolderType GetFolder1)
	{
		object[] array = Invoke("GetFolder", new object[1] { GetFolder1 });
		return (GetFolderResponseType)array[0];
	}

	/// <summary>Retrieves folders asynchronously from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="GetFolder1">A folder to retrieve.</param>
	public void GetFolderAsync(GetFolderType GetFolder1)
	{
		GetFolderAsync(GetFolder1, null);
	}

	/// <summary>Retrieves folders asynchronously from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="GetFolder1">A folder to retrieve.</param>
	/// <param name="userState"></param>
	public void GetFolderAsync(GetFolderType GetFolder1, object userState)
	{
		if (GetFolderOperationCompleted == null)
		{
			GetFolderOperationCompleted = OnGetFolderOperationCompleted;
		}
		InvokeAsync("GetFolder", new object[1] { GetFolder1 }, GetFolderOperationCompleted, userState);
	}

	private void OnGetFolderOperationCompleted(object arg)
	{
		if (this.GetFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetFolderCompleted(this, new GetFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Creates a folder.</summary>
	/// <returns>An object representing a folder.</returns>
	/// <param name="CreateFolder1">A folder to create.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/CreateFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("CreateFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public CreateFolderResponseType CreateFolder([XmlElement("CreateFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] CreateFolderType CreateFolder1)
	{
		object[] array = Invoke("CreateFolder", new object[1] { CreateFolder1 });
		return (CreateFolderResponseType)array[0];
	}

	/// <summary>Creates a folder asynchronously.</summary>
	/// <param name="CreateFolder1">A folder to create.</param>
	public void CreateFolderAsync(CreateFolderType CreateFolder1)
	{
		CreateFolderAsync(CreateFolder1, null);
	}

	/// <summary>Creates a folder asynchronously.</summary>
	/// <param name="CreateFolder1">A folder to create.</param>
	/// <param name="userState"></param>
	public void CreateFolderAsync(CreateFolderType CreateFolder1, object userState)
	{
		if (CreateFolderOperationCompleted == null)
		{
			CreateFolderOperationCompleted = OnCreateFolderOperationCompleted;
		}
		InvokeAsync("CreateFolder", new object[1] { CreateFolder1 }, CreateFolderOperationCompleted, userState);
	}

	private void OnCreateFolderOperationCompleted(object arg)
	{
		if (this.CreateFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.CreateFolderCompleted(this, new CreateFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Deletes a folder from the mailbox.</summary>
	/// <param name="DeleteFolder1">Represents the folder to delete from the mailbox.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/DeleteFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("DeleteFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public DeleteFolderResponseType DeleteFolder([XmlElement("DeleteFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] DeleteFolderType DeleteFolder1)
	{
		object[] array = Invoke("DeleteFolder", new object[1] { DeleteFolder1 });
		return (DeleteFolderResponseType)array[0];
	}

	/// <summary>Deletes a folder from the mailbox asynchronously.</summary>
	/// <param name="DeleteFolder1">The folder to delete from the mailbox.</param>
	public void DeleteFolderAsync(DeleteFolderType DeleteFolder1)
	{
		DeleteFolderAsync(DeleteFolder1, null);
	}

	/// <summary>Represents the folder to delete asynchronously from the mailbox.</summary>
	/// <param name="DeleteFolder1">The folder to delete from the mailbox.</param>
	/// <param name="userState"></param>
	public void DeleteFolderAsync(DeleteFolderType DeleteFolder1, object userState)
	{
		if (DeleteFolderOperationCompleted == null)
		{
			DeleteFolderOperationCompleted = OnDeleteFolderOperationCompleted;
		}
		InvokeAsync("DeleteFolder", new object[1] { DeleteFolder1 }, DeleteFolderOperationCompleted, userState);
	}

	private void OnDeleteFolderOperationCompleted(object arg)
	{
		if (this.DeleteFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.DeleteFolderCompleted(this, new DeleteFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Modifies properties of an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="UpdateFolder1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/UpdateFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("UpdateFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public UpdateFolderResponseType UpdateFolder([XmlElement("UpdateFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] UpdateFolderType UpdateFolder1)
	{
		object[] array = Invoke("UpdateFolder", new object[1] { UpdateFolder1 });
		return (UpdateFolderResponseType)array[0];
	}

	/// <summary>Asynchronously modifies properties of an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="UpdateFolder1"></param>
	public void UpdateFolderAsync(UpdateFolderType UpdateFolder1)
	{
		UpdateFolderAsync(UpdateFolder1, null);
	}

	/// <summary>Asynchronously modifies properties of an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="UpdateFolder1"></param>
	/// <param name="userState"></param>
	public void UpdateFolderAsync(UpdateFolderType UpdateFolder1, object userState)
	{
		if (UpdateFolderOperationCompleted == null)
		{
			UpdateFolderOperationCompleted = OnUpdateFolderOperationCompleted;
		}
		InvokeAsync("UpdateFolder", new object[1] { UpdateFolder1 }, UpdateFolderOperationCompleted, userState);
	}

	private void OnUpdateFolderOperationCompleted(object arg)
	{
		if (this.UpdateFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.UpdateFolderCompleted(this, new UpdateFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Moves folders from a specified folder and puts them in another folder.</summary>
	/// <param name="MoveFolder1">Folder to move.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/MoveFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("MoveFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public MoveFolderResponseType MoveFolder([XmlElement("MoveFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] MoveFolderType MoveFolder1)
	{
		object[] array = Invoke("MoveFolder", new object[1] { MoveFolder1 });
		return (MoveFolderResponseType)array[0];
	}

	/// <summary>Asynchronously moves folders from a specified folder and puts them in another folder.</summary>
	/// <param name="MoveFolder1">Folder to move.</param>
	public void MoveFolderAsync(MoveFolderType MoveFolder1)
	{
		MoveFolderAsync(MoveFolder1, null);
	}

	/// <summary>Asynchronously moves folders from a specified folder and puts them in another folder.</summary>
	/// <param name="MoveFolder1">Folder to move.</param>
	/// <param name="userState"></param>
	public void MoveFolderAsync(MoveFolderType MoveFolder1, object userState)
	{
		if (MoveFolderOperationCompleted == null)
		{
			MoveFolderOperationCompleted = OnMoveFolderOperationCompleted;
		}
		InvokeAsync("MoveFolder", new object[1] { MoveFolder1 }, MoveFolderOperationCompleted, userState);
	}

	private void OnMoveFolderOperationCompleted(object arg)
	{
		if (this.MoveFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.MoveFolderCompleted(this, new MoveFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Copies folders in a mailbox.</summary>
	/// <returns>An object representing a folder to copy.</returns>
	/// <param name="CopyFolder1">A folder to copy.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/CopyFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("CopyFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public CopyFolderResponseType CopyFolder([XmlElement("CopyFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] CopyFolderType CopyFolder1)
	{
		object[] array = Invoke("CopyFolder", new object[1] { CopyFolder1 });
		return (CopyFolderResponseType)array[0];
	}

	/// <summary>Copies folders in a mailbox asynchronously.</summary>
	/// <param name="CopyFolder1">A folder to copy.</param>
	public void CopyFolderAsync(CopyFolderType CopyFolder1)
	{
		CopyFolderAsync(CopyFolder1, null);
	}

	/// <summary>Copies folders in a mailbox asynchronously.</summary>
	/// <param name="CopyFolder1">A folder to copy.</param>
	/// <param name="userState"></param>
	public void CopyFolderAsync(CopyFolderType CopyFolder1, object userState)
	{
		if (CopyFolderOperationCompleted == null)
		{
			CopyFolderOperationCompleted = OnCopyFolderOperationCompleted;
		}
		InvokeAsync("CopyFolder", new object[1] { CopyFolder1 }, CopyFolderOperationCompleted, userState);
	}

	private void OnCopyFolderOperationCompleted(object arg)
	{
		if (this.CopyFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.CopyFolderCompleted(this, new CopyFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Subscribes client applications such as Outlook Web Access to either push or pull notifications.</summary>
	/// <param name="Subscribe1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/Subscribe", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("SubscribeResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public SubscribeResponseType Subscribe([XmlElement("Subscribe", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] SubscribeType Subscribe1)
	{
		object[] array = Invoke("Subscribe", new object[1] { Subscribe1 });
		return (SubscribeResponseType)array[0];
	}

	/// <summary>Asynchronously subscribes client applications such as Outlook Web Access to either push or pull notifications.</summary>
	/// <param name="Subscribe1"></param>
	public void SubscribeAsync(SubscribeType Subscribe1)
	{
		SubscribeAsync(Subscribe1, null);
	}

	/// <summary>Asynchronously subscribes client applications such as Outlook Web Access to either push or pull notifications.</summary>
	/// <param name="Subscribe1"></param>
	/// <param name="userState"></param>
	public void SubscribeAsync(SubscribeType Subscribe1, object userState)
	{
		if (SubscribeOperationCompleted == null)
		{
			SubscribeOperationCompleted = OnSubscribeOperationCompleted;
		}
		InvokeAsync("Subscribe", new object[1] { Subscribe1 }, SubscribeOperationCompleted, userState);
	}

	private void OnSubscribeOperationCompleted(object arg)
	{
		if (this.SubscribeCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.SubscribeCompleted(this, new SubscribeCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Drops a notification subscription.</summary>
	/// <param name="Unsubscribe1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/Unsubscribe", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("UnsubscribeResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public UnsubscribeResponseType Unsubscribe([XmlElement("Unsubscribe", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] UnsubscribeType Unsubscribe1)
	{
		object[] array = Invoke("Unsubscribe", new object[1] { Unsubscribe1 });
		return (UnsubscribeResponseType)array[0];
	}

	/// <summary>Asynchronously drops a subscription.</summary>
	/// <param name="Unsubscribe1"></param>
	public void UnsubscribeAsync(UnsubscribeType Unsubscribe1)
	{
		UnsubscribeAsync(Unsubscribe1, null);
	}

	/// <summary>Asynchronously drops a subscription.</summary>
	/// <param name="Unsubscribe1"></param>
	/// <param name="userState"></param>
	public void UnsubscribeAsync(UnsubscribeType Unsubscribe1, object userState)
	{
		if (UnsubscribeOperationCompleted == null)
		{
			UnsubscribeOperationCompleted = OnUnsubscribeOperationCompleted;
		}
		InvokeAsync("Unsubscribe", new object[1] { Unsubscribe1 }, UnsubscribeOperationCompleted, userState);
	}

	private void OnUnsubscribeOperationCompleted(object arg)
	{
		if (this.UnsubscribeCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.UnsubscribeCompleted(this, new UnsubscribeCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Requests notifications from the Microsoft Exchange Server 2007 Client Access server. </summary>
	/// <returns>An array of items and events that occurred in a mailbox since the last notification.</returns>
	/// <param name="GetEvents1">Notifications to request.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/GetEvents", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("GetEventsResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public GetEventsResponseType GetEvents([XmlElement("GetEvents", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] GetEventsType GetEvents1)
	{
		object[] array = Invoke("GetEvents", new object[1] { GetEvents1 });
		return (GetEventsResponseType)array[0];
	}

	/// <summary>Requests notifications from the Microsoft Exchange Server 2007 Client Access server.</summary>
	/// <param name="GetEvents1">Notifications to request.</param>
	public void GetEventsAsync(GetEventsType GetEvents1)
	{
		GetEventsAsync(GetEvents1, null);
	}

	/// <summary>Requests notifications from the Microsoft Exchange Server 2007 Client Access server.</summary>
	/// <param name="GetEvents1">Notifications to request.</param>
	/// <param name="userState"></param>
	public void GetEventsAsync(GetEventsType GetEvents1, object userState)
	{
		if (GetEventsOperationCompleted == null)
		{
			GetEventsOperationCompleted = OnGetEventsOperationCompleted;
		}
		InvokeAsync("GetEvents", new object[1] { GetEvents1 }, GetEventsOperationCompleted, userState);
	}

	private void OnGetEventsOperationCompleted(object arg)
	{
		if (this.GetEventsCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetEventsCompleted(this, new GetEventsCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Synchronizes folders between the Microsoft Exchange Server 2007 server and the client.</summary>
	/// <param name="SyncFolderHierarchy1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/SyncFolderHierarchy", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("SyncFolderHierarchyResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public SyncFolderHierarchyResponseType SyncFolderHierarchy([XmlElement("SyncFolderHierarchy", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] SyncFolderHierarchyType SyncFolderHierarchy1)
	{
		object[] array = Invoke("SyncFolderHierarchy", new object[1] { SyncFolderHierarchy1 });
		return (SyncFolderHierarchyResponseType)array[0];
	}

	/// <summary>Asynchronously matches folders between the Microsoft Exchange Server 2007 server and the client.</summary>
	/// <param name="SyncFolderHierarchy1"></param>
	public void SyncFolderHierarchyAsync(SyncFolderHierarchyType SyncFolderHierarchy1)
	{
		SyncFolderHierarchyAsync(SyncFolderHierarchy1, null);
	}

	/// <summary>Asynchronously synchronizes folders between the Microsoft Exchange Server 2007 server and the client.</summary>
	/// <param name="SyncFolderHierarchy1"></param>
	/// <param name="userState"></param>
	public void SyncFolderHierarchyAsync(SyncFolderHierarchyType SyncFolderHierarchy1, object userState)
	{
		if (SyncFolderHierarchyOperationCompleted == null)
		{
			SyncFolderHierarchyOperationCompleted = OnSyncFolderHierarchyOperationCompleted;
		}
		InvokeAsync("SyncFolderHierarchy", new object[1] { SyncFolderHierarchy1 }, SyncFolderHierarchyOperationCompleted, userState);
	}

	private void OnSyncFolderHierarchyOperationCompleted(object arg)
	{
		if (this.SyncFolderHierarchyCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.SyncFolderHierarchyCompleted(this, new SyncFolderHierarchyCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Synchronizes items between the Microsoft Exchange Server 2007 server and the client.</summary>
	/// <param name="SyncFolderItems1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/SyncFolderItems", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("SyncFolderItemsResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public SyncFolderItemsResponseType SyncFolderItems([XmlElement("SyncFolderItems", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] SyncFolderItemsType SyncFolderItems1)
	{
		object[] array = Invoke("SyncFolderItems", new object[1] { SyncFolderItems1 });
		return (SyncFolderItemsResponseType)array[0];
	}

	/// <summary>Asynchronously synchronizes folders between the Microsoft Exchange Server 2007 server and the client.</summary>
	/// <param name="SyncFolderItems1"></param>
	public void SyncFolderItemsAsync(SyncFolderItemsType SyncFolderItems1)
	{
		SyncFolderItemsAsync(SyncFolderItems1, null);
	}

	/// <summary>Asynchronously synchronizes folders between the Microsoft Exchange Server 2007 server and the client.</summary>
	/// <param name="SyncFolderItems1"></param>
	/// <param name="userState"></param>
	public void SyncFolderItemsAsync(SyncFolderItemsType SyncFolderItems1, object userState)
	{
		if (SyncFolderItemsOperationCompleted == null)
		{
			SyncFolderItemsOperationCompleted = OnSyncFolderItemsOperationCompleted;
		}
		InvokeAsync("SyncFolderItems", new object[1] { SyncFolderItems1 }, SyncFolderItemsOperationCompleted, userState);
	}

	private void OnSyncFolderItemsOperationCompleted(object arg)
	{
		if (this.SyncFolderItemsCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.SyncFolderItemsCompleted(this, new SyncFolderItemsCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Creates a managed folder in the Microsoft Exchange Server 2007 data store.</summary>
	/// <returns>An object representing a folder to create.</returns>
	/// <param name="CreateManagedFolder1">A folder to create.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/CreateManagedFolder", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("CreateManagedFolderResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public CreateManagedFolderResponseType CreateManagedFolder([XmlElement("CreateManagedFolder", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] CreateManagedFolderRequestType CreateManagedFolder1)
	{
		object[] array = Invoke("CreateManagedFolder", new object[1] { CreateManagedFolder1 });
		return (CreateManagedFolderResponseType)array[0];
	}

	/// <summary>Creates a managed folder asynchronously in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="CreateManagedFolder1">A managed folder to create.</param>
	public void CreateManagedFolderAsync(CreateManagedFolderRequestType CreateManagedFolder1)
	{
		CreateManagedFolderAsync(CreateManagedFolder1, null);
	}

	/// <summary>Creates a managed folder asynchronously in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="CreateManagedFolder1">A managed folder.</param>
	/// <param name="userState"></param>
	public void CreateManagedFolderAsync(CreateManagedFolderRequestType CreateManagedFolder1, object userState)
	{
		if (CreateManagedFolderOperationCompleted == null)
		{
			CreateManagedFolderOperationCompleted = OnCreateManagedFolderOperationCompleted;
		}
		InvokeAsync("CreateManagedFolder", new object[1] { CreateManagedFolder1 }, CreateManagedFolderOperationCompleted, userState);
	}

	private void OnCreateManagedFolderOperationCompleted(object arg)
	{
		if (this.CreateManagedFolderCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.CreateManagedFolderCompleted(this, new CreateManagedFolderCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Retrieves items from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="GetItem1">An item to retrieve.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/GetItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("GetItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public GetItemResponseType GetItem([XmlElement("GetItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] GetItemType GetItem1)
	{
		object[] array = Invoke("GetItem", new object[1] { GetItem1 });
		return (GetItemResponseType)array[0];
	}

	/// <summary>Retrieves items from the Microsoft Exchange Server 2007 data store asynchronously.</summary>
	/// <param name="GetItem1">An item to retrieve.</param>
	public void GetItemAsync(GetItemType GetItem1)
	{
		GetItemAsync(GetItem1, null);
	}

	/// <summary>Retrieves items asynchronously from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="GetItem1">An item to retrieve.</param>
	/// <param name="userState"></param>
	public void GetItemAsync(GetItemType GetItem1, object userState)
	{
		if (GetItemOperationCompleted == null)
		{
			GetItemOperationCompleted = OnGetItemOperationCompleted;
		}
		InvokeAsync("GetItem", new object[1] { GetItem1 }, GetItemOperationCompleted, userState);
	}

	private void OnGetItemOperationCompleted(object arg)
	{
		if (this.GetItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetItemCompleted(this, new GetItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Creates an item.</summary>
	/// <returns>An object representing an item to create.</returns>
	/// <param name="CreateItem1">An item to create.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/CreateItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("CreateItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public CreateItemResponseType CreateItem([XmlElement("CreateItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] CreateItemType CreateItem1)
	{
		object[] array = Invoke("CreateItem", new object[1] { CreateItem1 });
		return (CreateItemResponseType)array[0];
	}

	/// <summary>Creates an item asynchronously.</summary>
	/// <param name="CreateItem1">An item to create.</param>
	public void CreateItemAsync(CreateItemType CreateItem1)
	{
		CreateItemAsync(CreateItem1, null);
	}

	/// <summary>Creates an item asynchronously.</summary>
	/// <param name="CreateItem1">An item to create.</param>
	/// <param name="userState"></param>
	public void CreateItemAsync(CreateItemType CreateItem1, object userState)
	{
		if (CreateItemOperationCompleted == null)
		{
			CreateItemOperationCompleted = OnCreateItemOperationCompleted;
		}
		InvokeAsync("CreateItem", new object[1] { CreateItem1 }, CreateItemOperationCompleted, userState);
	}

	private void OnCreateItemOperationCompleted(object arg)
	{
		if (this.CreateItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.CreateItemCompleted(this, new CreateItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Deletes an item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="DeleteItem1">An item to delete.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/DeleteItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("DeleteItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public DeleteItemResponseType DeleteItem([XmlElement("DeleteItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] DeleteItemType DeleteItem1)
	{
		object[] array = Invoke("DeleteItem", new object[1] { DeleteItem1 });
		return (DeleteItemResponseType)array[0];
	}

	/// <summary>Deletes items asynchronously from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="DeleteItem1">An item to delete.</param>
	public void DeleteItemAsync(DeleteItemType DeleteItem1)
	{
		DeleteItemAsync(DeleteItem1, null);
	}

	/// <summary>Deletes items asynchronously from the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="DeleteItem1">An item to delete.</param>
	/// <param name="userState"></param>
	public void DeleteItemAsync(DeleteItemType DeleteItem1, object userState)
	{
		if (DeleteItemOperationCompleted == null)
		{
			DeleteItemOperationCompleted = OnDeleteItemOperationCompleted;
		}
		InvokeAsync("DeleteItem", new object[1] { DeleteItem1 }, DeleteItemOperationCompleted, userState);
	}

	private void OnDeleteItemOperationCompleted(object arg)
	{
		if (this.DeleteItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.DeleteItemCompleted(this, new DeleteItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Asynchronously modifies properties of an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="UpdateItem1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/UpdateItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("UpdateItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public UpdateItemResponseType UpdateItem([XmlElement("UpdateItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] UpdateItemType UpdateItem1)
	{
		object[] array = Invoke("UpdateItem", new object[1] { UpdateItem1 });
		return (UpdateItemResponseType)array[0];
	}

	/// <summary>Asynchronously modifies properties of an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="UpdateItem1"></param>
	public void UpdateItemAsync(UpdateItemType UpdateItem1)
	{
		UpdateItemAsync(UpdateItem1, null);
	}

	/// <summary>Asynchronously modifies properties of an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="UpdateItem1"></param>
	/// <param name="userState"></param>
	public void UpdateItemAsync(UpdateItemType UpdateItem1, object userState)
	{
		if (UpdateItemOperationCompleted == null)
		{
			UpdateItemOperationCompleted = OnUpdateItemOperationCompleted;
		}
		InvokeAsync("UpdateItem", new object[1] { UpdateItem1 }, UpdateItemOperationCompleted, userState);
	}

	private void OnUpdateItemOperationCompleted(object arg)
	{
		if (this.UpdateItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.UpdateItemCompleted(this, new UpdateItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Sends e-mail messages that are located in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="SendItem1"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/SendItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("SendItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public SendItemResponseType SendItem([XmlElement("SendItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] SendItemType SendItem1)
	{
		object[] array = Invoke("SendItem", new object[1] { SendItem1 });
		return (SendItemResponseType)array[0];
	}

	/// <summary>Asynchronously sends e-mail messages that are located in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="SendItem1"></param>
	public void SendItemAsync(SendItemType SendItem1)
	{
		SendItemAsync(SendItem1, null);
	}

	/// <summary>Asynchronously sends e-mail messages that are located in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="SendItem1"></param>
	/// <param name="userState"></param>
	public void SendItemAsync(SendItemType SendItem1, object userState)
	{
		if (SendItemOperationCompleted == null)
		{
			SendItemOperationCompleted = OnSendItemOperationCompleted;
		}
		InvokeAsync("SendItem", new object[1] { SendItem1 }, SendItemOperationCompleted, userState);
	}

	private void OnSendItemOperationCompleted(object arg)
	{
		if (this.SendItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.SendItemCompleted(this, new SendItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Moves one or more items to a single destination folder.</summary>
	/// <param name="MoveItem1">Item to move.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/MoveItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("MoveItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public MoveItemResponseType MoveItem([XmlElement("MoveItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] MoveItemType MoveItem1)
	{
		object[] array = Invoke("MoveItem", new object[1] { MoveItem1 });
		return (MoveItemResponseType)array[0];
	}

	/// <summary>Asynchronously moves one or more items to a single destination folder.</summary>
	/// <param name="MoveItem1">Item to move.</param>
	public void MoveItemAsync(MoveItemType MoveItem1)
	{
		MoveItemAsync(MoveItem1, null);
	}

	/// <summary>Asynchronously moves one or more items to a single destination folder.</summary>
	/// <param name="MoveItem1">Item to be move.</param>
	/// <param name="userState"></param>
	public void MoveItemAsync(MoveItemType MoveItem1, object userState)
	{
		if (MoveItemOperationCompleted == null)
		{
			MoveItemOperationCompleted = OnMoveItemOperationCompleted;
		}
		InvokeAsync("MoveItem", new object[1] { MoveItem1 }, MoveItemOperationCompleted, userState);
	}

	private void OnMoveItemOperationCompleted(object arg)
	{
		if (this.MoveItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.MoveItemCompleted(this, new MoveItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Copies an item and puts it in another folder.</summary>
	/// <returns>An object representing an item to copy.</returns>
	/// <param name="CopyItem1">An item to copy.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/CopyItem", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("CopyItemResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public CopyItemResponseType CopyItem([XmlElement("CopyItem", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] CopyItemType CopyItem1)
	{
		object[] array = Invoke("CopyItem", new object[1] { CopyItem1 });
		return (CopyItemResponseType)array[0];
	}

	/// <summary>Copies an item asynchronously and puts it in a different folder.</summary>
	/// <param name="CopyItem1">An item to copy.</param>
	public void CopyItemAsync(CopyItemType CopyItem1)
	{
		CopyItemAsync(CopyItem1, null);
	}

	/// <summary>Copies an item asynchronously and puts it in a different folder.</summary>
	/// <param name="CopyItem1">An item to copy.</param>
	/// <param name="userState"></param>
	public void CopyItemAsync(CopyItemType CopyItem1, object userState)
	{
		if (CopyItemOperationCompleted == null)
		{
			CopyItemOperationCompleted = OnCopyItemOperationCompleted;
		}
		InvokeAsync("CopyItem", new object[1] { CopyItem1 }, CopyItemOperationCompleted, userState);
	}

	private void OnCopyItemOperationCompleted(object arg)
	{
		if (this.CopyItemCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.CopyItemCompleted(this, new CopyItemCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Defines a request to create an attachment to an item in the Microsoft Exchange Server 2007 store.</summary>
	/// <returns>An object representing a request to create an attachment.</returns>
	/// <param name="CreateAttachment1">A request to create an attachment.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/CreateAttachment", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("CreateAttachmentResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public CreateAttachmentResponseType CreateAttachment([XmlElement("CreateAttachment", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] CreateAttachmentType CreateAttachment1)
	{
		object[] array = Invoke("CreateAttachment", new object[1] { CreateAttachment1 });
		return (CreateAttachmentResponseType)array[0];
	}

	/// <summary>Defines a request to create an attachment to an item asynchronously in the Microsoft Exchange Server 2007 store.</summary>
	/// <param name="CreateAttachment1">A request to create an attachment.</param>
	public void CreateAttachmentAsync(CreateAttachmentType CreateAttachment1)
	{
		CreateAttachmentAsync(CreateAttachment1, null);
	}

	/// <summary>Defines a request to create an attachment to an item asynchronously in the Microsoft Exchange Server 2007 store.</summary>
	/// <param name="CreateAttachment1">A request to create an attachment.</param>
	/// <param name="userState"></param>
	public void CreateAttachmentAsync(CreateAttachmentType CreateAttachment1, object userState)
	{
		if (CreateAttachmentOperationCompleted == null)
		{
			CreateAttachmentOperationCompleted = OnCreateAttachmentOperationCompleted;
		}
		InvokeAsync("CreateAttachment", new object[1] { CreateAttachment1 }, CreateAttachmentOperationCompleted, userState);
	}

	private void OnCreateAttachmentOperationCompleted(object arg)
	{
		if (this.CreateAttachmentCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.CreateAttachmentCompleted(this, new CreateAttachmentCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Deletes file and item attachments from an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="DeleteAttachment1">Represents a file or item attachment to delete from another item.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/DeleteAttachment", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("DeleteAttachmentResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public DeleteAttachmentResponseType DeleteAttachment([XmlElement("DeleteAttachment", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] DeleteAttachmentType DeleteAttachment1)
	{
		object[] array = Invoke("DeleteAttachment", new object[1] { DeleteAttachment1 });
		return (DeleteAttachmentResponseType)array[0];
	}

	/// <summary>Deletes file and item attachments asynchronously from an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="DeleteAttachment1">A file or item attachment to delete from another item.</param>
	public void DeleteAttachmentAsync(DeleteAttachmentType DeleteAttachment1)
	{
		DeleteAttachmentAsync(DeleteAttachment1, null);
	}

	/// <summary>Deletes file and item attachments asynchronously from an existing item in the Microsoft Exchange Server 2007 data store.</summary>
	/// <param name="DeleteAttachment1">A file or item attachment to delete from another item.</param>
	/// <param name="userState"></param>
	public void DeleteAttachmentAsync(DeleteAttachmentType DeleteAttachment1, object userState)
	{
		if (DeleteAttachmentOperationCompleted == null)
		{
			DeleteAttachmentOperationCompleted = OnDeleteAttachmentOperationCompleted;
		}
		InvokeAsync("DeleteAttachment", new object[1] { DeleteAttachment1 }, DeleteAttachmentOperationCompleted, userState);
	}

	private void OnDeleteAttachmentOperationCompleted(object arg)
	{
		if (this.DeleteAttachmentCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.DeleteAttachmentCompleted(this, new DeleteAttachmentCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Retrieves existing attachments on items in the Microsoft Exchange Server 2007 data store.</summary>
	/// <returns>An object representing the attachment to retrieve.</returns>
	/// <param name="GetAttachment1">Attachment to retrieve.</param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/GetAttachment", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ExchangeImpersonation")]
	[SoapHeader("MailboxCulture")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("GetAttachmentResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public GetAttachmentResponseType GetAttachment([XmlElement("GetAttachment", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] GetAttachmentType GetAttachment1)
	{
		object[] array = Invoke("GetAttachment", new object[1] { GetAttachment1 });
		return (GetAttachmentResponseType)array[0];
	}

	/// <summary>Retrieves existing attachments on items in the Microsoft Exchange Server 2007 data store asynchronously.</summary>
	/// <param name="GetAttachment1">Attachment to retrieve.</param>
	public void GetAttachmentAsync(GetAttachmentType GetAttachment1)
	{
		GetAttachmentAsync(GetAttachment1, null);
	}

	/// <summary>Retrieves existing attachments on items in the Microsoft Exchange Server 2007 data store asynchronously.</summary>
	/// <param name="GetAttachment1">Attachment to retrieve.</param>
	/// <param name="userState"></param>
	public void GetAttachmentAsync(GetAttachmentType GetAttachment1, object userState)
	{
		if (GetAttachmentOperationCompleted == null)
		{
			GetAttachmentOperationCompleted = OnGetAttachmentOperationCompleted;
		}
		InvokeAsync("GetAttachment", new object[1] { GetAttachment1 }, GetAttachmentOperationCompleted, userState);
	}

	private void OnGetAttachmentOperationCompleted(object arg)
	{
		if (this.GetAttachmentCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetAttachmentCompleted(this, new GetAttachmentCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Provides detailed information about the availability of a set of users, rooms, and resources within a specified time span. </summary>
	/// <returns>Provides current user availability information at a specified level of detail. Outlook Web Access uses Simple Mail Transfer Protocol (SMTP) addresses to identify the requested user information. The Availability service processes information requests for each client.</returns>
	/// <param name="GetUserAvailabilityRequest">User availability information at a specified level of detail. </param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/GetUserAvailability", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ProxyRequestTypeHeader")]
	[SoapHeader("SerializedSecurityContext")]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("GetUserAvailabilityResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public GetUserAvailabilityResponseType GetUserAvailability([XmlElement(Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] GetUserAvailabilityRequestType GetUserAvailabilityRequest)
	{
		object[] array = Invoke("GetUserAvailability", new object[1] { GetUserAvailabilityRequest });
		return (GetUserAvailabilityResponseType)array[0];
	}

	/// <summary>Asynchronously provides detailed information about the availability of a set of users, rooms, and resources within a specified time span.</summary>
	/// <param name="GetUserAvailabilityRequest"></param>
	public void GetUserAvailabilityAsync(GetUserAvailabilityRequestType GetUserAvailabilityRequest)
	{
		GetUserAvailabilityAsync(GetUserAvailabilityRequest, null);
	}

	/// <summary>Asynchronously provides detailed information about the availability of a set of users, rooms, and resources within a specified time span.</summary>
	/// <param name="GetUserAvailabilityRequest"></param>
	/// <param name="userState"></param>
	public void GetUserAvailabilityAsync(GetUserAvailabilityRequestType GetUserAvailabilityRequest, object userState)
	{
		if (GetUserAvailabilityOperationCompleted == null)
		{
			GetUserAvailabilityOperationCompleted = OnGetUserAvailabilityOperationCompleted;
		}
		InvokeAsync("GetUserAvailability", new object[1] { GetUserAvailabilityRequest }, GetUserAvailabilityOperationCompleted, userState);
	}

	private void OnGetUserAvailabilityOperationCompleted(object arg)
	{
		if (this.GetUserAvailabilityCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetUserAvailabilityCompleted(this, new GetUserAvailabilityCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Retrieves a mailbox user's Out of Office settings and messages.</summary>
	/// <returns>A mailbox user's Out of Office settings and messages.</returns>
	/// <param name="GetUserOofSettingsRequest"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/GetUserOofSettings", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("GetUserOofSettingsResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public GetUserOofSettingsResponse GetUserOofSettings([XmlElement(Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] GetUserOofSettingsRequest GetUserOofSettingsRequest)
	{
		object[] array = Invoke("GetUserOofSettings", new object[1] { GetUserOofSettingsRequest });
		return (GetUserOofSettingsResponse)array[0];
	}

	/// <summary>Asynchronously retrieves a mailbox user's Out of Office settings and messages.</summary>
	/// <param name="GetUserOofSettingsRequest"></param>
	public void GetUserOofSettingsAsync(GetUserOofSettingsRequest GetUserOofSettingsRequest)
	{
		GetUserOofSettingsAsync(GetUserOofSettingsRequest, null);
	}

	/// <summary>Asynchronously retrieves a mailbox user's Out of Office settings and messages.</summary>
	/// <param name="GetUserOofSettingsRequest"></param>
	/// <param name="userState"></param>
	public void GetUserOofSettingsAsync(GetUserOofSettingsRequest GetUserOofSettingsRequest, object userState)
	{
		if (GetUserOofSettingsOperationCompleted == null)
		{
			GetUserOofSettingsOperationCompleted = OnGetUserOofSettingsOperationCompleted;
		}
		InvokeAsync("GetUserOofSettings", new object[1] { GetUserOofSettingsRequest }, GetUserOofSettingsOperationCompleted, userState);
	}

	private void OnGetUserOofSettingsOperationCompleted(object arg)
	{
		if (this.GetUserOofSettingsCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.GetUserOofSettingsCompleted(this, new GetUserOofSettingsCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Sets a mailbox user's Out of Office settings and message.</summary>
	/// <param name="SetUserOofSettingsRequest"></param>
	[SoapDocumentMethod("http://schemas.microsoft.com/exchange/services/2006/messages/SetUserOofSettings", Use = SoapBindingUse.Literal, ParameterStyle = SoapParameterStyle.Bare)]
	[SoapHeader("ServerVersionInfoValue", Direction = SoapHeaderDirection.Out)]
	[return: XmlElement("SetUserOofSettingsResponse", Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")]
	public SetUserOofSettingsResponse SetUserOofSettings([XmlElement(Namespace = "http://schemas.microsoft.com/exchange/services/2006/messages")] SetUserOofSettingsRequest SetUserOofSettingsRequest)
	{
		object[] array = Invoke("SetUserOofSettings", new object[1] { SetUserOofSettingsRequest });
		return (SetUserOofSettingsResponse)array[0];
	}

	/// <summary>Asynchronously sets a mailbox user's Out of Office settings and message.</summary>
	/// <param name="SetUserOofSettingsRequest"></param>
	public void SetUserOofSettingsAsync(SetUserOofSettingsRequest SetUserOofSettingsRequest)
	{
		SetUserOofSettingsAsync(SetUserOofSettingsRequest, null);
	}

	/// <summary>Asynchronously sets a mailbox user's Out of Office settings and message.</summary>
	/// <param name="SetUserOofSettingsRequest"></param>
	/// <param name="userState"></param>
	public void SetUserOofSettingsAsync(SetUserOofSettingsRequest SetUserOofSettingsRequest, object userState)
	{
		if (SetUserOofSettingsOperationCompleted == null)
		{
			SetUserOofSettingsOperationCompleted = OnSetUserOofSettingsOperationCompleted;
		}
		InvokeAsync("SetUserOofSettings", new object[1] { SetUserOofSettingsRequest }, SetUserOofSettingsOperationCompleted, userState);
	}

	private void OnSetUserOofSettingsOperationCompleted(object arg)
	{
		if (this.SetUserOofSettingsCompleted != null)
		{
			InvokeCompletedEventArgs e = (InvokeCompletedEventArgs)arg;
			this.SetUserOofSettingsCompleted(this, new SetUserOofSettingsCompletedEventArgs(e.Results, e.Error, e.Cancelled, e.UserState));
		}
	}

	/// <summary>Requests cancellation of a pending background operation.</summary>
	/// <param name="userState">Specifies the user state when the request cancellation occurs. </param>
	public new void CancelAsync(object userState)
	{
		base.CancelAsync(userState);
	}

	private bool IsLocalFileSystemWebService(string url)
	{
		if (url == null || url == string.Empty)
		{
			return false;
		}
		Uri uri = new Uri(url);
		if (uri.Port >= 1024 && string.Compare(uri.Host, "localHost", StringComparison.OrdinalIgnoreCase) == 0)
		{
			return true;
		}
		return false;
	}
}
