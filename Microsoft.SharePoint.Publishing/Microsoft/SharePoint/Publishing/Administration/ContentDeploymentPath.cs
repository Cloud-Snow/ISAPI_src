using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.Administration;
using Microsoft.SharePoint.Publishing.Internal.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Describes a content deployment path. This class cannot be inherited.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentPath : DisposableListItemWrapper
{
	internal static class FieldNames
	{
		internal const string Name = "Name";

		internal const string Title = "Title";

		internal const string Description = "Description";

		internal const string IdGuid = "ItemId_Guid";

		internal const string IsPathEnabled = "IsPathEnabled";

		internal const string SourceServerUrl = "SourceServerUrl";

		internal const string SourceSiteCollection = "SourceSiteCollection";

		internal const string AuthenticationType = "AuthenticationType";

		internal const string CredentialId = "CredentialId";

		internal const string QuickDeployJobId = "QuickDeployJobId";

		internal const string DestinationAdminServerUrl = "DestinationAdminServerUrl";

		internal const string DestinationServerUrl = "DestinationServerUrl";

		internal const string DestinationSiteCollection = "DestinationSiteCollection";

		internal const string IncludeUserInfoDateTime = "includeUserInfoDateTime";

		internal const string IncludeSecurity = "IncludeSecurity";

		internal const string DeploymentStatus = "DeploymentStatus";

		internal const string KeepTemporaryFiles = "KeepTemporaryFiles";

		internal const string EnableEventReceivers = "EnableEventReceivers";

		internal const string EnableCompression = "EnableCompression";
	}

	internal static class DeprecatedFieldNames
	{
		internal const string IncludeAuthorEditInfo = "IncludeAuthorEditInfo";

		internal const string Id = "ItemId";
	}

	internal const int PathNameMaxLength = 60;

	internal const string AuthenticationTypeWindows = "ntlm";

	internal const string RootSiteCollectionUrl = "/";

	private SPListItem pathItem;

	private ContentDeploymentPathCredential credential;

	private ContentDeploymentJob quickDeployJob;

	private DeploymentStatusDictionary deploymentStatusDictionary;

	private bool isNewlyCreated;

	private bool isPathRenamed;

	private ContentDeploymentPathCollection parentCollection;

	internal override SPListItem ListItem => pathItem;

	/// <summary>Gets or sets the name for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	/// <returns>The name of this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" />.</returns>
	public string Name
	{
		get
		{
			object obj = pathItem["Name"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			if (string.Compare(Name, value, StringComparison.Ordinal) != 0)
			{
				ValidateName(value, isPathRenamed: true);
				pathItem["Name"] = value;
				pathItem["Title"] = value;
				if (QuickDeployJob != null)
				{
					string formattedString = Resources.GetFormattedString("CDQuickDeployJobName", value);
					QuickDeployJob.Name = formattedString;
				}
				isPathRenamed = true;
			}
		}
	}

	/// <summary>Gets or sets text describing this content deployment path.</summary>
	/// <returns>A string that contains a description of this content deployment path.</returns>
	public string Description
	{
		get
		{
			object obj = pathItem["Description"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			pathItem["Description"] = value;
		}
	}

	/// <summary>Gets or sets the Id for this <see cref="P:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	/// <returns>The Id for this <see cref="P:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" />. </returns>
	public Guid Id
	{
		get
		{
			return GetPathId(pathItem);
		}
		private set
		{
			pathItem["ItemId_Guid"] = value;
		}
	}

	/// <summary>Gets or sets the value indicating whether this <see cref="P:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object is enabled or disabled.</summary>
	/// <returns>A value indicating whether the content deployment path is enabled or disabled.</returns>
	public bool IsPathEnabled
	{
		get
		{
			object fieldValue = pathItem["IsPathEnabled"];
			return Store.GetBooleanFromWssBooleanFieldValue(fieldValue);
		}
		set
		{
			pathItem["IsPathEnabled"] = Store.GetWssBooleanFieldValueFromBoolean(value);
		}
	}

	internal Guid QuickDeployJobId
	{
		get
		{
			if (pathItem["QuickDeployJobId"] == null || string.IsNullOrEmpty(pathItem["QuickDeployJobId"].ToString()))
			{
				return Guid.Empty;
			}
			return new Guid(pathItem["QuickDeployJobId"].ToString());
		}
		private set
		{
			pathItem["QuickDeployJobId"] = value;
		}
	}

	/// <summary>Gets the Quick Deploy job for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	public ContentDeploymentJob QuickDeployJob
	{
		get
		{
			if (quickDeployJob == null && QuickDeployJobId != Guid.Empty)
			{
				quickDeployJob = ContentDeploymentJob.GetInstance(QuickDeployJobId);
			}
			return quickDeployJob;
		}
	}

	/// <summary>Gets the parent collection for this content deployment path.</summary>
	public ContentDeploymentPathCollection ParentCollection => parentCollection;

	/// <summary>Gets jobs from the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJobCollection" /> object for this content deployment path.</summary>
	/// <returns>Jobs from <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJobCollection" /> for this content deployment path.</returns>
	public ContentDeploymentJobCollection Jobs
	{
		get
		{
			ULS.SendTraceTag(895841896u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Jobs(): Begin: pathName: '{0}'.", Name);
			SPList cDJobsList = DeploymentFeatureHandler.GetCDJobsList(pathItem.ParentList.ParentWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "PathId", SPFieldType.Text, Id.ToString());
			camlQuery.RowLimit = 2000u;
			SPListItemCollection items = cDJobsList.GetItems(camlQuery);
			ContentDeploymentJobCollection result = new ContentDeploymentJobCollection(items);
			ULS.SendTraceTag(895841897u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Jobs(): End: pathName: '{0}'.", Name);
			return result;
		}
	}

	/// <summary>Gets or sets the URI for the source server for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	public Uri SourceServerUri
	{
		get
		{
			object obj = pathItem["SourceServerUrl"];
			return new Uri((obj == null) ? string.Empty : obj.ToString());
		}
		set
		{
			ValidateEditModeChanges("SourceServerUri");
			CommonUtilities.ConfirmNotNull(value, "SourceServerUri");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "SourceServerUri");
			pathItem["SourceServerUrl"] = value2;
		}
	}

	/// <summary>Gets or sets the source site collection for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	public string SourceSiteCollection
	{
		get
		{
			object obj = pathItem["SourceSiteCollection"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			ValidateEditModeChanges("SourceSiteCollection");
			CommonUtilities.ConfirmNotNull(value, "SourceSiteCollection");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "SourceSiteCollection");
			pathItem["SourceSiteCollection"] = value2;
		}
	}

	internal string SourceSiteUrl
	{
		get
		{
			Uri uri = new Uri(SourceServerUri, SourceSiteCollection);
			return uri.ToString();
		}
	}

	/// <summary>Gets or sets the URI for the destination administration virtual server.</summary>
	/// <returns>The URI for the destination administration virtual server.</returns>
	public Uri DestinationAdminServerUri
	{
		get
		{
			object obj = pathItem["DestinationAdminServerUrl"];
			return new Uri((obj == null) ? string.Empty : obj.ToString());
		}
		set
		{
			ValidateEditModeChanges("DestinationAdminServerUri");
			CommonUtilities.ConfirmNotNull(value, "DestinationAdminServerUri");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "DestinationAdminServerUri");
			pathItem["DestinationAdminServerUrl"] = value2;
		}
	}

	/// <summary>Gets or sets the URI for the destination server.</summary>
	/// <returns>The URI for the destination server.</returns>
	public Uri DestinationServerUri
	{
		get
		{
			object obj = pathItem["DestinationServerUrl"];
			return new Uri((obj == null) ? string.Empty : obj.ToString());
		}
		set
		{
			ValidateEditModeChanges("DestinationServerUri");
			CommonUtilities.ConfirmNotNull(value, "DestinationServerUri");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "DestinationServerUri");
			pathItem["DestinationServerUrl"] = value2;
		}
	}

	/// <summary>Gets or sets the destination site collection.</summary>
	/// <returns>The destination site collection.</returns>
	public string DestinationSiteCollection
	{
		get
		{
			object obj = pathItem["DestinationSiteCollection"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			ValidateEditModeChanges("DestinationSiteCollection");
			CommonUtilities.ConfirmNotNull(value, "DestinationSiteCollection");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "DestinationSiteCollection");
			pathItem["DestinationSiteCollection"] = value2;
		}
	}

	internal string DestinationSiteUrl
	{
		get
		{
			Uri uri = new Uri(DestinationServerUri, DestinationSiteCollection);
			return uri.ToString();
		}
	}

	/// <summary>Gets or sets the Windows-based authentication type.</summary>
	/// <returns>A Windows-based authentication type.</returns>
	public string AuthenticationType
	{
		get
		{
			object obj = pathItem["AuthenticationType"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "AuthenticationType");
			string value2 = value.ToString();
			pathItem["AuthenticationType"] = value2;
		}
	}

	/// <summary>Gets or sets the user Id that is required to access the administration virtual server that is the destination for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	public string UserId
	{
		get
		{
			return Credential.UserId;
		}
		set
		{
			Credential.UserId = value;
		}
	}

	/// <summary>Gets or sets the password that is used to contact the administration virtual server that is the destination of this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	/// <returns>The password that is used to contact the administration virtual server that is the destination of this content deployment path.</returns>
	public string Password
	{
		get
		{
			return "******";
		}
		set
		{
			Credential.Password = SPSecureString.FromString(value);
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.Deployment.SPImportUserInfoDateTimeOption" /> for this content deployment path.</summary>
	/// <returns>Information about the current user, and the date and time that the content is deployed.</returns>
	public SPImportUserInfoDateTimeOption IncludeUserInfoDateTime
	{
		get
		{
			return (SPImportUserInfoDateTimeOption)int.Parse(pathItem["includeUserInfoDateTime"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			pathItem["includeUserInfoDateTime"] = (int)value;
		}
	}

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.Deployment.SPIncludeSecurity" /> property for this content deployment path.</summary>
	/// <returns>A value that indicating whether to secure this <see cref="P:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</returns>
	public SPIncludeSecurity IncludeSecurity
	{
		get
		{
			return (SPIncludeSecurity)int.Parse(pathItem["IncludeSecurity"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			pathItem["IncludeSecurity"] = (int)value;
		}
	}

	/// <summary>Gets the deployment status from the collection of deployment object status objects.</summary>
	/// <returns>The status of this content deployment job.</returns>
	public DeploymentStatusDictionary DeploymentStatusDictionary
	{
		get
		{
			if (deploymentStatusDictionary == null)
			{
				object obj = pathItem["DeploymentStatus"];
				if (obj == null)
				{
					deploymentStatusDictionary = new DeploymentStatusDictionary();
				}
				else
				{
					string serializedXml = obj.ToString();
					deploymentStatusDictionary = DeploymentStatusDictionary.DeserializeFromXml(serializedXml);
				}
			}
			return deploymentStatusDictionary;
		}
	}

	/// <summary>Gets or sets a value indicating whether to enable event receivers during import.</summary>
	/// <returns>A value indicating whether event receivers are enabled or disabled during import.</returns>
	public bool EnableEventReceivers
	{
		get
		{
			object fieldValue = pathItem["EnableEventReceivers"];
			return Store.GetBooleanFromWssBooleanFieldValue(fieldValue);
		}
		set
		{
			pathItem["EnableEventReceivers"] = Store.GetWssBooleanFieldValueFromBoolean(value);
		}
	}

	/// <summary>Gets or sets a value indicating whether to enable compression during export.</summary>
	/// <returns>A value indicating whether compression during export is enabled or disabled.</returns>
	public bool EnableCompression
	{
		get
		{
			object fieldValue = pathItem["EnableCompression"];
			return Store.GetBooleanFromWssBooleanFieldValue(fieldValue);
		}
		set
		{
			pathItem["EnableCompression"] = Store.GetWssBooleanFieldValueFromBoolean(value);
		}
	}

	/// <summary>Gets or sets a value indicating whether to keep temporary files after content deployment is finished.</summary>
	/// <returns>A value indicating whether to keep temporary files that were generated during export after the export process is complete.</returns>
	public TemporaryFilesOption KeepTemporaryFiles
	{
		get
		{
			if (pathItem["KeepTemporaryFiles"] == null)
			{
				return TemporaryFilesOption.Never;
			}
			return (TemporaryFilesOption)int.Parse(pathItem["KeepTemporaryFiles"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			pathItem["KeepTemporaryFiles"] = (int)value;
		}
	}

	private Guid CredentialId
	{
		get
		{
			return new Guid(pathItem["CredentialId"].ToString());
		}
		set
		{
			pathItem["CredentialId"] = value;
		}
	}

	private ContentDeploymentPathCredential Credential
	{
		get
		{
			if (credential == null)
			{
				credential = ContentDeploymentPathCredential.GetInstance(CredentialId);
			}
			return credential;
		}
	}

	internal override void Initialize(SPListItem pathItem)
	{
		Initialize(pathItem, isNewlyCreated: false);
	}

	internal override void Initialize(SPListItem pathItem, bool isNewlyCreated)
	{
		ULS.SendTraceTag(895841892u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Initialize(): Begin.");
		this.pathItem = pathItem;
		this.isNewlyCreated = isNewlyCreated;
		if (this.isNewlyCreated)
		{
			ULS.SendTraceTag(895841893u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Initialize(): Initializing a newly created path.");
			Id = Guid.NewGuid();
			IsPathEnabled = true;
			credential = ContentDeploymentPathCredential.CreateNew(Id);
			CredentialId = credential.Id;
			AuthenticationType = "ntlm";
			IncludeUserInfoDateTime = SPImportUserInfoDateTimeOption.None;
			IncludeSecurity = SPIncludeSecurity.All;
			EnableCompression = true;
			EnableEventReceivers = false;
			ULS.SendTraceTag(895841894u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Initialize(): Creating a quick-deploy job.");
		}
		ULS.SendTraceTag(895841895u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Initialize(): End.");
	}

	internal ContentDeploymentPath(ContentDeploymentPathCollection inParentCollection)
	{
		parentCollection = inParentCollection;
		isNewlyCreated = true;
	}

	internal ContentDeploymentPath(SPListItem pathItem, ContentDeploymentPathCollection inParentCollection)
	{
		parentCollection = inParentCollection;
		Initialize(pathItem, isNewlyCreated: false);
	}

	private ContentDeploymentPath(SPListItem pathItem, bool isNewlyCreated)
	{
		Initialize(pathItem, isNewlyCreated);
	}

	private void ValidateEditModeChanges(string propertyName)
	{
		if (!isNewlyCreated)
		{
			throw new ContentDeploymentException(Resources.GetFormattedString("ErrorCannotEditCDPathPropertyForAnExistingPath", Name, propertyName));
		}
	}

	private void ValidateSourceDestinationPipe()
	{
		CamlQueryHelper camlQueryHelper = new CamlQueryHelper();
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "SourceServerUrl", SPFieldType.Text, SourceServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "SourceSiteCollection", SPFieldType.Text, SourceSiteCollection);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationServerUrl", SPFieldType.Text, DestinationServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationSiteCollection", SPFieldType.Text, DestinationSiteCollection);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationAdminServerUrl", SPFieldType.Text, DestinationAdminServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		SPQuery query = camlQueryHelper.Query;
		query.RowLimit = 2u;
		SPListItemCollection items = pathItem.ParentList.GetItems(query);
		if ((isNewlyCreated && items.Count >= 1) || (!isNewlyCreated && items.Count > 1))
		{
			throw new ArgumentException(Resources.GetString("CDErrorDuplicateSourceDestTuple"));
		}
		camlQueryHelper = new CamlQueryHelper();
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "SourceServerUrl", SPFieldType.Text, DestinationServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "SourceSiteCollection", SPFieldType.Text, DestinationSiteCollection);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationServerUrl", SPFieldType.Text, SourceServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationSiteCollection", SPFieldType.Text, SourceSiteCollection);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		query = camlQueryHelper.Query;
		query.RowLimit = 2u;
		items = pathItem.ParentList.GetItems(query);
		if (items.Count >= 1)
		{
			throw new ArgumentException(Resources.GetFormattedString("CDErrorCircularDeployment", CommonUtilities.ConcatUrls(DestinationServerUri.ToString(), DestinationSiteCollection), CommonUtilities.ConcatUrls(SourceServerUri.ToString(), SourceSiteCollection)));
		}
		camlQueryHelper = new CamlQueryHelper();
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationServerUrl", SPFieldType.Text, DestinationServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationSiteCollection", SPFieldType.Text, DestinationSiteCollection);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.Eq, "DestinationAdminServerUrl", SPFieldType.Text, DestinationAdminServerUri.ToString());
		camlQueryHelper.AddWhereClause(CamlQueryHelper.OperationType.And);
		query = camlQueryHelper.Query;
		query.RowLimit = 2u;
		items = pathItem.ParentList.GetItems(query);
		if (items.Count > 1 || (items.Count == 1 && !RepresentsSamePath(items[0], Id)))
		{
			throw new ArgumentException(Resources.GetFormattedString("CDErrorDuplicateTargetDeployment", CommonUtilities.ConcatUrls(DestinationServerUri.ToString(), DestinationSiteCollection)));
		}
	}

	private static bool RepresentsSamePath(SPListItem listItem, Guid pathId)
	{
		bool result = false;
		if (listItem != null && listItem.Fields.ContainsField("ItemId_Guid"))
		{
			result = pathId == GetPathId(listItem);
		}
		return result;
	}

	private static Guid GetPathId(SPListItem listItem)
	{
		return new Guid(listItem["ItemId_Guid"].ToString());
	}

	private void ValidateName(string pathName, bool isPathRenamed)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(pathName, "Name");
		if (pathName.Length > 60)
		{
			throw new ArgumentException(Resources.GetString("CDErrorPathNameTooLOng"));
		}
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "Name", SPFieldType.Text, pathName);
		camlQuery.RowLimit = 2u;
		SPListItemCollection items = pathItem.ParentList.GetItems(camlQuery);
		if (((isNewlyCreated || isPathRenamed) && items.Count >= 1) || (!isNewlyCreated && items.Count > 1))
		{
			throw new ArgumentException(Resources.GetString("CDErrorDuplicateCDPathName"));
		}
	}

	private void Validate()
	{
		ValidateName(Name, isPathRenamed);
		ValidateSourceDestinationPipe();
		CommonUtilities.ConfirmNotNullOrEmpty(SourceServerUri.ToString(), "SourceServerUri");
		CommonUtilities.ConfirmNotNullOrEmpty(SourceSiteCollection.ToString(), "SourceSiteCollection");
		CommonUtilities.ConfirmNotNullOrEmpty(DestinationAdminServerUri.ToString(), "DestinationAdminServerUri");
		CommonUtilities.ConfirmNotNullOrEmpty(DestinationServerUri.ToString(), "DestinationServerUri");
		CommonUtilities.ConfirmNotNullOrEmpty(DestinationSiteCollection.ToString(), "DestinationSiteCollection");
		if (string.Compare(SourceSiteUrl, DestinationSiteUrl, StringComparison.OrdinalIgnoreCase) == 0)
		{
			throw new ContentDeploymentException(Resources.GetString("CDErrorInvalidSiteCollection"));
		}
		Guid guid = Guid.Empty;
		using (SPSite sPSite = new SPSite(SourceSiteUrl))
		{
			if (sPSite.ContentDatabase != null)
			{
				guid = sPSite.ContentDatabase.Id;
			}
			CheckSourceStatusAndThrow();
		}
		GetRemoteAdminServerUrlToUse();
		try
		{
			using SPSite sPSite2 = new SPSite(DestinationSiteUrl);
			if (sPSite2.ContentDatabase != null && sPSite2.ContentDatabase.Id == guid)
			{
				throw new ContentDeploymentException(Resources.GetString("CDErrorSameContentDBDeployment"));
			}
		}
		catch (FileNotFoundException)
		{
		}
		catch (SPException)
		{
		}
	}

	private static NetworkCredential GetRemoteCredential(string userId, string password)
	{
		NetworkCredential networkCredential = null;
		CommonUtilities.SplitDomainUserNames(userId, out var domainName, out var userName);
		if (string.IsNullOrEmpty(domainName))
		{
			return new NetworkCredential(userId, password);
		}
		return new NetworkCredential(userName, password, domainName);
	}

	internal CredentialCache GetCredentialCache(string url)
	{
		return GetCredentialCache(url, Credential.UserId, SPSecureString.ToString(Credential.Password), AuthenticationType);
	}

	internal static CredentialCache GetCredentialCache(string url, string userName, string password, string authenticationType)
	{
		NetworkCredential remoteCredential = GetRemoteCredential(userName, password);
		CredentialCache credentialCache = new CredentialCache();
		credentialCache.Add(new Uri(url), authenticationType, remoteCredential);
		return credentialCache;
	}

	internal string GetRemoteAdminServerUrlToUse()
	{
		ContentDeploymentRemoteImportSoapClient contentDeploymentRemoteImportSoapClient = null;
		try
		{
			string text = DestinationAdminServerUri.ToString();
			contentDeploymentRemoteImportSoapClient = new ContentDeploymentRemoteImportSoapClient(text);
			contentDeploymentRemoteImportSoapClient.Credentials = GetCredentialCache(text);
			contentDeploymentRemoteImportSoapClient.PreAuthenticate = true;
			string remoteAdminServerUrl = contentDeploymentRemoteImportSoapClient.GetRemoteAdminServerUrl();
			if (string.IsNullOrEmpty(remoteAdminServerUrl))
			{
				return text;
			}
			return remoteAdminServerUrl;
		}
		finally
		{
			contentDeploymentRemoteImportSoapClient?.Dispose();
		}
	}

	/// <summary>Retrieves the virtual server names and URLs for the destination server farm.</summary>
	/// <returns>The virtual server names and URLs for the destination server farm.</returns>
	public VirtualServerInformation[] GetVirtualServersInformation()
	{
		string text = DestinationAdminServerUri.ToString();
		CredentialCache credentialCache = GetCredentialCache(text);
		return GetVirtualServersInformation(text, credentialCache);
	}

	/// <summary>Uses the credentials provided to rRetrieves the virtual server names and URLs for the specified destination server farm.</summary>
	/// <returns>The virtual server names and URLs for the destination server farm.</returns>
	/// <param name="destinationAdminServerUrl">The URL for the destination administration server.</param>
	/// <param name="credentials">The credentials that are required to access the destination administration server.</param>
	public static VirtualServerInformation[] GetVirtualServersInformation(string destinationAdminServerUrl, ICredentials credentials)
	{
		ContentDeploymentRemoteImportSoapClient contentDeploymentRemoteImportSoapClient = null;
		try
		{
			contentDeploymentRemoteImportSoapClient = new ContentDeploymentRemoteImportSoapClient(destinationAdminServerUrl);
			contentDeploymentRemoteImportSoapClient.Credentials = credentials;
			contentDeploymentRemoteImportSoapClient.PreAuthenticate = true;
			return contentDeploymentRemoteImportSoapClient.GetVirtualServersInformation();
		}
		finally
		{
			contentDeploymentRemoteImportSoapClient?.Dispose();
		}
	}

	/// <summary>Gets the site collection names for the given virtual server on the destination farm.</summary>
	/// <returns>The site collection names for the specified virtual server on the destination farm. </returns>
	/// <param name="virtualServerUrl">The URL for the virtual server on the destination server farm.</param>
	public string[] GetSiteCollectionNames(string virtualServerUrl)
	{
		string text = DestinationAdminServerUri.ToString();
		CredentialCache credentialCache = GetCredentialCache(text);
		return GetSiteCollectionNames(virtualServerUrl, text, credentialCache);
	}

	/// <summary>Uses the credentials that are provided to rRetrieves site collection names for the specified virtual server on the destination server farm.</summary>
	/// <returns>The site collection names for the specified virtual server on the destination server farm, based on the specified parameters.</returns>
	/// <param name="virtualServerUrl">The URL for the virtual server on the destination server farm.</param>
	/// <param name="destinationAdminServerUrl">The URL for the destination administration server.</param>
	/// <param name="credentials">The credentials that are required to access the destination administration server.</param>
	public static string[] GetSiteCollectionNames(string virtualServerUrl, string destinationAdminServerUrl, ICredentials credentials)
	{
		ContentDeploymentRemoteImportSoapClient contentDeploymentRemoteImportSoapClient = null;
		try
		{
			contentDeploymentRemoteImportSoapClient = new ContentDeploymentRemoteImportSoapClient(destinationAdminServerUrl);
			contentDeploymentRemoteImportSoapClient.Credentials = credentials;
			contentDeploymentRemoteImportSoapClient.PreAuthenticate = true;
			return contentDeploymentRemoteImportSoapClient.GetSiteCollectionNames(virtualServerUrl);
		}
		finally
		{
			contentDeploymentRemoteImportSoapClient?.Dispose();
		}
	}

	/// <summary>Updates this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> path.</summary>
	public void Update()
	{
		ULS.SendTraceTag(895841898u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Update(): Begin: Updating pathName: '{0}'.", Name);
		ULS.SendTraceTag(895841899u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Update(): Validating path settings");
		Validate();
		bool flag = false;
		if (QuickDeployJob != null)
		{
			using SPSite site = new SPSite(SourceSiteUrl);
			if (!PublishingSite.IsPublishingSite(site))
			{
				quickDeployJob.Delete();
				QuickDeployJobId = Guid.Empty;
				quickDeployJob = null;
			}
		}
		else
		{
			using SPSite site2 = new SPSite(SourceSiteUrl);
			if (PublishingSite.IsPublishingSite(site2))
			{
				quickDeployJob = ContentDeploymentJob.GetAllJobs().Add();
				string formattedString = Resources.GetFormattedString("CDQuickDeployJobName", Name);
				quickDeployJob.Name = formattedString;
				quickDeployJob.Description = formattedString;
				quickDeployJob.IsEnabled = false;
				quickDeployJob.IsQuickDeployJob = true;
				quickDeployJob.JobType = ContentDeploymentJobType.ServerToServer;
				quickDeployJob.Path = this;
				quickDeployJob.ExportMethod = SPExportMethodType.ExportAll;
				quickDeployJob.NotificationSettings = ContentDeploymentNotificationSettings.None;
				QuickDeployJobId = quickDeployJob.Id;
				flag = true;
			}
		}
		pathItem["DeploymentStatus"] = DeploymentStatusDictionary.SerializeToXml();
		Credential.Update();
		pathItem.Update();
		if (flag)
		{
			ULS.SendTraceTag(896219235u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Update(): Creating quick-deploy job: '{0}'.", quickDeployJob.Name);
			quickDeployJob.Update();
			quickDeployJob.TimerJobDefinition.Schedule = SPSchedule.FromString("every 15 minutes between 0 and 59");
			quickDeployJob.Update();
		}
		else if (isPathRenamed)
		{
			if (quickDeployJob != null)
			{
				quickDeployJob.Update();
			}
			isPathRenamed = false;
		}
		if (isNewlyCreated)
		{
			isNewlyCreated = false;
		}
		ULS.SendTraceTag(896219236u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Update(): End: Updating pathName: '{0}'.", Name);
	}

	/// <summary>Deletes the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object definition from this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object.</summary>
	public void Delete()
	{
		ULS.SendTraceTag(895841902u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Delete(): Begin: Deleting PathName: '{0}'", Name);
		ListItemBasedReadOnlyCollection<ContentDeploymentJob> jobs = Jobs;
		checked
		{
			for (int num = jobs.Count - 1; num >= 0; num--)
			{
				try
				{
					Jobs[num].Delete();
				}
				catch (Exception ex)
				{
					ULSEvent.eventCmsCDDeleteJobFailed_ss.Send(Name, ex.ToString());
				}
			}
			try
			{
				Credential.Delete();
			}
			catch (Exception ex2)
			{
				ULSEvent.eventCmsCDDeleteCredFailed_ss.Send(Name, ex2.ToString());
			}
			pathItem.Delete();
			ULS.SendTraceTag(895841903u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.Delete(): End:");
		}
	}

	public ContentDeploymentSourceError[] CheckSourceStatus(int maxErrors)
	{
		using SPSite site = new SPSite(SourceSiteUrl);
		return ContentDeploymentSourceStatus.CheckSourceStatus(site, maxErrors);
	}

	internal void CheckSourceStatusAndThrow()
	{
		if (ContentDeploymentConfiguration.GetInstance().EnableSourceStatusCheck)
		{
			ContentDeploymentSourceError[] array = CheckSourceStatus(1);
			if (array != null && array.Length > 0)
			{
				throw new ContentDeploymentException(string.Format(CultureInfo.InvariantCulture, Resources.GetString("CDErrorSourceStatusCheck"), new object[1] { SourceSiteUrl }));
			}
		}
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object with the specified <paramref name="pathName" />. </summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> with the specified <paramref name="pathName" />.</returns>
	/// <param name="pathName">The name of the specified content deployment path.</param>
	public static ContentDeploymentPath GetInstance(string pathName)
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(896219237u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.GetInstance(): Begin: pathName: '{0}'", pathName);
		CommonUtilities.ConfirmNotNullOrEmpty(pathName, "pathName");
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			SPList cDPathList = DeploymentFeatureHandler.GetCDPathList(adminRootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "Name", SPFieldType.Text, pathName);
			camlQuery.RowLimit = 2u;
			SPListItemCollection items = cDPathList.GetItems(camlQuery);
			if (items.Count != 1)
			{
				throw new ArgumentOutOfRangeException("pathName", Resources.GetFormattedString("CDErrorPathNotFound", pathName));
			}
			ContentDeploymentPath result = new ContentDeploymentPath(items[0], isNewlyCreated: false);
			ULS.SendTraceTag(895841905u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.GetInstance(): End: pathName: '{0}'", pathName);
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}

	/// <summary>Returns a <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> object with the specified <paramref name="pathId" />.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> with the specified <paramref name="pathId" />.</returns>
	/// <param name="pathId">Id of the content deployment path.</param>
	public static ContentDeploymentPath GetInstance(Guid pathId)
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(896219238u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.GetInstance(): Begin: pathId: '{0}'", pathId.ToString());
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			SPList cDPathList = DeploymentFeatureHandler.GetCDPathList(adminRootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "ItemId_Guid", SPFieldType.Guid, pathId.ToString());
			camlQuery.RowLimit = 2u;
			SPListItemCollection items = cDPathList.GetItems(camlQuery);
			if (items.Count != 1)
			{
				throw new ArgumentOutOfRangeException("pathId", Resources.GetFormattedString("CDErrorPathNotFound", pathId));
			}
			ContentDeploymentPath result = new ContentDeploymentPath(items[0], isNewlyCreated: false);
			ULS.SendTraceTag(895841907u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.GetInstance(): End: pathId: '{0}'", pathId.ToString());
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}

	/// <summary>Returns a list of all paths that are used by the current instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> class that are associated with this <see cref="T:Microsoft.SharePoint.SPSite" />.</summary>
	/// <returns>All paths that are used by the current instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentPath" /> class.</returns>
	public static ContentDeploymentPathCollection GetAllPaths()
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(896219239u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.GetAllPaths(): Begin");
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			DeploymentFeatureHandler.EnsureFeatureEnabled();
			SPList cDPathList = DeploymentFeatureHandler.GetCDPathList(adminRootWeb);
			ContentDeploymentPathCollection result = new ContentDeploymentPathCollection(cDPathList.Items);
			ULS.SendTraceTag(895841909u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentPath.GetAllPaths(): End");
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}
}
