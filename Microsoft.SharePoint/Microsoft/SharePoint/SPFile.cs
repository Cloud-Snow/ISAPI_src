using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Cobalt;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.ApplicationRuntime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.DocumentPreview;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint;

/// <summary>Represents a file in a SharePoint Web site that can be a Web Part Page, an item in a document library, or a file in a folder.</summary>
[ClientCallableType(Name = "File", ServerTypeId = "{df28be1e-74b5-4b21-b73a-2bbac0a23d8a}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", DeleteMethodClientName = "DeleteObject", ReadStreamMethodClientName = "OpenBinaryStream", WriteStreamMethodClientName = "SaveBinaryStream", ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/web/folders/getbyurl({folderrelativeurl})/files/getbyurl({filerelativeurl})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.InternalInterface, ExcludeInterface = typeof(ISPFileSyncObject))]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.InternalInterface, ExcludeInterface = typeof(ISPShareableByLinkObject))]
[SubsetCallableType]
public class SPFile : ISPShareableByLinkObject, ISPFileSyncObject
{
	[ClientCallableType(Name = "CheckOutType", ServerTypeId = "5a1b05ac-9a61-4594-939d-9650cc8abc6c")]
	[SubsetCallableType]
	public enum SPCheckOutType
	{
		Online,
		Offline,
		None
	}

	[SubsetCallableType]
	public enum SPLockType
	{
		Exclusive,
		Shared,
		None
	}

	public delegate void CustomFileSubmissionPostProcessing(XmlDocument submissionResult);

	/// <summary>Specifies the check-out status for a file in a document library.</summary>
	[Obsolete("SPFile.SPCheckOutStatus is obsolete. Use SPFile.SPCheckOutType instead.")]
	public enum SPCheckOutStatus
	{
		/// <summary>Specifies that the file is not checked out.</summary>
		None,
		/// <summary>Specifies that the file has been opened by a user and is locked for editing. A short-term check-out, or file-locking, has effect only while the application renews the lock.</summary>
		ShortTerm,
		/// <summary>Specifies that the file is check outed out for a long term.</summary>
		LongTerm,
		/// <summary>Specifies that the file is checked out offline.</summary>
		LongTermOffline
	}

	internal class SPFileWorkItemHost : ISPWorkItemHost
	{
		private SPFile currentFile;

		private Guid currentWorkItemType = Guid.Empty;

		private SPFileWorkItemHost()
		{
		}

		internal SPFileWorkItemHost(SPFile file, Guid workItemType)
		{
			if (file != null)
			{
				currentFile = file;
				currentWorkItemType = workItemType;
				return;
			}
			throw SPUtility.GetStandardArgumentNullException("file");
		}

		public void GetWorkItems(SPWorkItemCollection workItems, out uint pdwColCount, out uint pdwRowCount, out object pvarWorkItems)
		{
			pdwColCount = 0u;
			pdwRowCount = 0u;
			pvarWorkItems = null;
			SPList parentList = currentFile.Item.ParentList;
			SPWeb parentWeb = parentList.ParentWeb;
			SPRequest request = parentWeb.Request;
			SPSecurity.SetListInHttpContext(HttpContext.Current, parentList.InternalName);
			Guid pParentId = parentList.ID;
			Guid pBatchId = currentFile.UniqueId;
			request.GetWorkItemsAsSafeArray(parentWeb.Url, ref pParentId, ref currentWorkItemType, ref pBatchId, out pdwColCount, out pdwRowCount, out pvarWorkItems);
		}

		void ISPWorkItemHost.GetWorkItemsForUser(SPWorkItemCollection workItems, int userId, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
		{
			throw new NotImplementedException();
		}

		void ISPWorkItemHost.GetWorkItemsWithPayload(SPWorkItemCollection workItems, int userId, Guid subType, string textPayload, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
		{
			throw new NotImplementedException();
		}
	}

	private enum StorageManagementPersonalizationColumns
	{
		UserId,
		LoginName,
		Size
	}

	internal const byte SPFileLevelUnused = 0;

	internal const SPFileLevel SPFileLevelMin = SPFileLevel.Published;

	private SPFileCollection m_Files;

	private string m_strWebRelativeUrl;

	private string m_strIconUrl;

	private byte[] m_FileBuffer;

	private SPWeb m_Web;

	private SPFileVersionCollection m_FileVersions;

	private Guid m_uniqueId;

	private SPBasePermissions m_basePerms;

	private SPAuditMaskType? m_auditMask = null;

	internal int m_Index;

	private object m_PropertyArray;

	private Hashtable m_htProperties;

	private SPFilePropertyValues m_allProps;

	internal static readonly int MAX_MINORVERSION = 512;

	internal static readonly int MaxDirName = 256;

	internal static readonly int MaxLeafName = 128;

	internal static Guid ApprovalWorkItemType = new Guid("BCB9459B-83A8-4564-B1D3-E9E198478F4E");

	internal static Guid UnpublishWorkItemType = new Guid("A04D7106-70C3-4ac4-9D2A-45692032EC62");

	private SPListItem m_Item;

	private SPFile m_TransformParent;

	private bool m_bTriedToGetTransformParent;

	private string m_strParentLeafName = string.Empty;

	private bool m_bTriedToGetParentLeafName;

	private int m_TransformParentUIVersion = -2;

	private Guid m_GeneratingTransformerId = Guid.Empty;

	private bool m_bTriedToGetGeneratingTransformerId;

	private SPLinkCollectionPair m_lcp;

	private SPFileLevel? m_iLevel = null;

	private SPDocumentLibrary m_doclib;

	private Guid m_docLibGuid = Guid.Empty;

	private int? m_docVersion = null;

	private long? m_nextBSN = null;

	private long? m_nextBSNAllocated = null;

	private long? m_metadataNextBSN = null;

	private SPFileStreamSchema? m_sourceSchema = null;

	private string m_contentTag;

	private bool? m_contentVersionIsDirty = null;

	private SPTemporaryStreamFactory m_stmFactory;

	private SPFileFragmentManager m_fragMgr;

	private Guid m_idForNewDoc = Guid.NewGuid();

	private Guid? m_parentId = null;

	private int? m_contentVer = null;

	private SPUser m_modifiedByUser;

	private bool? m_exists = null;

	private SPFileVersionEventCollection m_versionEvents;

	private Guid m_ScopeId = Guid.Empty;

	internal SPVirusCheckStatus VirusStatus
	{
		get
		{
			object obj = Properties["vti_virusstatus"];
			if (obj == null)
			{
				return SPVirusCheckStatus.Clean;
			}
			return (SPVirusCheckStatus)System.Convert.ToByte((int)obj);
		}
	}

	internal int VirusVendorId
	{
		get
		{
			object obj = Properties["vti_virusvendorid"];
			if (obj == null)
			{
				return 0;
			}
			return (int)obj;
		}
	}

	internal string VirusInfo => Properties["vti_virusinfo"] as string;

	internal byte[] VirusInfoEx
	{
		get
		{
			string text = (string)Properties["vti_virusinfoex"];
			if (text == null || text.Length == 0)
			{
				return null;
			}
			return SPUtility.HexStringToByteArray(text);
		}
	}

	internal Guid NewDocId => m_idForNewDoc;

	internal SPFileFragmentManager FileFragmentManager
	{
		get
		{
			if (m_fragMgr == null)
			{
				m_fragMgr = new SPFileFragmentManager(this);
			}
			return m_fragMgr;
		}
	}

	internal SPTemporaryStreamFactory FileStreamFactory
	{
		get
		{
			if (m_stmFactory == null)
			{
				m_stmFactory = new SPTemporaryStreamFactory();
			}
			return m_stmFactory;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPBasePermissions EffectiveRawPermissions
	{
		get
		{
			if (m_basePerms == SPBasePermissions.EmptyMask)
			{
				PropertiesCore(throwException: true);
			}
			if (m_basePerms == SPBasePermissions.EmptyMask)
			{
				Web.Request.GetSecurityInfo(Web.Url, Url, out var _, out var pEffectivePermMask, out var _, out var _);
				m_basePerms = (SPBasePermissions)pEffectivePermMask;
			}
			return m_basePerms | SPSecurity.PermissionsAdded.Permissions;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAuditMaskType EffectiveAuditMask
	{
		get
		{
			if (!m_auditMask.HasValue)
			{
				uint pAuditFlags = 0u;
				GetDirNameLeafName(out var dirName, out var leafName);
				Web.Request.ReadAuditFlags(Web.Url, Web.Site.ID, dirName, leafName, 1, bEffectiveAuditMask: true, out pAuditFlags);
				m_auditMask = (SPAuditMaskType)pAuditFlags;
			}
			return m_auditMask.Value;
		}
	}

	internal Guid ScopeId
	{
		get
		{
			if (m_ScopeId == Guid.Empty)
			{
				Web.Request.GetSecurityInfo(Web.Url, Url, out m_ScopeId, out var _, out var _, out var _);
			}
			return m_ScopeId;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the file exists.</summary>
	/// <returns>true if the file exists; otherwise, false.</returns>
	[ClientCallable]
	public bool Exists
	{
		get
		{
			if (!m_exists.HasValue)
			{
				try
				{
					Hashtable hashtable = PropertiesCore(throwException: false);
					if (hashtable == null)
					{
						return false;
					}
					m_exists = true;
				}
				catch
				{
					return false;
				}
			}
			return m_exists.Value;
		}
	}

	internal bool PropertiesInitialized => m_htProperties != null;

	/// <summary>Gets metadata for the file.</summary>
	/// <returns>A System.Collections.Hashtable object that contains the metadata.</returns>
	public Hashtable Properties => PropertiesCore(throwException: true);

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableProperty(Name = "Properties")]
	internal SPPropertyValues Properties_Client
	{
		get
		{
			ThrowIfNullProperties();
			if (m_allProps == null)
			{
				m_allProps = new SPFilePropertyValues(this);
			}
			return m_allProps;
		}
	}

	/// <summary>Gets a collection of link objects that represent the forward links in the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLinkCollection" /> object that represents the forward links.</returns>
	public SPLinkCollection ForwardLinks
	{
		get
		{
			if (m_lcp == null)
			{
				m_lcp = new SPLinkCollectionPair(Web, Url);
			}
			return m_lcp.ForwardLinks;
		}
	}

	/// <summary>Gets a collection of link objects that represent the backward links of the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLinkCollection" /> object that represents the backward links.</returns>
	public SPLinkCollection BackwardLinks
	{
		get
		{
			if (m_lcp == null)
			{
				m_lcp = new SPLinkCollectionPair(Web, Url);
			}
			return m_lcp.BackwardLinks;
		}
	}

	/// <summary>Gets the display name of the file.</summary>
	/// <returns>A string that contains the name.</returns>
	[ClientCallable]
	public string Title
	{
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			return (string)Properties["vti_title"];
		}
	}

	/// <summary>Gets the size of the file in bytes, excluding the size of any Web Parts that are used in the file.</summary>
	/// <returns>A 64-bit integer that represents the size of the file.</returns>
	[ClientCallable]
	public long Length
	{
		[ClientCallableExceptionConstraint(FixedId = "accessdenied", Condition = "Lack of permissions to perform the operation.", ErrorType = typeof(UnauthorizedAccessException))]
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			return System.Convert.ToInt64(Properties["vti_filesize"]);
		}
	}

	/// <summary>Gets the size of the file in bytes, including the size of any Web Parts that are used in the file.</summary>
	/// <returns>A long integer that specifies the size of the file.</returns>
	public long TotalLength
	{
		get
		{
			string serverRelativeUrlFromUrl = Web.GetServerRelativeUrlFromUrl(Url);
			Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(serverRelativeUrlFromUrl, out var dirName, out var leafName);
			Web.Request.GetSizeOfWebPartsOnPage(Web.Url, dirName, leafName, out var dSizeOfParts, out var dSizeOfFragments);
			return Length + dSizeOfParts + dSizeOfFragments;
		}
	}

	/// <summary>Gets a collection of user storage objects that contain information about each user of the Web Part Page, including the user name, user ID, and the number of bytes that the Web Part personalizations consume.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserStorageCollection" /> object that represents the user storage collection.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPUserStorageCollection LengthByUser
	{
		get
		{
			SPLimitedWebPartManager sPLimitedWebPartManager = null;
			try
			{
				sPLimitedWebPartManager = GetLimitedWebPartManager(PersonalizationScope.Shared);
			}
			catch
			{
			}
			return sPLimitedWebPartManager?.WebPartManager.LengthByUser;
		}
	}

	/// <summary>Gets the user who uploaded the document to the server or created the document on the server.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who uploaded or created the document.</returns>
	[ClientCallable]
	public SPUser Author
	{
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			string text = (string)Properties["vti_author"];
			if (text == null || text == string.Empty)
			{
				return null;
			}
			return Web.SiteUsers[text];
		}
	}

	/// <summary>Gets a user object that represents the user who last modified the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user.</returns>
	[ClientCallable]
	public SPUser ModifiedBy
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			if (m_modifiedByUser == null)
			{
				string text = (string)Properties["vti_modifiedby"];
				if (string.IsNullOrEmpty(text))
				{
					m_modifiedByUser = null;
				}
				else
				{
					try
					{
						m_modifiedByUser = Web.SiteUsers[text];
					}
					catch (SPException ex)
					{
						if (SPClaimEncodingManager.IsEncodedClaimUser(text))
						{
							throw;
						}
						ULS.SendTraceTag(2160411u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "SPFile.ModifiedBy failed to look up the user:'{0}' with Exception:'{1}. Trying the claims user.", text, ex.Message);
						m_modifiedByUser = GetModifiedByFallback(text);
						if (m_modifiedByUser == null)
						{
							throw;
						}
						ULS.SendTraceTag(2160412u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "GetModifiedByFallback was succesful in getting the user.");
					}
				}
			}
			return m_modifiedByUser;
		}
	}

	/// <summary>Gets a date and time value that indicates when the file was created.</summary>
	/// <returns>A System.DateTime object that specifies when the file was created in Coordinated Universal Time (UTC).</returns>
	[ClientCallable]
	public DateTime TimeCreated
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			return DateTime.SpecifyKind((DateTime)Properties["vti_timecreated"], DateTimeKind.Utc);
		}
	}

	internal DateTime TimeLastWritten => DateTime.SpecifyKind((DateTime)Properties["vti_timelastwritten"], DateTimeKind.Utc);

	/// <summary>Gets a date and time value that indicates when the file was last modified.</summary>
	/// <returns>A System.DateTime object that indicates the date and time in Coordinated Universal Time (UTC).</returns>
	[ClientCallable]
	public DateTime TimeLastModified
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			return DateTime.SpecifyKind((DateTime)Properties["vti_timelastmodified"], DateTimeKind.Utc);
		}
	}

	/// <summary>Gets the customization (also known as "ghost") status of the file object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPCustomizedPageStatus" /> value that indicates the customization status.</returns>
	[ClientCallable]
	public SPCustomizedPageStatus CustomizedPageStatus
	{
		get
		{
			string setupPath = SetupPath;
			if (string.IsNullOrEmpty(setupPath))
			{
				return SPCustomizedPageStatus.None;
			}
			bool flag = false;
			try
			{
				object obj = Properties["vti_hasdefaultcontent"];
				if (obj != null)
				{
					flag = bool.Parse((string)obj);
				}
			}
			catch (FormatException)
			{
			}
			if (!flag)
			{
				return SPCustomizedPageStatus.Customized;
			}
			return SPCustomizedPageStatus.Uncustomized;
		}
	}

	internal string SetupPath
	{
		get
		{
			object obj = Properties["vti_setuppath"];
			return obj as string;
		}
	}

	/// <summary>A hash stamp marking different versions of a file.</summary>
	/// <returns>Returns a  <see cref="T:System.String" /> uniquely identifying the version of a file.</returns>
	[ClientCallable]
	public string ETag
	{
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			return (string)Properties["vti_etag"];
		}
	}

	public SPLockType LockType
	{
		get
		{
			object obj = Properties["vti_sourcecontrollocktype"];
			if (obj != null && Properties.ContainsKey("vti_sourcecontrollockexpiresvalue") && Properties.ContainsKey("vti_sourcecontroltimecheckedout") && Properties.ContainsKey("vti_sourcecontrolcheckedoutby"))
			{
				return (SPLockType)(int)obj;
			}
			return SPLockType.None;
		}
	}

	public string LockId
	{
		get
		{
			object obj = Properties["vti_sourcecontrollockid"];
			return (string)obj;
		}
	}

	public DateTime LockedDate
	{
		get
		{
			object obj = Properties["vti_sourcecontroltimecheckedout"];
			if (LockType == SPLockType.None || obj == null)
			{
				throw SPFileLockException.MakeGenericException(this, SPFileLockExceptionType.NoLockExists);
			}
			return (DateTime)obj;
		}
	}

	public DateTime LockExpires
	{
		get
		{
			object obj = Properties["vti_sourcecontrollockexpiresvalue"];
			if (LockType == SPLockType.None || obj == null)
			{
				throw SPFileLockException.MakeGenericException(this, SPFileLockExceptionType.NoLockExists);
			}
			return (DateTime)obj;
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, Value = "MUST return null if there is no lock.", FixedId = "1")]
	[ClientCallable]
	public SPUser LockedByUser
	{
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			object obj = Properties["vti_sourcecontrolcheckedoutby"];
			if (LockType == SPLockType.None || obj == null)
			{
				return null;
			}
			return Web.SiteUsers[(string)obj];
		}
	}

	/// <summary>Gets the status of the check-out, indicating whether the check-out is long-term or short-term.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile.SPCheckOutStatus" /> value that indicates the status of the check-out. </returns>
	[Obsolete("SPFile.CheckOutStatus is obsolete. Use SPFile.CheckOutType instead.")]
	public SPCheckOutStatus CheckOutStatus
	{
		get
		{
			if (CheckOutType == SPCheckOutType.Online)
			{
				return SPCheckOutStatus.LongTerm;
			}
			if (CheckOutType == SPCheckOutType.Offline)
			{
				return SPCheckOutStatus.LongTermOffline;
			}
			if (LockType != SPLockType.None)
			{
				return SPCheckOutStatus.ShortTerm;
			}
			return SPCheckOutStatus.None;
		}
	}

	[ClientCallable]
	public SPCheckOutType CheckOutType
	{
		get
		{
			object obj = Properties["vti_sourcecontrolcheckouttolocal"];
			if (obj != null && Properties.ContainsKey("vti_sourcecontroltimecheckedout") && Properties.ContainsKey("vti_sourcecontrolcheckedoutby"))
			{
				if ((string)obj == "true")
				{
					return SPCheckOutType.Offline;
				}
				return SPCheckOutType.Online;
			}
			return SPCheckOutType.None;
		}
	}

	/// <summary>Gets the date and time that the file was checked out.</summary>
	/// <returns>A DateTime object that specifies when the file was checked out in Coordinated Universal Time (Greenwich Mean Time).</returns>
	public DateTime CheckedOutDate
	{
		get
		{
			object obj = Properties["vti_sourcecontroltimecheckedout"];
			if (CheckOutType == SPCheckOutType.None || obj == null)
			{
				throw SPFileCheckOutException.MakeGenericException(this, SPFileCheckOutExceptionType.NoCheckOutExists);
			}
			return (DateTime)obj;
		}
	}

	/// <summary>Gets the date and time that the short-term check-out expires.</summary>
	/// <returns>A DateTime object that specifies when the check-out expires.</returns>
	[Obsolete("SPFile.CheckOutExpires is obsolete. Use SPFile.LockExpires instead.")]
	public DateTime CheckOutExpires
	{
		get
		{
			object obj = Properties["vti_sourcecontrollockexpiresvalue"];
			if (CheckOutType == SPCheckOutType.None || obj == null)
			{
				throw SPFileCheckOutException.MakeGenericException(this, SPFileCheckOutExceptionType.NoCheckOutExists);
			}
			return (DateTime)obj;
		}
	}

	/// <summary>Gets the user who has checked out the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user. Returns null if the file is not locked or checked out.</returns>
	[Obsolete("SPFile.CheckedOutBy is obsolete.  Use SPFile.LockedByUser or SPFile.CheckedOutByUser instead.")]
	public SPUser CheckedOutBy
	{
		get
		{
			object obj = Properties["vti_sourcecontrolcheckedoutby"];
			if (obj == null)
			{
				return null;
			}
			return Web.SiteUsers[(string)obj];
		}
	}

	[ClientCallable]
	public SPUser CheckedOutByUser
	{
		get
		{
			object obj = Properties["vti_sourcecontrolcheckedoutby"];
			if (CheckOutType == SPCheckOutType.None || obj == null)
			{
				return null;
			}
			return Web.SiteUsers[(string)obj];
		}
	}

	/// <summary>Gets the comment that is used when a document is checked into a document library.</summary>
	/// <returns>A string that contains the comment, or an empty string if there is no check-in comment.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 1023)]
	[ClientCallable]
	public string CheckInComment
	{
		get
		{
			string text = (string)Properties["vti_sourcecontrolcheckincomment"];
			if (text == null)
			{
				text = "";
			}
			return text;
		}
	}

	internal string LockedByUserIdentity
	{
		get
		{
			if (Web.Site.WebApplication.UseClaimsAuthentication)
			{
				return LockedByUser.Name.ToString();
			}
			return LockedByUser.LoginName.ToString();
		}
	}

	internal string CheckedOutByUserIdentity
	{
		get
		{
			if (Web.Site.WebApplication.UseClaimsAuthentication)
			{
				return CheckedOutByUser.Name.ToString();
			}
			return CheckedOutByUser.LoginName.ToString();
		}
	}

	/// <summary>Gets the name of the application that created the .htm or .aspx file.</summary>
	/// <returns>A string that contains the name of the application.</returns>
	public string Generator => (string)Properties["vti_generator"];

	/// <summary>Gets the name of the character set that is used in the file.</summary>
	/// <returns>A string that contains the name of the character set that is used in the file.</returns>
	public string CharSetName => (string)Properties["vti_charset"];

	/// <summary>Gets a string that identifies the application in which the file was created.</summary>
	/// <returns>A string that contains the programmatic identifier of the application.</returns>
	public string ProgID => (string)Properties["vti_progid"];

	/// <summary>Gets the version number of the file.</summary>
	/// <returns>A 32-bit integer that indicates the version number.</returns>
	[ClientCallable]
	public int UIVersion
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			return SPFileVersionCollection.VersionIdFromObject(Properties);
		}
	}

	/// <summary>Gets the major version of the file.</summary>
	/// <returns>A 32-bit integer that indicates the major version.</returns>
	[ClientCallable]
	public int MajorVersion
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			return UIVersion / MAX_MINORVERSION;
		}
	}

	/// <summary>Gets the minor version of the file.</summary>
	/// <returns>A 32-bit integer that indicates the minor version.</returns>
	[ClientCallable]
	public int MinorVersion
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			return UIVersion % MAX_MINORVERSION;
		}
	}

	/// <summary>Gets the version of the file.</summary>
	/// <returns>A string that contains the version of the file, including the major and minor version numbers in the format "n.n".</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string UIVersionLabel
	{
		[ClientCallableExceptionConstraint(FixedId = "FileNotFound", ErrorType = typeof(FileNotFoundException), Condition = "File cannot be found.")]
		get
		{
			return MajorVersion.ToString() + '.' + MinorVersion.ToString();
		}
	}

	internal SPFileVersionEventCollection VersionEvents
	{
		get
		{
			if (m_versionEvents == null)
			{
				m_versionEvents = new SPFileVersionEventCollection(this);
			}
			return m_versionEvents;
		}
	}

	internal SPFileCollection Files
	{
		get
		{
			EnsureParentFileCollection();
			return m_Files;
		}
	}

	/// <summary>Gets the parent folder of the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the parent folder.</returns>
	public SPFolder ParentFolder
	{
		get
		{
			if (m_Files == null)
			{
				int num = Url.LastIndexOf('/');
				if (-1 == num)
				{
					return Web.RootFolder;
				}
				string strUrl = Url.Substring(0, num);
				return Web.GetFolder(strUrl);
			}
			return m_Files.Folder;
		}
	}

	/// <summary>Gets the site-relative URL of the file.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string Url
	{
		get
		{
			EnsureWebRelativeUrl();
			return m_strWebRelativeUrl;
		}
	}

	/// <summary>Gets the GUID that uniquely identifies the file in the content database.</summary>
	/// <returns>A GUID that identifies the file.</returns>
	[ClientCallable]
	public Guid UniqueId
	{
		get
		{
			if (m_uniqueId == Guid.Empty)
			{
				if (m_htProperties != null)
				{
					string g = m_htProperties["vti_replid"].ToString().Substring(4);
					m_uniqueId = new Guid(g);
				}
				else
				{
					EnsureUniqueId();
				}
			}
			return m_uniqueId;
		}
	}

	internal Guid ParentId
	{
		get
		{
			if (!m_parentId.HasValue)
			{
				m_parentId = new Guid((string)Properties["vti_parentid"]);
			}
			return m_parentId.Value;
		}
	}

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string LinkingUrl
	{
		get
		{
			string serverFileRedirectForLinking = SPUtility.GetServerFileRedirectForLinking2(Web, Web.GetServerRelativeUrlFromUrl(Url), ProgID, ProgID, UniqueId, bForHtmlRender: false);
			if (SPRequestModule.IsCsomRestRequest(HttpContext.Current))
			{
				string text = Path.GetExtension(Name);
				if (text == null)
				{
					text = string.Empty;
				}
				if (serverFileRedirectForLinking == null)
				{
					ULS.SendTraceTag(5834566u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "LinkingUrl CSOM request for non-redirecting file type: {0}", text);
				}
				else
				{
					ULS.SendTraceTag(5834567u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "LinkingUrl CSOM request for redirecting file type: {0} Redirect: {1}", text, serverFileRedirectForLinking);
				}
			}
			if (serverFileRedirectForLinking == null)
			{
				return string.Empty;
			}
			return serverFileRedirectForLinking;
		}
	}

	/// <summary>Gets the relative URL of the file based on the URL for the server.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallable]
	public string ServerRelativeUrl
	{
		get
		{
			if (Web.ServerRelativeUrl == "/")
			{
				return Web.ServerRelativeUrl + Url;
			}
			return Web.ServerRelativeUrl + "/" + Url;
		}
	}

	internal string FullUrl => Web.Url + '/' + Url;

	internal string CanonicalId => SPObjectFactory.GetFileCanonicalId(this);

	/// <summary>Gets the URL to the icon that is associated with the file.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string IconUrl
	{
		get
		{
			if (m_strIconUrl == null)
			{
				GetIconUrl();
			}
			return m_strIconUrl;
		}
	}

	/// <summary>Gets the name of the file including the extension.</summary>
	/// <returns>A string that contains the file name including the extension.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 260)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Name
	{
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			return Path.GetFileName(Url);
		}
	}

	internal int DocVersion
	{
		get
		{
			if (!m_docVersion.HasValue)
			{
				object obj = Properties["vti_docstoreversion"];
				if (obj != null)
				{
					m_docVersion = (int)obj;
				}
				else
				{
					m_docVersion = -1;
				}
			}
			return m_docVersion.Value;
		}
	}

	internal int MetaInfoVersion
	{
		get
		{
			object obj = Properties["vti_metainfoversion"];
			if (obj != null)
			{
				return (int)obj;
			}
			return -1;
		}
	}

	internal int InternalVersion
	{
		get
		{
			object obj = Properties["vti_internalversion"];
			if (obj != null)
			{
				return (int)obj;
			}
			return -1;
		}
	}

	internal long NextBSN
	{
		get
		{
			if (!m_nextBSN.HasValue)
			{
				m_nextBSN = long.Parse((string)Properties["vti_nextbsn"], CultureInfo.InvariantCulture);
			}
			return m_nextBSN.Value;
		}
	}

	internal long NextBSNAllocated
	{
		get
		{
			if (!m_nextBSNAllocated.HasValue && Properties.ContainsKey("vti_nextbsnallocated"))
			{
				m_nextBSNAllocated = long.Parse((string)Properties["vti_nextbsnallocated"], CultureInfo.InvariantCulture);
			}
			if (m_nextBSNAllocated.HasValue)
			{
				return m_nextBSNAllocated.Value;
			}
			return NextBSN;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal SPFileStreamSchema StreamSchema
	{
		get
		{
			if (!m_sourceSchema.HasValue)
			{
				m_sourceSchema = (SPFileStreamSchema)System.Convert.ToByte(Properties["vti_streamschema"], CultureInfo.InvariantCulture);
			}
			return m_sourceSchema.Value;
		}
	}

	internal byte[] Sha1Hash => GetHashFromStreamHash((string)Properties["vti_streamhash"], 0);

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal SPFileBITSStreamInfo LastBITSCommit
	{
		get
		{
			string text = (string)Properties["vti_lastbitscommit"];
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(9188448u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "MKEY_LastBITSCommit property is null or empty");
				return null;
			}
			SPFileBITSStreamInfo sPFileBITSStreamInfo = SPFileBITSStreamInfo.FromString(text);
			if (sPFileBITSStreamInfo == null)
			{
				ULS.SendTraceTag(9188449u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFileBITSStreamInfo object is null");
			}
			return sPFileBITSStreamInfo;
		}
	}

	internal byte[] XorHash => GetHashFromStreamHash((string)Properties["vti_streamhash"], 2);

	[ClientCallable]
	internal string ContentTag
	{
		get
		{
			if (m_contentTag == null)
			{
				m_contentTag = (string)Properties["vti_contenttag"];
			}
			return m_contentTag;
		}
	}

	internal int ContentVersion
	{
		get
		{
			if (!m_contentVer.HasValue)
			{
				object obj = Properties["vti_contentversion"];
				if (obj != null)
				{
					m_contentVer = (int)obj;
				}
				else
				{
					m_contentVer = -1;
				}
			}
			return m_contentVer.Value;
		}
	}

	internal bool ContentTagIsDirty
	{
		get
		{
			if (!m_contentVersionIsDirty.HasValue)
			{
				object obj = Properties["vti_contentversionisdirty"];
				if (obj != null)
				{
					m_contentVersionIsDirty = !((string)obj == "false");
				}
			}
			return m_contentVersionIsDirty.Value;
		}
	}

	public bool RequiresCheckout => DocumentLibrary?.ForceCheckout ?? false;

	public SPDocumentLibrary DocumentLibrary
	{
		get
		{
			if (m_doclib == null)
			{
				Guid documentLibraryId = DocumentLibraryId;
				if (documentLibraryId == Guid.Empty)
				{
					m_doclib = null;
				}
				else
				{
					m_doclib = Web.Lists.GetListById(documentLibraryId, bThrowException: false) as SPDocumentLibrary;
				}
			}
			return m_doclib;
		}
	}

	/// <summary>Gets a collection of file version objects that represent the versions of the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileVersionCollection" /> object that represents the file versions.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPFileVersionCollection Versions
	{
		get
		{
			if (m_FileVersions == null)
			{
				m_FileVersions = new SPFileVersionCollection(Web, this);
			}
			return m_FileVersions;
		}
	}

	/// <summary>Gets the list item object that corresponds to the file if the file belongs to a document library.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item. </returns>
	public SPListItem Item
	{
		get
		{
			if (m_Item == null)
			{
				if (m_Files == null)
				{
					m_Item = Web.GetItem(ServerRelativeUrl, true, false, false);
				}
				else
				{
					m_Item = m_Files.Folder.GetItem(ServerRelativeUrl);
				}
			}
			return m_Item;
		}
	}

	[ClientCallable]
	public SPListItem ListItemAllFields
	{
		get
		{
			if (m_Item == null)
			{
				if (m_Files == null)
				{
					m_Item = Web.GetItem(ServerRelativeUrl, true, false, false);
				}
				else
				{
					m_Item = m_Files.Folder.GetItem(ServerRelativeUrl);
				}
			}
			return m_Item;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the file belongs to a document library.</summary>
	/// <returns>true if the file belongs to a document library; otherwise, false.</returns>
	public bool InDocumentLibrary => Guid.Empty != DocumentLibraryId;

	internal Guid DocumentLibraryId
	{
		get
		{
			if (m_docLibGuid == Guid.Empty)
			{
				if (m_Files != null)
				{
					m_docLibGuid = m_Files.DocumentLibraryId;
				}
				else
				{
					string containingList = Web.Request.GetContainingList(Web.Url, Url, bFile: true, bIsDocLib: true);
					if (!string.IsNullOrEmpty(containingList))
					{
						m_docLibGuid = new Guid(containingList);
					}
				}
			}
			return m_docLibGuid;
		}
	}

	/// <summary>Gets the level of publication for the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileLevel" /> value that indicates the level of publication.</returns>
	[ClientCallable]
	public SPFileLevel Level
	{
		[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
		get
		{
			if (!m_iLevel.HasValue)
			{
				m_iLevel = (SPFileLevel)(int)Properties["vti_level"];
			}
			return m_iLevel.Value;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the file object was created as part of a document transform.</summary>
	/// <returns>true if the file object was created as part of a document transform; otherwise, false.</returns>
	[Obsolete("This member is obsolete.", false)]
	[SubsetCallableIncludeObsoleteMember]
	public bool IsConvertedFile => !string.IsNullOrEmpty(SourceLeafName);

	/// <summary>Gets the leaf name of the parent document for the file.</summary>
	/// <returns>A string that contains the leaf name, or an empty string if the document does not have a parent.</returns>
	[Obsolete("This member is obsolete.", false)]
	[SubsetCallableIncludeObsoleteMember]
	public string SourceLeafName
	{
		get
		{
			if (!m_bTriedToGetParentLeafName)
			{
				m_bTriedToGetParentLeafName = true;
				if (Properties["vti_dtparentleafname"] != null)
				{
					m_strParentLeafName = (string)Properties["vti_dtparentleafname"];
				}
			}
			return m_strParentLeafName;
		}
	}

	/// <summary>Gets the version number of the parent document for the file.</summary>
	/// <returns>A 32-bit integer that indicates the version number, or -1 if the document does not have a parent.</returns>
	[Obsolete("This member is obsolete.", false)]
	[SubsetCallableIncludeObsoleteMember]
	public int SourceUIVersion
	{
		get
		{
			if (m_TransformParentUIVersion == -2)
			{
				if (Properties["vti_dtparentversion"] != null)
				{
					m_TransformParentUIVersion = (int)Properties["vti_dtparentversion"];
				}
				else
				{
					m_TransformParentUIVersion = -1;
				}
			}
			return m_TransformParentUIVersion;
		}
	}

	/// <summary>Gets the ID of the transformer that is used to create the file, or Guid.Empty if the file is not a child file.</summary>
	/// <returns>A System.Guid object that identifies the transformer.</returns>
	[Obsolete("This member is obsolete.", false)]
	[SubsetCallableIncludeObsoleteMember]
	public Guid GeneratingConverterId
	{
		get
		{
			if (!m_bTriedToGetGeneratingTransformerId)
			{
				m_bTriedToGetGeneratingTransformerId = true;
				if (Properties["vti_dttransformerid"] != null)
				{
					m_GeneratingTransformerId = new Guid(Properties["vti_dttransformerid"].ToString());
				}
			}
			return m_GeneratingTransformerId;
		}
	}

	/// <summary>Gets the parent file object of the file that was created through document transforms.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the parent file object, or null if the file was not created through document transforms.</returns>
	[Obsolete("This member is obsolete.", false)]
	[SubsetCallableIncludeObsoleteMember]
	public SPFile SourceFile
	{
		get
		{
			if (!m_bTriedToGetTransformParent)
			{
				m_bTriedToGetTransformParent = true;
				if (IsConvertedFile)
				{
					try
					{
						m_TransformParent = Files[SourceLeafName];
					}
					catch (ArgumentException)
					{
						m_TransformParent = null;
					}
					if (m_TransformParent != null && m_TransformParent.UIVersion != SourceUIVersion)
					{
						m_TransformParent = null;
					}
				}
			}
			return m_TransformParent;
		}
	}

	public SPWeb Web => m_Web;

	/// <summary>Gets a Boolean value that indicates whether users who do not have access to view the source file, or who do not have the appropriate client application installed, are redirected to server-side rendering of the file when they click a link to view it.</summary>
	/// <returns>true if users are redirected to server-side rendering of the file; otherwise, false.</returns>
	public bool ServerRedirected => ServerRedirectedUrl != null;

	internal string ServerRedirectedUrl => SPUtility.MapToServerFileRedirect(Web, Web.GetServerRelativeUrlFromUrl(Url), ProgID, UniqueId, bForHtmlRender: false, -1);

	/// <summary>Gets a Boolean value that indicates whether Information Rights Management is enabled for the file.</summary>
	/// <returns>true if Information Rights Manament is enabled; otherwise, false.</returns>
	public bool IsIRMed => EffectiveInformationRightsManagementSettings != null;

	[ClientCallable(IsBeta = true)]
	public bool IrmEnabled
	{
		get
		{
			if (!SPInformationRightsManagementFileSettings.IsEnabled())
			{
				return false;
			}
			object property = GetProperty("vti_irm_IrmEnabled");
			if (property == null || !(property is int))
			{
				return false;
			}
			return (int)property == 2;
		}
		set
		{
			if (!SPInformationRightsManagementFileSettings.IsEnabled())
			{
				throw new NotImplementedException();
			}
			SetProperty("vti_irm_IrmEnabled", value ? 2 : 0);
		}
	}

	[ClientCallable(IsBeta = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPInformationRightsManagementFileSettings InformationRightsManagementSettings => new SPInformationRightsManagementFileSettings(this);

	[ClientCallable(IsBeta = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPEffectiveInformationRightsManagementSettings EffectiveInformationRightsManagementSettings
	{
		get
		{
			if (Web.Request.FIrmProtectorFor(ServerRelativeUrl) && SPIrmSettingsHelper.IsSiteSubscriptionIrmEnabled(Web.Site))
			{
				SPList containingList = GetContainingList();
				if (containingList != null && containingList.IrmEnabled)
				{
					return new SPEffectiveInformationRightsManagementSettings(containingList);
				}
				if (IrmEnabled)
				{
					return new SPEffectiveInformationRightsManagementSettings(this);
				}
			}
			return null;
		}
	}

	internal bool StreamInLine
	{
		get
		{
			bool result = false;
			Guid iD = Web.Site.ID;
			Guid uniqueId = UniqueId;
			SqlSession sqlSession = Web.Site.SqlSession;
			int value = 1;
			int value2 = 1;
			int value3 = 0;
			int value4 = 62914560;
			try
			{
				using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetDocStreamsForABS(iD, uniqueId, value3, value4, value, value2, uniqueId, 0, 0L);
				using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, new SPNoCheckSecurableObject()))
				{
					using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.SequentialAccess);
					while (sqlDataReader.Read())
					{
						result = true;
					}
				}
				if (sPSqlCommand.ReturnValue != 0)
				{
					throw SPException.FromWin32(sPSqlCommand.ReturnValue);
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(4846422u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Failed to get the stream out from Site {0} with exception: {1}", iD.ToString(), ex.ToString());
			}
			return result;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsSharedAccessRequested => SPUtility.HasSharedAccess(UniqueId);

	/// <summary>Gets the collection of event receiver definitions for the file.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPEventReceiverDefinitionCollection" /> object that represents the event receiver definitions.</returns>
	public SPEventReceiverDefinitionCollection EventReceivers => new SPEventReceiverDefinitionCollection(this);

	bool ISPShareableByLinkObject.IsContainer
	{
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
		get
		{
			return false;
		}
	}

	internal long MetadataNextBSN
	{
		get
		{
			if (!m_metadataNextBSN.HasValue)
			{
				m_metadataNextBSN = long.Parse((string)Properties["vti_metadatanextbsn"], CultureInfo.InvariantCulture);
			}
			return m_metadataNextBSN.Value;
		}
	}

	internal static bool ChunkUploadFeatureEnabled
	{
		get
		{
			if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ChunkUploadLargeFile))
			{
				return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ChunkUploadAllFile);
			}
			return true;
		}
	}

	internal SPFile(SPFileCollection files, int index)
	{
		m_Files = files;
		m_Index = index;
		m_strWebRelativeUrl = (string)m_Files.Folder.m_Files[0, index];
		m_Web = m_Files.Web;
		m_uniqueId = Guid.Empty;
		m_iLevel = null;
	}

	internal SPFile(SPWeb web, string strUrl)
		: this(web, strUrl, 0)
	{
	}

	internal SPFile(SPWeb web, string strUrl, byte iLevel)
	{
		m_Files = null;
		m_Index = -1;
		m_strWebRelativeUrl = strUrl;
		m_Web = web;
		m_uniqueId = Guid.Empty;
		if (iLevel == 0)
		{
			m_iLevel = null;
		}
		else
		{
			m_iLevel = (SPFileLevel)iLevel;
		}
	}

	internal SPFile(SPWeb web, Guid uniqueId)
	{
		m_Files = null;
		m_Index = -1;
		m_strWebRelativeUrl = null;
		m_Web = web;
		m_uniqueId = uniqueId;
		m_iLevel = null;
	}

	internal bool CheckExists()
	{
		bool flag = false;
		try
		{
			string url = Url;
			Guid uniqueId = UniqueId;
			return url != null && uniqueId != Guid.Empty;
		}
		catch (Exception)
		{
			return false;
		}
	}

	internal void SendTrace(ULSCat cat, ULSTraceLevel trace)
	{
		try
		{
			ULS.SendTraceTag(1718105194u, cat, trace, "File: Url={0}, DocId={1}, Size={2}, ETag={3}, ContentTag={4}, ContentTagIsDirty={5}", Url, UniqueId, Length, ETag, ContentTag, ContentTagIsDirty);
			ULS.SendTraceTag(1718105195u, cat, trace, "File Lock: LockType={0}, LockId={1}, LockedByUser={2}, CheckOutType={3}", LockType, LockId, Properties["vti_sourcecontrolcheckedoutby"], CheckOutType);
		}
		catch
		{
		}
	}

	internal Hashtable PropertiesCore(bool throwException)
	{
		if (m_htProperties == null)
		{
			SPBasePermissions permMask = SPBasePermissions.EmptyMask;
			if (m_Files == null)
			{
				m_PropertyArray = Web.GetFileOrFolderProperties(Url, ListDocsFlags.ListDocsFlags_Files, throwException, out permMask);
			}
			else
			{
				m_PropertyArray = m_Files.Folder.m_Files[1, m_Index];
				if (m_PropertyArray == m_Files.Folder.m_Files)
				{
					m_PropertyArray = Web.GetFileOrFolderProperties(Url, ListDocsFlags.ListDocsFlags_Files, throwException, out permMask);
					if (m_PropertyArray != null)
					{
						m_Files.Folder.m_Files[1, m_Index] = m_PropertyArray;
					}
				}
				else if (m_Files.Folder.m_Files[2, m_Index] != null)
				{
					permMask = (SPBasePermissions)m_Files.Folder.m_Files[2, m_Index];
				}
			}
			if (m_PropertyArray != null)
			{
				m_htProperties = SPUtility.HashtableFromArray(m_PropertyArray);
				m_iLevel = (SPFileLevel)(int)m_htProperties["vti_level"];
			}
			if (m_htProperties != null)
			{
				InitializeStaticProperties(m_htProperties, permMask);
			}
		}
		return m_htProperties;
	}

	public void AddProperty(object key, object value)
	{
		Properties.Add(key, value);
	}

	public void DeleteProperty(object key)
	{
		Properties.Remove(key);
	}

	public void SetProperty(object key, object value)
	{
		Properties[key] = value;
	}

	public object GetProperty(object key)
	{
		return Properties[key];
	}

	internal void InitializeProperties(object metainfo, SPBasePermissions permMask)
	{
		m_PropertyArray = metainfo;
		m_htProperties = SPUtility.HashtableFromArray(m_PropertyArray);
		InitializeStaticProperties(m_htProperties, permMask);
	}

	private void InitializeStaticProperties(Hashtable props, SPBasePermissions permMask)
	{
		m_uniqueId = new Guid(props["vti_replid"].ToString().Substring(4));
		m_docVersion = (int)props["vti_docstoreversion"];
		m_contentTag = (string)props["vti_contenttag"];
		m_contentVersionIsDirty = !((string)props["vti_contentversionisdirty"] == "false");
		m_basePerms = permMask;
		m_nextBSN = long.Parse((string)props["vti_nextbsn"], CultureInfo.InvariantCulture);
		if (props.ContainsKey("vti_nextbsnallocated"))
		{
			m_nextBSNAllocated = long.Parse((string)props["vti_nextbsnallocated"], CultureInfo.InvariantCulture);
		}
		else
		{
			m_nextBSNAllocated = null;
		}
		m_metadataNextBSN = long.Parse((string)props["vti_metadatanextbsn"], CultureInfo.InvariantCulture);
		m_sourceSchema = (SPFileStreamSchema)System.Convert.ToByte(props["vti_streamschema"], CultureInfo.InvariantCulture);
	}

	private void DirtyStaticProperties()
	{
		m_basePerms = SPBasePermissions.EmptyMask;
		m_docVersion = null;
		m_contentTag = null;
		m_contentVersionIsDirty = null;
		m_nextBSN = null;
		m_nextBSNAllocated = null;
		m_metadataNextBSN = null;
		m_sourceSchema = null;
		m_parentId = null;
		m_contentVer = null;
		m_modifiedByUser = null;
		m_exists = null;
	}

	internal void UpdateStaticProps(long newNextBSN, byte partition)
	{
		switch (partition)
		{
		case 0:
			m_nextBSN = newNextBSN;
			m_nextBSNAllocated = newNextBSN;
			break;
		case 251:
			m_nextBSNAllocated = newNextBSN;
			break;
		default:
			m_metadataNextBSN = newNextBSN;
			break;
		}
	}

	private SPUser GetModifiedByFallback(string modifiedBy)
	{
		string text = null;
		SPClaimProviderManager local = SPClaimProviderManager.Local;
		SPClaim sPClaim = null;
		SPUser result = null;
		if (null != local)
		{
			sPClaim = local.ConvertIdentifierToClaim(modifiedBy, SPIdentifierTypes.WindowsSamAccountName);
		}
		else
		{
			ULS.SendTraceTag(2160413u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "Failed to get the claim manager");
		}
		if (sPClaim != null)
		{
			text = sPClaim.ToEncodedString();
		}
		else
		{
			ULS.SendTraceTag(2160414u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "Failed to convert identifier {0} to claims.", modifiedBy);
		}
		if (text != null)
		{
			ULS.SendTraceTag(2160415u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "Looking up the claims user: {0}", text);
			result = Web.SiteUsers[text];
		}
		else
		{
			ULS.SendTraceTag(2160416u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "Failed to get the encoded string from the claims object.");
		}
		return result;
	}

	internal string GetBSNTagForPartition(byte partition)
	{
		if (!SPFileStreamStore.PartitionMapping.ContainsValue(partition))
		{
			throw SPUtility.GetStandardArgumentException("partition");
		}
		return GenerateBSNTag(nextBSN: partition switch
		{
			0 => NextBSN, 
			251 => NextBSNAllocated, 
			_ => MetadataNextBSN, 
		}, docId: UniqueId, timeLastWrittenTicks: TimeLastWritten.Ticks, isDirty: ContentTagIsDirty);
	}

	internal SPFileVersionCollection GetVersionsForLevel(SPFileLevel lvl)
	{
		return new SPFileVersionCollection(Web, this, lvl);
	}

	internal void InitializeItem(SPListItem item)
	{
		if (m_Item == null && item != null)
		{
			m_Item = item;
		}
	}

	public SPListItem GetListItem(params string[] fields)
	{
		if (fields == null)
		{
			throw SPUtility.GetStandardArgumentNullException("fields");
		}
		if (m_Item == null)
		{
			if (m_Files == null)
			{
				m_Item = Web.GetItem(ServerRelativeUrl, bFile: true, cacheRowsetAndId: false, bDatesInUtc: false, fields);
			}
			else
			{
				m_Item = m_Files.Folder.GetItem(ServerRelativeUrl, fields);
			}
		}
		return m_Item;
	}

	internal SPList GetContainingList()
	{
		SPList result = null;
		string containingList = Web.Request.GetContainingList(Web.Url, Url, bFile: true, InDocumentLibrary);
		if (!string.IsNullOrEmpty(containingList))
		{
			result = Web.Lists[new Guid(containingList)];
		}
		return result;
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public string GetWOPIFrameUrl(SPWOPIFrameAction action)
	{
		if (!InDocumentLibrary)
		{
			return string.Empty;
		}
		return action switch
		{
			SPWOPIFrameAction.View => SPWOPIHost.GetFrameUrl(this, SPWOPIAction.View), 
			SPWOPIFrameAction.Edit => SPWOPIHost.GetFrameUrl(this, SPWOPIAction.Edit), 
			SPWOPIFrameAction.MobileView => SPWOPIHost.GetFrameUrl(this, SPWOPIAction.MobileView), 
			SPWOPIFrameAction.InteractivePreview => SPWOPIHost.GetFrameUrl(this, SPWOPIAction.InteractivePreview), 
			_ => string.Empty, 
		};
	}

	internal static byte[] GetHashFromStreamHash(string hexStr, byte hashWanted)
	{
		if (string.IsNullOrWhiteSpace(hexStr))
		{
			return null;
		}
		return GetHashFromStreamHash(SPUtility.HexStringToByteArray(hexStr), hashWanted);
	}

	internal static byte[] GetHashFromStreamHash(byte[] bytes, byte hashWanted)
	{
		if ((hashWanted == 0 && SPFarm.CheckFlag(ServerDebugFlags.DisableSha1Hash)) || (hashWanted == 2 && SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash)))
		{
			return null;
		}
		if (bytes == null)
		{
			ULS.SendTraceTag(9240971u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Monitorable, "SPFile.GetHashFromStreamHash: bytes is null. hashWanted:[{0}] is not available.", hashWanted);
			return null;
		}
		int num = 0;
		while (num < bytes.Length)
		{
			switch (bytes[num])
			{
			case 0:
				if (hashWanted == 0)
				{
					if (num + 21 > bytes.Length)
					{
						throw new InvalidOperationException();
					}
					byte[] array2 = new byte[20];
					Array.ConstrainedCopy(bytes, num + 1, array2, 0, 20);
					return array2;
				}
				num += 21;
				break;
			case 1:
				num += 21;
				break;
			case 2:
				if (hashWanted == 2)
				{
					if (num + 20 + 1 > bytes.Length)
					{
						throw new InvalidOperationException();
					}
					byte[] array = new byte[20];
					Array.ConstrainedCopy(bytes, num + 1, array, 0, 20);
					return array;
				}
				num += 21;
				break;
			default:
				return null;
			}
		}
		ULS.SendTraceTag(6410509u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Monitorable, "SPFile.GetHashFromStreamHash failed to get hash. hashWanted:[{0}]", hashWanted);
		return null;
	}

	internal static byte[] GenerateSha1Hash(Stream stm)
	{
		byte[] array = new byte[21];
		array[0] = 0;
		using SHA1 sHA = SHA1.Create();
		Array.ConstrainedCopy(sHA.ComputeHash(stm), 0, array, 1, 20);
		return array;
	}

	internal void UpdateVirusInfo(SPVirusCheckStatus status, string message, int vendorId, byte[] virusInfoEx)
	{
		try
		{
			long nextBSN = NextBSN;
			ULS.SendTraceTag(2428935u, ULSCat.msoulscat_WSS_Files, (SPAntivirusSettings.HResultFromStatus(status) != 0) ? ULSTraceLevel.Medium : ULSTraceLevel.Verbose, "Virus status for UpdateVirusInfo({0}): {1}", Url, status);
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_UpdateVirusInfo(Web.Site.ID, UniqueId, (byte)Level, DocVersion, nextBSN, 1L, (byte)StreamSchema, vendorId, (byte)status, message, virusInfoEx, false, (int)Length);
			Web.Site.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw SPException.FromWin32(sPSqlCommand.ReturnValue);
			}
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InternalInterface)]
	void ISPFileSyncObject.Update(string matchingETag, Guid originatorId, out string newETag)
	{
		UpdateInternalCore(migrationSemantics: false, systemUpdate: false, useIncomingLastModifiedTime: true, matchingETag, null, out newETag, originatorId);
	}

	/// <summary>Updates the database with changes that are made to the file.</summary>
	[ClientCallable]
	public void Update()
	{
		UpdateInternal(migrationSemantics: false);
	}

	internal void UpdateInternal(bool migrationSemantics, bool reGhost = false, string checkLockId = null)
	{
		string newETag = null;
		UpdateInternalCore(migrationSemantics, reGhost, useIncomingLastModifiedTime: false, null, checkLockId, out newETag);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal void SystemUpdate(string eTag, bool incrementItemVersion)
	{
		UpdateInternalCore(migrationSemantics: true, systemUpdate: true, useIncomingLastModifiedTime: false, eTag, null, out var _, default(Guid), incrementItemVersion);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal void UpdateInternalCore(bool migrationSemantics, bool systemUpdate, bool useIncomingLastModifiedTime, string matchingETag, string checkLockId, out string newETag, Guid originatorId = default(Guid), bool incrementItemVersion = true)
	{
		newETag = null;
		if (m_htProperties == null)
		{
			return;
		}
		byte piLevel = 0;
		try
		{
			SPUtility.UpdateArrayFromHashtable(ref m_PropertyArray, m_htProperties);
			Web.Request.UpdateFileOrFolderProperties(Web.Url, Url, checkLockId, m_PropertyArray, migrationSemantics, systemUpdate, useIncomingLastModifiedTime, incrementItemVersion, matchingETag, ref originatorId, out newETag, out piLevel);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			if (piLevel == 0)
			{
				m_iLevel = null;
			}
			else
			{
				m_iLevel = (SPFileLevel)piLevel;
			}
			DirtyThisFileObject();
		}
	}

	private void EnsureParentFileCollection()
	{
		if (m_Files == null)
		{
			m_Files = ParentFolder.Files;
			m_Index = m_Files[Url].m_Index;
		}
	}

	/// <summary>Returns the URL for the file based on the site or subsite URL.</summary>
	/// <returns>A string that contains the URL.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Url;
	}

	/// <summary>Moves the file to the destination URL but does not overwrite an existing file of the same name.</summary>
	/// <param name="newUrl">A string that specifies the destination URL.</param>
	public void MoveTo(string newUrl)
	{
		MoveCopyInternal(newUrl, (MoveUrlFlags)0, requireWebFilePermission: true, null, Guid.Empty, out var _);
	}

	/// <summary>Moves the file to the destination URL but overwrites an existing file of the same name only if <paramref name="bOverwrite" /> is true.</summary>
	/// <param name="newUrl">A string that contains the destination URL.</param>
	/// <param name="bOverWrite">true to overwrite an existing file of the same name; otherwise, false.</param>
	public void MoveTo(string newUrl, bool bOverWrite)
	{
		MoveCopyInternal(newUrl, bOverWrite ? MoveUrlFlags.Overwrite : ((MoveUrlFlags)0), requireWebFilePermission: true, null, Guid.Empty, out var _);
	}

	/// <summary>Moves the file to the specified destination URL based on the type of operation that is specified.</summary>
	/// <param name="newUrl">A string that specifies the destination URL.</param>
	/// <param name="flags"></param>
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(SPFileLockException), ErrorCode = -2147024729, Condition = "The file is not locked")]
	[ClientCallable]
	public void MoveTo([ClientCallableConstraint(FixedId = "10", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "11", Type = ClientCallableConstraintType.RelativeOrAbsoluteUrl)] string newUrl, [ClientCallableConstraint(FixedId = "12", Type = ClientCallableConstraintType.Custom, Value = "MUST be MoveOperations.Overwrite OR MoveOperations.AllowBrokenThickets")] SPMoveOperations flags)
	{
		if (flags != (flags & (SPMoveOperations.Overwrite | SPMoveOperations.AllowBrokenThickets)))
		{
			ULS.SendTraceTag(943221626u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "Unknown flag passed to SPFile.MoveTo. {0}", SPUtility.StackTraceString(1));
			throw SPUtility.GetStandardArgumentException("flags");
		}
		MoveCopyInternal(newUrl, (MoveUrlFlags)flags, requireWebFilePermission: true, null, Guid.Empty, out var _);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void MoveTo(string newUrl, SPMoveOperations flags, bool requireWebFilePermission)
	{
		if (flags != (flags & (SPMoveOperations.Overwrite | SPMoveOperations.AllowBrokenThickets | SPMoveOperations.BypassApprovePermission)))
		{
			ULS.SendTraceTag(1701590135u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "Unknown flag passed to SPFile.MoveTo. {0}", SPUtility.StackTraceString(1));
			throw SPUtility.GetStandardArgumentException("flags");
		}
		MoveCopyInternal(newUrl, (MoveUrlFlags)flags, requireWebFilePermission, null, Guid.Empty, out var _);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InternalInterface)]
	void ISPFileSyncObject.MoveTo(string newUrl, string etagMatch, Guid originatorId, out string newETag)
	{
		MoveCopyInternal(newUrl, (MoveUrlFlags)0, requireWebFilePermission: true, etagMatch, originatorId, out newETag);
	}

	/// <summary>Copies the file to the destination URL but does not overwrite an existing file of the same name.</summary>
	/// <param name="strNewUrl">A string that specifies the destination URL.</param>
	public void CopyTo(string strNewUrl)
	{
		MoveCopyInternal(strNewUrl, MoveUrlFlags.IsCopy, requireWebFilePermission: true, null, Guid.Empty, out var _);
	}

	/// <summary>Copies the file to the destination URL but overwrites an existing file of the same name only if <paramref name="bOverwrite" /> is true.</summary>
	/// <param name="strNewUrl">A string that specifies the destination URL.</param>
	/// <param name="bOverWrite">true to overwrite a file of the same name; otherwise false.</param>
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(SPFileLockException), ErrorCode = -2147024729, Condition = "The file is not locked")]
	[ClientCallable]
	public void CopyTo([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(Type = ClientCallableConstraintType.RelativeOrAbsoluteUrl)] string strNewUrl, bool bOverWrite)
	{
		MoveCopyInternal(strNewUrl, (MoveUrlFlags)(2 | (bOverWrite ? 1 : 0)), requireWebFilePermission: true, null, Guid.Empty, out var _);
	}

	internal void CopyToFormsDir(string strNewUrl, bool keepNewerDestination)
	{
		MoveUrlFlags moveUrlFlags = (MoveUrlFlags)7;
		if (keepNewerDestination)
		{
			moveUrlFlags |= MoveUrlFlags.OverwriteIfNewer;
		}
		MoveCopyInternal(strNewUrl, moveUrlFlags, requireWebFilePermission: true, null, Guid.Empty, out var _);
	}

	private void MoveCopyInternal(string strNewUrl, MoveUrlFlags grf, bool requireWebFilePermission, string etagMatch, Guid originatorId, out string newETag)
	{
		string webRelativeUrlFromUrl = Web.GetWebRelativeUrlFromUrl(strNewUrl);
		bool flag = (grf & MoveUrlFlags.IsCopy) != 0;
		bool flag2 = (grf & MoveUrlFlags.BypassApprovePermission) != 0;
		newETag = null;
		grf &= (MoveUrlFlags)(-65);
		if (requireWebFilePermission)
		{
			grf |= MoveUrlFlags.RequireWebFilePermission;
		}
		if (!flag && flag2)
		{
			SPListItem sPListItem = ((m_Item == null) ? Web.GetItem(Url, true, false, false, "_Level") : Item);
			if (sPListItem != null && !sPListItem.HasPublishedVersion)
			{
				grf |= MoveUrlFlags.BypassApprovePermission;
			}
		}
		string strWebRelativeUrl = m_strWebRelativeUrl;
		try
		{
			Web.Request.MoveUrl(Web.Url, Url, webRelativeUrlFromUrl, grf, etagMatch, ref originatorId, out newETag);
			if (!flag)
			{
				m_strWebRelativeUrl = webRelativeUrlFromUrl;
				m_uniqueId = Guid.Empty;
			}
		}
		catch (Exception ex)
		{
			if (!(ex is SPException { ErrorCode: -2130575257 }) || (grf & MoveUrlFlags.OverwriteIfNewer) == 0)
			{
				throw MakeException(ex);
			}
		}
		finally
		{
			m_iLevel = null;
			if (!flag)
			{
				DirtyFileCollection();
			}
			else
			{
				DirtyThisFileObject();
			}
		}
		WriteFileActivityLog(this, flag ? "FileCopied" : "FileMoved", strWebRelativeUrl);
	}

	/// <param name="additionalInformation"></param>
	public OfficialFileResult SendToOfficialFile(out string additionalInformation)
	{
		additionalInformation = null;
		return SendToOfficialFile((string)Item[SPBuiltInFieldId.ContentType], out additionalInformation);
	}

	/// <param name="recordSeries"></param>
	/// <param name="additionalInformation"></param>
	public OfficialFileResult SendToOfficialFile(string recordSeries, out string additionalInformation)
	{
		return SendToOfficialFile(recordSeries, null, null, string.Empty, SPOfficialFileSubmissionMode.Manual, out additionalInformation);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public OfficialFileResult SendToOfficialFile(string recordSeries, SPOfficialFileHost targetHost, string submitterEmail, SPOfficialFileSubmissionMode submissionMode, out string additionalInformation)
	{
		using (new SPMonitoredScope("Official File Sender", uint.MaxValue, new SPSqlQueryCounter(100)))
		{
			return SendToOfficialFile(recordSeries, targetHost, null, submitterEmail, submissionMode, out additionalInformation);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public OfficialFileResult SendToOfficialFile(string recordSeries, SPOfficialFileHost targetHost, RecordsRepositoryProperty[] rgofp, string submitterEmail, SPOfficialFileSubmissionMode submissionMode, out string additionalInformation)
	{
		string strRecordSeries = (string.IsNullOrEmpty(recordSeries) ? ((string)Item[SPBuiltInFieldId.ContentType]) : recordSeries);
		return OfficialFile.SubmitFile(this, strRecordSeries, rgofp, out additionalInformation, targetHost, submitterEmail, submissionMode);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static OfficialFileResult SendToOfficialFile(SPWeb web, Uri objectUrl, byte[] rgbFile, RecordsRepositoryProperty[] rgofp, string recordSeries, Uri destinationUrl, string submitterEmail, SPOfficialFileSubmissionMode submissionMode, CustomFileSubmissionPostProcessing customProcessor, out string additionalInformation)
	{
		if (destinationUrl == null)
		{
			throw SPUtility.GetStandardArgumentNullException("destinationUrl");
		}
		SPOfficialFileHost sPOfficialFileHost = new SPOfficialFileHost(bCreateUniqueId: false);
		sPOfficialFileHost.OfficialFileUrl = destinationUrl;
		sPOfficialFileHost.Action = SPOfficialFileAction.Copy;
		return OfficialFile.SubmitFile(web, objectUrl, rgbFile, rgofp, recordSeries, out additionalInformation, sPOfficialFileHost, submitterEmail, customProcessor);
	}

	/// <summary>Replaces all instances in the file of a specified link with a new link.</summary>
	/// <param name="oldUrl">A string that contains the absolute URL to be replaced.</param>
	/// <param name="newUrl">A string that contains the absolute URL with which to replace the old URL.</param>
	public void ReplaceLink(string oldUrl, string newUrl)
	{
		try
		{
			Web.Request.PatchUrl(Web.Url, Url, oldUrl, newUrl, 0);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject();
		}
	}

	/// <summary>Opens the file in binary format.</summary>
	/// <returns>A byte array that contains the file content.</returns>
	public byte[] OpenBinary()
	{
		return OpenBinary(SPOpenBinaryOptions.None);
	}

	/// <summary>Opens the specified file as a byte array and specifies options that control how the file opens.</summary>
	/// <returns>Returns a byte array that contains the file content.</returns>
	/// <param name="openOptions">Passes in the value specified from the <see cref="T:Microsoft.SharePoint.SPOpenBinaryOptions" />  enumeration. </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public byte[] OpenBinary(SPOpenBinaryOptions openOptions)
	{
		if (m_FileBuffer == null)
		{
			string etagNew;
			string contentTagNew;
			using Stream stream = GetFileStream((OpenBinaryFlags)openOptions, null, out etagNew, out contentTagNew);
			m_FileBuffer = new byte[stream.Length];
			int val = m_FileBuffer.Length;
			int num = 0;
			int num2;
			do
			{
				num2 = stream.Read(m_FileBuffer, num, Math.Min(val, m_FileBuffer.Length - num));
				num += num2;
			}
			while (num2 > 0 && num < m_FileBuffer.Length);
		}
		return m_FileBuffer;
	}

	public bool CanOpenFile(bool checkCanGetFileSource)
	{
		string eTag;
		return CanOpenFile(checkCanGetFileSource, out eTag);
	}

	public bool CanOpenFile(bool checkCanGetFileSource, out string eTag)
	{
		eTag = null;
		bool result = false;
		OpenBinaryFlags openBinaryFlags = OpenBinaryFlags.OpenBinaryFlags_CheckPermissionOnly;
		if (!checkCanGetFileSource)
		{
			openBinaryFlags |= OpenBinaryFlags.OpenBinaryFlags_CheckHttpGetPermission;
		}
		using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
		{
			try
			{
				string etagNew;
				string contentTagNew;
				using (GetFileStream(openBinaryFlags, null, out etagNew, out contentTagNew))
				{
					result = true;
				}
				eTag = etagNew;
			}
			catch (UnauthorizedAccessException)
			{
				result = false;
			}
		}
		return result;
	}

	/// <summary>Opens the file as a stream.</summary>
	/// <returns>A System.IO.Stream object that represents the file.</returns>
	[ClientCallableMethod(OperationType = OperationType.Read, ClientLibraryTargets = (ClientLibraryTargets.DotNetFramework | ClientLibraryTargets.Silverlight | ClientLibraryTargets.RESTful))]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public Stream OpenBinaryStream()
	{
		return OpenBinaryStream(SPOpenBinaryOptions.None);
	}

	/// <summary>Opens the specified file as a stream and specifies options that control how the file opens.</summary>
	/// <returns>A System.IO.Stream object that represents the file.</returns>
	/// <param name="openOptions">Passes in the value specified from the <see cref="T:Microsoft.SharePoint.SPOpenBinaryOptions" />  enumeration. </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public Stream OpenBinaryStream(SPOpenBinaryOptions openOptions)
	{
		string etagNew;
		return OpenBinaryStream(openOptions, null, out etagNew);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public Stream OpenBinaryStream(SPOpenBinaryOptions openOptions, string etagNotMatch, out string etagNew)
	{
		string contentTagNew;
		return OpenBinaryStream(openOptions, etagNotMatch, out etagNew, out contentTagNew);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public Stream OpenBinaryStream(SPOpenBinaryOptions openOptions, string etagNotMatch, out string etagNew, out string contentTagNew)
	{
		using (SPMonitoredScopeFactory.Create(0u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "SPFile.OpenBinaryStream"))
		{
			Stream fileStream = GetFileStream((OpenBinaryFlags)openOptions, etagNotMatch, out etagNew, out contentTagNew);
			WriteFileActivityLog(this, "FileViewed", null);
			return fileStream;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	internal void OpenBinaryStream(SPOpenBinaryOptions openOptions, string etagNotMatch, SPFileStreamManager spMgr, out string etagNew, out string contentTagNew)
	{
		GetFileStream(Web, Url, (SPFileLevel)0, (OpenBinaryFlags)openOptions, etagNotMatch, spMgr, out etagNew, out contentTagNew, out var _);
		WriteFileActivityLog(this, "FileViewed", null);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public Stream OpenBinaryStream(SPOpenBinaryOptions openOptions, string etagNotMatch, SPFileRightsManagementSettings fileRightsManagementSettings, out string etagNew, out string contentTagNew)
	{
		SPFileInfo fileprops;
		Stream fileStream = GetFileStream(Web, Url, (SPFileLevel)0, (OpenBinaryFlags)openOptions, etagNotMatch, null, fileRightsManagementSettings, out etagNew, out contentTagNew, out fileprops);
		WriteFileActivityLog(this, "FileViewed", null);
		return fileStream;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal Stream OpenBinaryStream(SPOpenBinaryOptions openOptions, bool throwOnVirusFound, out SPVirusCheckStatus virusCheckStatus, out string virusCheckMessage)
	{
		string etagNew;
		string contentTagNew;
		SPFileInfo fileprops;
		Stream fileStream = GetFileStream(Web, Url, (SPFileLevel)0, (OpenBinaryFlags)openOptions, null, null, null, throwOnVirusFound, out virusCheckStatus, out virusCheckMessage, out etagNew, out contentTagNew, out fileprops);
		WriteFileActivityLog(this, "FileViewed", null);
		return fileStream;
	}

	/// <summary>Saves the file in binary format based on the specified byte array.</summary>
	/// <param name="file"></param>
	public void SaveBinary(byte[] file)
	{
		using Stream file2 = new MemoryStream(file);
		SaveBinary(file2, checkRequiredFields: false, createVersion: false, null, null, null, out var _);
	}

	/// <summary>Saves the file in binary format based on the specified stream.</summary>
	/// <param name="file"></param>
	[ClientCallableMethod(Name = "SaveBinaryStream", ClientLibraryTargets = ClientLibraryTargets.RESTful)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void SaveBinary(Stream file)
	{
		SaveBinary(file, checkRequiredFields: false, createVersion: false, null, null, null, out var _);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void SaveBinary(Stream file, SPFileSaveBinaryParameters parameters)
	{
		if (parameters == null)
		{
			parameters = new SPFileSaveBinaryParameters();
		}
		if (parameters.CellStoragePartitionsToDelete != null)
		{
			int count = parameters.CellStoragePartitionsToDelete.Count;
			if (count > 0)
			{
				parameters.FragmentPartitionsToDelete = new SPFileFragmentPartition[count];
				SPFileFragmentManager fileFragmentManager = FileFragmentManager;
				for (int i = 0; i < count; i++)
				{
					parameters.FragmentPartitionsToDelete[i] = fileFragmentManager.GetFileFragmentPartition(parameters.CellStoragePartitionsToDelete[i]);
				}
			}
			else
			{
				parameters.FragmentPartitionsToDelete = new SPFileFragmentPartition[1];
				parameters.FragmentPartitionsToDelete[0] = new SPFileFragmentPartition(new byte[1] { 255 });
			}
		}
		string text = null;
		if (parameters.PartitionsToDelete != null)
		{
			text = string.Empty;
			foreach (string item in parameters.PartitionsToDelete)
			{
				if (text.Length != 0)
				{
					text += ",";
				}
				text += SPFileStreamStore.PartitionMapping[item].ToString(CultureInfo.InvariantCulture);
			}
		}
		SaveBinaryInternal(file, parameters.FileSizeToSave, parameters.FileStreamManager, parameters.IsBackgroundSave, parameters.CheckInComment, parameters.CheckRequiredFields, parameters.AutoCheckoutOnInvalidData, parameters.IsMigrate, parameters.IsPublish, parameters.CreateVersion, parameters.LockIdMatch, parameters.ModifiedBy, parameters.TimeLastModified, parameters.Properties, parameters.FragmentPartitionToCheck, parameters.FragmentIdToCheck, parameters.FragmentPartitionsToDelete, text, parameters.FileFormatMetaInfo, parameters.ETagMatch, parameters.SyncUpdate, parameters.NewLockType, parameters.NewLockId, parameters.NewLockTimeout, parameters.RefreshLock, parameters.RequireWebFilePermissions, parameters.FailIfRequiredCheckout, parameters.ValidateRequiredFields, parameters.NewDocId, parameters.BypassMaximumFileSizeCheck, parameters.BypassSiteQuotaCheck, parameters.BypassVirusScan, parameters.NewVirusStatus, parameters.NewVirusVendorId, parameters.NewVirusInfo, parameters.NewVirusInfoEx, parameters.UseTimeLastModified, parameters.RecalculateHash, parameters.PersistBITSStreamInfo, parameters.BITSSessionId, parameters.OriginatorId, out var virusCheckStatus, out var virusCheckMessage, out var etagReturn, out var ignoredRequiredProps, out var fileProps);
		parameters.OutVirusCheckStatus = virusCheckStatus;
		parameters.OutVirusCheckMessage = virusCheckMessage;
		parameters.OutETagNew = etagReturn;
		parameters.OutIgnoredRequiredProperties = ignoredRequiredProps;
		parameters.OutNextBSN = fileProps.nextBSN;
		parameters.OutBITSStreamInfo = (string.IsNullOrEmpty(fileProps.strBITSInfo) ? null : SPFileBITSStreamInfo.FromString(fileProps.strBITSInfo));
		if (parameters.ThrowOnVirusFound)
		{
			int num = SPAntivirusSettings.HResultFromStatus(virusCheckStatus);
			if (num != 0)
			{
				throw new SPException(SPResource.GetString("FileScanErrorWithInfo", virusCheckMessage), num);
			}
		}
	}

	/// <summary>Saves the file in binary format based on the specified byte array and a Boolean value that specifies whether to check required fields.</summary>
	/// <param name="file"></param>
	/// <param name="checkRequiredFields">true to check required fields when saving the file; otherwise, false.</param>
	public void SaveBinary(byte[] file, bool checkRequiredFields)
	{
		using Stream file2 = new MemoryStream(file);
		SaveBinary(file2, checkRequiredFields, createVersion: false, null, null, null, out var _);
	}

	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful, ResourceUsageHints = ResourceUsageHints.LongOperation)]
	internal void SaveBinary([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPFileSaveBinaryInformation parameters)
	{
		if (parameters == null)
		{
			throw new ArgumentNullException("parameters");
		}
		if (parameters.Content == null && parameters.ContentStream == null)
		{
			throw new ArgumentException("Either paramegers.Content or parameters.ContentStream cannot be null.");
		}
		bool checkRequiredFields = parameters.CheckRequiredFields;
		string eTag = parameters.ETag;
		Stream stream = ((parameters.ContentStream == null) ? new MemoryStream(parameters.Content) : parameters.ContentStream);
		using (stream)
		{
			SaveBinary(stream, checkRequiredFields, createVersion: false, eTag, null, null, out var _);
		}
		if (parameters.FieldValues == null || parameters.FieldValues.Count <= 0)
		{
			return;
		}
		SPListItem listItemAllFields = ListItemAllFields;
		foreach (string key in parameters.FieldValues.Keys)
		{
			object value = parameters.FieldValues[key];
			listItemAllFields[key] = value;
		}
		listItemAllFields.UpdateOverwriteVersion();
	}

	/// <summary>Saves the file in binary format based on the specified stream and a Boolean value that specifies whether to check required fields.</summary>
	/// <param name="file"></param>
	/// <param name="checkRequiredFields">true to check required fields when saving the file; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void SaveBinary(Stream file, bool checkRequiredFields)
	{
		SaveBinary(file, checkRequiredFields, createVersion: false, null, null, null, out var _);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void SaveBinary(Stream file, bool checkRequiredFields, bool createVersion, string etagMatch, string lockIdMatch, Stream fileFormatMetaInfo, out string etagNew)
	{
		SaveBinary(file, checkRequiredFields, createVersion, etagMatch, lockIdMatch, fileFormatMetaInfo, requireWebFilePermissions: true, out etagNew);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void SaveBinary(Stream file, bool checkRequiredFields, bool createVersion, string etagMatch, string lockIdMatch, Stream fileFormatMetaInfo, bool requireWebFilePermissions, out string etagNew)
	{
		SPFileSaveBinaryParameters sPFileSaveBinaryParameters = new SPFileSaveBinaryParameters();
		sPFileSaveBinaryParameters.CheckRequiredFields = checkRequiredFields;
		sPFileSaveBinaryParameters.AutoCheckoutOnInvalidData = false;
		sPFileSaveBinaryParameters.CreateVersion = createVersion;
		sPFileSaveBinaryParameters.LockIdMatch = lockIdMatch;
		sPFileSaveBinaryParameters.FileFormatMetaInfo = fileFormatMetaInfo;
		sPFileSaveBinaryParameters.ETagMatch = etagMatch;
		sPFileSaveBinaryParameters.RequireWebFilePermissions = requireWebFilePermissions;
		sPFileSaveBinaryParameters.ValidateRequiredFields = false;
		sPFileSaveBinaryParameters.ThrowOnVirusFound = true;
		SaveBinary(file, sPFileSaveBinaryParameters);
		etagNew = sPFileSaveBinaryParameters.OutETagNew;
	}

	private void SaveBinaryInternal(Stream file, long fileSizeToSave, SPFileStreamManager spmgr, bool isBackgroundSave, string checkInComment, bool checkRequiredFields, bool autoCheckoutOnInvalidData, bool bIsMigrate, bool bIsPublish, bool bForceCreateVersion, string lockIdMatch, SPUser modifiedBy, DateTime timeLastModified, object varProperties, SPFileFragmentPartition partitionToCheck, SPFileFragmentId fragmentIdToCheck, SPFileFragmentPartition[] fragPartitionsToDelete, string csvPartsToDelete, Stream formatMetadata, string etagToMatch, bool bSyncUpdate, SPLockType lockType, string lockId, TimeSpan lockTimeout, bool refreshLock, bool requireWebFilePermissions, bool failIfRequiredCheckout, bool validateReqFields, Guid newDocId, bool bypassMaxFileCheck, bool bypassQuotaCheck, bool bypassVirusScan, SPVirusCheckStatus newVirusStatus, int newVirusVendorId, string newVirusInfo, byte[] newVirusInfoEx, bool bUseTimeLastModified, bool recalculateHash, bool persistBITSInfo, Guid BITSSessionId, Guid originatorId, out SPVirusCheckStatus virusCheckStatus, out string virusCheckMessage, out string etagReturn, out bool ignoredRequiredProps, out SPFileInfo fileProps)
	{
		SPFileStream outStream = null;
		SPFileStream sPFileStream = null;
		etagReturn = null;
		byte piLevel = 0;
		ignoredRequiredProps = false;
		if (file == null && spmgr == null)
		{
			throw SPUtility.GetStandardArgumentNullException("file");
		}
		if (checkInComment == null)
		{
			checkInComment = string.Empty;
		}
		long num = 1L;
		if (bIsMigrate)
		{
			num |= 8;
			if (bIsPublish)
			{
				num |= 0x10;
			}
		}
		else
		{
			if (checkRequiredFields)
			{
				num |= 0x200000;
			}
			if (autoCheckoutOnInvalidData)
			{
				num |= 0x10000000;
			}
		}
		if (bForceCreateVersion)
		{
			num |= 0x1000;
		}
		if (bSyncUpdate)
		{
			num |= 0x20000000;
		}
		if (!requireWebFilePermissions)
		{
			num |= int.MinValue;
		}
		if (failIfRequiredCheckout)
		{
			num |= 4;
		}
		if (bUseTimeLastModified)
		{
			num |= 0x20;
		}
		if (recalculateHash && !SPFarm.CheckFlag(ServerDebugFlags.DisableRecalculateHash))
		{
			num |= 0x1000000000L;
		}
		if (isBackgroundSave)
		{
			num |= 0x100000000L;
		}
		if (bypassMaxFileCheck)
		{
			num |= 0x200000000L;
		}
		if (bypassQuotaCheck)
		{
			num |= 0x400000000L;
		}
		if (bypassVirusScan)
		{
			num |= 0x800000000L;
		}
		if (persistBITSInfo)
		{
			num |= 0x2000000000L;
		}
		try
		{
			Microsoft.SharePoint.CoordinatedStreamBuffer.ILockBytes lockBytes = null;
			long num2 = -1L;
			if (file != null)
			{
				if (CloneStreamIfNeeded(Web, file, fileSizeToSave, out outStream))
				{
					lockBytes = outStream.LockBytes;
					num2 = outStream.Length;
				}
				else
				{
					Bytes bytes = new BytesFromStream(file);
					lockBytes = new LockBytesFromBytes(bytes);
					num2 = bytes.Length;
				}
			}
			sPFileStream = ((formatMetadata != null) ? CloneUnknownStreamToSPFileStream(Web, formatMetadata) : null);
			if (PropertiesInitialized)
			{
				SendTrace(ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium);
			}
			SPFileSaveParams sfsp = new SPFileSaveParams
			{
				PutFileOpt = num,
				bstrCreatedBy = null,
				bstrModifiedBy = modifiedBy?.LoginName,
				iCreatedByID = 0,
				iModifiedByID = (modifiedBy?.ID ?? 0),
				varTimeCreated = null,
				varTimeLastModified = ((timeLastModified == DateTime.MinValue) ? null : ((object)(ulong)timeLastModified.Ticks)),
				varProperties = varProperties,
				bstrCheckinComment = checkInComment,
				bstrLockIdMatch = lockIdMatch,
				bstrEtagToMatch = etagToMatch,
				lockType = (int)lockType,
				lockId = lockId,
				minutes = (int)lockTimeout.TotalMinutes,
				fRefreshLock = (refreshLock ? 1 : 0),
				bValidateReqFields = (validateReqFields ? 1 : 0),
				gNewDocId = newDocId,
				PartitionsToDelete = csvPartsToDelete,
				PartitionIdToCheck = ((partitionToCheck == null) ? byte.MaxValue : partitionToCheck.privateToByte()),
				FileFragmentPartitionsToDelete = ((fragPartitionsToDelete == null) ? null : SPFileFragmentPartition.ArrayToString(fragPartitionsToDelete)),
				FileFragmentIdToCheck = ((fragmentIdToCheck == null) ? (-1) : fragmentIdToCheck.privateToInt64()),
				virusStatus = (byte)newVirusStatus,
				VirusVendorId = newVirusVendorId,
				VirusInfo = newVirusInfo,
				VirusInfoEx = newVirusInfoEx,
				BITSSessionId = BITSSessionId,
				OriginatorId = originatorId
			};
			Web.Request.PutFile(Web.Url, Url, (file != null) ? lockBytes : null, (file != null) ? num2 : spmgr.OutputLength, spmgr, sPFileStream?.LockBytes, sfsp, out fileProps, out var pdwVirusCheckStatus, out virusCheckMessage, out etagReturn, out piLevel, out var pbIgnoredReqProps);
			ignoredRequiredProps = ((pbIgnoredReqProps != 0) ? true : false);
			virusCheckStatus = (SPVirusCheckStatus)pdwVirusCheckStatus;
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			outStream?.Close();
			sPFileStream?.Close();
			if (piLevel == 0)
			{
				m_iLevel = null;
			}
			else
			{
				m_iLevel = (SPFileLevel)piLevel;
			}
			DirtyThisFileObject();
		}
		ShortcutLinkUtilities.UpdateIfShortcutLink(this);
	}

	internal void Dirty()
	{
		DirtyThisFileObject();
	}

	private void DirtyFileCollection()
	{
		try
		{
			if (m_Files != null)
			{
				m_Files.SetParentFolderAsDirty();
				m_Files = null;
				m_Index = -1;
			}
		}
		finally
		{
			DirtyThisFileObject();
		}
	}

	private void DirtyThisFileObject()
	{
		DirtyThisFileObject(forLocking: false);
	}

	private void DirtyThisFileObject(bool forLocking)
	{
		if (m_Files != null)
		{
			m_Files.Folder.m_Files[1, m_Index] = m_Files.Folder.m_Files;
		}
		if (m_FileVersions != null)
		{
			m_FileVersions.Dirty();
		}
		m_PropertyArray = null;
		m_htProperties = null;
		m_Item = null;
		if (!forLocking)
		{
			DirtyStaticProperties();
		}
		m_strIconUrl = null;
		m_FileBuffer = null;
		m_doclib = null;
		m_docLibGuid = Guid.Empty;
		m_auditMask = null;
		if (m_lcp != null)
		{
			m_lcp.Dirty();
		}
		if (m_FileVersions != null)
		{
			m_FileVersions.Dirty();
		}
	}

	internal Stream GetFileStream(OpenBinaryFlags openOptions, string etagNotMatch, out string etagNew, out string contentTagNew)
	{
		SPFileInfo fileprops;
		return GetFileStream(Web, Url, (SPFileLevel)0, openOptions, etagNotMatch, null, null, out etagNew, out contentTagNew, out fileprops);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal void GenerateAndGetHashes(out byte[] sha1Hash, out byte[] xorHash, out string etagNew, out string contentTagNew, out long streamLength, bool force = false)
	{
		OpenBinaryFlags openBinaryFlags = (OpenBinaryFlags)258;
		if (!SPFarm.CheckFlag(ServerDebugFlags.DisableRecalculateHash))
		{
			openBinaryFlags |= OpenBinaryFlags.OpenBinaryFlags_RecalculateHash;
		}
		else
		{
			ULS.SendTraceTag(6410510u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "ServerDebugFlags.DisableRecalculateHash is on");
		}
		if (force)
		{
			openBinaryFlags |= OpenBinaryFlags.OpenBinaryFlags_ForceRecalculateHash;
		}
		SPFileInfo fileprops;
		using (Stream stream = GetFileStream(Web, Url, (SPFileLevel)0, openBinaryFlags, null, null, null, out etagNew, out contentTagNew, out fileprops))
		{
			streamLength = stream.Length;
		}
		xorHash = GetHashFromStreamHash(fileprops.hexStrStreamHash, 2);
		sha1Hash = GetHashFromStreamHash(fileprops.hexStrStreamHash, 0);
	}

	internal static Stream GetFileStream(SPWeb web, string fileUrl, SPFileLevel level, OpenBinaryFlags openOptions, string etagNotMatch, out string etagNew, out string contentTagNew)
	{
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		SPFileInfo fileprops;
		return GetFileStream(web, fileUrl, level, openOptions, etagNotMatch, null, null, throwOnVirusFound: true, out virusCheckStatus, out virusCheckMessage, out etagNew, out contentTagNew, out fileprops);
	}

	internal static Stream GetFileStream(SPWeb web, string fileUrl, SPFileLevel level, OpenBinaryFlags openOptions, string etagNotMatch, SPFileStreamManager spMgr, out string etagNew, out string contentTagNew, out SPFileInfo fileprops)
	{
		return GetFileStream(web, fileUrl, level, openOptions, etagNotMatch, spMgr, null, out etagNew, out contentTagNew, out fileprops);
	}

	internal static Stream GetFileStream(SPWeb web, string fileUrl, SPFileLevel level, OpenBinaryFlags openOptions, string etagNotMatch, SPFileStreamManager spMgr, SPFileRightsManagementSettings rightsManagementSettings, out string etagNew, out string contentTagNew, out SPFileInfo fileprops)
	{
		SPVirusCheckStatus virusCheckStatus;
		string virusCheckMessage;
		return GetFileStream(web, fileUrl, level, openOptions, etagNotMatch, spMgr, rightsManagementSettings, throwOnVirusFound: true, out virusCheckStatus, out virusCheckMessage, out etagNew, out contentTagNew, out fileprops);
	}

	internal static Stream GetFileStream(SPWeb web, string fileUrl, SPFileLevel level, OpenBinaryFlags openOptions, string etagNotMatch, SPFileStreamManager spMgr, SPFileRightsManagementSettings rightsManagementSettings, bool throwOnVirusFound, out SPVirusCheckStatus virusCheckStatus, out string virusCheckMessage, out string etagNew, out string contentTagNew, out SPFileInfo fileprops)
	{
		ULS.SendTraceTag(1718105196u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.VerboseEx, "SPFile.GetFileStream: Fetching stream for file {0}. OpenOptions={1}, ETagNotMatch={2}", fileUrl, openOptions, etagNotMatch);
		Stream result = null;
		try
		{
			uint pdwVirusCheckStatus = 0u;
			bool bHonorCustomIrm = false;
			IrmProtectionParams fileIrmSettings = default(IrmProtectionParams);
			if (rightsManagementSettings != null)
			{
				fileIrmSettings = rightsManagementSettings.ConvertToUnmanaged();
				bHonorCustomIrm = true;
			}
			if ((openOptions & OpenBinaryFlags.OpenBinaryFlags_RecalculateHash) != OpenBinaryFlags.OpenBinaryFlags_None && SPFarm.CheckFlag(ServerDebugFlags.DisableRecalculateHash))
			{
				openOptions &= (OpenBinaryFlags)(-2049);
			}
			object fileAsStream = web.Request.GetFileAsStream(web.Url, fileUrl, level != (SPFileLevel)0, (byte)level, openOptions, etagNotMatch, spMgr, bHonorCustomIrm, fileIrmSettings, out pdwVirusCheckStatus, out virusCheckMessage, out etagNew, out contentTagNew, out fileprops);
			virusCheckStatus = (SPVirusCheckStatus)pdwVirusCheckStatus;
			ULS.SendTraceTag(1718105197u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "SPFile.GetFileStream: Fetched stream for file {0}. ETagReturn={1}, ContentTagNew={2}", fileUrl, etagNew, contentTagNew);
			if (throwOnVirusFound)
			{
				int num = SPAntivirusSettings.HResultFromStatusForNative(virusCheckStatus);
				if (num != 0)
				{
					throw new SPException(SPResource.GetString("FileScanErrorWithInfo", virusCheckMessage), num);
				}
			}
			if (fileAsStream != null)
			{
				if (fileAsStream is SPCoordinatedLockBytesBase clbb)
				{
					result = new SPFileStream(clbb, web, readOnly: false);
				}
				else if (fileAsStream is CobaltStream cobaltStream)
				{
					result = new SPFileStream(cobaltStream.GetStream(), web, readOnly: false);
				}
				else
				{
					ULS.SendTraceTag(374288u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "No stream returned");
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6035412u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Exception : {0}", ex.ToString());
			ULS.PerfmonIncrement(PCID.SPFileOpenBinaryStreamFail, 1L);
			throw;
		}
		ULS.PerfmonIncrement(PCID.SPFileOpenBinaryStreamSuccess, 1L);
		return result;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal static Stream GetAnyFileStream(Guid siteId, string fileUrl, Guid docId, byte level, int histVersion, OpenBinaryFlags openOptions, bool throwOnVirusFound, out SPVirusCheckStatus virusStatus, out string virusMessage)
	{
		object obj = null;
		uint pdwVirusCheckStatus;
		using (SPRequest sPRequest = SPFarm.Request)
		{
			obj = sPRequest.GetAnyFileStream(fileUrl, siteId, docId, level, (uint)histVersion, openOptions, out pdwVirusCheckStatus, out virusMessage);
		}
		virusStatus = (SPVirusCheckStatus)pdwVirusCheckStatus;
		if (throwOnVirusFound)
		{
			int num = SPAntivirusSettings.HResultFromStatusForNative(virusStatus);
			if (num != 0)
			{
				throw new SPException(SPResource.GetString("FileScanErrorWithInfo", virusMessage), num);
			}
		}
		if (obj is CobaltStream cobaltStream)
		{
			return cobaltStream.GetStream();
		}
		return null;
	}

	internal static bool CloneStreamIfNeeded(SPWeb web, Stream inputStream, long bytesToSave, out SPFileStream outStream)
	{
		if (inputStream.CanSeek && bytesToSave == -1)
		{
			inputStream.Seek(0L, SeekOrigin.Begin);
			outStream = null;
			return false;
		}
		if (SPUtility.StreamCanStat(inputStream, out var length, out var position) && bytesToSave == -1)
		{
			outStream = CloneStreamToSPFileStream(web, inputStream, length - position);
			return true;
		}
		outStream = CloneStreamToSPFileStream(web, inputStream, bytesToSave);
		return true;
	}

	internal static SPFileStream CloneUnknownStreamToSPFileStream(SPWeb web, Stream inputStream)
	{
		if (inputStream.CanSeek)
		{
			inputStream.Seek(0L, SeekOrigin.Begin);
			return CloneStreamToSPFileStream(web, inputStream, inputStream.Length);
		}
		if (SPUtility.StreamCanStat(inputStream, out var length, out var position))
		{
			return CloneStreamToSPFileStream(web, inputStream, length - position);
		}
		return CloneStreamToSPFileStream(web, inputStream, -1L);
	}

	internal static SPFileStream CloneStreamToSPFileStream(SPWeb web, Stream stream, long bytesToCopy)
	{
		int num = 64320;
		int num2 = (int)bytesToCopy;
		byte[] buffer = new byte[num];
		int num3 = 0;
		SPFileStream sPFileStream = null;
		if (bytesToCopy > (long)web.Site.WebApplication.GetMaxFileSizeForExtensionInBytes(null))
		{
			uint errorCode = 24u;
			int errorCode2 = (int)SPWin32ErrorHelper.HresultFromWin32(errorCode);
			string strMessage = SPResource.GetString("FileTooLargeException");
			throw new SPException(strMessage, errorCode2);
		}
		if (bytesToCopy >= 0)
		{
			if (bytesToCopy < num)
			{
				num = (int)bytesToCopy;
			}
			sPFileStream = new SPFileStream(web, num2);
			int num4;
			do
			{
				num4 = stream.Read(buffer, 0, num);
				sPFileStream.Write(buffer, 0, num4);
				num3 += num4;
			}
			while (num3 < num2 && num4 > 0);
			if (num3 != num2)
			{
				throw new ArgumentOutOfRangeException("bytesToCopy");
			}
			sPFileStream.Seek(0L, SeekOrigin.Begin);
			sPFileStream.Flush();
			return sPFileStream;
		}
		throw new IOException();
	}

	public void DeleteCellStoragePartition(string partitionId)
	{
		if (partitionId == null)
		{
			throw SPUtility.GetStandardArgumentNullException("partitionId");
		}
		SPFileFragmentManager fileFragmentManager = FileFragmentManager;
		fileFragmentManager.DeleteAllFragments(fileFragmentManager.GetFileFragmentPartition(partitionId));
	}

	private Guid DeleteCore(DeleteOp deleteOp, string etagMatch, Guid originatorId)
	{
		try
		{
			Web.Request.DeleteUrl(Web.Url, Url, DeleteFlags.DelFlag_None, etagMatch, (uint)deleteOp, ref originatorId, out var pgDeleteTransactionId);
			return pgDeleteTransactionId;
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			m_iLevel = null;
			DirtyFileCollection();
		}
	}

	/// <summary>Deletes the file object.</summary>
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "5", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		DeleteCore(DeleteOp.Delete, null, Guid.Empty);
	}

	internal void Delete(string etagMatch)
	{
		DeleteCore(DeleteOp.Delete, etagMatch, Guid.Empty);
	}

	/// <summary>Sends the file to the recycle bin.</summary>
	/// <returns>A System.Guid object that identifies the file.</returns>
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "filenotfound", Condition = "File cannot be found.", ErrorType = typeof(FileNotFoundException))]
	[ClientCallableMethod(RemoveThisObjectFromParentCollection = true)]
	public Guid Recycle()
	{
		return DeleteCore(DeleteOp.Recycle, null, Guid.Empty);
	}

	internal void TryRecycle(string etagMatch, Guid originatorId)
	{
		DeleteCore(DeleteOp.TryRecycle, etagMatch, originatorId);
	}

	/// <summary>Returns the file to its original uncustomized state so that its logic becomes cached in memory (also known as "ghosted") rather than stored in the database.</summary>
	public void RevertContentStream()
	{
		SQM.DpIncrementOne(SQMDP.DATAID_REGHOSTPAGE);
		RevertContentStreamInternal();
	}

	internal void RevertContentStreamInternal()
	{
		if (CustomizedPageStatus == SPCustomizedPageStatus.None)
		{
			throw new SPException(SPResource.GetString("FileRevertCustomizedPageNone"));
		}
		if (CustomizedPageStatus == SPCustomizedPageStatus.Uncustomized)
		{
			return;
		}
		string genericSetupPathWithFallback = SPUtility.GetGenericSetupPathWithFallback(Path.Combine("Template", SetupPath));
		new FileIOPermission(FileIOPermissionAccess.Read, genericSetupPathWithFallback).Assert();
		try
		{
			if (!System.IO.File.Exists(genericSetupPathWithFallback))
			{
				ULS.SendTraceTag(2466701u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Error reverting the content stream of the file at {0}. The file specified in the setup path for this file could not be found. The setup path is {1}.", Url, genericSetupPathWithFallback);
				throw new FileNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "FileRevertSetupPathNotFound"));
			}
		}
		finally
		{
			CodeAccessPermission.RevertAssert();
		}
		Hashtable properties = Properties;
		byte piLevel = 0;
		try
		{
			bool bCheckedOut = CheckOutType != SPCheckOutType.None && LockType != SPLockType.None;
			Web.Request.RevertContentStreams(Web.Url, Url, bCheckedOut);
			if (properties != null)
			{
				object o = null;
				SPUtility.UpdateArrayFromHashtable(ref o, properties);
				string pbNewETag = null;
				Guid pgOriginatorId = Guid.Empty;
				Web.Request.UpdateFileOrFolderProperties(Web.Url, Url, null, o, fMigrationSemantics: false, fSystemUpdate: true, fUseIncomingLastModifiedTime: false, fIncrementItemVersion: true, null, ref pgOriginatorId, out pbNewETag, out piLevel);
			}
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			if (piLevel == 0)
			{
				m_iLevel = null;
			}
			else
			{
				m_iLevel = (SPFileLevel)piLevel;
			}
			DirtyThisFileObject();
		}
	}

	public void ConvertLock(SPLockType fromType, SPLockType toType, string fromLockId, string toLockId, TimeSpan newTimeout)
	{
		if (fromType == SPLockType.None || toType == SPLockType.None)
		{
			throw SPFileLockException.MakeGenericException(this, SPFileLockExceptionType.BadLockArguments);
		}
		try
		{
			Web.Request.ConvertFileLock(Web.Url, Url, (int)fromType, (int)toType, fromLockId, toLockId, (int)newTimeout.TotalMinutes);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject(forLocking: true);
		}
	}

	/// <param name="lockType"></param>
	/// <param name="lockId"></param>
	/// <param name="timeout"></param>
	public void Lock(SPLockType lockType, string lockId, TimeSpan timeout)
	{
		if (lockType == SPLockType.None)
		{
			throw SPFileLockException.MakeGenericException(this, SPFileLockExceptionType.BadLockArguments);
		}
		try
		{
			Web.Request.GetFileLock(Web.Url, Url, (int)lockType, lockId, (int)timeout.TotalMinutes);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject(forLocking: true);
		}
	}

	public void RefreshLock(string lockId, TimeSpan timeout)
	{
		try
		{
			Web.Request.RefreshFileLock(Web.Url, Url, lockId, (int)timeout.TotalMinutes);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject(forLocking: true);
		}
	}

	public void ReleaseLock(string lockId)
	{
		try
		{
			Web.Request.ReleaseFileLock(Web.Url, Url, lockId);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject(forLocking: true);
		}
	}

	public void CreateSharedAccessRequest()
	{
		CoauthTransitionTable.Current?.AddDocIdToTransitionTable(UniqueId);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void RemoveSharedAccessRequest()
	{
		CoauthTransitionTable.Current?.RemoveDocIdFromTransitionTable(UniqueId);
	}

	internal void TriggerCoalesceAndUpgrade()
	{
		Roundtrip roundtrip = CobaltApi.CreateNonExecutingRoundtrip();
		QueryChangesRequest queryChangesRequest = roundtrip.QueryChanges();
		queryChangesRequest.Input = new QueryChangesRequest.InputType
		{
			TheFilter = new FilterNot(new FilterAll())
		};
		object context;
		Atom bytes = roundtrip.SerializeInputToProtocol(ProtocolVersion.FssHttpB, out context);
		using (Stream inputStream = new StreamFromBytes(bytes, 0uL))
		{
			Stream stream = SPUtility.ExecuteCobaltRequest(inputStream, this);
			roundtrip.DeserializeOutputFromProtocol(Atom.CreateFromStream(stream), context);
		}
		roundtrip.ThrowIfAnyError();
	}

	private Stream MakeSeekableStream(Stream inputStream)
	{
		if (inputStream.CanSeek)
		{
			return new SPWrapperStream(inputStream, ownStream: false);
		}
		Stream stream = null;
		try
		{
			long length = inputStream.Length;
			stream = SPUtility.CreateCoordinatedStreamBuffer(length);
			inputStream.CopyTo(stream, 60000);
			if (stream.Length != length)
			{
				stream.Dispose();
				ULS.SendTraceTag(7157205u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "SPFile - MakeSeekableStream - Failed to read all advertised bytes from caller [read: {0}, expected: {1}]", stream.Length, length);
				return null;
			}
			stream.Seek(0L, SeekOrigin.Begin);
			return stream;
		}
		catch (Exception ex)
		{
			stream?.Dispose();
			ULS.SendTraceTag(7157206u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Unexpected, "SPFile - MakeSeekableStream throw exception [exception {0}]", ex);
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			return null;
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public Stream ExecuteCobaltRequest(Stream inputStream)
	{
		Stream result = null;
		if (inputStream == null)
		{
			throw SPUtility.GetStandardArgumentNullException("inputStream");
		}
		using (Stream stream = MakeSeekableStream(inputStream))
		{
			if (stream != null)
			{
				result = SPUtility.ExecuteCobaltRequest(stream, this);
			}
		}
		return result;
	}

	/// <summary>Checks the file out of a document library.</summary>
	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPFileCheckOutException), ErrorCode = -2130575306, Condition = "The file is already checked out for editing.")]
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorType = typeof(UnauthorizedAccessException), Condition = "Insufficient permissions to perform operation")]
	[ClientCallable]
	public void CheckOut()
	{
		CheckOut(SPCheckOutType.Online, null);
	}

	/// <summary>Checks out the file from a document library based on a Boolean value that indicates whether to check the file out to the local computer, and that indicates the last date that the file was modified.</summary>
	/// <param name="bCheckOutToLocal"></param>
	/// <param name="lastModified"></param>
	public void CheckOut(bool checkOutToLocal, string lastModifiedDate)
	{
		SPCheckOutType checkOutType = CheckOutType;
		if (checkOutType == SPCheckOutType.None)
		{
			CheckOut(checkOutToLocal ? SPCheckOutType.Offline : SPCheckOutType.Online, lastModifiedDate);
		}
		else
		{
			ConvertCheckOut(checkOutType, checkOutToLocal ? SPCheckOutType.Offline : SPCheckOutType.Online, lastModifiedDate);
		}
	}

	public void CheckOut(SPCheckOutType checkOutType, string lastModifiedDate)
	{
		if (checkOutType == SPCheckOutType.None)
		{
			throw SPFileCheckOutException.MakeGenericException(this, SPFileCheckOutExceptionType.BadCheckOutArguments);
		}
		try
		{
			Web.Request.CheckOutFile(Web.Url, Url, (int)checkOutType, lastModifiedDate);
			m_iLevel = SPFileLevel.Checkout;
			WriteFileActivityLog(this, "FileCheckedOut", null);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject();
		}
	}

	internal void ConvertCheckOut(SPCheckOutType fromType, SPCheckOutType toType, string lastModifiedDate)
	{
		if (fromType == SPCheckOutType.None || toType == SPCheckOutType.None)
		{
			throw SPFileCheckOutException.MakeGenericException(this, SPFileCheckOutExceptionType.BadCheckOutArguments);
		}
		try
		{
			Web.Request.ConvertCheckout(Web.Url, Url, (int)fromType, (int)toType, lastModifiedDate);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			DirtyThisFileObject();
		}
	}

	/// <summary>Undoes the file check-out.</summary>
	[ClientCallable]
	public void UndoCheckOut()
	{
		try
		{
			Web.Request.UncheckOutFile(Web.Url, Url);
			WriteFileActivityLog(this, "FileCheckOutDiscarded", null);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			m_iLevel = null;
			DirtyThisFileObject();
		}
	}

	/// <summary>Checks in the file to a document library based on the specified comment and type of check in to perform.</summary>
	/// <param name="comment">A string that contains a comment about the check in.</param>
	/// <param name="checkInType">An <see cref="T:Microsoft.SharePoint.SPCheckinType" /> value that specifies the type of check in.</param>
	public void CheckIn(string comment, SPCheckinType checkInType)
	{
		CheckIn(comment, checkInType, bIsMigrate: false, 0);
	}

	/// <summary>Checks in the file to a document library with the specified comment.</summary>
	/// <param name="comment">A string that contains a comment about the check in.</param>
	public void CheckIn(string comment)
	{
		CheckIn(comment, SPCheckinType.MinorCheckIn);
	}

	[ClientCallableMethod(Name = "CheckIn")]
	internal void CheckIn_Client([ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 1023)] string comment, SPCheckinType checkInType)
	{
		if (Item.MissingRequiredFields)
		{
			throw new SPException(SPResource.GetString("CheckInWithMissingFields"));
		}
		CheckIn(comment, checkInType, bIsMigrate: false, 0);
	}

	internal void CheckIn(string comment, SPCheckinType checkInType, bool bIsMigrate, int modifiedById)
	{
		if (checkInType > SPCheckinType.OverwriteCheckIn || checkInType < SPCheckinType.MinorCheckIn)
		{
			throw new SPException(SPResource.GetString("CheckinTypeError"));
		}
		SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
		SP2DSafeArrayWriter sP2DSafeArrayWriter2 = new SP2DSafeArrayWriter();
		try
		{
			Web.Request.CheckInFile(Web.Url, Url, (int)checkInType, comment, bIsMigrate, modifiedById, sP2DSafeArrayWriter, sP2DSafeArrayWriter2);
			WriteFileActivityLog(this, "FileCheckedIn", null);
		}
		catch (Exception ex)
		{
			throw MakeException(ex, sP2DSafeArrayWriter, sP2DSafeArrayWriter2);
		}
		finally
		{
			if (m_FileVersions != null)
			{
				m_FileVersions.Dirty();
			}
			m_iLevel = null;
			DirtyThisFileObject();
		}
	}

	/// <summary>Submits the file for content approval with the specified comment.</summary>
	/// <param name="comment">A string that contains the comment.</param>
	[ClientCallableExceptionConstraint(FixedId = "1", ErrorType = typeof(SPException), Condition = "You can only publish, unpublish documents in a minor version enabled list. You cannot perform this action on a checked out document. You can only Unpublish a major version or approved document. Or Cancel publish for a pending document.")]
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "9", ErrorType = typeof(SPFileLockException), ErrorCode = -2147024729, Condition = "The file is not locked")]
	[ClientCallable]
	public void Publish([ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 1023)] string comment)
	{
		PublishOrUnPublish(comment, fPublish: true);
	}

	/// <summary>Removes the file with the specified comment from content approval.</summary>
	/// <param name="comment"></param>
	[ClientCallableExceptionConstraint(FixedId = "6", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018887, Condition = "There is an exclusive lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "7", ErrorType = typeof(SPFileLockException), ErrorCode = -2147018894, Condition = "There is a shared lock on the file")]
	[ClientCallableExceptionConstraint(FixedId = "9", ErrorType = typeof(SPFileLockException), ErrorCode = -2147024729, Condition = "The file is not locked")]
	[ClientCallable]
	public void UnPublish([ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 1023)] string comment)
	{
		PublishOrUnPublish(comment, fPublish: false);
	}

	/// <summary>Takes the most current approved or major version of the file offline.</summary>
	public void TakeOffline()
	{
		try
		{
			Web.Request.TakePublishFileOffline(Web.Url, Url);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			m_iLevel = null;
			DirtyThisFileObject();
		}
	}

	/// <summary>Approves the file submitted for content approval with the specified comment.</summary>
	/// <param name="comment">A string that contains the comment.</param>
	[ClientCallable]
	public void Approve(string comment)
	{
		ApproveOrDeny(comment, fApprove: true);
	}

	/// <summary>Denies the file that was submitted for content approval.</summary>
	/// <param name="comment">A string that contains a comment about the denial.</param>
	[ClientCallable]
	public void Deny(string comment)
	{
		ApproveOrDeny(comment, fApprove: false);
	}

	/// <param name="startDate"></param>
	public void ScheduleStart(DateTime startDate)
	{
		ScheduleStart(startDate, setModerationStatus: true, string.Empty);
	}

	/// <param name="startDate"></param>
	/// <param name="approvalComment"></param>
	public void ScheduleStart(DateTime startDate, string approvalComment)
	{
		ScheduleStart(startDate, setModerationStatus: true, approvalComment);
	}

	/// <param name="startDate"></param>
	/// <param name="setModerationStatus"></param>
	public void ScheduleStart(DateTime startDate, bool setModerationStatus)
	{
		ScheduleStart(startDate, setModerationStatus, string.Empty);
	}

	/// <param name="startDate"></param>
	/// <param name="setModerationStatus"></param>
	/// <param name="approvalComment"></param>
	public void ScheduleStart(DateTime startDate, bool setModerationStatus, string approvalComment)
	{
		SPListItem item = Item;
		if (item == null || !item.ParentList.EnableMinorVersions)
		{
			throw new SPException(SPResource.GetString("ScheduleRequiresMinorVersionsEnabledError"));
		}
		if (!item.ParentList.EnableModeration)
		{
			throw new SPException(SPResource.GetString("ScheduleRequiresModerationEnabledError"));
		}
		item.CheckPermissions(SPBasePermissions.ApproveItems);
		SPUser currentUser = Web.CurrentUser;
		SPModerationInformation moderationInformation = item.ModerationInformation;
		if (moderationInformation.Status == SPModerationStatusType.Approved)
		{
			throw new SPException(SPResource.GetString("SchedulingApprovedItemError"));
		}
		AddFileWorkItem(ApprovalWorkItemType, startDate, currentUser, GetTextPayLoadForApprovalComment(approvalComment));
		if (setModerationStatus)
		{
			moderationInformation.Status = SPModerationStatusType.Scheduled;
			item.Update();
			m_iLevel = null;
			DirtyThisFileObject();
		}
	}

	private static string GetTextPayLoadForApprovalComment(string approvalComment)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlNode xmlNode = xmlDocument.CreateElement("root");
		xmlDocument.AppendChild(xmlNode);
		XmlNode xmlNode2 = xmlDocument.CreateElement("comment");
		XmlAttribute xmlAttribute = xmlDocument.CreateAttribute("value");
		xmlAttribute.Value = approvalComment;
		xmlNode2.Attributes.SetNamedItem(xmlAttribute);
		xmlNode.AppendChild(xmlNode2);
		return xmlNode.OuterXml;
	}

	/// <param name="endDate"></param>
	public void ScheduleEnd(DateTime endDate)
	{
		SPListItem item = Item;
		if (item == null || !item.ParentList.EnableMinorVersions)
		{
			throw new SPException(SPResource.GetString("ScheduleRequiresMinorVersionsEnabledError"));
		}
		if (!item.ParentList.EnableModeration)
		{
			throw new SPException(SPResource.GetString("ScheduleRequiresModerationEnabledError"));
		}
		item.CheckPermissions(SPBasePermissions.ApproveItems);
		if (endDate != DateTime.MaxValue)
		{
			SPUser currentUser = Web.CurrentUser;
			AddFileWorkItem(UnpublishWorkItemType, endDate, currentUser, string.Empty);
			return;
		}
		if (item.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			RemoveExistingWorkItems(UnpublishWorkItemType);
			return;
		}
		Guid siteId = Item.Web.Site.ID;
		Guid webId = Item.Web.ID;
		Guid itemId = Item.UniqueId;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteId);
			using SPWeb sPWeb = sPSite.OpenWeb(webId);
			SPFile file = sPWeb.GetFile(itemId);
			file.RemoveExistingWorkItems(UnpublishWorkItemType);
		});
	}

	private Guid AddFileWorkItem(Guid workItemType, DateTime jobDate, SPUser jobUser, string textPayLoad)
	{
		SPWorkItemCollection workItems = null;
		Guid workItemID = Guid.NewGuid();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(Item.Web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(Item.Web.ID);
			SPFile file = sPWeb.GetFile(Item.UniqueId);
			try
			{
				file.RemoveExistingWorkItems(workItemType);
				workItems = file.GetWorkItems(workItemType);
			}
			catch (SPException)
			{
				throw new SPException(SPResource.GetString("SchedulingNotEnabledError"));
			}
			bool allowUnsafeUpdates = sPWeb.AllowUnsafeUpdates;
			sPWeb.AllowUnsafeUpdates = true;
			workItems.Add(jobDate, workItemID, Guid.Empty, Item.ID, UniqueId, UniqueId, rememberWebId: true, jobUser.ID, null, textPayLoad, inProgress: false);
			sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
		});
		return workItemID;
	}

	private SPWorkItemCollection GetWorkItems(Guid workItemType)
	{
		SPList parentList = Item.ParentList;
		SPFileWorkItemHost host = new SPFileWorkItemHost(this, workItemType);
		return new SPWorkItemCollection(host, Web, parentList, workItemType, parentList.ID);
	}

	private void RemoveExistingWorkItems(Guid workItemType)
	{
		SPWorkItemCollection sPWorkItemCollection = null;
		sPWorkItemCollection = GetWorkItems(workItemType);
		if (sPWorkItemCollection.Count > 0)
		{
			for (int num = sPWorkItemCollection.Count - 1; num >= 0; num--)
			{
				sPWorkItemCollection[num].Delete();
			}
		}
	}

	private void PublishOrUnPublish(string comment, bool fPublish)
	{
		SPListItem item = Item;
		SPModerationInformation sPModerationInformation = null;
		if (item == null || !item.ParentList.EnableMinorVersions)
		{
			throw new SPException(SPResource.GetString("PublishError"));
		}
		if (CheckOutType == SPCheckOutType.Online)
		{
			throw new SPException(SPResource.GetString("ChangeStateCheckoutError"));
		}
		sPModerationInformation = item.ModerationInformation;
		if (!fPublish && ((sPModerationInformation != null && (sPModerationInformation.Status == SPModerationStatusType.Draft || sPModerationInformation.Status == SPModerationStatusType.Denied)) || (sPModerationInformation == null && MinorVersion != 0)))
		{
			throw new SPException(SPResource.GetString("UnPublishError"));
		}
		try
		{
			Web.Request.PublishFile(Web.Url, Url, comment, fPublish);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			m_iLevel = null;
			DirtyThisFileObject();
		}
	}

	private void ApproveOrDeny(string comment, bool fApprove)
	{
		SPListItem item = Item;
		SPModerationInformation sPModerationInformation = null;
		_ = Web.Request;
		_ = Web.Url;
		if (item != null)
		{
			sPModerationInformation = item.ModerationInformation;
		}
		if (item == null || sPModerationInformation == null)
		{
			throw new SPException(SPResource.GetString("ApproveError"));
		}
		if ((fApprove && sPModerationInformation.Status == SPModerationStatusType.Approved) || (!fApprove && sPModerationInformation.Status == SPModerationStatusType.Denied))
		{
			return;
		}
		if (fApprove)
		{
			sPModerationInformation.Status = SPModerationStatusType.Approved;
		}
		else
		{
			sPModerationInformation.Status = SPModerationStatusType.Denied;
		}
		sPModerationInformation.Comment = comment;
		try
		{
			Item.Update();
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			m_iLevel = null;
			DirtyThisFileObject();
		}
	}

	private void GetIconUrl()
	{
		string empty = string.Empty;
		try
		{
			empty = ProgID;
		}
		catch (Exception)
		{
			empty = string.Empty;
		}
		m_strIconUrl = SPUtility.MapToIcon(Web, ServerRelativeUrl, (empty != null) ? empty : string.Empty);
	}

	internal static string BuildETag(Guid docId, int docVersion, ETagFlags flags)
	{
		string pbstrEtag = null;
		using SPRequestAny sPRequestAny = SPFarm.RequestAny;
		sPRequestAny.Request.BuildETag(docVersion, docId, flags, out pbstrEtag);
		return pbstrEtag;
	}

	internal static bool CompareETags(string etag1, string etag2, out bool equal)
	{
		return CompareETags(etag1, etag2, strict: false, out equal);
	}

	internal static bool CompareETags(string etag1, string etag2, bool strict, out bool equal)
	{
		if (strict)
		{
			equal = StringComparer.Ordinal.Equals(etag1, etag2);
			return true;
		}
		equal = false;
		try
		{
			Guid pgDocid = Guid.NewGuid();
			Guid pgDocid2 = Guid.NewGuid();
			int plVersion;
			int plVersion2;
			using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
			{
				sPRequestAny.Request.ParseETag(etag1, out plVersion, out pgDocid, out var _);
				sPRequestAny.Request.ParseETag(etag2, out plVersion2, out pgDocid2, out var _);
			}
			equal = plVersion == plVersion2 && pgDocid == pgDocid2;
		}
		catch
		{
			return false;
		}
		return true;
	}

	internal static string GenerateBSNTag(Guid docId, long nextBSN, long timeLastWrittenTicks, bool isDirty)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0},{1},{2},{3}", nextBSN, timeLastWrittenTicks, docId, isDirty ? Guid.NewGuid() : Guid.Empty);
	}

	internal static bool CompareBSNTags(byte partition, string clientBSNTag, string serverBSNTag, out bool incrementallyDifferent)
	{
		if (string.Equals(clientBSNTag, serverBSNTag, StringComparison.Ordinal))
		{
			incrementallyDifferent = false;
			return true;
		}
		string[] array = clientBSNTag.Split(',');
		string[] array2 = serverBSNTag.Split(',');
		try
		{
			Guid guid = Guid.Parse(array[2]);
			Guid guid2 = Guid.Parse(array2[2]);
			if (guid != guid2)
			{
				incrementallyDifferent = false;
				return false;
			}
			long num = long.Parse(array[1], CultureInfo.InvariantCulture);
			long num2 = long.Parse(array2[1], CultureInfo.InvariantCulture);
			long num3 = long.Parse(array[0], CultureInfo.InvariantCulture);
			long num4 = long.Parse(array2[0], CultureInfo.InvariantCulture);
			if (num3 > num4)
			{
				incrementallyDifferent = false;
				return false;
			}
			if (num3 < num4)
			{
				if (new DateTime(num) > new DateTime(num2))
				{
					if (partition == 0)
					{
						incrementallyDifferent = false;
						return false;
					}
					incrementallyDifferent = true;
					return false;
				}
				incrementallyDifferent = true;
				return false;
			}
			if (num == num2)
			{
				Guid guid3 = Guid.Parse(array[3]);
				Guid guid4 = Guid.Parse(array2[3]);
				if (guid3 != guid4)
				{
					incrementallyDifferent = true;
					return false;
				}
				incrementallyDifferent = true;
				return true;
			}
			if (partition == 0)
			{
				incrementallyDifferent = false;
				return false;
			}
			incrementallyDifferent = true;
			return false;
		}
		catch
		{
			incrementallyDifferent = true;
			return false;
		}
	}

	internal string GetNextContentTag(Guid newDocId, string currentContentTag)
	{
		try
		{
			int plContentVersion;
			int plDocVersion;
			Guid pgDocid;
			if (currentContentTag == null)
			{
				plContentVersion = 0;
				plDocVersion = 0;
				pgDocid = newDocId;
			}
			else
			{
				Web.Request.ParseCTag(currentContentTag, out plDocVersion, out plContentVersion, out pgDocid);
			}
			if (Exists)
			{
				pgDocid = UniqueId;
				if (plDocVersion <= 0)
				{
					plDocVersion = DocVersion;
				}
			}
			Web.Request.BuildCTag(plDocVersion + 1, plContentVersion + 1, pgDocid, out var pbstrCTag);
			return pbstrCTag;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1735274867u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Could not generate next ContentTag from {0}. {1}.", currentContentTag, ex);
			throw;
		}
	}

	internal static bool CompareContentTags(string contentTag1, string contentTag2, bool strictMatch, out int match)
	{
		match = -2;
		int plDocVersion;
		int plContentVersion;
		Guid pgDocid;
		int plDocVersion2;
		int plContentVersion2;
		Guid pgDocid2;
		try
		{
			using SPRequestAny sPRequestAny = SPFarm.RequestAny;
			sPRequestAny.Request.ParseCTag(contentTag1, out plDocVersion, out plContentVersion, out pgDocid);
			sPRequestAny.Request.ParseCTag(contentTag2, out plDocVersion2, out plContentVersion2, out pgDocid2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1735274868u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Could not compare ContentTags with strict match={0}, {1} == {2}. {3}.", strictMatch, contentTag1, contentTag2, ex);
			return false;
		}
		if (pgDocid == Guid.Empty || pgDocid2 == Guid.Empty || pgDocid != pgDocid2)
		{
			match = -2;
		}
		else if (strictMatch)
		{
			if (plContentVersion == plContentVersion2 && plDocVersion == plDocVersion2)
			{
				match = 0;
			}
			else if (plContentVersion == plContentVersion2)
			{
				if (plDocVersion < plDocVersion2)
				{
					match = -1;
				}
				else
				{
					match = 1;
				}
			}
			else if (plDocVersion == plDocVersion2)
			{
				if (plContentVersion < plContentVersion2)
				{
					match = -1;
				}
				else
				{
					match = 1;
				}
			}
			else if (plContentVersion < plContentVersion2)
			{
				match = -1;
			}
			else
			{
				match = 1;
			}
		}
		else if (plContentVersion == plContentVersion2)
		{
			match = 0;
		}
		else if (plContentVersion < plContentVersion2)
		{
			match = -1;
		}
		else
		{
			match = 1;
		}
		return true;
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	internal static int GetContentVerFromTag(string contentTag)
	{
		int plContentVersion = 0;
		int plDocVersion = 0;
		try
		{
			using SPRequestAny sPRequestAny = SPFarm.RequestAny;
			sPRequestAny.Request.ParseCTag(contentTag, out plDocVersion, out plContentVersion, out var _);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1735274869u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Could not get ContentVersion from ContentTag {0}. {1}", contentTag, ex);
			plContentVersion = 0;
		}
		return plContentVersion;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public void SaveFileFormatMetaInfoStream(Stream data, int dataOffset, int dataLength, bool failIfExists, string etagMatch)
	{
		SaveFFM(data, dataOffset, dataLength, failIfExists, etagMatch, null);
	}

	internal void SaveFFM(Stream data, int dataOffset, int dataLength, bool failIfExists, string etagMatch, string contentTagMatch)
	{
		Guid pgDocid = Guid.Empty;
		int plVersion = -1;
		try
		{
			SPFileLevel level = Level;
			if (etagMatch != null)
			{
				using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
				{
					sPRequestAny.Request.ParseETag(etagMatch, out plVersion, out pgDocid, out var _);
				}
				if (pgDocid != UniqueId)
				{
					throw SPUtility.GetStandardArgumentException("etagMatch");
				}
			}
			else
			{
				pgDocid = UniqueId;
			}
			byte[] array = new byte[dataLength];
			if (data != null)
			{
				if (dataLength != data.Read(array, dataOffset, dataLength))
				{
					throw new IOException();
				}
				if (dataLength > 64320)
				{
					ULS.SendTraceTag(1681419112u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Saving FFM with size {0} for file {1}.", dataLength, Url);
				}
			}
			else if (dataLength != 0)
			{
				throw SPUtility.GetStandardArgumentException("dataLength");
			}
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SaveFileFormatMetaInfo(Web.Site.ID, pgDocid, (byte)level, (etagMatch == null) ? ((int?)null) : new int?(plVersion), (contentTagMatch == null) ? ((int?)null) : new int?(GetContentVerFromTag(contentTagMatch)), (data == null) ? null : array, dataLength, failIfExists);
			Web.Site.SqlSession.ExecuteNonQuery(sPSqlCommand);
			SPFileFragmentManager.HandleSqlResult(sPSqlCommand.ReturnValue);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.MarshalByRefObject)]
	public Stream OpenFileFormatMetaInfoStream(string etagMatch)
	{
		bool ffmConsistent;
		return OpenFFM(etagMatch, null, out ffmConsistent);
	}

	internal Stream OpenFFM(string etagMatch, string contentTagMatch, out bool ffmConsistent)
	{
		Stream stream = null;
		Guid pgDocid = Guid.Empty;
		int plVersion = -1;
		ffmConsistent = false;
		try
		{
			SPFileLevel level = Level;
			if (etagMatch != null)
			{
				using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
				{
					sPRequestAny.Request.ParseETag(etagMatch, out plVersion, out pgDocid, out var _);
				}
				if (pgDocid != UniqueId)
				{
					throw SPUtility.GetStandardArgumentException("etagMatch");
				}
			}
			else
			{
				pgDocid = UniqueId;
			}
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_FetchFileFormatMetaInfo(Web.Site.ID, pgDocid, (byte)level, (etagMatch == null) ? ((int?)null) : new int?(plVersion), (contentTagMatch == null) ? ((int?)null) : new int?(GetContentVerFromTag(contentTagMatch)));
			using (SqlDataReader sqlDataReader = Web.Site.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.SequentialAccess))
			{
				if (sqlDataReader.Read())
				{
					if (sqlDataReader.IsDBNull(0))
					{
						stream = null;
					}
					else
					{
						stream = FileStreamFactory.CreateStream(sqlDataReader, 0);
						FileStreamFactory.DiscardBuffer();
					}
					ffmConsistent = sqlDataReader.GetSqlBoolean(1).IsTrue;
				}
			}
			SPFileFragmentManager.HandleSqlResult(sPSqlCommand.ReturnValue);
			return stream;
		}
		catch (Exception ex)
		{
			stream?.Close();
			throw MakeException(ex);
		}
	}

	/// <summary>Deletes all personalization information from the Web Part Page, home page, or wiki page for the user with the specified ID.</summary>
	/// <param name="userId">A 32-bit integer that specifies the user ID.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void DeleteAllPersonalizations(int userId)
	{
		SPLimitedWebPartManager sPLimitedWebPartManager = null;
		try
		{
			sPLimitedWebPartManager = Web.GetLimitedWebPartManager(ServerRelativeUrl, PersonalizationScope.Shared);
		}
		catch
		{
		}
		sPLimitedWebPartManager?.WebPartManager.ResetAllPersonalizationState(userId);
	}

	/// <summary>Deletes personalization information for all users from the Web Part Page.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void DeleteAllPersonalizationsAllUsers()
	{
		SPLimitedWebPartManager sPLimitedWebPartManager = null;
		try
		{
			sPLimitedWebPartManager = Web.GetLimitedWebPartManager(ServerRelativeUrl, PersonalizationScope.Shared);
		}
		catch
		{
		}
		sPLimitedWebPartManager?.WebPartManager.ResetAllPersonalizationState();
	}

	/// <summary>Returns the Web Part manager that is associated with the Web Part Page.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.WebPartPages.SPLimitedWebPartManager" /> object that represents the Web Part manager.</returns>
	/// <param name="scope">A System.Web.UI.WebControls.WebParts.PersonalizationScope value that specifies either Shared, meaning that personalization data applies to all users and can be saved, or User, meaning that both user-specific personalization data, and personalization data that applies to all users, is loaded for controls on the page, but that only user-specific data can be saved.</param>
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorType = typeof(FileNotFoundException), Condition = "New instance of initialstate webpartmanager must exist")]
	[ClientCallableExceptionConstraint(FixedId = "5", ErrorType = typeof(SPException), Condition = "1)Url extension is null\\n2)Url extension is empty\n3)Url extension is not aspx\n4)Url extension is not master or ascx and url extension is not allowmasterpage")]
	[ClientCallableMethod(CacheReturnValue = true, OperationType = OperationType.Read, ClientMethodEndCodeSnippet = "CheckScope({0});")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPLimitedWebPartManager GetLimitedWebPartManager(PersonalizationScope scope)
	{
		if (PersonalizationScope.Shared != scope && scope != PersonalizationScope.User)
		{
			throw new ArgumentOutOfRangeException("scope");
		}
		Uri pageUrl = new Uri(Web.Url + '/' + Url);
		return Web.GetLimitedWebPartManagerInternal(pageUrl, (PersonalizationScope.Shared != scope) ? PageView.Personal : PageView.Shared, forRender: false, includeHidden: true);
	}

	/// <summary>Use the <see cref="M:Microsoft.SharePoint.SPFile.GetLimitedWebPartManager(System.Web.UI.WebControls.WebParts.PersonalizationScope)" /> method to return an <see cref="T:Microsoft.SharePoint.WebPartPages.SPLimitedWebPartManager" /> object to manage Web Parts instead. (In Windows SharePoint Services 2.0 the GetWebPartCollection method returned the Web Part collection that is associated with the Web Part Page.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebPartCollection" /> object that represents the Web Parts.</returns>
	/// <param name="storage">A <see cref="T:Microsoft.SharePoint.WebPartPages.Storage" /> value that specifies the scope of the collection that is returned according to all or individual users of the collection.</param>
	[Obsolete("Use SPFile.GetLimitedWebPartManager instead.")]
	public SPWebPartCollection GetWebPartCollection(Storage storage)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(926246505u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Obsolete API SPFile.GetWebPartCollection is being called by {0}.\nUse of this API should be eliminated over time to ensure a smooth upgrade to future versions of Microsoft SharePoint Foundation that no longer support this API.", new object[1] { SPUtility.StackTraceString(1) }));
		}
		SPWebPartCollection sPWebPartCollection = null;
		if (Storage.Personal != storage && Storage.Shared != storage)
		{
			throw new ArgumentException(WebPartPageResource.GetString("InvalidStorage"));
		}
		try
		{
			SPLimitedWebPartManager limitedWebPartManager = GetLimitedWebPartManager((Storage.Shared == storage) ? PersonalizationScope.Shared : PersonalizationScope.User);
			return limitedWebPartManager.WebPartManager.SPWebParts;
		}
		catch (FileNotFoundException)
		{
			return null;
		}
	}

	/// <summary>Returns the contents of the file from the cache for HTML translation, excluding cache items that are older than the date the file was last modified.</summary>
	/// <returns>A byte array that contains the cache items.</returns>
	/// <param name="strTranslatedName">A string that contains the name of the file in the cache after it was translated.</param>
	/// <param name="jobType">A 32-bit integer that uniquely identifies the type of translation (for example, whether the conversion is for Internet Explorer 5.01 or later or for Internet Explorer 5.0 or earlier).</param>
	public byte[] GetHtmlTranslateCacheItem(string strTranslatedName, int jobType)
	{
		string pbstrReqName = "";
		return (byte[])Web.Request.GetHtmlTrCacheItemIfValid(Web.Url + "/" + Url, strTranslatedName, jobType, out pbstrReqName);
	}

	/// <summary>Puts the contents of the file into the cache for HTML translation.</summary>
	/// <param name="strTranslatedName">A string that contains the name of the file in the cache after it is translated.</param>
	/// <param name="jobType">A 32-bit integer that uniquely identifies the type of translation (for example, whether the conversion is for Internet Explorer 5.01 or later or for Internet Explorer 5.0 or earlier).</param>
	/// <param name="fMainThicketFile">true to specify that the file is the first item that is returned when any cache item related to the file is requested; otherwise, false.</param>
	/// <param name="rgbFileContents">A byte array that contains the content to store for the cache item.</param>
	public void SetHtmlTranslateCacheItem(string strTranslatedName, int jobType, bool fMainThicketFile, byte[] rgbFileContents)
	{
		Web.Request.SetHtmlTrCacheItem(Web.Url + "/" + Url, strTranslatedName, jobType, fMainThicketFile, rgbFileContents);
	}

	/// <summary>Returns the name of the main file from the cache for HTML translation.</summary>
	/// <returns>A string that contains the name of the main file.</returns>
	/// <param name="jobType">A 32-bit integer that uniquely identifies the type of translation (for example, whether the conversion is for Internet Explorer 5.01 or later or for Internet Explorer 5.0 or earlier).</param>
	public string GetHtmlTranslateCacheNameFromStsName(int jobType)
	{
		string pbstrReqName = "";
		Web.Request.GetHtmlTrCacheItemIfValid(Web.Url + "/" + Url, null, jobType, out pbstrReqName);
		return pbstrReqName;
	}

	/// <summary>Returns the transform state of the file with respect to the specified transformer ID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileConversionState" /> value that indicates the conversion state.</returns>
	/// <param name="ConverterId">A System.Guid object that specifies the document transformer.</param>
	/// <param name="workItemId">A System.Guid object that specifies the work item ID that is returned by the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method. This ID must be used to determine whether a work item is pending.</param>
	[Obsolete("This member is obsolete - use the specialized Office services for converting documents", false)]
	[SubsetCallableIncludeObsoleteMember]
	public SPFileConversionState GetConversionState(Guid ConverterId, Guid workItemId)
	{
		SPWebApplication webApplication = Web.Site.WebApplication;
		if (!webApplication.DocumentConversionsEnabled)
		{
			return SPFileConversionState.NotAvailable;
		}
		SPDocumentConverter converter = webApplication.DocumentConverters.GetConverter(ConverterId);
		if (converter == null || !converter.SupportsFile(Name))
		{
			return SPFileConversionState.NotAvailable;
		}
		if (GetConvertedFile(ConverterId) != null)
		{
			return SPFileConversionState.Completed;
		}
		SPWorkItemCollection sPWorkItemCollection = null;
		if (workItemId != Guid.Empty)
		{
			sPWorkItemCollection = new SPWorkItemCollection(Web.Site, Web, Item.ParentList, SPWssDocConversionsWIJD.DocConversionsWIType, Guid.Empty);
			SPWorkItem sPWorkItem = sPWorkItemCollection[workItemId];
			try
			{
				if ((sPWorkItem.InternalState & SPWorkItemStatus.Completed) == 0)
				{
					return SPFileConversionState.Pending;
				}
			}
			catch (ArgumentNullException)
			{
			}
		}
		sPWorkItemCollection = new SPWorkItemCollection(Web.Site, Web, Item.ParentList, SPWssDocConversionsWIJD.DocConversionsWIType, Item.ParentList.ID);
		sPWorkItemCollection.DefaultBatchId = UniqueId;
		sPWorkItemCollection.GetAllWorkItems = true;
		foreach (SPWorkItem item in sPWorkItemCollection)
		{
			ExecutingTransformRequest executingTransformRequest = new ExecutingTransformRequest();
			if (executingTransformRequest.FInit(SPDTUtils.DecodeProperties(item.BinaryPayload)) && executingTransformRequest.ConverterId == ConverterId)
			{
				return SPFileConversionState.Pending;
			}
		}
		return SPFileConversionState.Available;
	}

	/// <summary>Transforms the file using the specified transformer.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileConversionResult" /> value that indicates the conversion status.</returns>
	/// <param name="ConverterId">A System.Guid object that identifies the specific document transformer to use to transform the document.</param>
	/// <param name="newFileName">A string that contains the leaf name of the file to be created. The extension is automatically appended by the transformer.</param>
	/// <param name="configInfo">A string that contains the configuration information that is passed to the transform application when thistransform is requested. The information is specific to the transformapplication and can be an empty string or null.</param>
	/// <param name="handlerAssembly">Optional. A string that specifies an assembly to load. Together with the <paramref name="handlerClass" /> parameter, you can specify a pre-conversion or post-conversion handler to invoke before or after the conversion to do different tasks with the converted content, rather than just have the conversion framework make it into a file. The value of this parameter can be null. </param>
	/// <param name="handlerClass">Optional. A string that specifies a class to instantiate that is defined in the assembly specified by the <paramref name="handlerAssembly" /> parameter. The class must implement the <see cref="T:Microsoft.SharePoint.ISPConversionProcessor" /> interface and its methods. Together with the <paramref name="handlerAssembly" /> parameter, you can specify a pre-conversion or post-conversion handler to invoke before or after the conversion to do different tasks with the converted content, rather than just have the conversion framework make it into a file. The value of this parameter can be null.</param>
	/// <param name="priority">The priority of this transform. A lowerpriority means this transform will be processed faster. Transforms that are initiated through the user interface have a priority of 1. Bulk operations that are performed through custom script should have a lower priority.</param>
	/// <param name="peopleToAlert">A semi-colon-delimited list of e-mail addresses of people to whom to send an alert when the transform is completed. If the string is empty or null, no alert is sent.</param>
	/// <param name="sendACopy">true to attach a copy of the transformed document to the notification; otherwise, false.</param>
	/// <param name="synchronous">true to run the conversion synchronously; otherwise, false.</param>
	/// <param name="workItemId">An out parameter that gets the ID of thework item for this asynchronous request, or that gets Guid.Empty in the case of a synchronous request.</param>
	[Obsolete("This member is obsolete - use the specialized Office services instead", false)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPFileConversionResult Convert(Guid ConverterId, string newFileName, string configInfo, string handlerAssembly, string handlerClass, byte priority, string peopleToAlert, bool sendACopy, bool synchronous, out Guid workItemId)
	{
		workItemId = Guid.Empty;
		switch (GetConversionState(ConverterId, Guid.Empty))
		{
		case SPFileConversionState.Pending:
			return SPFileConversionResult.Pending;
		case SPFileConversionState.Completed:
			return SPFileConversionResult.AlreadyCompleted;
		case SPFileConversionState.NotAvailable:
			return SPFileConversionResult.NotAvailable;
		default:
		{
			SPWebApplication webApplication = Web.Site.WebApplication;
			SPDocumentConverter converter = webApplication.DocumentConverters.GetConverter(ConverterId);
			if (IsIRMed)
			{
				if (!Web.Request.FIrmProtectorFor(newFileName + "." + converter.ConvertTo))
				{
					return SPFileConversionResult.Blocked;
				}
				sendACopy = false;
			}
			ExecutingTransformRequest etr = new ExecutingTransformRequest();
			if (etr.FInit(ConverterId, newFileName, configInfo, peopleToAlert, Web.CurrentUser.LoginName, Web.Site.Url, handlerAssembly, handlerClass, sendACopy, Web.Site.ID, Web.ID, UniqueId))
			{
				if (synchronous)
				{
					SPDocumentTransformDriver sPDocumentTransformDriver = new SPDocumentTransformDriver();
					SPFileConversionResult result = sPDocumentTransformDriver.Transform(webApplication, etr);
					sPDocumentTransformDriver.Dispose();
					return result;
				}
				Guid workItemIdT = Guid.Empty;
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					SPSite sPSite = null;
					try
					{
						sPSite = new SPSite(etr.SiteUrl);
						workItemIdT = sPSite.AddWorkItem(Guid.NewGuid(), DateTime.UtcNow, SPWssDocConversionsWIJD.DocConversionsWIType, Web.ID, Item.ParentList.ID, Item.ID, fSetWebId: true, Guid.Empty, UniqueId, Web.CurrentUser.ID, etr.ToByteArray(), null, Guid.Empty);
					}
					finally
					{
						sPSite?.Dispose();
					}
				});
				workItemId = workItemIdT;
				if (workItemId != Guid.Empty)
				{
					ULS.PerfmonIncrement(PCID.DocConvQueue_Count, 1L);
					return SPFileConversionResult.Success;
				}
			}
			return SPFileConversionResult.Failure;
		}
		}
	}

	/// <summary>Returns the child file that was created from this file using document transforms and the specified transformer.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFile" /> object that represents the child file that was created from this file, or null if this file object was not transformed using the specified transformer.</returns>
	/// <param name="ConverterId">A System.Guid object that specifies the document transformer that was used to transform this document.</param>
	[Obsolete("This member is obsolete.", false)]
	[SubsetCallableIncludeObsoleteMember]
	public SPFile GetConvertedFile(Guid ConverterId)
	{
		foreach (SPFile file in Files)
		{
			if (file.GeneratingConverterId == ConverterId && file.SourceLeafName == Name && file.SourceUIVersion == UIVersion)
			{
				return file;
			}
		}
		return null;
	}

	private void GetDirNameLeafName(out string dirName, out string leafName)
	{
		string fullOrRelativeUri = SPUtility.ServerRelativeUrlForStore(Web.GetServerRelativeUrlFromUrl(Url, includeQueryString: false, canonicalizeUrl: false));
		Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(fullOrRelativeUri, out dirName, out leafName);
	}

	private void EnsureUniqueId()
	{
		if (m_uniqueId != Guid.Empty)
		{
			return;
		}
		GetDirNameLeafName(out var dirName, out var leafName);
		SqlParameter DocId;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetDocIdUrl(Web.Site.ID, dirName, leafName, out DocId))
		{
			Web.Site.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue == 0 && !(DocId.Value is DBNull))
			{
				m_uniqueId = (Guid)DocId.Value;
			}
		}
		if (!(m_uniqueId == Guid.Empty))
		{
			return;
		}
		throw new FileNotFoundException();
	}

	private void EnsureWebRelativeUrl()
	{
		if (m_strWebRelativeUrl != null)
		{
			return;
		}
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyOpenPermissionCheck, Web))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetUrlDocId(Web.Site.ID, Web.ID, m_uniqueId);
			using SqlDataReader sqlDataReader = Web.Site.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				string text = sqlDataReader.GetString(0);
				string text2 = sqlDataReader.GetString(1);
				if (text.Length == 0)
				{
					m_strWebRelativeUrl = Web.GetWebRelativeUrlFromUrl("/" + text2, includeQueryString: true, canonicalizeUrl: false);
				}
				else
				{
					m_strWebRelativeUrl = Web.GetWebRelativeUrlFromUrl("/" + text + "/" + text2, includeQueryString: true, canonicalizeUrl: false);
				}
			}
		}
		if (m_strWebRelativeUrl != null)
		{
			return;
		}
		throw new FileNotFoundException();
	}

	/// <summary>Returns information about storage management for the Web Part Page.</summary>
	/// <returns>A System.Data.DataTable object that contains the storage information.</returns>
	/// <param name="spSite">An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the site collection.</param>
	/// <param name="DocumentGuid">A GUID that specifies the Web Part Page.</param>
	/// <param name="soVar">An <see cref="T:Microsoft.SharePoint.SPSite.StorageManagementSortedOn" /> value that specifies whether items on the page are sorted by size or by date.</param>
	/// <param name="sordVar">An <see cref="T:Microsoft.SharePoint.SPSite.StorageManagementSortOrder" /> value that specifies the direction in which items are sorted on the page.</param>
	/// <param name="nMaxResults">An unsigned 32-bit integer that specifies the maximum number of results to return.</param>
	[Obsolete("SPFile.StorageManagementWebPartPageInformation is expensive; avoid using it.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static DataTable StorageManagementWebPartPageInformation(SPSite spSite, Guid DocumentGuid, SPSite.StorageManagementSortedOn soVar, SPSite.StorageManagementSortOrder sordVar, uint nMaxResults)
	{
		DataTable dataTable = null;
		uint num = 0u;
		if (sordVar == SPSite.StorageManagementSortOrder.Increasing)
		{
			num |= 0x10;
		}
		if (soVar == SPSite.StorageManagementSortedOn.Size)
		{
			num |= 2;
			if (spSite == null)
			{
				throw SPUtility.GetStandardArgumentNullException("spSite");
			}
			spSite.RootWeb.Request.GetWebPartPagePersonalizations(spSite.RootWeb.Url, DocumentGuid, num, nMaxResults, out var pvarUsers);
			object[,] objRawData = (object[,])pvarUsers;
			StorageManagementPersonalizationColumns storageManagementPersonalizationColumns = StorageManagementPersonalizationColumns.UserId;
			if (objRawData != null)
			{
				SPUtility.LoadDataTable(storageManagementPersonalizationColumns.GetType(), ref objRawData, out dataTable);
			}
			else
			{
				dataTable = new DataTable();
			}
			return dataTable;
		}
		throw SPUtility.GetStandardArgumentException("soVar");
	}

	internal Exception MakeException(Exception ex, SP2DSafeArrayWriter listRestrictInsertCallback, SP2DSafeArrayWriter listUniqueFieldCallback)
	{
		ULS.SendTraceTag(963473518u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "File exception: {0}", ex);
		if (ex is SPException { ErrorCode: var errorCode } ex2)
		{
			switch (errorCode)
			{
			case -2130575306:
			{
				SPCheckOutType sPCheckOutType;
				try
				{
					sPCheckOutType = CheckOutType;
				}
				catch (Exception)
				{
					sPCheckOutType = SPCheckOutType.Online;
				}
				return new SPFileCheckOutException(this, ex2.Message, ex2.ErrorCode, (sPCheckOutType == SPCheckOutType.Online) ? SPFileCheckOutExceptionType.OnlineCheckOutExists : SPFileCheckOutExceptionType.OfflineCheckOutExists);
			}
			case -2147024738:
				return new SPFileCheckOutException(this, ex2.Message, ex2.ErrorCode, SPFileCheckOutExceptionType.NoCheckOutExists);
			case -2147018887:
				return new SPFileLockException(this, SPFileLockException.GetFileLockString(this, SPFileLockExceptionType.ExclusiveLockExists), ex2.ErrorCode, SPFileLockExceptionType.ExclusiveLockExists);
			case -2147018894:
				return new SPFileLockException(this, SPFileLockException.GetFileLockString(this, SPFileLockExceptionType.SharedLockExists), ex2.ErrorCode, SPFileLockExceptionType.SharedLockExists);
			case -2147023436:
				return new SPFileLockException(this, ex2.Message, ex2.ErrorCode, SPFileLockExceptionType.BadLockArguments);
			case -2147024729:
				return new SPFileLockException(this, ex2.Message, ex2.ErrorCode, SPFileLockExceptionType.NoLockExists);
			case -2130575169:
			{
				SPDuplicateValuesFoundException.SPUniqueFieldsInformation sPUniqueFieldsInformation = null;
				if (listUniqueFieldCallback != null)
				{
					sPUniqueFieldsInformation = SPDuplicateValuesFoundException.SPUniqueFieldsInformation.DeserializeFromSafeArray(ParentFolder.ParentList, listUniqueFieldCallback.DataArray);
				}
				else
				{
					sPUniqueFieldsInformation = new SPDuplicateValuesFoundException.SPUniqueFieldsInformation();
					sPUniqueFieldsInformation.ErrorMessage = SPResource.GetString("HasDuplicatesExceptionGenericErrorMessage");
				}
				return new SPDuplicateValuesFoundException(ex2.ErrorCode, sPUniqueFieldsInformation);
			}
			case -2130575159:
			{
				SPInvalidLookupValuesException.SPInvalidLookupFieldsInformation sPInvalidLookupFieldsInformation = null;
				if (listRestrictInsertCallback != null)
				{
					sPInvalidLookupFieldsInformation = SPInvalidLookupValuesException.SPInvalidLookupFieldsInformation.DeserializeFromSafeArray(ParentFolder.ParentList, listRestrictInsertCallback.DataArray);
				}
				else
				{
					sPInvalidLookupFieldsInformation = new SPInvalidLookupValuesException.SPInvalidLookupFieldsInformation();
					sPInvalidLookupFieldsInformation.ErrorMessage = SPResource.GetString("HasInvalidLookupValuesExceptionGenericErrorMessage");
				}
				return new SPInvalidLookupValuesException(ex2.ErrorCode, sPInvalidLookupFieldsInformation);
			}
			}
		}
		return ex;
	}

	internal Exception MakeException(Exception ex)
	{
		return MakeException(ex, null, null);
	}

	internal bool FCoauthTransitionsDisabled()
	{
		SPWebApplication webApplication = Web.Site.WebApplication;
		bool result = false;
		if (Web.Site.WebApplication.Properties.ContainsKey("DisableCoauthTransitions"))
		{
			try
			{
				result = System.Convert.ToBoolean(webApplication.Properties["DisableCoauthTransitions"], CultureInfo.InvariantCulture);
			}
			catch (InvalidCastException)
			{
			}
			catch (FormatException)
			{
			}
			catch (ArgumentException)
			{
			}
		}
		return result;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default, null);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, type, null);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite, DateTime? expiration)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default, expiration);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.ShareByLink(bool bReadWrite, SPShareByLinkHelper.SharingType type, DateTime? expiration)
	{
		return SPShareByLinkImplementation.ShareByLink(this, bReadWrite, type, expiration);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public string GetPreAuthorizedAccessUrl(int expirationHours)
	{
		return SPShareByLinkImplementation.GetPreAuthorizedAccessUrl(this, new TimeSpan(expirationHours, 0, 0));
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	void ISPShareableByLinkObject.UnshareLink(bool bReadWrite)
	{
		SPShareByLinkImplementation.UnshareLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	void ISPShareableByLinkObject.UnshareLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		SPShareByLinkImplementation.UnshareLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite, SPRoleAssignmentCollection roleAssignments)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default, roleAssignments);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	string ISPShareableByLinkObject.GetSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type, SPRoleAssignmentCollection roleAssignments)
	{
		return SPShareByLinkImplementation.GetSharingLink(this, bReadWrite, type, roleAssignments);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanManageSharingLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.CanManageSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanManageSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.CanManageSharingLink(this, bReadWrite, type);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanGetSharingLink(bool bReadWrite)
	{
		return SPShareByLinkImplementation.CanGetSharingLink(this, bReadWrite, SPShareByLinkHelper.SharingType.Default);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	bool ISPShareableByLinkObject.CanGetSharingLink(bool bReadWrite, SPShareByLinkHelper.SharingType type)
	{
		return SPShareByLinkImplementation.CanGetSharingLink(this, bReadWrite, type);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	internal string GetImagePreviewUrl(int width, int height, string clientType)
	{
		StringBuilder stringBuilder = new StringBuilder(SPUtility.DetermineLayoutsUrl(Web, HttpContext.Current, includeLCID: false, doNotInitWeb: true));
		stringBuilder.Append("getpreview.ashx");
		stringBuilder.AppendFormat("?path={0}", ServerRelativeUrl);
		stringBuilder.AppendFormat("&resolution={0}", PreviewStreamConstants.GetBestResolution(width, height));
		if (!string.IsNullOrEmpty(clientType))
		{
			stringBuilder.AppendFormat("&clienttype={0}", clientType);
		}
		return stringBuilder.ToString();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.DebugOnly)]
	internal void UndirtyStream(SPFileStreamManager spfm)
	{
		try
		{
			Web.Request.UndirtyFile(Web.Url, Url, spfm, (byte)Level);
		}
		catch (Exception ex)
		{
			throw MakeException(ex);
		}
		finally
		{
			Dirty();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string GetWOPILegacySupportUrl(SPWOPIFrameAction action)
	{
		return SPWOPIHost.GetWOPIRestrictedTargetUrl(this, action);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Stream OpenAlternateStream(string streamType)
	{
		SPFileAlternateStreamStore sPFileAlternateStreamStore = SPFileAlternateStreamStore.Create(this);
		return sPFileAlternateStreamStore.OpenAlternateStream(streamType, 0u, forceGetStream: false, throwOnWriteStreamFails: false);
	}

	[ClientCallableMethod(ResourceUsageHints = ResourceUsageHints.LongOperation)]
	internal long StartUpload(Guid uploadId, Stream stream)
	{
		if (ChunkUploadFeatureEnabled)
		{
			if (RequiresCheckout)
			{
				SPUser currentUser = Web.CurrentUser;
				SPUser checkedOutByUser = CheckedOutByUser;
				if (checkedOutByUser == null || checkedOutByUser.ID != currentUser.ID)
				{
					CheckOut();
					ULS.SendTraceTag(5825670u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "CheckOut file for chunk file upload. uploadId: {0}", uploadId);
				}
			}
			SPBITSSession.Create(this, uploadId);
			LargeFileUploadCallEvent largeFileUploadCallEvent = new LargeFileUploadCallEvent("StartUpload", uploadId, 0L, 0L);
			long result = 0L;
			if (stream != null)
			{
				largeFileUploadCallEvent.Length = stream.Length;
				result = SPBITSSession.AddFragment(this, uploadId, 0L, stream.Length, stream);
			}
			largeFileUploadCallEvent.WriteLog();
			return result;
		}
		throw new NotImplementedException();
	}

	[ClientCallableMethod(ResourceUsageHints = ResourceUsageHints.LongOperation)]
	internal long ContinueUpload(Guid uploadId, long fileOffset, Stream stream)
	{
		return ContinueUploadEx(uploadId, fileOffset, stream, 0uL);
	}

	internal long ContinueUploadEx(Guid uploadId, long fileOffset, Stream stream, ulong expectedFinalFileLength)
	{
		if (ChunkUploadFeatureEnabled)
		{
			if (stream == null)
			{
				throw new ArgumentNullException("stream");
			}
			LargeFileUploadCallEvent largeFileUploadCallEvent = new LargeFileUploadCallEvent("ContinueUpload", uploadId, fileOffset, stream.Length);
			largeFileUploadCallEvent.WriteLog();
			return SPBITSSession.AddFragment(this, uploadId, fileOffset, stream.Length, stream, (expectedFinalFileLength != 0) ? new ulong?(expectedFinalFileLength) : ((ulong?)null));
		}
		throw new NotImplementedException();
	}

	[ClientCallableMethod(ResourceUsageHints = ResourceUsageHints.LongOperation)]
	internal SPFile FinishUpload(Guid uploadId, long fileOffset, Stream stream)
	{
		if (ChunkUploadFeatureEnabled)
		{
			if (stream == null)
			{
				throw new ArgumentNullException("stream");
			}
			string text = uploadId.ToString();
			LargeFileUploadCallEvent largeFileUploadCallEvent = new LargeFileUploadCallEvent("FinishUpload", uploadId, fileOffset, stream.Length);
			largeFileUploadCallEvent.WriteLog();
			try
			{
				Hashtable hashtable = new Hashtable();
				hashtable["vti_lastbitssessionid"] = text;
				SPBITSSession.AddFragment(this, uploadId, fileOffset, stream.Length, stream);
				object o = null;
				SPUtility.UpdateArrayFromHashtable(ref o, hashtable);
				SPFileSaveBinaryParameters sPFileSaveBinaryParameters = new SPFileSaveBinaryParameters();
				sPFileSaveBinaryParameters.ETagMatch = ETag;
				sPFileSaveBinaryParameters.Properties = o;
				sPFileSaveBinaryParameters.LockIdMatch = text;
				sPFileSaveBinaryParameters.BITSSessionId = uploadId;
				sPFileSaveBinaryParameters.PersistBITSStreamInfo = true;
				SPFileSaveBinaryParameters sPFileSaveBinaryParameters2 = sPFileSaveBinaryParameters;
				if (SPBITSSession.CobaltBitsEnabled)
				{
					SPBITSSession.CloseAndCommit(this, uploadId, null, sPFileSaveBinaryParameters2);
				}
				else
				{
					Stream file = SPBITSSession.Close(this, uploadId);
					SaveBinary(file, sPFileSaveBinaryParameters2);
				}
			}
			catch (SPException)
			{
				SPFileBITSStreamInfo lastBITSCommit = LastBITSCommit;
				if (lastBITSCommit != null)
				{
					if (lastBITSCommit.BITSSessionID == uploadId)
					{
						ULS.SendTraceTag(9188450u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFile::FinishUpload stmInfo.BITSSessionID matches uploadId {0}. Return success.", uploadId);
						return this;
					}
					ULS.SendTraceTag(9188451u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "SPFile::FinishUpload stmInfo.BITSSessionID {0} does not match uploadId {1}", lastBITSCommit.BITSSessionID, uploadId);
				}
				throw;
			}
			return this;
		}
		throw new NotImplementedException();
	}

	[ClientCallableMethod]
	internal void CancelUpload(Guid uploadId)
	{
		if (ChunkUploadFeatureEnabled)
		{
			LargeFileUploadCallEvent largeFileUploadCallEvent = new LargeFileUploadCallEvent("CancelUpload", uploadId, 0L, 0L);
			largeFileUploadCallEvent.WriteLog();
			SPBITSSession.Cancel(this, uploadId);
			return;
		}
		throw new NotImplementedException();
	}

	internal SPBITSSession.UploadStatus GetUploadStatus(Guid uploadId)
	{
		if (ChunkUploadFeatureEnabled)
		{
			LargeFileUploadCallEvent largeFileUploadCallEvent = new LargeFileUploadCallEvent("GetUploadStatus", uploadId, 0L, 0L);
			largeFileUploadCallEvent.WriteLog();
			return SPBITSSession.GetStatus(this, uploadId);
		}
		throw new NotImplementedException();
	}

	internal static void WriteFileActivityLog(SPFile spFile, string fileActivity, string dstUrl, string userSharedWith = null, string sharingType = null, Guid machineId = default(Guid), Guid domainGuid = default(Guid))
	{
		if (spFile == null)
		{
			return;
		}
		try
		{
			WriteFileActivityLog(spFile.Web, spFile.Exists ? spFile.UniqueId : spFile.NewDocId, spFile.Name, SPFileSystemObjectType.File, dstUrl, (spFile.ParentFolder != null) ? spFile.ParentFolder.Url : string.Empty, (spFile.Web != null) ? spFile.Web.WebTemplateId : 0, (spFile.Web != null && spFile.Web.CurrentUser != null) ? spFile.Web.CurrentUser.LoginName : null, userSharedWith, sharingType, fileActivity, machineId, domainGuid);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6575319u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "WriteFileActivityLog failed with exception: {0}", ex.Message);
		}
	}

	internal static void WriteFolderActivityLog(SPListItem item, string fileActivity, string userSharedWith, string sharingType)
	{
		if (item != null && item.Folder != null)
		{
			WriteFileActivityLog(item.Web, item.Folder.UniqueId, item.Folder.Name, SPFileSystemObjectType.Folder, null, (item.Folder.ParentFolder != null) ? item.Folder.ParentFolder.Url : string.Empty, (item.Web != null) ? item.Web.WebTemplateId : 0, (item.Web != null && item.Web.CurrentUser != null) ? item.Web.CurrentUser.LoginName : null, userSharedWith, sharingType, fileActivity);
		}
	}

	internal static void WriteFolderActivityLog(SPFolder folder, string fileActivity, string userSharedWith, string sharingType)
	{
		if (folder != null)
		{
			WriteFileActivityLog(folder.ParentWeb, folder.UniqueId, folder.Name, SPFileSystemObjectType.Folder, null, (folder.ParentFolder != null) ? folder.ParentFolder.Url : string.Empty, (folder.ParentWeb != null) ? folder.ParentWeb.WebTemplateId : 0, (folder.ParentWeb != null && folder.ParentWeb.CurrentUser != null) ? folder.ParentWeb.CurrentUser.LoginName : null, userSharedWith, sharingType, fileActivity);
		}
	}

	internal static void WriteItemSharingActivityLog(SPListItem item, string fileActivity, string userSharedWith, string sharingType)
	{
		if (item != null)
		{
			if (item.FileSystemObjectType == SPFileSystemObjectType.File)
			{
				WriteFileActivityLog(item.File, fileActivity, null, userSharedWith, sharingType);
			}
			else if (item.FileSystemObjectType == SPFileSystemObjectType.Folder)
			{
				WriteFolderActivityLog(item, fileActivity, userSharedWith, sharingType);
			}
		}
	}

	internal static void WriteFileActivityLog(SPWeb spWeb, Guid documentId, string fileName, SPFileSystemObjectType objectType, string dstFileUrl, string parentFolderName, int webTemplateId, string userLogin, string userSharedWith, string sharingType, string fileActivity, Guid machineId = default(Guid), Guid domainGuid = default(Guid))
	{
		LogAuditFileActivityRecord(fileName, objectType, dstFileUrl, fileActivity, userLogin, userSharedWith, sharingType, documentId, webTemplateId, spWeb, parentFolderName, machineId, domainGuid);
	}

	internal static bool ShouldAddItemActivityLog(SPListItem item)
	{
		if (item != null)
		{
			if (item.FileSystemObjectType != SPFileSystemObjectType.File)
			{
				return item.FileSystemObjectType == SPFileSystemObjectType.Folder;
			}
			return true;
		}
		return false;
	}

	private static string GetIPAddress(HttpContext context)
	{
		if (context == null || context.Request == null)
		{
			return string.Empty;
		}
		string text = context.Request.Headers["X-FD-ClientIp"];
		if (string.IsNullOrEmpty(text))
		{
			text = context.Request.Headers["X-Forwarded-For"];
		}
		if (string.IsNullOrEmpty(text))
		{
			text = context.Request.ServerVariables["REMOTE_ADDR"];
		}
		if (text == null)
		{
			text = string.Empty;
		}
		return text;
	}

	private void ThrowIfNullProperties()
	{
		if (Properties == null)
		{
			throw new FileNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "FileNotFound"));
		}
	}

	private static void LogAuditFileActivityRecord(string srcFile, SPFileSystemObjectType objectType, string dstRelUrl, string fileActivity, string userLogin, string userSharedWith, string sharingType, Guid documentId, int webTemplateId, SPWeb spWeb, string parentFolderName, Guid machineId = default(Guid), Guid domainGuid = default(Guid))
	{
		if (!SPAuditLog.Enabled)
		{
			return;
		}
		try
		{
			SharePointFileOperationAuditRecord sharePointFileOperationAuditRecord = new SharePointFileOperationAuditRecord();
			sharePointFileOperationAuditRecord.Operation = fileActivity;
			sharePointFileOperationAuditRecord.SetUserProperties(userLogin);
			sharePointFileOperationAuditRecord.SetObjectInfoFromManagedPath(spWeb, parentFolderName, srcFile, fileActivity, dstRelUrl);
			sharePointFileOperationAuditRecord.ItemType = objectType.ToString();
			if (!string.IsNullOrEmpty(userSharedWith))
			{
				sharePointFileOperationAuditRecord.UserSharedWith = sharePointFileOperationAuditRecord.ConvertSpLoginToUserId(userSharedWith);
			}
			sharePointFileOperationAuditRecord.SharingType = sharingType;
			if (domainGuid != Guid.Empty)
			{
				sharePointFileOperationAuditRecord.MachineDomainInfo = domainGuid.ToString();
			}
			if (machineId != Guid.Empty)
			{
				sharePointFileOperationAuditRecord.MachineId = machineId.ToString();
			}
			Dictionary<string, KeyValuePair<bool, string>> dictionary = new Dictionary<string, KeyValuePair<bool, string>>();
			dictionary.Add(SPAuditLog.FileOperationPropertyKeys[0], new KeyValuePair<bool, string>(key: false, documentId.ToString()));
			Guid guid = spWeb?.Site.ID ?? Guid.Empty;
			dictionary.Add(SPAuditLog.FileOperationPropertyKeys[1], new KeyValuePair<bool, string>(key: false, guid.ToString()));
			dictionary.Add(SPAuditLog.FileOperationPropertyKeys[2], new KeyValuePair<bool, string>(key: false, webTemplateId.ToString()));
			dictionary.Add(SPAuditLog.FileOperationPropertyKeys[3], new KeyValuePair<bool, string>(key: true, parentFolderName));
			dictionary.Add(SPAuditLog.FileOperationPropertyKeys[4], new KeyValuePair<bool, string>(key: false, sharePointFileOperationAuditRecord.ItemType));
			SPAuditLog.WriteAudit(sharePointFileOperationAuditRecord, dictionary);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8185872u, ULSCat.msoulscat_WSS_Usage, ULSTraceLevel.Unexpected, "Exception in SPFile.LogAuditFileActivityRecord() Error message: {0}", ex);
		}
	}
}
