using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents an item in the Recycle Bin for a Web site or a site collection.</summary>
[ClientCallableType(Name = "RecycleBinItem", ServerTypeId = "{5ebf462e-9e9a-440c-992b-abbb3916563d}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "ObjectUrlPath", EntityKeyPropertyNames = "ID", DeleteMethodClientName = "DeleteObject", ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/web/RecycleBin({recyclebinitemid})")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPRecycleBinItem : IComparable
{
	private readonly SPRecycleBinItemCollection m_items;

	private readonly object[,] m_properties;

	private readonly int m_index;

	private readonly Guid m_id;

	private SPWeb m_web;

	private string m_imageUrl;

	private object[,] Properties => m_properties;

	/// <summary>Gets the Web site from which the item was deleted.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb Web
	{
		get
		{
			if (m_web == null && ItemType != SPRecycleBinItemType.Web)
			{
				if (m_items.Web != null)
				{
					m_web = m_items.Web;
				}
				else
				{
					Guid guid = new Guid((byte[])Properties[17, m_index]);
					if (m_items.m_dictWebs.ContainsKey(guid))
					{
						m_web = m_items.m_dictWebs[guid];
					}
					else
					{
						m_web = m_items.Site.AllWebs[guid];
						m_items.m_dictWebs.Add(guid, m_web);
					}
				}
			}
			return m_web;
		}
	}

	internal Guid WebId
	{
		get
		{
			if (m_web != null)
			{
				return m_web.ID;
			}
			if (m_items.Web != null)
			{
				return m_items.Web.ID;
			}
			return new Guid((byte[])Properties[17, m_index]);
		}
	}

	private SPSite Site
	{
		get
		{
			if (m_items.Site != null)
			{
				return m_items.Site;
			}
			return m_items.Web.Site;
		}
	}

	private SPWebApplication WebApplication => Site.WebApplication;

	/// <summary>Gets the GUID of the item.</summary>
	/// <returns>A System.Guid object that identifies the transaction ID of the delete transaction. This value does not correspond to the original ID of the item.</returns>
	[ClientCallable(Name = "Id")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	public Guid ID => m_id;

	internal string CanonicalId => SPObjectFactory.GetRecycleBinItemCanonicalId(m_items, this);

	internal Uri ObjectUrlPath => SPObjectUrlPath.GetUrlPath(m_items, this);

	/// <summary>Gets the Rrecycle Bin stage of the item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemState" /> value that indicates the Recycle Bin stage of the item.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST NOT be None")]
	[ClientCallable]
	public SPRecycleBinItemState ItemState => (SPRecycleBinItemState)(byte)Properties[14, m_index];

	/// <summary>Gets the type of the Recycle Bin item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemType" /> value that indicates the type of the Recycle Bin item.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST NOT be None")]
	[ClientCallable]
	public SPRecycleBinItemType ItemType => (SPRecycleBinItemType)(byte)Properties[12, m_index];

	internal SPRecycleBinItemType OriginalItemType => (SPRecycleBinItemType)(byte)Properties[13, m_index];

	/// <summary>Gets the title of the item.</summary>
	/// <returns>A string that contains the item title.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Title => (string)Properties[0, m_index];

	internal string TitleAlternative => GetTitleAlternative(LeafName);

	/// <summary>Gets the Web site–relative URL of the list or folder that originally contained the item.</summary>
	/// <returns>A string that contains the Web site–relative URL of the list or folder that originally contained the item.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 256)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.RelativeUrl)]
	[ClientCallable]
	public string DirName => (string)Properties[1, m_index];

	/// <summary>Gets the leaf name of the item.</summary>
	/// <returns>A string that contains the leaf name of the item.</returns>
	[ClientCallableConstraint(FixedId = "illegalchars", Type = ClientCallableConstraintType.Custom, Value = "It MUST NOT contain the following characters: ([\"#%\\*:<>?\\\\|\\x7F]). ")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 260)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string LeafName => (string)Properties[2, m_index];

	/// <summary>Gets the user who originally created the item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who originally created the item.</returns>
	[ClientCallable]
	public SPUser Author
	{
		get
		{
			int authorId = AuthorId;
			if (authorId == -1)
			{
				return null;
			}
			if (Web != null)
			{
				return Web.SiteUsers.GetByID(authorId);
			}
			if (Site != null && Site.RootWeb != null)
			{
				return Site.RootWeb.SiteUsers.GetByID(authorId);
			}
			return null;
		}
	}

	/// <summary>Gets the Windows SharePoint Services user ID of the user who originally created the item.</summary>
	/// <returns>A 32-bit integer that identifies the user ID of the user who originally created the item.</returns>
	public int AuthorId
	{
		get
		{
			object obj = Properties[3, m_index];
			if (obj == null)
			{
				return -1;
			}
			return (int)obj;
		}
	}

	/// <summary>Gets the display name of the user who originally created the item.</summary>
	/// <returns>A string that contains the display name of the user who originally created the item.</returns>
	public string AuthorName => (string)Properties[4, m_index];

	/// <summary>Gets the e-mail address of the user who originally created the item.</summary>
	/// <returns>A string that contains the e-mail address of the user who originally created the item.</returns>
	public string AuthorEmail => (string)Properties[5, m_index];

	/// <summary>Gets the user who deleted the item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user who deleted the item.</returns>
	[ClientCallable]
	public SPUser DeletedBy
	{
		get
		{
			int id = (int)Properties[8, m_index];
			if (Web != null)
			{
				return Web.SiteUsers.GetByID(id);
			}
			if (Site != null && Site.RootWeb != null)
			{
				return Site.RootWeb.SiteUsers.GetByID(id);
			}
			return null;
		}
	}

	/// <summary>Gets the ID of the user who deleted the item.</summary>
	/// <returns>A 32-bit integer that identifies the user who deleted the item.</returns>
	public int DeletedById => (int)Properties[8, m_index];

	/// <summary>Gets the display name of the user who deleted the item.</summary>
	/// <returns>A string that contains the display name of the user who deleted the item.</returns>
	public string DeletedByName => (string)Properties[9, m_index];

	/// <summary>Gets the e-mail address of the user who deleted the item.</summary>
	/// <returns>A string that contains the e-mail address of the user who deleted the item.</returns>
	public string DeletedByEmail => (string)Properties[10, m_index];

	/// <summary>Gets the date and time that the item was deleted.</summary>
	/// <returns>A System.DateTime structure that contains the date and time that the item was deleted.</returns>
	[ClientCallable]
	public DateTime DeletedDate => DateTime.SpecifyKind(SPUtility.CreateDateTimeFromSqlString((string)Properties[6, m_index]), DateTimeKind.Utc);

	/// <summary>Gets the size of the item in bytes.</summary>
	/// <returns>A 64-bit integer that indicates the size of the item in bytes. </returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MinValue, Value = 0)]
	[ClientCallable]
	public long Size => (long)Properties[7, m_index];

	public string ProgId => (string)Properties[16, m_index];

	/// <summary>Gets the server-relative URL to the icon of the item.</summary>
	/// <returns>A string that contains the server-relative URL to the icon of the item; for example, /_layouts/images/MyImage.gf.</returns>
	public string ImageUrl
	{
		get
		{
			if (m_imageUrl == null)
			{
				if (ItemType == SPRecycleBinItemType.File || ItemType == SPRecycleBinItemType.FileVersion || ItemType == SPRecycleBinItemType.Attachment)
				{
					m_imageUrl = "/" + SPUtility.ContextLayoutsFolder + "/images/" + SPUtility.MapToIcon(Web, LeafName, (ProgId != null) ? ProgId : string.Empty);
				}
				else if (ItemType == SPRecycleBinItemType.Folder || ItemType == SPRecycleBinItemType.FolderWithLists)
				{
					m_imageUrl = "/" + SPUtility.ContextLayoutsFolder + "/images/folder.gif";
				}
				else if (ItemType == SPRecycleBinItemType.CascadeParent)
				{
					m_imageUrl = "/" + SPUtility.ContextLayoutsFolder + "/images/cascadedeleteparent.gif";
				}
				else if (ItemType == SPRecycleBinItemType.Web)
				{
					m_imageUrl = "/" + SPUtility.ContextLayoutsFolder + "/images/SharePointFoundation16.png";
				}
				else
				{
					m_imageUrl = (string)Properties[15, m_index];
				}
			}
			return m_imageUrl;
		}
	}

	internal SPRecycleBinItem(SPRecycleBinItemCollection items, int index)
	{
		m_items = items;
		m_index = index;
		m_properties = items.m_properties;
		m_id = new Guid((byte[])m_properties[11, m_index]);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	int IComparable.CompareTo(object o)
	{
		SPRecycleBinItem sPRecycleBinItem = (SPRecycleBinItem)o;
		int num = 0;
		if (ItemType == SPRecycleBinItemType.List || ItemType == SPRecycleBinItemType.FolderWithLists)
		{
			num--;
		}
		if (sPRecycleBinItem.ItemType == SPRecycleBinItemType.List || sPRecycleBinItem.ItemType == SPRecycleBinItemType.FolderWithLists)
		{
			num++;
		}
		if (num != 0)
		{
			return num;
		}
		num = DirName.CompareTo(sPRecycleBinItem.DirName);
		if (num != 0)
		{
			return num;
		}
		num = Title.CompareTo(sPRecycleBinItem.Title);
		if (num != 0)
		{
			return num;
		}
		return ID.CompareTo(sPRecycleBinItem.ID);
	}

	internal static string GetTitleAlternative(string leafName)
	{
		if (!string.IsNullOrEmpty(leafName))
		{
			int i;
			for (i = 0; i < leafName.Length && char.IsDigit(leafName, i); i++)
			{
			}
			if (i > 0)
			{
				return SPResource.GetString("IdAsTitle", leafName.Substring(0, i));
			}
		}
		return string.Empty;
	}

	/// <summary>Moves the item from the end-user Recycle Bin to the second stage Recycle Bin of the site collection.</summary>
	public void MoveToSecondStage()
	{
		if (ItemState != SPRecycleBinItemState.FirstStageRecycleBin)
		{
			throw new InvalidOperationException();
		}
		if (WebApplication.SecondStageRecycleBinQuota == 0)
		{
			throw new InvalidOperationException();
		}
		if (!SPRecycleBinUtility.MoveToSecondStage(Site, Web, ID))
		{
			throw new InvalidOperationException();
		}
		m_items.SetAsDirty();
	}

	/// <summary>Deletes the item permanently from the Recycle Bin.</summary>
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	public void Delete()
	{
		int num = SPRecycleBinUtility.Delete(Site, Web, ID);
		if ((-2147024896 | num) == -2147024860)
		{
			throw new SPQueryThrottledException();
		}
		if (num != 0)
		{
			throw new InvalidOperationException();
		}
		m_items.SetAsDirty();
		DeleteApp();
	}

	internal void DeleteApp()
	{
		if (ItemType != SPRecycleBinItemType.App)
		{
			return;
		}
		Guid appInstanceId = Guid.Parse(LeafName);
		if (Web.CurrentUser.UserToken.IsSystemAccount)
		{
			if (SPAppCatalog.TryGetAppInstance(Site, appInstanceId, out var instance))
			{
				SPApp.SuperuserUninstall(instance, Site.ID, Site.SqlSession, Site.ContentDatabaseId);
			}
		}
		else
		{
			SPAppCatalog.GetAppInstance(Web, appInstanceId)?.Uninstall();
		}
	}

	/// <summary>Restores the item to its original location.</summary>
	[ClientCallableExceptionConstraint(FixedId = "2", ErrorCode = -2147024713, Condition = "A List with the same name already exists", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "3", ErrorCode = -2130575168, Condition = "1)Duplicate values for the file were found for the columns in the list \n2)Duplicate values for the folder were found for the columns in the list \n3)Duplicate values for the listitem were found for the columns in the list \n4)The restore of one of the Recycle Bin items in the batch failed because of above.", ErrorType = typeof(SPException))]
	[ClientCallableExceptionConstraint(FixedId = "4", ErrorCode = -2147024816, Condition = "A file or folder with the same name already exists", ErrorType = typeof(SPException))]
	[ClientCallableMethod(RemoveThisObjectFromParentCollection = true)]
	public void Restore()
	{
		SQM.DpIncrementOne(SQMDP.DATAID_RECYCLERESTORES);
		SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
		try
		{
			if (ItemType == SPRecycleBinItemType.App)
			{
				Guid appInstanceId = Guid.Parse(LeafName);
				SPAppCatalog.GetAppInstance(Web, appInstanceId)?.Restore();
			}
			else if (m_items.BinType == SPRecycleBinType.SiteRecycleBin)
			{
				m_items.Site.Request.RestoreAdminRecycleBinItem(m_items.Site.Url, ID, sP2DSafeArrayWriter);
			}
			else
			{
				Web.Request.RestoreRecycleBinItem(Web.Url, ID, sP2DSafeArrayWriter);
			}
			if (ItemType == SPRecycleBinItemType.Web)
			{
				ULS.SendTraceTag(1975831u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Restored web at url {0}. Checking if parent site collection {1} needs upgrade", DirName + "/" + LeafName, Site.Url);
				if (Site.NeedsUpgradeByType(versionUpgrade: false, recursive: true))
				{
					ULS.SendTraceTag(1975832u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Site collection {0} needs upgrade. Running B2B upgrade on it.", Site.Url);
					Site.RunUpgradeSiteSession(versionUpgrade: false, queueOnly: false, sendEmail: false);
				}
			}
		}
		catch (SPQueryThrottledException)
		{
			throw;
		}
		catch (SPException ex2)
		{
			SPRecycleBinRestoreErrorData errorData = SPRecycleBinRestoreErrorData.GetErrorData(ex2, this, sP2DSafeArrayWriter);
			SPRecycleBinUtility.ThrowAppropriateRestoreException(errorData);
			throw;
		}
		m_items.SetAsDirty();
	}
}
