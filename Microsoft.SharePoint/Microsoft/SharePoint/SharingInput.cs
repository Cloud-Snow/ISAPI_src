using System;
using System.Collections.Specialized;
using System.Web;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SharingInput
{
	private const string OBJECT_FIELD_NAME = "obj";

	private const string ACL_OBJECT_FIELD_NAME = "acl_obj";

	internal ShareObjectType ShareObjectType;

	internal string ShareObjectString;

	private string url;

	internal bool UseSimplifiedRoles { get; set; }

	internal SPWeb Web { get; set; }

	internal SPList List
	{
		get
		{
			if (PathInfo == null)
			{
				return null;
			}
			try
			{
				return PathInfo.List;
			}
			catch (Exception)
			{
				return null;
			}
		}
	}

	internal SPListItem ListItem
	{
		get
		{
			if (PathInfo == null)
			{
				return null;
			}
			try
			{
				return PathInfo.ListItem;
			}
			catch (Exception)
			{
				return null;
			}
		}
	}

	internal HttpContext Context { get; set; }

	internal int GroupId { get; set; }

	internal bool AddToGroupMode => GroupId > 0;

	internal DocumentInformation PathInfo { get; set; }

	internal AclUIMode AclMode => GetModeFromObjects(Web, List, ListItem);

	internal string Url
	{
		get
		{
			if (PathInfo != null)
			{
				return PathInfo.DocId;
			}
			return url;
		}
	}

	private SharingInput(HttpContext context, string url, SPWeb web, int groupId, bool useSimplifiedRoles, ShareObjectType objtype, string objstring)
	{
		this.url = url;
		Context = context;
		Web = web;
		GroupId = groupId;
		UseSimplifiedRoles = useSimplifiedRoles;
		ShareObjectType = objtype;
		ShareObjectString = objstring;
	}

	private SharingInput(HttpContext context, DocumentInformation docinfo, int groupId, bool useSimplifiedRoles)
	{
		Context = context;
		Web = docinfo.Web;
		PathInfo = docinfo;
		GroupId = groupId;
		UseSimplifiedRoles = useSimplifiedRoles;
	}

	internal static SharingInput CreateSharingInputFromPath(HttpContext context, string url, int groupId, bool useSimplifiedRoles)
	{
		Uri uri = new Uri(url);
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uri.Query);
		if (nameValueCollection.Get("forSharing") != null || nameValueCollection.Get("acl_obj") != null || nameValueCollection.Get("obj") != null || nameValueCollection.Get("objURL") != null || nameValueCollection.Get("List") != null)
		{
			return CreateLegacySharingInput(context, url, groupId, useSimplifiedRoles);
		}
		return CreateSharingInput(context, url, groupId, useSimplifiedRoles);
	}

	internal static SharingInput CreateSharingInput(HttpContext context, string url, int groupId, bool useSimplifiedRoles)
	{
		DocumentInformation docinfo = new DocumentInformation(url, useContext: false);
		return new SharingInput(context, docinfo, groupId, useSimplifiedRoles);
	}

	internal static SharingInput CreateLegacySharingInput(HttpContext context, string url, int groupId, bool useSimplifiedRoles)
	{
		Uri uri = new Uri(url);
		DocumentInformation documentInformation = new DocumentInformation(url, useContext: false);
		SPWeb web = documentInformation.Web;
		if (web.Site.CompatibilityLevel < 15)
		{
			SPReliabilityMonitorBase.WriteUsageTag(7094468u, "ShareObject API called in 14 mode.");
			throw new NotImplementedException();
		}
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uri.Query);
		ShareObjectType objtype = ShareObjectType.ObjectName;
		string value = nameValueCollection.Get("forSharing");
		if (!string.IsNullOrWhiteSpace(value) && "1".Equals(value, StringComparison.OrdinalIgnoreCase))
		{
			useSimplifiedRoles = true;
		}
		string objstring;
		if (SPSharingUtility.FValidString(nameValueCollection.Get("acl_obj")))
		{
			objstring = nameValueCollection.Get("acl_obj");
		}
		else if (SPSharingUtility.FValidString(nameValueCollection.Get("obj")))
		{
			objstring = nameValueCollection.Get("obj");
		}
		else if (SPSharingUtility.FValidString(nameValueCollection.Get("objURL")))
		{
			objstring = nameValueCollection.Get("objURL");
			objtype = ShareObjectType.ObjectUrl;
		}
		else
		{
			string text = nameValueCollection.Get("List");
			if (SPSharingUtility.FValidString(text))
			{
				SPList sPList = null;
				if (web != null)
				{
					sPList = web.Lists.GetById(new Guid(text));
				}
				string text2 = ((sPList == null || sPList.BaseType != SPBaseType.DocumentLibrary) ? ",list" : ",doclib");
				objstring = text + text2;
			}
			else
			{
				objstring = web.Url + ",web";
			}
		}
		return new SharingInput(context, url, web, groupId, useSimplifiedRoles, objtype, objstring);
	}

	private static AclUIMode GetModeFromObjects(SPWeb web, SPList list, SPListItem item)
	{
		AclUIMode aclUIMode = AclUIMode.WEB;
		if (item != null)
		{
			if (item.ParentList.BaseType == SPBaseType.DocumentLibrary)
			{
				if ((string)item["FSObjType"] == "1")
				{
					string strProgID = "";
					if (item["HTML_x0020_File_x0020_Type"] != null)
					{
						strProgID = item["HTML_x0020_File_x0020_Type"].ToString();
					}
					string value = SPUtility.MapToControl(web, item.Url, strProgID);
					if (!string.IsNullOrEmpty(value))
					{
						return AclUIMode.DOCUMENT;
					}
					return AclUIMode.DOCLIBFOLDER;
				}
				return AclUIMode.DOCUMENT;
			}
			if ((string)item["FSObjType"] == "1")
			{
				return AclUIMode.FOLDER;
			}
			return AclUIMode.LISTITEM;
		}
		if (list != null)
		{
			if (list.BaseType == SPBaseType.DocumentLibrary)
			{
				return AclUIMode.DOCLIB;
			}
			return AclUIMode.LIST;
		}
		return AclUIMode.WEB;
	}
}
