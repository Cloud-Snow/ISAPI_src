using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Conveys the context of a document conversion.</summary>
[Obsolete("This class is obsolete.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPExecutingConversionRequest
{
	private Guid m_TransformerId;

	private string m_NewFileName;

	private string m_ConfigInfo = string.Empty;

	private string m_PeopleToAlert = string.Empty;

	private string m_AccountName = string.Empty;

	private string m_SiteUrl = string.Empty;

	private string m_HandlerAssembly = string.Empty;

	private string m_HandlerClass = string.Empty;

	private bool m_SendACopy;

	private Guid m_SiteId;

	private Guid m_WebId;

	private Guid m_FileId;

	/// <summary>Gets the GUID of the document converter.</summary>
	/// <returns>A System.Guid object that identifies the document converter.</returns>
	[Obsolete("This member is obsolete.", false)]
	public Guid ConverterId => m_TransformerId;

	/// <summary>Gets the requested name of the file to be created as a result of the conversion, as passed to the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method.</summary>
	/// <returns>A string that contains the name of the file to be created.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string NewFileName => m_NewFileName;

	/// <summary>Gets the string that is passed to the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method of the <see cref="T:Microsoft.SharePoint.SPFile" /> class as configuration information.</summary>
	/// <returns>A string that contains the configuration information.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string ConfigInfo => m_ConfigInfo;

	/// <summary>Gets the e-mail addresses to which to send mail when the conversion is completed, as passed to the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method.</summary>
	/// <returns>A string that contains the e-mail addresses.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string PeopleToAlert => m_PeopleToAlert;

	/// <summary>Gets the name of the user who is requesting the conversion.</summary>
	/// <returns>A string that contains the name of the user.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string AccountName => m_AccountName;

	/// <summary>Gets the URL of the Web site that contains the file that is being converted.</summary>
	/// <returns>A string that contains the URL of the Web site.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string SiteUrl => m_SiteUrl;

	/// <summary>Gets the name of the assembly that contains the class that implements the <see cref="T:Microsoft.SharePoint.ISPConversionProcessor" /> interface as specified by the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method request.</summary>
	/// <returns>A string that contains the name of the assembly.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string HandlerAssembly => m_HandlerAssembly;

	/// <summary>Gets the name of the class that implements the <see cref="T:Microsoft.SharePoint.ISPConversionProcessor" /> interface as specified by the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method request.</summary>
	/// <returns>A string that contains the name of the class.</returns>
	[Obsolete("This member is obsolete.", false)]
	public string HandlerClass => m_HandlerClass;

	/// <summary>Gets a Boolean value that indicates whether the e-mail message to send when the conversion is completed contains a copy of the converted document, as requested by the call to the <see cref="M:Microsoft.SharePoint.SPFile.Convert(System.Guid,System.String,System.String,System.String,System.String,System.Byte,System.String,System.Boolean,System.Boolean,System.Guid@)" /> method.</summary>
	/// <returns>true if the e-mail message is sent when the conversion is completed; otherwise, false.</returns>
	[Obsolete("This member is obsolete.", false)]
	public bool SendACopy => m_SendACopy;

	/// <summary>Gets the GUID of the site collection object that contains the file that is being converted.</summary>
	/// <returns>A System.Guid object that identifies the site collection.</returns>
	[Obsolete("This member is obsolete.", false)]
	public Guid SiteId => m_SiteId;

	/// <summary>Gets the GUID of the Web site that contains the file that is being converted.</summary>
	/// <returns>A System.Guid object that identifies the Web site.</returns>
	[Obsolete("This member is obsolete.", false)]
	public Guid WebId => m_WebId;

	/// <summary>Gets the GUID of the file that is being converted.</summary>
	/// <returns>A System.Guid object that identifies the file.</returns>
	[Obsolete("This member is obsolete.", false)]
	public Guid FileId => m_FileId;

	/// <summary>Gets a Boolean value that indicates whether the object is fully instantiated.</summary>
	/// <returns>true if the object is fully instantiated; otherwise, false.</returns>
	[Obsolete("This member is obsolete.", false)]
	public bool Valid
	{
		get
		{
			if (ConverterId != Guid.Empty && SiteId != Guid.Empty && WebId != Guid.Empty)
			{
				return FileId != Guid.Empty;
			}
			return false;
		}
	}

	/// <summary>Do not instantiate an <see cref="T:Microsoft.SharePoint.SPExecutingConversionRequest" /> object because the document conversion framework handles this.</summary>
	[Obsolete("This member is obsolete.", false)]
	public SPExecutingConversionRequest()
	{
	}

	internal bool FInit(Guid TransformerId, string NewFileName, string ConfigInfo, string PeopleToAlert, string AccountName, string SiteUrl, string HandlerAssembly, string HandlerClass, bool SendACopy, Guid SiteId, Guid WebId, Guid FileId)
	{
		m_TransformerId = TransformerId;
		m_NewFileName = NewFileName;
		m_ConfigInfo = ConfigInfo;
		m_PeopleToAlert = PeopleToAlert;
		m_AccountName = AccountName;
		m_SiteUrl = SiteUrl;
		m_HandlerAssembly = HandlerAssembly;
		m_HandlerClass = HandlerClass;
		m_SendACopy = SendACopy;
		m_SiteId = SiteId;
		m_WebId = WebId;
		m_FileId = FileId;
		return true;
	}

	internal bool FInit(Hashtable htProps)
	{
		if (htProps.ContainsKey(SPDTUtils.AccountName))
		{
			m_AccountName = htProps[SPDTUtils.AccountName] as string;
		}
		if (htProps.ContainsKey(SPDTUtils.ConfigInfo))
		{
			m_ConfigInfo = htProps[SPDTUtils.ConfigInfo] as string;
		}
		if (htProps.ContainsKey(SPDTUtils.FileId))
		{
			m_FileId = new Guid(htProps[SPDTUtils.FileId] as string);
		}
		if (htProps.ContainsKey(SPDTUtils.NewFileName))
		{
			m_NewFileName = htProps[SPDTUtils.NewFileName] as string;
		}
		if (htProps.ContainsKey(SPDTUtils.PeopleToAlert))
		{
			m_PeopleToAlert = htProps[SPDTUtils.PeopleToAlert] as string;
		}
		if (htProps.ContainsKey(SPDTUtils.HandlerAssembly) && htProps.ContainsKey(SPDTUtils.HandlerClass))
		{
			m_HandlerAssembly = htProps[SPDTUtils.HandlerAssembly] as string;
			m_HandlerClass = htProps[SPDTUtils.HandlerClass] as string;
		}
		if (htProps.ContainsKey(SPDTUtils.TransformerId))
		{
			m_TransformerId = new Guid(htProps[SPDTUtils.TransformerId] as string);
		}
		if (htProps.ContainsKey(SPDTUtils.SendACopy))
		{
			m_SendACopy = bool.Parse(htProps[SPDTUtils.SendACopy] as string);
		}
		if (htProps.ContainsKey(SPDTUtils.SiteId))
		{
			m_SiteId = new Guid(htProps[SPDTUtils.SiteId] as string);
		}
		if (htProps.ContainsKey(SPDTUtils.SiteUrl))
		{
			m_SiteUrl = htProps[SPDTUtils.SiteUrl] as string;
		}
		if (htProps.ContainsKey(SPDTUtils.WebId))
		{
			m_WebId = new Guid(htProps[SPDTUtils.WebId] as string);
		}
		return Valid;
	}

	/// <summary>Used internally to return the properties of the object as a byte array.</summary>
	/// <returns>A Byte array that contains the properties.</returns>
	[Obsolete("This member is obsolete.", false)]
	public byte[] ToByteArray()
	{
		Hashtable hashtable = new Hashtable(12);
		hashtable.Add(SPDTUtils.AccountName, AccountName);
		if (!string.IsNullOrEmpty(ConfigInfo))
		{
			hashtable.Add(SPDTUtils.ConfigInfo, ConfigInfo);
		}
		hashtable.Add(SPDTUtils.FileId, FileId);
		if (!string.IsNullOrEmpty(HandlerAssembly) && !string.IsNullOrEmpty(HandlerClass))
		{
			hashtable.Add(SPDTUtils.HandlerAssembly, HandlerAssembly);
			hashtable.Add(SPDTUtils.HandlerClass, HandlerClass);
		}
		hashtable.Add(SPDTUtils.NewFileName, NewFileName);
		if (!string.IsNullOrEmpty(PeopleToAlert))
		{
			hashtable.Add(SPDTUtils.PeopleToAlert, PeopleToAlert);
		}
		hashtable.Add(SPDTUtils.SendACopy, SendACopy);
		hashtable.Add(SPDTUtils.SiteId, SiteId);
		hashtable.Add(SPDTUtils.SiteUrl, SiteUrl);
		hashtable.Add(SPDTUtils.TransformerId, ConverterId);
		hashtable.Add(SPDTUtils.WebId, WebId);
		return SPDTUtils.EncodeProperties(hashtable);
	}
}
