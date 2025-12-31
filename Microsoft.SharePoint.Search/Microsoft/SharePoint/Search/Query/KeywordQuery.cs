using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

[ClientCallableType(Name = "KeywordQuery", ServerTypeId = "{80173281-FFFD-47b6-9A49-312E06FF8428}", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class KeywordQuery : Query
{
	private SPTimeZone _TimeZone;

	private KeywordQueryPropertiesType_Client keywordQueryProperties_Client;

	public StringCollection SelectProperties => KeywordQueryProperties.SelectProperties;

	[ClientCallableProperty(Name = "SelectProperties", RequiredRight = ResourceRight.None)]
	public ClientStringCollection SelectProperties_Client => new ClientStringCollection(KeywordQueryProperties.SelectProperties);

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public SortCollection SortList => KeywordQueryProperties.SortList;

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public bool EnableSorting
	{
		get
		{
			return KeywordQueryProperties.EnableSorting;
		}
		set
		{
			KeywordQueryProperties.EnableSorting = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public ReorderingRuleCollection ReorderingRules
	{
		get
		{
			return KeywordQueryProperties.ReorderingRules;
		}
		set
		{
			KeywordQueryProperties.ReorderingRules = value;
		}
	}

	[ClientCallableProperty(RequiredRight = ResourceRight.None)]
	public string HiddenConstraints
	{
		get
		{
			return KeywordQueryProperties.HiddenConstraints;
		}
		set
		{
			KeywordQueryProperties.HiddenConstraints = value;
		}
	}

	public bool EnableUrlSmashing
	{
		get
		{
			return KeywordQueryProperties.EnableUrlSmashing;
		}
		set
		{
			KeywordQueryProperties.EnableUrlSmashing = value;
		}
	}

	public SPTimeZone TimeZone
	{
		get
		{
			return _TimeZone;
		}
		set
		{
			_TimeZone = value;
			KeywordQueryProperties.TimeZoneID = ((int?)value?.ID) ?? (-1);
		}
	}

	[ClientCallableProperty(Name = "TimeZoneId", RequiredRight = ResourceRight.None)]
	public int TimeZoneId
	{
		get
		{
			if (_TimeZone == null)
			{
				return -1;
			}
			return _TimeZone.ID;
		}
		set
		{
			TimeZone = TimeZoneManager.LookupTimeZone(value);
		}
	}

	public string SearchTerms => base.QueryProxy.GetSearchTerms(KeywordQueryProperties);

	internal KeywordQueryProperties KeywordQueryProperties => base.QueryProperties as KeywordQueryProperties;

	[ClientCallableProperty(Name = "Properties", RequiredRight = ResourceRight.None)]
	public KeywordQueryPropertiesType_Client KeywordQueryProperties_Client
	{
		get
		{
			if (keywordQueryProperties_Client == null)
			{
				keywordQueryProperties_Client = new KeywordQueryPropertiesType_Client(KeywordQueryProperties);
			}
			return keywordQueryProperties_Client;
		}
	}

	public KeywordQuery(string Application)
		: base(Application)
	{
	}

	public KeywordQuery(SPSite site)
		: base(site)
	{
	}

	public KeywordQuery(SPWeb web)
		: base(web)
	{
	}

	[ClientCallableMethod(RequiredRight = ResourceRight.None)]
	public KeywordQuery()
		: base((SPWeb)null)
	{
	}

	internal override void SerializeQuery(XmlTextWriter xmlWriter)
	{
		base.SerializeQuery(xmlWriter);
		xmlWriter.WriteAttributeString("KeywordType", bool.TrueString);
		xmlWriter.WriteAttributeString("HiddenConstraints", KeywordQueryProperties.HiddenConstraints);
		xmlWriter.WriteEndElement();
	}

	internal override void DeserializeQuery(XmlTextReader xmlReader)
	{
		base.DeserializeQuery(xmlReader);
		KeywordQueryProperties.HiddenConstraints = xmlReader.GetAttribute("HiddenConstraints");
		if (string.IsNullOrEmpty(KeywordQueryProperties.HiddenConstraints))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "HiddenConstraints");
		}
	}

	internal override void SetQueryAuditData()
	{
		AuditEvent(KeywordQueryProperties.HiddenConstraints);
	}

	internal override QueryProperties CreateQueryProperties()
	{
		return new KeywordQueryProperties();
	}

	internal override ISearchQueryServiceApplication CreateQueryProxy(string Application)
	{
		return new KeywordQueryInternal(Application);
	}

	internal override void PreQueryExecute()
	{
		base.PreQueryExecute();
		if (SelectProperties.Count == 0)
		{
			KeywordQueryProperties keywordQueryProperties = (KeywordQueryProperties)base.QueryProperties;
			keywordQueryProperties.SelectProperties = Configuration.Properties;
		}
	}
}
