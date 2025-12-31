using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedDataLink", ServerTypeId = "B75FD87C-C0F0-4A07-B46D-A63C7240EAFC", ValueObject = true)]
[DataContract(Name = "MDL", Namespace = "http://Microsoft/Office/Server/Microfeed")]
[Obsolete("Please use SPSocialPostDefinitionDataItem instead", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMicrofeedDataLink
{
	[ClientCallableProperty]
	[DataMember(Name = "a", EmitDefaultValue = false)]
	public string PlaceHolderName { get; set; }

	[ClientCallableProperty]
	[DataMember(Name = "b", EmitDefaultValue = false)]
	public SPMicrofeedDataLinkTypes DataLinkType { get; set; }

	[ClientCallableProperty]
	[DataMember(Name = "c", EmitDefaultValue = false)]
	public string Name { get; set; }

	[ClientCallableProperty]
	[DataMember(Name = "d", EmitDefaultValue = false)]
	public string StringValue { get; set; }

	[ClientCallableProperty]
	[DataMember(Name = "e", EmitDefaultValue = false)]
	public Guid UniqueId { get; set; }

	[DataMember(Name = "f", EmitDefaultValue = false)]
	public string AccountName { get; set; }

	[ClientCallableProperty]
	public Uri UriValue
	{
		get
		{
			if (Uri.TryCreate(StringValue, UriKind.Absolute, out var result))
			{
				return result;
			}
			return null;
		}
		set
		{
			Uri uri = value;
			if (uri != null)
			{
				if (uri.OriginalString.StartsWith("www.", StringComparison.OrdinalIgnoreCase))
				{
					uri = new Uri("http://" + uri.OriginalString);
				}
				StringValue = uri.AbsoluteUri;
			}
		}
	}

	[ClientCallableProperty]
	public DateTime DateTimeValue
	{
		get
		{
			if (DataLinkType == SPMicrofeedDataLinkTypes.DateTime && DateTime.TryParse(StringValue, out var result))
			{
				return result;
			}
			return new DateTime(0L);
		}
		set
		{
			DateTime dateTime = value;
			StringValue = dateTime.ToString("r", CultureInfo.CurrentCulture);
		}
	}

	public SPMicrofeedDataLink()
		: this(string.Empty, Guid.NewGuid(), string.Empty, string.Empty, SPMicrofeedDataLinkTypes.None)
	{
	}

	public SPMicrofeedDataLink(string name, Uri value, SPMicrofeedDataLinkTypes dataLinkType)
		: this(string.Empty, Guid.NewGuid(), name, value.AbsoluteUri, dataLinkType)
	{
	}

	public SPMicrofeedDataLink(string placeHolderName, string value, SPMicrofeedDataLinkTypes dataLinkType)
		: this(placeHolderName, Guid.NewGuid(), string.Empty, value, dataLinkType)
	{
	}

	public SPMicrofeedDataLink(string placeHolderName, string name, string value, SPMicrofeedDataLinkTypes dataLinkType)
		: this(placeHolderName, Guid.NewGuid(), name, value, dataLinkType)
	{
	}

	public SPMicrofeedDataLink(string placeHolderName, string name, DateTime dateValue)
		: this(placeHolderName, Guid.NewGuid(), name, dateValue.ToString("r", CultureInfo.CurrentCulture), SPMicrofeedDataLinkTypes.DateTime)
	{
	}

	internal SPMicrofeedDataLink(string placeHolderName, Guid uniqueId, string name, string value, SPMicrofeedDataLinkTypes dataLinkType = SPMicrofeedDataLinkTypes.String)
	{
		UniqueId = uniqueId;
		PlaceHolderName = placeHolderName;
		Name = name;
		StringValue = value;
		DataLinkType = dataLinkType;
	}

	internal static SPMicrofeedDataLink ToServer(MicrofeedDataLink clientObj)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = new SPMicrofeedDataLink();
		sPMicrofeedDataLink.DataLinkType = (SPMicrofeedDataLinkTypes)clientObj.DataLinkType;
		sPMicrofeedDataLink.DateTimeValue = clientObj.DateTimeValue;
		sPMicrofeedDataLink.Name = clientObj.Name;
		sPMicrofeedDataLink.PlaceHolderName = clientObj.PlaceHolderName;
		sPMicrofeedDataLink.StringValue = clientObj.StringValue;
		sPMicrofeedDataLink.UniqueId = clientObj.UniqueId;
		return sPMicrofeedDataLink;
	}

	internal static MicrofeedDataLink ToClient(SPMicrofeedDataLink clientObj)
	{
		MicrofeedDataLink microfeedDataLink = new MicrofeedDataLink();
		microfeedDataLink.DataLinkType = (MicrofeedDataLinkType)clientObj.DataLinkType;
		microfeedDataLink.DateTimeValue = clientObj.DateTimeValue;
		microfeedDataLink.Name = clientObj.Name;
		microfeedDataLink.PlaceHolderName = clientObj.PlaceHolderName;
		microfeedDataLink.StringValue = clientObj.StringValue;
		microfeedDataLink.UniqueId = clientObj.UniqueId;
		return microfeedDataLink;
	}

	public override bool Equals(object obj)
	{
		if (!(obj is SPMicrofeedDataLink sPMicrofeedDataLink))
		{
			return false;
		}
		if (base.Equals(obj) && Name == sPMicrofeedDataLink.Name)
		{
			return StringValue == sPMicrofeedDataLink.StringValue;
		}
		return false;
	}

	public bool Equals(SPMicrofeedDataLink p)
	{
		if (base.Equals(p) && Name == p.Name)
		{
			return StringValue == p.StringValue;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return StringValue.GetHashCode();
	}

	public static bool operator ==(SPMicrofeedDataLink a, SPMicrofeedDataLink b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return true;
		}
		if ((object)a == null || (object)b == null)
		{
			return false;
		}
		if (a.Name == b.Name)
		{
			return a.StringValue == b.StringValue;
		}
		return false;
	}

	public static bool operator !=(SPMicrofeedDataLink a, SPMicrofeedDataLink b)
	{
		if (object.ReferenceEquals(a, b))
		{
			return false;
		}
		if ((object)a == null || (object)b == null)
		{
			return true;
		}
		if (a.Name == b.Name)
		{
			return !(a.StringValue == b.StringValue);
		}
		return true;
	}
}
