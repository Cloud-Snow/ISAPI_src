using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Globals : TopologyObjectBase
{
	internal static readonly Guid DefaultId = new Guid("{14B00C34-3F09-441F-AF5D-6BBE3AB5E630}");

	private SPWebService m_SPWebService;

	internal Guid DefaultSmtpServiceId => Guid.Empty;

	/// <summary>Obsolete.</summary>
	public SmtpService DefaultSmtpService
	{
		get
		{
			if (base.TopologyManager == null)
			{
				throw new InvalidOperationException();
			}
			return null;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	internal int DefaultMailCodePage => 0;

	/// <summary>Obsolete.</summary>
	public Encoding DefaultMailEncoding
	{
		get
		{
			Encoding uTF = Encoding.UTF8;
			try
			{
				return Encoding.GetEncoding(0);
			}
			catch (Exception)
			{
				return Encoding.UTF8;
			}
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public string DefaultFromAddress
	{
		get
		{
			return null;
		}
		set
		{
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	public string DefaultReplyToAddress
	{
		get
		{
			return null;
		}
		set
		{
			base.IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="topologyManager"></param>
	protected internal Globals(TopologyManager topologyManager)
		: base(topologyManager)
	{
		SPFarm farm = base.Farm;
		if (null == farm)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		m_SPWebService = farm.Services.GetValue<SPWebService>(string.Empty);
		Initialize(m_SPWebService);
	}
}
