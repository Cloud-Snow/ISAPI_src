using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a natural language used within the context of Microsoft Windows SharePoint Services. </summary>
[ClientCallableType(Name = "Language", ValueObject = true, ServerTypeId = "{EAE9F1B5-1AE9-417B-9A8B-04A1B4C05A4B}", SampleUrl = "{apiroot}/sp_serversettings.getglobalinstalledlanguages({compatibilitylevel})")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPLanguage
{
	private int m_lcid;

	private string m_strName;

	private string m_languageTag;

	/// <summary>Gets the locale identifier (LCID) for the language. </summary>
	/// <returns>A 32-bit integer that specifies the LCID.</returns>
	[ClientCallable(Name = "Lcid")]
	public int LCID => m_lcid;

	[ClientCallable]
	public string LanguageTag
	{
		get
		{
			if (!string.IsNullOrEmpty(m_languageTag))
			{
				return m_languageTag;
			}
			if (m_lcid != -1)
			{
				using SPRequestAny sPRequestAny = SPFarm.RequestAny;
				sPRequestAny.Request.GetLanguageTag((uint)m_lcid, out m_languageTag);
			}
			return m_languageTag;
		}
	}

	/// <summary>Gets the name of the language as displayed in the user interface. </summary>
	/// <returns>A string that contains the display name of the language.</returns>
	[ClientCallable]
	public string DisplayName => m_strName;

	internal SPLanguage(int lcid, string name, string languageTag = null)
	{
		m_lcid = lcid;
		m_strName = name;
		m_languageTag = languageTag;
	}

	public override bool Equals(object obj)
	{
		if (obj is SPLanguage sPLanguage && sPLanguage.LCID == LCID)
		{
			return true;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return LCID;
	}
}
