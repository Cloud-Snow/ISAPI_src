using System.Data.SqlClient;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a new post to a user's Web log.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileWebLogChange : UserProfileChange
{
	private string m_Title;

	private string m_PermaLink;

	/// <summary>Gets the title of a post on the user's Web log.</summary>
	/// <returns>The title of a post on the user's Web log.</returns>
	public string Title => m_Title;

	/// <summary>Gets the permanent link to a post on the user's Web log.</summary>
	/// <returns>The permanent link to a post on the user's Web log</returns>
	public string PermaLink => m_PermaLink;

	internal UserProfileWebLogChange(ProfileManagerBase profileManager, SqlDataReader reader, bool loadProfile, ProfileBase profile)
		: base(profileManager, reader, loadProfile, profile)
	{
		string s = (string)reader["NewValueData"];
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(s)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		m_Title = xmlDocument.SelectSingleNode("//Title").InnerText;
		m_PermaLink = xmlDocument.SelectSingleNode("//PermaLink").InnerText;
	}
}
