using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WorkflowUtil;

namespace Microsoft.Office.Workflow.Utility;

[Serializable]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Contact
{
	private string m_loginName;

	private string m_displayName;

	private string m_emailAddress;

	private SPPrincipalType m_principalType;

	private int m_principalId;

	[NonSerialized]
	private SPPrincipal m_principal;

	public string LoginName => m_loginName;

	public string DisplayName => m_displayName;

	public string EmailAddress => m_emailAddress;

	public SPPrincipalType PrincipalType => m_principalType;

	public int PrincipalID => m_principalId;

	public bool IsCollection => (m_principalType & (SPPrincipalType.DistributionList | SPPrincipalType.SecurityGroup | SPPrincipalType.SharePointGroup)) != 0;

	public bool IsSPUser => PrincipalTypeIsSPUser(m_principalType);

	public string Xml => ToPersonXml(this, usePartnerControlsNamespace: false);

	private Contact()
	{
		m_principalId = -1;
	}

	public bool Equals(Contact c)
	{
		if (c == null)
		{
			return false;
		}
		if (IsSPUser == c.IsSPUser && IsCollection == c.IsCollection && PrincipalID == c.PrincipalID && PrincipalType == c.PrincipalType)
		{
			if (!string.IsNullOrEmpty(LoginName))
			{
				return LoginName == c.LoginName;
			}
			return EmailAddress == c.EmailAddress;
		}
		return false;
	}

	public static Contact FromName(string name, SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(web, name, SPPrincipalType.All, SPPrincipalSource.All, null, inputIsEmailOnly: false);
		if (sPPrincipalInfo != null)
		{
			Contact contact = new Contact();
			contact.InitFromPrincipalInfo(sPPrincipalInfo);
			if (contact.m_principalId == -1 && (sPPrincipalInfo.PrincipalType == SPPrincipalType.User || sPPrincipalInfo.PrincipalType == SPPrincipalType.SecurityGroup))
			{
				web.SiteUsers.Add(contact.m_loginName, contact.m_emailAddress, contact.m_displayName, null);
				SPUser sPUser = web.SiteUsers[contact.m_loginName];
				contact.m_principalId = sPUser.ID;
			}
			return contact;
		}
		if (name.IndexOf('@') >= 0)
		{
			Contact contact2 = new Contact();
			contact2.m_displayName = name;
			contact2.m_emailAddress = name;
			contact2.m_principalType = SPPrincipalType.None;
			return contact2;
		}
		return null;
	}

	public static Contact FromPrincipalInfo(SPPrincipalInfo pi)
	{
		Contact contact = new Contact();
		contact.InitFromPrincipalInfo(pi);
		return contact;
	}

	public static Contact FromPrincipal(SPPrincipal principal)
	{
		Contact contact = new Contact();
		contact.InitFromPrincipal(principal);
		return contact;
	}

	public static Contact FromPrincipalID(int id, SPWeb web)
	{
		try
		{
			SPUser byID = web.SiteUsers.GetByID(id);
			return FromPrincipal(byID);
		}
		catch
		{
		}
		try
		{
			SPGroup byID2 = web.SiteGroups.GetByID(id);
			return FromPrincipal(byID2);
		}
		catch
		{
		}
		return null;
	}

	public static Contact FromSharePointUserString(string strId, SPWeb web)
	{
		int num = strId.IndexOf(";#");
		if (num >= 0)
		{
			strId = strId.Remove(num);
		}
		int id = Convert.ToInt32(strId, CultureInfo.InvariantCulture);
		return FromPrincipalID(id, web);
	}

	public static Contact FromDisplayNameAndEmailAddress(string name, string email)
	{
		Contact contact = new Contact();
		contact.m_displayName = name;
		contact.m_emailAddress = email;
		contact.m_principalType = SPPrincipalType.None;
		return contact;
	}

	private void InitFromPrincipalInfo(SPPrincipalInfo pi)
	{
		if (pi == null)
		{
			throw new ArgumentNullException();
		}
		m_loginName = pi.LoginName;
		m_displayName = pi.DisplayName;
		m_emailAddress = pi.Email;
		m_principalType = pi.PrincipalType;
		m_principalId = pi.PrincipalId;
		if (string.IsNullOrEmpty(m_displayName))
		{
			m_displayName = m_loginName;
		}
	}

	private void InitFromPrincipal(SPPrincipal principal)
	{
		if (principal == null)
		{
			throw new ArgumentNullException();
		}
		if (principal is SPUser)
		{
			SPUser sPUser = (SPUser)principal;
			m_loginName = sPUser.LoginName;
			m_displayName = sPUser.Name;
			m_emailAddress = sPUser.Email;
			m_principalType = ((!sPUser.IsDomainGroup) ? SPPrincipalType.User : SPPrincipalType.SecurityGroup);
		}
		else
		{
			SPGroup sPGroup = (SPGroup)principal;
			m_loginName = sPGroup.Name;
			m_displayName = sPGroup.Name;
			m_emailAddress = sPGroup.DistributionGroupEmail;
			m_principalType = SPPrincipalType.SharePointGroup;
		}
		m_principal = principal;
		m_principalId = principal.ID;
		if (string.IsNullOrEmpty(m_displayName))
		{
			m_displayName = m_loginName;
		}
	}

	public SPPrincipal GetPrincipal(SPWeb web)
	{
		if (m_principal != null)
		{
			return m_principal;
		}
		if (m_principalId != -1)
		{
			if (m_principalType == SPPrincipalType.SharePointGroup)
			{
				m_principal = web.SiteGroups.GetByID(m_principalId);
			}
			else
			{
				m_principal = web.SiteUsers.GetByID(m_principalId);
			}
			return m_principal;
		}
		if (!CanCreatePrincipal(m_principalType))
		{
			return null;
		}
		web.SiteUsers.Add(m_loginName, m_emailAddress, m_displayName, null);
		InitFromPrincipal(web.SiteUsers[m_loginName]);
		return m_principal;
	}

	public static string ToPersonXml(Contact contact)
	{
		return ToPersonXml(contact, usePartnerControlsNamespace: true);
	}

	internal static string ToPersonXml(Contact contact, bool usePartnerControlsNamespace)
	{
		if (contact == null)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		string arg;
		string value;
		if (usePartnerControlsNamespace)
		{
			arg = "pc";
			value = "<pc:Person xmlns:pc=\"http://schemas.microsoft.com/office/infopath/2007/PartnerControls\">";
		}
		else
		{
			arg = "my";
			value = "<my:Person xmlns:my=\"http://schemas.microsoft.com/office/infopath/2003/myXSD\">";
		}
		stringBuilder.Append(value);
		stringBuilder.AppendFormat("<{0}:DisplayName>", arg);
		stringBuilder.Append(Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(contact.DisplayName));
		stringBuilder.AppendFormat("</{0}:DisplayName>", arg);
		if (contact.PrincipalType != SPPrincipalType.None)
		{
			stringBuilder.AppendFormat("<{0}:AccountId>", arg);
			stringBuilder.Append(Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(contact.LoginName));
			stringBuilder.AppendFormat("</{0}:AccountId>", arg);
			stringBuilder.AppendFormat("<{0}:AccountType>", arg);
			switch (contact.PrincipalType)
			{
			case SPPrincipalType.User:
				stringBuilder.Append("User");
				break;
			case SPPrincipalType.DistributionList:
				stringBuilder.Append("DistributionList");
				break;
			case SPPrincipalType.SecurityGroup:
				stringBuilder.Append("SecurityGroup");
				break;
			case SPPrincipalType.SharePointGroup:
				stringBuilder.Append("SharePointGroup");
				break;
			}
			stringBuilder.AppendFormat("</{0}:AccountType>", arg);
		}
		else
		{
			stringBuilder.AppendFormat("<{0}:AccountId>", arg);
			stringBuilder.Append(Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(contact.EmailAddress));
			stringBuilder.AppendFormat("</{0}:AccountId>", arg);
			stringBuilder.AppendFormat("<{0}:AccountType>SmtpAddress</{0}:AccountType>", arg);
		}
		stringBuilder.AppendFormat("</{0}:Person>", arg);
		return stringBuilder.ToString();
	}

	private static bool CanCreatePrincipal(SPPrincipalType principalType)
	{
		return PrincipalTypeIsSPUser(principalType);
	}

	public static bool PrincipalTypeIsSPUser(SPPrincipalType principalType)
	{
		return (principalType & (SPPrincipalType.User | SPPrincipalType.SecurityGroup)) != 0;
	}

	public static Contact[] ToContacts(string inputXml, SPWeb web)
	{
		List<Contact> list = new List<Contact>();
		XmlTextReader xmlTextReader = new XmlTextReader(new StringReader("<DummyRoot>" + inputXml + "</DummyRoot>"));
		xmlTextReader.WhitespaceHandling = WhitespaceHandling.Significant;
		xmlTextReader.Read();
		while (!xmlTextReader.EOF)
		{
			xmlTextReader.Read();
			if (!xmlTextReader.IsStartElement())
			{
				continue;
			}
			string text = null;
			string text2 = null;
			string text3 = null;
			XmlReader xmlReader = xmlTextReader.ReadSubtree();
			xmlReader.Read();
			while (!xmlReader.EOF)
			{
				if (xmlReader.IsStartElement() && xmlReader.LocalName == "DisplayName")
				{
					text2 = xmlReader.ReadString();
				}
				else if (xmlReader.IsStartElement() && xmlReader.LocalName == "AccountId")
				{
					text = xmlReader.ReadString();
				}
				else if (xmlReader.IsStartElement() && xmlReader.LocalName == "AccountType")
				{
					text3 = xmlReader.ReadString();
				}
				xmlReader.Read();
			}
			if (!string.IsNullOrEmpty(text))
			{
				text2 = (string.IsNullOrEmpty(text2) ? text : text2.Trim());
				text3 = (string.IsNullOrEmpty(text3) ? string.Empty : text3.Trim());
				if (text3.Equals("SmtpAddress") || web == null)
				{
					list.Add(FromDisplayNameAndEmailAddress(text2, text));
				}
				else
				{
					list.Add(FromName(text, web));
				}
			}
		}
		return list.ToArray();
	}

	public static Contact[] ExpandGroups(SPWeb web, Contact[] reviewers, int maxCount, out bool reachedMaxCount)
	{
		if (maxCount < 0)
		{
			reachedMaxCount = true;
			return null;
		}
		List<Contact> list = new List<Contact>();
		Dictionary<string, SPPrincipalInfo> dictionary = new Dictionary<string, SPPrincipalInfo>();
		reachedMaxCount = false;
		foreach (Contact contact in reviewers)
		{
			if (contact.IsCollection)
			{
				if (contact.PrincipalType == SPPrincipalType.SharePointGroup)
				{
					SPGroup byID = web.SiteGroups.GetByID(contact.PrincipalID);
					foreach (SPPrincipal user in byID.Users)
					{
						list.Add(FromPrincipal(user));
					}
				}
				else
				{
					dictionary.Clear();
					ExpandGroupRecursively(web, contact.LoginName, dictionary, maxCount - list.Count, out reachedMaxCount);
					foreach (SPPrincipalInfo value in dictionary.Values)
					{
						list.Add(FromPrincipalInfo(value));
					}
				}
			}
			else
			{
				list.Add(contact);
			}
			if (list.Count > maxCount)
			{
				reachedMaxCount = true;
				break;
			}
		}
		return list.ToArray();
	}

	private static void ExpandGroupRecursively(SPWeb web, string groupName, Dictionary<string, SPPrincipalInfo> dict, int maxCount, out bool reachedMaxCount)
	{
		reachedMaxCount = false;
		SPPrincipalInfo[] principalsInGroup = SPUtility.GetPrincipalsInGroup(web, groupName, maxCount, out reachedMaxCount);
		if (principalsInGroup == null)
		{
			return;
		}
		SPPrincipalInfo[] array = principalsInGroup;
		foreach (SPPrincipalInfo sPPrincipalInfo in array)
		{
			if (sPPrincipalInfo.PrincipalType == SPPrincipalType.SecurityGroup || sPPrincipalInfo.PrincipalType == SPPrincipalType.DistributionList)
			{
				ExpandGroupRecursively(web, sPPrincipalInfo.LoginName, dict, maxCount, out reachedMaxCount);
			}
			else
			{
				dict[sPPrincipalInfo.LoginName] = sPPrincipalInfo;
			}
			if (dict.Count > maxCount)
			{
				reachedMaxCount = true;
				break;
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return DisplayName;
	}

	internal static bool IsPersonXml(object val)
	{
		string text = val as string;
		if (!string.IsNullOrEmpty(text))
		{
			text = text.Trim();
			if (text.StartsWith("<pc:Person", StringComparison.Ordinal) || text.StartsWith("<my:Person", StringComparison.Ordinal))
			{
				return true;
			}
		}
		return false;
	}

	internal static int GetPrincipalIdFromPersonXml(string val, SPWeb web)
	{
		if (string.IsNullOrEmpty(val))
		{
			throw new ArgumentException("val");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		Contact[] array = ToContacts(val, web);
		if (array.Length > 0 && array[0] != null)
		{
			return array[0].PrincipalID;
		}
		return -1;
	}

	internal static string GetSharePointUserStringFromPersonXml(string personXml, SPWeb web)
	{
		if (string.IsNullOrEmpty(personXml))
		{
			return string.Empty;
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		bool flag = false;
		StringBuilder stringBuilder = new StringBuilder();
		Contact[] array = ToContacts(personXml, web);
		Contact[] array2 = array;
		foreach (Contact contact in array2)
		{
			if (contact != null && contact.PrincipalID > 0)
			{
				if (flag)
				{
					stringBuilder.Append(";#");
				}
				stringBuilder.Append(contact.PrincipalID + ";#" + contact.DisplayName.Replace(";", ";;"));
				flag = true;
			}
		}
		return stringBuilder.ToString();
	}
}
