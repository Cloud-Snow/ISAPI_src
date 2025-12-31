using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Contains the value for an <see cref="T:Microsoft.SharePoint.SPFieldUser" /> object.</summary>
[ClientCallableType(Name = "FieldUserValue", ServerTypeId = "c956ab54-16bd-4c18-89d2-996f57282a6f", ValueObject = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldUserValue : SPFieldLookupValue
{
	private SPWeb m_web;

	private SPUser m_user;

	private string m_sip;

	private string m_title;

	private string m_email;

	private string m_picture;

	private string m_department;

	private string m_jobTitle;

	private string m_name;

	private bool m_fMultiInitialized;

	/// <summary>Gets the value of the user field as a string.</summary>
	/// <returns>A string that contains the value of the lookup field.</returns>
	[ClientCallable]
	public override string LookupValue
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return "***";
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return base.LookupValue;
		}
	}

	/// <summary>Gets the user that is associated with the field value.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user.</returns>
	public SPUser User
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (m_user == null && base.LookupId != 0)
			{
				m_user = m_web.SiteUsers.GetByIDNoThrow(base.LookupId);
			}
			return m_user;
		}
	}

	/// <summary>Gets the Session Initiation Protocol (SIP) address of the user.</summary>
	/// <returns>A string that contains the SIP address of the user.</returns>
	public string SipAddress
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_sip;
		}
	}

	internal string Title
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_title;
		}
	}

	internal string Email
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			if (m_email != null)
			{
				return m_email;
			}
			try
			{
				SPUser user = User;
				if (user != null)
				{
					m_email = user.Email;
				}
			}
			catch (Exception)
			{
			}
			return m_email;
		}
	}

	[ClientCallable(Name = "Email")]
	internal string Email_Client
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_email;
		}
	}

	internal string Picture
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_picture;
		}
	}

	internal string Department
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_department;
		}
	}

	internal string JobTitle
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_jobTitle;
		}
	}

	public string LoginName
	{
		get
		{
			if (base.IsSecretFieldValue)
			{
				return null;
			}
			if (!m_fMultiInitialized)
			{
				initExpandedUserFieldsFromMultiColumnValue();
			}
			return m_name;
		}
	}

	public SPFieldUserValue()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldUserValue" /> class based on the specified Web site.</summary>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site for the field.</param>
	public SPFieldUserValue(SPWeb web)
	{
		m_web = web;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldUserValue" /> class based on the specified Web site and field value.</summary>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that specifies the Web site in which to create the field.</param>
	/// <param name="fieldValue">A string that contains a field value.</param>
	public SPFieldUserValue(SPWeb web, string fieldValue)
		: base(fieldValue)
	{
		m_web = web;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldUserValue" /> class based on the specified Web site, lookup ID, and lookup value.</summary>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site in which to create the field.</param>
	/// <param name="lookupId">A 32-bit integer that specifies the ID of the user field.</param>
	/// <param name="lookupValue">A string that contains the value of the user field.</param>
	public SPFieldUserValue(SPWeb web, int lookupId, string lookupValue)
		: base(lookupId, lookupValue)
	{
		m_web = web;
	}

	private void initExpandedUserFieldsFromMultiColumnValue()
	{
		if (m_fMultiInitialized)
		{
			return;
		}
		List<string> subColumnValues = null;
		if (SPFieldMultiColumnValue.TryParseMultiColumnValue(base.LookupValue, SPGlobal.DelimiterType.InternalSub, bIncludeEmpty: false, out subColumnValues) && subColumnValues.Count >= 5)
		{
			base.LookupValue = subColumnValues[0];
			m_name = subColumnValues[1];
			m_email = subColumnValues[2];
			m_sip = subColumnValues[3];
			m_title = subColumnValues[4];
			if (subColumnValues.Count >= 6)
			{
				m_picture = subColumnValues[5];
				if (subColumnValues.Count >= 7)
				{
					m_department = subColumnValues[6];
					if (subColumnValues.Count >= 8)
					{
						m_jobTitle = subColumnValues[7];
					}
				}
			}
		}
		m_fMultiInitialized = true;
	}

	internal PickerEntity ConvertToPickerEntity()
	{
		if (!m_fMultiInitialized)
		{
			initExpandedUserFieldsFromMultiColumnValue();
		}
		SPPrincipalInfo principal = new SPPrincipalInfo(MatchType.AccountName, SPPrincipalType.User, m_name, base.LookupId, m_email, m_sip, string.Empty, m_title, m_department, m_jobTitle);
		PickerEntity pickerEntity = PeopleEditor.ConvertPrincipalInfoToPickerEntity(principal);
		pickerEntity.IsResolved = true;
		return pickerEntity;
	}
}
