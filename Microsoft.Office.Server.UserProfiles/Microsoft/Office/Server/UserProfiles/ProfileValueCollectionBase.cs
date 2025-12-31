using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides the abstract base class that represents the values for a profile property.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class ProfileValueCollectionBase : CollectionBase, IEnumerable
{
	private bool m_IsDirty;

	private ProfileSubtypeProperty m_property;

	private Privacy m_Privacy = Privacy.NotSet;

	private ProfileManagerBase m_objManager;

	private ProfileBase m_Profile;

	/// <summary>Returns the profile property associated with this profile property.</summary>
	[Obsolete("Use ProfileSubtypeProperty instead.")]
	public Property Property => new Property(m_property);

	/// <summary>Returns the profile subtype property associated with this profile property.</summary>
	public ProfileSubtypeProperty ProfileSubtypeProperty => m_property;

	/// <summary>Gets or sets the value of the profile property.</summary>
	public object Value
	{
		get
		{
			string text = "Failed getting returnVal from innerString";
			object obj = null;
			try
			{
				if (base.InnerList != null && base.InnerList.Count > 0)
				{
					obj = this[0];
				}
				UserProfile userProfile = m_Profile as UserProfile;
				if (ProfileSubtypeProperty == null || ProfileSubtypeProperty.CoreProperty == null)
				{
					ULS.SendTraceTag(8941901u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileBaseValueCollection.Value: ProfileSubtypeProperty or ProfileSubtypeProperty.CoreProperty is null");
					return null;
				}
				if (obj == null)
				{
					if (userProfile != null && userProfile.IsPlaceHolder)
					{
						return obj;
					}
					text = "Failed getting returnVal from m_objManager for property ";
					text += ProfileSubtypeProperty.CoreProperty.Name;
					PropertyDataType propertyDataType = m_objManager.PropertyDataTypes[ProfileSubtypeProperty.CoreProperty.Type];
					if (propertyDataType.Name.Equals("boolean"))
					{
						obj = false;
					}
				}
				if (ProfileSubtypeProperty.Name.Equals("SID", StringComparison.OrdinalIgnoreCase))
				{
					text = "Failed getting UserProfile object ";
					text = "Failed in ConvertSidToString ";
					obj = Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(obj as byte[], userProfile?.IsWindowsAccount ?? false);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2447565u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileBaseValueCollection:get_Value threw exception: {0} while at checkpoint {1}", ex, text);
				throw;
			}
			return obj;
		}
		set
		{
			CheckUpdatePermissions();
			PropertyDataType propDataType = m_objManager.PropertyDataTypes[Property.Type];
			ICollection collection = value as ICollection;
			if (ProfileSubtypeProperty == null || ProfileSubtypeProperty.CoreProperty == null)
			{
				ULS.SendTraceTag(8941902u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileBaseValueCollection.Value: ProfileSubtypeProperty or ProfileSubtypeProperty.CoreProperty is null");
			}
			else if (collection != null)
			{
				ArrayList arrayList = new ArrayList();
				foreach (string item in collection)
				{
					if (item != null)
					{
						object value2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedSingleValue(item, ProfileSubtypeProperty, propDataType, m_objManager.AccountNameFormat, m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, m_objManager.SiteInfoObject);
						arrayList.Add(value2);
					}
				}
				if (arrayList.Count == 0 && Property.IsRequired)
				{
					throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfile_cs2"));
				}
				_SetUnvalidatedValues(arrayList);
			}
			else
			{
				value = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedValue(value, ProfileSubtypeProperty, propDataType, m_objManager.AccountNameFormat, m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, m_objManager.SiteInfoObject);
				SetUnvalidatedValue(value);
			}
		}
	}

	/// <param name="index"></param>
	public object this[int index]
	{
		get
		{
			if (index >= base.InnerList.Count)
			{
				return null;
			}
			object obj = base.InnerList[index];
			if (obj != null && (ProfileSubtypeProperty == null || ProfileSubtypeProperty.CoreProperty == null))
			{
				ULS.SendTraceTag(8941903u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileBaseValueCollection: ProfileSubtypeProperty or ProfileSubtypeProperty.CoreProperty is null");
				return null;
			}
			if (obj != null && ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
			{
				if (!(obj is Guid))
				{
					ULS.SendTraceTag(1684617579u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileBaseValueCollection: Unexpected value: {0}", obj.ToString());
					return null;
				}
				obj = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetTermStringForTermId(ProfileSubtypeProperty.CoreProperty, (Guid)obj);
			}
			return obj;
		}
		set
		{
			CheckUpdatePermissions();
			if (value != null && (ProfileSubtypeProperty == null || ProfileSubtypeProperty.CoreProperty == null))
			{
				ULS.SendTraceTag(8941904u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileBaseValueCollection: ProfileSubtypeProperty or ProfileSubtypeProperty.CoreProperty is null");
				return;
			}
			if (value != null && ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
			{
				base.InnerList[index] = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetTermIdForTermString(ProfileSubtypeProperty.CoreProperty, (string)value);
			}
			else
			{
				base.InnerList[index] = value;
			}
			IsDirty = true;
		}
	}

	/// <summary>Returns the Privacy object associated with this profile property.</summary>
	public Privacy Privacy
	{
		get
		{
			return _GetPrivacy(checkPermissions: true);
		}
		set
		{
			if (value != m_Privacy && (m_Privacy != Privacy.NotSet || value != Property.DefaultPrivacy))
			{
				if (!(m_Profile as UserProfile).HasFullAccessRights)
				{
					throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs1"));
				}
				if (ProfileSubtypeProperty == null)
				{
					throw new ArgumentNullException("value");
				}
				Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedPrivacyArgument(value);
				if (!Property.UserOverridePrivacy)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_GetPrivacy_CannotOverride"), new object[1] { Property.Name }));
				}
				m_Privacy = value;
				IsDirty = true;
			}
		}
	}

	protected internal ProfileBase Profile => m_Profile;

	protected internal ProfileManagerBase ProfileManager => m_objManager;

	protected internal bool IsDirty
	{
		get
		{
			return m_IsDirty;
		}
		set
		{
			m_IsDirty = value;
		}
	}

	private Privacy _GetPrivacy(bool checkPermissions)
	{
		UserProfile userProfile = m_Profile as UserProfile;
		if (checkPermissions && (userProfile == null || !userProfile.HasFullAccessRights) && !m_Profile.CheckEditPermission(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUser(m_Profile.UserProfileManager)) && !m_objManager.IsAppProfileAdmin)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs0"));
		}
		if (!Property.UserOverridePrivacy || Privacy.NotSet == m_Privacy)
		{
			return Property.DefaultPrivacy;
		}
		return m_Privacy;
	}

	/// <summary>Returns the enumerator to iterate through values of this collection.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public new IEnumerator GetEnumerator()
	{
		if (ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
		{
			Term[] taxonomyTerms = GetTaxonomyTerms();
			List<string> list = new List<string>();
			if (taxonomyTerms != null)
			{
				Term[] array = taxonomyTerms;
				foreach (Term term in array)
				{
					list.Add(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetTermStringForTermId(ProfileSubtypeProperty.CoreProperty, term.Id));
				}
			}
			return list.GetEnumerator();
		}
		return base.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnRemove(int index, object value)
	{
		CheckUpdatePermissions();
		IsDirty = true;
		base.OnRemove(index, value);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnClear()
	{
		CheckUpdatePermissions();
		IsDirty = true;
		base.OnClear();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInsert(int index, object value)
	{
		CheckUpdatePermissions();
		PropertyDataType propDataType = m_objManager.PropertyDataTypes[Property.Type];
		value = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedValue(value, ProfileSubtypeProperty, propDataType, m_objManager.AccountNameFormat, m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, m_objManager.SiteInfoObject);
		IsDirty = true;
		base.OnInsert(index, value);
	}

	/// <summary>Converts the value of this profile property to a string.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Value.ToString();
	}

	/// <summary>Gets the list of terms, if this is a taxonomic property.</summary>
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public Term[] GetTaxonomyTerms()
	{
		List<Guid?> taxonomyTermIds = GetTaxonomyTermIds();
		if (taxonomyTermIds == null || taxonomyTermIds.Count == 0)
		{
			return new Term[0];
		}
		List<Guid> list = new List<Guid>(taxonomyTermIds.Count);
		foreach (Guid? item in taxonomyTermIds)
		{
			if (item.HasValue)
			{
				list.Add(item.Value);
			}
		}
		if (list.Count == 0)
		{
			return new Term[0];
		}
		TermSet termSet = ProfileSubtypeProperty.CoreProperty.TermSet;
		TermCollection termCollection = null;
		if (termSet != null)
		{
			termCollection = termSet.TermStore.GetTerms(list.ToArray());
		}
		else
		{
			TaxonomySession taxonomySession = m_objManager.UserProfileApplicationProxy.GetTaxonomySession(m_objManager.PartitionID);
			termCollection = taxonomySession.GetTerms(list.ToArray());
		}
		return termCollection.ToArray();
	}

	/// <summary>Adds a new taxonomy term to the collection, if this is a taxonomic property.</summary>
	/// <param name="term"></param>
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public int AddTaxonomyTerm(Term term)
	{
		CheckUpdatePermissions();
		if (term == null)
		{
			throw new ArgumentNullException("term");
		}
		if (ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
		{
			if (ProfileSubtypeProperty.CoreProperty.IsMultivalued)
			{
				if (!base.InnerList.Contains(term.Id))
				{
					IsDirty = true;
					return base.InnerList.Add(term.Id);
				}
			}
			else if (base.InnerList[0] as Guid? != term.Id)
			{
				IsDirty = true;
				base.InnerList[0] = term.Id;
				return 0;
			}
			return -1;
		}
		throw new InvalidOperationException(StringResourceManager.GetString("Exception_UserProfile_cs52"));
	}

	/// <summary>Removes a taxonomy term from the collection, if this is a taxonomic property.</summary>
	/// <param name="term"></param>
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public void RemoveTaxonomyTerm(Term term)
	{
		CheckUpdatePermissions();
		if (term == null)
		{
			throw new ArgumentNullException("term");
		}
		if (!ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
		{
			return;
		}
		if (ProfileSubtypeProperty.CoreProperty.IsMultivalued)
		{
			if (base.InnerList.Contains(term.Id))
			{
				IsDirty = true;
				base.InnerList.Remove(term.Id);
			}
		}
		else if (base.InnerList[0] as Guid? == term.Id)
		{
			this[0] = null;
		}
	}

	internal void SetPrivacy(Privacy privacy)
	{
		m_Privacy = privacy;
	}

	internal ProfileValueCollectionBase(ProfileBase profile, ProfileManagerBase manager, ProfileSubtypeProperty property)
		: this(profile, property)
	{
		m_objManager = manager;
	}

	internal ProfileValueCollectionBase(ProfileBase profile, ProfileSubtypeProperty property)
	{
		m_Profile = profile;
		m_property = property;
	}

	/// <param name="o"></param>
	public int Add(object o)
	{
		CheckUpdatePermissions();
		PropertyDataType propDataType = m_objManager.PropertyDataTypes[Property.Type];
		o = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ValidatedValue(o, ProfileSubtypeProperty, propDataType, m_objManager.AccountNameFormat, m_objManager.UserProfileApplicationProxy, m_objManager.PartitionID, m_objManager.SiteInfoObject);
		return AddUnvalidatedValue(o);
	}

	protected internal int AddUnvalidatedValue(object value)
	{
		return AddUnvalidatedValue(value, setDirty: true);
	}

	protected internal int AddUnvalidatedValue(object value, bool setDirty)
	{
		if (setDirty)
		{
			int num = base.InnerList.IndexOf(value);
			if (num >= 0)
			{
				return num;
			}
			IsDirty = true;
		}
		return base.InnerList.Add(value);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected internal void _SetUnvalidatedValues(ICollection value)
	{
		_SetUnvalidatedValues(value, setDirty: true);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected internal void _SetUnvalidatedValues(ICollection value, bool setDirty)
	{
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		bool flag = true;
		byte[] array = value as byte[];
		if (array != null)
		{
			if (base.InnerList.Count == 1)
			{
				byte[] a = base.InnerList[0] as byte[];
				if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.ByteValueEquals(a, array))
				{
					flag = false;
				}
			}
		}
		else if (base.InnerList.Count == value.Count)
		{
			int num = 0;
			flag = false;
			foreach (object item in value)
			{
				object obj = item;
				if ((obj == null && base.InnerList[num] != null) || (obj != null && base.InnerList[num] == null) || (obj != null && !obj.Equals(base.InnerList[num])))
				{
					flag = true;
					break;
				}
				num = checked(num + 1);
			}
		}
		if (flag)
		{
			base.InnerList.Clear();
			if (array != null)
			{
				base.InnerList.Add(value);
			}
			else
			{
				base.InnerList.AddRange(value);
			}
			if (setDirty)
			{
				m_IsDirty = true;
			}
		}
	}

	protected internal void SetUnvalidatedValue(object value)
	{
		SetUnvalidatedValue(value, setDirty: true);
	}

	protected internal void SetUnvalidatedValue(object value, bool setDirty)
	{
		_SetUnvalidatedValues(new object[1] { value }, setDirty);
	}

	protected internal void SetUnvalidatedValues(object[] values)
	{
		SetUnvalidatedValues(values, setDirty: true);
	}

	protected internal void SetUnvalidatedValues(object[] values, bool setDirty)
	{
		_SetUnvalidatedValues(values, setDirty);
	}

	protected internal void ClearUnvalidated()
	{
		base.InnerList.Clear();
	}

	internal bool PrivacyCheck()
	{
		return PrivacyCheck(_GetPrivacy(checkPermissions: false), Privacy.Private, Property.PrivacyPolicy, m_Profile.ViewerRights);
	}

	internal bool PrivacyCheck(Privacy requestedPrivacy)
	{
		return PrivacyCheck(_GetPrivacy(checkPermissions: false), requestedPrivacy, Property.PrivacyPolicy, m_Profile.ViewerRights);
	}

	internal static bool PrivacyCheck(Privacy propertyPrivacy, Privacy requestedPrivacy, PrivacyPolicy privacyPolicy, int viewRights)
	{
		if (PrivacyPolicy.Disabled != privacyPolicy && propertyPrivacy != Privacy.NotSet && propertyPrivacy <= requestedPrivacy)
		{
			return (int)((uint)propertyPrivacy & (uint)viewRights) > 0;
		}
		return false;
	}

	internal List<Guid?> GetTaxonomyTermIds()
	{
		if (ProfileSubtypeProperty.CoreProperty.IsTaxonomic)
		{
			List<Guid?> list = new List<Guid?>();
			int count = base.InnerList.Count;
			for (int i = 0; i < count; i = checked(i + 1))
			{
				if (base.InnerList[i] != null && base.InnerList[i].GetType() == typeof(Guid))
				{
					list.Add((Guid?)base.InnerList[i]);
				}
				else
				{
					list.Add(null);
				}
			}
			return list;
		}
		return null;
	}

	internal void SetTaxonomyTermIds(List<Guid> termIds)
	{
		if (termIds.Count <= 0 && ProfileSubtypeProperty.IsRequired)
		{
			throw new PropertyInvalidValueException(StringResourceManager.GetString("Exception_UserProfile_cs2"));
		}
		_SetUnvalidatedValues(termIds);
	}

	protected abstract void CheckUpdatePermissions();
}
