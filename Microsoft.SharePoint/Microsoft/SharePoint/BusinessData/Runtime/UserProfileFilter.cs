using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class UserProfileFilter : SystemFilter
{
	private IProfileProvider currentUserProfile;

	private string userProfilePropertyName;

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	public UserProfileFilter(IFilterDescriptor fd)
		: base(fd)
	{
		INamedPropertyDictionary properties = fd.GetProperties();
		string text = null;
		if (properties.TryGetValue("UserProfileProvider", out var value))
		{
			text = value as string;
		}
		if (string.IsNullOrEmpty(text))
		{
			throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UserProfileFilter_MissingProfileProvider"), new object[2] { fd.Name, fd.Id }), typeof(IFilterDescriptor), ExceptionHelper.Instance);
		}
		Exception inner = null;
		try
		{
			currentUserProfile = (IProfileProvider)Activator.CreateInstance(Type.GetType(text, throwOnError: true));
		}
		catch (TypeLoadException ex)
		{
			inner = ex;
		}
		catch (TypeInitializationException ex2)
		{
			inner = ex2;
		}
		catch (InvalidCastException ex3)
		{
			inner = ex3;
		}
		catch (BadImageFormatException ex4)
		{
			inner = ex4;
		}
		catch (FileNotFoundException ex5)
		{
			inner = ex5;
		}
		catch (FileLoadException ex6)
		{
			inner = ex6;
		}
		catch (ArgumentException ex7)
		{
			inner = ex7;
		}
		if (currentUserProfile == null)
		{
			throw new InvalidMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UserProfileFilter_CannotLoadProfileProvider"), new object[2] { fd.Name, fd.Id }), inner, "UserProfileProvider", base.FilterDescriptor.Name, typeof(IFilterDescriptor), ExceptionHelper.Instance);
		}
		if (properties.TryGetValue("UserProfilePropertyName", out value))
		{
			userProfilePropertyName = value as string;
			return;
		}
		throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UserProfileFilter_MissingProfilePropertyName"), new object[2] { fd.Name, fd.Id }), typeof(IFilterDescriptor), ExceptionHelper.Instance);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal override void SetValue()
	{
		using (new SPMonitoredScope("Microsoft.SharePoint.BusinessData.Runtime.UserProfileFilter.SetValue:  CurrentUserProfile Type : " + currentUserProfile.GetType()))
		{
			object obj = currentUserProfile.GetProfileValue(userProfilePropertyName);
			foreach (ITypeDescriptor typeDescriptor in base.FilterDescriptor.GetTypeDescriptors())
			{
				Type dotNetType = typeDescriptor.GetParameter().TypeReflector.GetDotNetType(typeDescriptor);
				if (obj == null || dotNetType.IsAssignableFrom(obj.GetType()))
				{
					DateTime? dateTime = obj as DateTime?;
					if (dateTime.HasValue && dateTime.Value.Kind == DateTimeKind.Unspecified)
					{
						ULS.SendTraceTag(1731211639u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Medium, "The value for User Profile Property '{0}' was a DateTime with unspecified Kind. Assuming UTC.", userProfilePropertyName);
						obj = DateTime.SpecifyKind(dateTime.Value, DateTimeKind.Utc);
					}
					base[typeDescriptor] = obj;
					continue;
				}
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UserProfileFilter_BadType"), new object[3]
				{
					obj,
					(obj != null) ? obj.GetType().FullName : "<unknown>",
					dotNetType.FullName
				}));
			}
		}
	}
}
