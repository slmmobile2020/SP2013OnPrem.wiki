### Step by Step : 1 

***Objectives***

* How to create new project
* How to install required NuGet Package to getting started with PnP Core
* How to get SharePoint Context to Office 365 tenant site using OfficeDevPnP.Core.AuthenticationManager
* How to use PnP Extension Methods for rapid development

_**Environment : Office 365 - SharePoint**_
* Start new visual studio 2015 Console App (can be any other but for test this is quick one)
* Install NuGet: Microsoft.IdentityModel 
* Install NuGet: Microsoft.Identity.Model.Extensions
* Install NuGet: SharePointPnPCoreOnline
* Go to Solution Explorer >> Program.cs
* Include following at the top
``using Microsoft.SharePoint.Client;``
* Under Main()

``
   
            string oSiteUrl = YourSiteUrl;
            string tanantUser = YourUserId;
            string tanantPw = YourUserPassword;

            // Getting the required SP Context
            OfficeDevPnP.Core.AuthenticationManager am = new OfficeDevPnP.Core.AuthenticationManager();
            ClientContext ctx = am.GetSharePointOnlineAuthenticatedContextTenant(oSiteUrl, tanantUser, tanantPw);

            //Using PnP Extention Methods
            FieldCollection fields = ctx.Web.Fields;
            IEnumerable<Field> results = ctx.LoadQuery<Field>(fields.Where(item => item.Hidden != false));
            ctx.ExecuteQuery();

            foreach (Field field in results)
            {
                Console.WriteLine("{0} - {1}", field.Id, field.InternalName);
            }
            Console.WriteLine("\nPlease press enter key to terminate ... ");
            Console.ReadLine();
            return;

``

