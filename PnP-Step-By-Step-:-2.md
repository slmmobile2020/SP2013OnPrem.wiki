**Simple local file upload to SharePoint Library(will expand this functionality)**

`


static void UploadFile(ClientContext context)		
        {
            string libraryName = "Docs";
            string localFilePath = "C:\\Users\\ukspsmakwana\\Documents\\Partner Scorecard\\Backup\\TeamContribution_JS.js";
            List library = null;
            
            // create library if it not exists
            if (!context.Web.ListExists(libraryName))
            {
                context.Web.CreateDocumentLibrary(libraryName);
            }

            // get the root folder
            library = context.Web.Lists.GetByTitle(libraryName);
            context.Load(library, l => l.RootFolder);
            context.ExecuteQuery();

            // upload the file
            library.RootFolder.UploadFile("TeamContribution_JS.js", localFilePath, true);
        }

`