
// Global Property Service
const SCRIPT_PROPS = PropertiesService.getScriptProperties();

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  // Or DocumentApp or FormApp.
  ui.createMenu('Market Sheet Tools')
      .addItem('Refresh All Data','refreshData')
      .addItem('Update SDE Data', 'importSDE')
      .addToUi();
}

//Globalvariables

const timeDelay = 2000;
const utilitySheetName = "Utility"



// Function to refresh data 
// sets cells to 0 to retrigger sheet formulas. 
// 1 prevents updating on cell contents change
// This compensates for a refresh bug.

async function refreshData() {
  SpreadsheetApp.flush();
    refreshAllData();
    refreshDynamicData();
    refreshStaticData();

}
  
function refreshAllData () {

  // Load sheet with variable  
  let resetRow = [
      [0,0]
  ];  
    //Use with Care to avoid conflicts
var activeSheet = SpreadsheetApp.getActiveSpreadsheet();
var utilitySheet = activeSheet.getSheetByName(utilitySheetName);
  utilitySheet.getRange(utilitySheetName +'!B3:C3')
      .setValues(resetRow);

}

function refreshDynamicData(){

  //Time delay before changing back
  Utilities.sleep(timeDelay)

//Use with Care to avoid conflicts
var activeSheet = SpreadsheetApp.getActiveSpreadsheet();
var utilitySheet = activeSheet.getSheetByName(utilitySheetName);
  // Define reference link to specified cell
  utilitySheet.getRange(utilitySheetName +'!B3')
    .setValue(1);
 
}

function refreshStaticData(){

    //Time delay before changing back
    Utilities.sleep(timeDelay)

    //Use with Care to avoid conflicts
var activeSheet = SpreadsheetApp.getActiveSpreadsheet();
var utilitySheet = activeSheet.getSheetByName(utilitySheetName);
    //Load sheet with variable
    utilitySheet.getRange(utilitySheetName +'!C3')
      .setValue(1);

}

/**
 * SED Loader : Runs each SDE update
 */
 function importSDE()
{
    // Display an alert box with a title, message, input field, and "Yes" and "No" buttons. The
    // user can also close the dialog by clicking the close button in its title bar.
    var ui = SpreadsheetApp.getUi();

    var response = ui.alert('Updating the SDE', 
        'Updating the SDE may take several minutes. In the meantime do not close the window otherwise you will have to restart. Continue?',
        ui.ButtonSet.YES_NO);
        
    // Process the user's response.
    if (response == ui.Button.YES) {
        SpreadsheetApp.flush()
        const sdePages = [
        /**   new SdePage(
              "SDE_sample",
              "sample.csv",
              [ "sample headers", "These are not required",]
              ),*/
            new SdePage(
              "SDE_invTypes",
              "invTypes.csv",
              /** Optional headers,  
               * invTypes is 100+ megabytes. Select Collumns needed to help it laod faster. 
              */
              [ "typeID","groupID","typeName",]
              ),
            new SdePage(
              "SDE_agtAgents",
              "agtAgents.csv",
              /** Optional headers,  
               * invTypes is 100+ megabytes. Select Collumns needed to help it laod faster. 
              */
              []
              ),
            new SdePage(
              "SDE_AgentTypes",
              "agtAgentTypes.csv",
              /** Optional headers,  
               * invTypes is 100+ megabytes. Select Collumns needed to help it laod faster. 
              */
              []
              ),
                          new SdePage(
              "SDE_invUniqueNames",
              "invUniqueNames.csv",
              /** Optional headers,  
               * invTypes is 100+ megabytes. Select Collumns needed to help it laod faster. 
              */
              []
              )

          ];
        //build the sde pages with each page configuration  
        sdePages.forEach(sdePage => buildSDEs(sdePage));


    } else if (response == ui.Button.NO) {
        ui.alert('SDE unchanged.');
    } else {
        ui.alert('SDE unchanged.');
    }
 
 }

/**
 * Enhances Google Sheets' native "query" method.  Allows you to specify column-names instead of using the column letters in the SQL statement (no spaces allowed in identifiers)
 * 
 * Sample : =query(data!A1:I,SQL("data!A1:I1","SELECT Owner-Name,Owner-Email,Type,Account-Name",false),true)
 *  
 * Params : useColNums (boolean) : false/default = generate "SELECT A, B, C" syntax 
 *                                 true = generate "SELECT Col1, Col2, Col3" syntax
 * reference: https://productforums.google.com/forum/#!topic/docs/vTgy3hgj4M4
 * by: Matthew Quinlan
 */
function sqlFromHeaderNames(rangeName, queryString, useColNums){
 
  let ss = SpreadsheetApp.getActiveSpreadsheet();

  let range;
  try{
    range = ss.getRange(rangeName);
  }
  catch(e){
    range = ss.getRangeByName(rangeName);
  }

  let headers = range.getValues()[0];
  
  for (var i=0; i<headers.length; i++) {
    if (headers[i].length < 1) continue;
    var re = new RegExp("\\b"+headers[i]+"\\b","gm");
    if (useColNums) {
      var columnName="Col"+Math.floor(i+1);
      queryString = queryString.replace(re,columnName);
    }
    else {
      var columnLetter=range.getCell(1,i+1).getA1Notation().split(/[0-9]/)[0];
      queryString = queryString.replace(re,columnLetter);
    }
  }
  //Logger.log(queryString);
  return queryString;
}

