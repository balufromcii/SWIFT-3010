# SWIFT Framework (Simple Web Interface For Tracking)
# File name module-app.py
# Date Created: 2026-05-10

from flask import Flask, session, redirect, url_for, render_template, request, jsonify, session
from werkzeug.utils import secure_filename
import logging
import sys
import json
import os
from string import Template
import datetime
import openpyxl

# Hardware

ModuleTopicsUIConfig = {
    "hardware": {
        "name": "Hardware", 
        "id_prefix":"hw",
        "htmlcode":"hw",
        "list_cols":["rec_id", "rec_desig","hw_mftr","hw_model","isms_status", "hw_geo_location","hw_sp_desig"],
        "list_labels":["Selector","Designation","Manufacturer","Model","ISMS Status", "Geo Location","Security Profile"],
        "grid_tmpl_cols":"4em 10em 15em 1fr 5em 10em 5em;"
    },
    "profile": {
        "name": "Security Profiles", 
        "id_prefix":"sp",
        "htmlcode":"sp",
        "list_cols":["rec_id", "sp_name","sp_desc","sp_impact"],
        "list_labels":["Selector", "Security Profile Name","Profile Description","Potential Impact"],
        "grid_tmpl_cols":"4em 15em 1fr 10em;"
    },
    "profile-section": {
        "name": "Sections", 
        "id_prefix":"sps",
        "htmlcode":"sps",
        "list_cols":["rec_id", "section_name","section_desc"],
        "list_labels":["Selector", "Section Name","Section Description"],
        "grid_tmpl_cols":"4em 1fr 2fr;"
    },
    "section-item": {
        "name": "Section Item", 
        "id_prefix":"si",
        "htmlcode":"si",
        "list_cols":["rec_id", "item_heading","item_particulars", "parent_section"],
        "list_labels":["Selector", "Item Heading","Item Particulars", "Parent Section"],
        "grid_tmpl_cols":"4em 1fr 2fr 5em;"
    }    
}

class ExcelReader:
    def __init__(self, filePath, configsList):
        # loading with data_only to ensure we get values without formulae
        self.wkBook = openpyxl.load_workbook(filePath, data_only=True)
        self.configsList = configsList 

    def getSheetConfig(self, sheetName):
        sheetConfig = None
        for config in self.configsList:
            if config.get("sheet_name") == sheetName:
                sheetConfig = config
                break
        return sheetConfig
        
    def getSheetNames(self):
        for sheetName in self.wkBook.sheetnames:
            yield sheetName
            
    def getRows(self, sheetName):
        sheetConfig = self.getSheetConfig(sheetName)
        if not sheetConfig: 
            return
            
        currentSheet = self.wkBook[sheetConfig.get("sheet_name")]
        
        if currentSheet:
            columnsRequired = sheetConfig.get("columns")
            for row in currentSheet.iter_rows(min_row=sheetConfig.get("start_row"), max_row= currentSheet.max_row if sheetConfig.get("end_row") is None else sheetConfig.get("end_row")):
                record = {"sheet_name":sheetName, "row_num": row[0].row}
                for colKey, colNum in columnsRequired.items():
                    cellValue = row[colNum].value
                    if str(cellValue).startswith("="):
                        cellValue = "DEFAULT"
                    if type(cellValue) == str:
                        cellValue = cellValue.strip()
                        
                    record[colKey] = cellValue if cellValue is None else str(cellValue)

                yield record


class DataCategory:
    def __init__(self, categoryRef):
        self.categoryRef = categoryRef
        self.num = 0 # for record numbering
        self.attribDefs = {}
        self.props = ModuleTopicsUIConfig.get(self.categoryRef, {})
        self.parentCategory = None
        self.childCategories = {}
        self.levelNum = 0 # the level number of a topic is specific to a module.

    def getCategoryRef(self):
        return self.categoryRef
        
    def setLevelNumber(self, aNum):
        self.levelNum = aNum
        
    def getLevelNumber(self):
        return self.levelNum

    def getNextNumber(self):
        self.num+=1
        return self.num
        
    def getProperty(self, pName):
        if pName in self.props:
            return self.props.get(pName)
        else:
            print("Warning: Property '" + pName + "' not found in definition for category '" + self.categoryRef + "'.")
            return "unknown"
        
    def initAttribDefs(self, keyName, displayName, dataType):
        self.attribDefs[keyName] = {"display_name":displayName, "data_type":dataType}

    def hasAttribKey(self, aKey):
        return aKey in ModuleClass.moduleAttribs
 
    def getAttribs(self):
        return self.attribDefs.keys()
    
    def getLabelsAsHTML(self):
        labelsAsHTML = []
        labelsAsHTML.append("<li>Selector</li>")
        for v in self.attribDefs.values():
            labelsAsHTML.append("<li>" + v.get("display_name") + "</li>")
            
        return labelsAsHTML
        
    def getNewRecord(self):
        newRecord =  DataCategoryRecord()
        newRecord.initAttribs(self.getAttribs())
        newRecord.initRecordId(self.getProperty("id_prefix") + str(self.getNextNumber()))
        for aKey in self.childCategories.keys():
            newRecord.addChildRef(aKey)
            
        return newRecord
        
    def setParentCategory(self, aModuleDefn):
        self.parentCategory = aModuleDefn
        # do not add child module reference to root
        if not self.parentCategory == "root":
            self.parentCategory.addChildCategory(self)

    def getParentModule(self):
        return self.parentCategory
    
    def addChildCategory(self, aCat):
        if not aCat.getCategoryRef() in self.childCategories:
            self.childCategories[aCat.getCategoryRef()] = aCat

    # associated modules are parent and child modules
    def getAssocModules(self):
        assocModules = {}
        # add parent module ref
        if not self.parentCategory == "root":
            assocModules[self.parentCategory.getCategoryRef()] = "P" # parent

        for k,v in self.childCategories.items():
            assocModules[v.getCategoryRef()] = "C" # Child

        return assocModules
        #prepare a consolidated list
        #return " ".join(assocModules.keys())


class DataCategoryRecord:
    def __init__(self):
        self.attribs = None
        self.tags = {}
        self.recordId = None
        self.childRecords = {} # {childModuleRef1:[],childModuleRef2:[]}
        self.parentRecord = None # if root

    def getRecordId(self):
        return self.recordId
        
    def setParentRecord(self, aRecord):
        self.parentRecord = aRecord
        
    def getParentRecord(self):
        return self.parentRecord
        
    def initAttribs(self, attribKeys):
        self.attribs = dict.fromkeys(attribKeys)
        
    def initRecordId(self, rId):
        self.recordId = rId
        
    def addChildRef(self, childRef):
        if not childRef in self.childRecords:
            self.childRecords[childRef] = {}

    def hasChild(self, childRef, recordId):
        try:
            self.childRecords[childRef][recordId]
        except KeyError:
            return False
            
        return True
        
    # allow for multiple children of the same child module ref
    def addChildRecord(self, childRef, aRecord):
        self.childRecords[childRef][aRecord.getRecordId()] = aRecord

        # set the parent of the child record
        aRecord.setParentRecord(self)
        
        # add child record id as a tag to current record
        self.addTag(aRecord.getRecordId())
        # add current record id as a tag to child record
        aRecord.addTag(self.getRecordId())
        
    def getChildRecords(self, childRef):
        return self.childRecords.get(childRef)
        
    def setAttribute(self, aKey, aValue):
        if aKey in self.attribs:
            self.attribs[aKey] = aValue
        else:
            print("Error: ",aKey," not found!")
            
    def getAttributes(self):
        return self.attribs
        
    def getAttribValue(self, aKey):
        return self.attribs.get(aKey, "INVALID_KEY")
        
    def addTag(self, aTag):
        if not aTag.lower() in self.tags:
            self.tags[aTag.lower()] = 0
            
        self.tags[aTag.lower()]+=1
        
    def getTags(self):
        return " ".join(self.tags.keys())

    def getRecordKeyValue(self):
        return self.attribs.get("rec_id", "NO_DATA")
        
    # this method returns a dictionary
    def getRecordData(self, listOfCols):
        #return self.attribs
        recData = {}
        #print(self.attribs)
        for c in listOfCols:
            recData[c] = self.attribs.get(c, "NO_DATA")
        return recData

class ModuleManager:
    def __init__(self):
        self.dictionaryPath = os.path.join(os.getcwd(),"config","module_dictionary.xlsx")
        self.topicsDefinition = [
            {"sheet_name":"Topics", "start_row": 3, "end_row":None, 
                "columns":{
                    "category_name":1, 
                    "attrib_display_name":2, 
                    "attrib_key_name":3,
                    "attrib_data_type":4
                }
            }
        ]
        self.RelationshipDefinition = [
            {"sheet_name":"Relationships", "start_row": 3, "end_row":None, 
                "columns":{
                    "parent_category":1, 
                    "child_category":2, 
                    "cardinality":3, 
                    "level_number":4
                }
            }
        ]
        self.dataFileConfig = [
            {"sheet_name":"Sheet", "start_row": 4, "end_row":None, 
                "columns":{
                    "parent_type_ref":0, 
                    "parent_record_ref":1, 
                    "info_type_ref":2,
                    "info_type_record_ref":3,
                    "attrib_key":4, 
                    "attrib_value":5
                }
            }
        ]

        self.dataCategories = {}
        self.categoryRecords = {}
        
        self.errors = []

    def initModuleTopics(self):
        # initialize relationships first!
        self._initRelationships()
        
        categoryReader = ExcelReader(self.dictionaryPath, self.topicsDefinition)
        for row in categoryReader.getRows("Topics"):
            categoryName = row.get("category_name")
            attribDisplayName = row.get("attrib_display_name")
            attribKeyName = row.get("attrib_key_name")
            attribDataType = row.get("attrib_data_type")

            if categoryName:
                categoryRef = self._toRef(categoryName)
            else:
                print("Configuration Error: Blank records in Module Dictionary")
                sys.exit()

            dataCategory = self.dataCategories.get(categoryRef)
            if dataCategory:
                dataCategory.initAttribDefs(attribKeyName, attribDisplayName, attribDataType)
            else:
                print("Initialization Error: Category '" + categoryName  + "' not initialized.")
                sys.exit()

        print("Data Categories Loaded: ", ", ".join(self.dataCategories.keys()))
        
    def _initRelationships(self):
        relationshipReader = ExcelReader(self.dictionaryPath, self.RelationshipDefinition)
        for row in relationshipReader.getRows("Relationships"):

            parentCategoryName = row.get("parent_category")
            childCategoryName =  row.get("child_category")
            cardinality = row.get("cardinality") # not in use
            categoryLevelNum = row.get("level_number")
            
            parentCategoryRef = self._toRef(parentCategoryName)
            childCategoryRef = self._toRef(childCategoryName)
            
            # add the child category if not present
            if not childCategoryRef in self.dataCategories:
                dataCategory = DataCategory(childCategoryRef)
                self.dataCategories[childCategoryRef] = dataCategory
                
            # create a container to hold the category records
            if not childCategoryRef in self.categoryRecords:
                self.categoryRecords[childCategoryRef] = {}                
            
            curDataCategory = self.dataCategories.get(childCategoryRef)
            curDataCategory.setLevelNumber(categoryLevelNum)
            
            # set the parent category
            if parentCategoryRef == "root":
                parentCategory = "root" # a string
            else:
                parentCategory = self.dataCategories.get(parentCategoryRef)
                if not parentCategory:
                    print("Initialization Error: Parent Category '" + parentCategoryName  + "' not initialized.")
                    sys.exit()
                    
            curDataCategory.setParentCategory(parentCategory)
               
    
    # this method converts the given string to a reference
    def _toRef(self, aString):
        return aString.lower().replace(" ","-")
        
    def hasErrors(self):
        return len(self.errors) > 0
        

    def initModuleData(self):
        moduleDataPath = os.path.join(os.getcwd(),"data-in","module_data.xlsx")
        rowCount = 0
        dataFileReader = ExcelReader(moduleDataPath, self.dataFileConfig)
        for dataRow in dataFileReader.getRows("Sheet"):
            rowCount+=1
            
            parentTypeName = dataRow.get("parent_type_ref")
            parentRecordRef = dataRow.get("parent_record_ref")
            categoryName = dataRow.get("info_type_ref")
            categoryRecordRef = dataRow.get("info_type_record_ref")
            recordAttribKey = dataRow.get("attrib_key")
            recordAttribValue = dataRow.get("attrib_value")
            
            if not categoryName:
                continue

            categoryRef = self._toRef(categoryName)
            parentTypeRef = self._toRef(parentTypeName)

            # create category record objects and add it to the category records list
            curDataCategory = self.dataCategories.get(categoryRef)
            if not curDataCategory:
                print("Error: No definition found for Data Category '" + categoryName + "'.")
                sys.exit()

            # since one attribute is on a dataRow - create a new category record when the first attribute is encountered
            if not categoryRecordRef in self.categoryRecords[categoryRef]:
                newDataCategoryRecord = curDataCategory.getNewRecord()
                self.categoryRecords[categoryRef][categoryRecordRef] = newDataCategoryRecord
                # add the record id attrib, values to the newly created module record
                newDataCategoryRecord.setAttribute(recordAttribKey, recordAttribValue)
            else:
                # add the remaining attrib, values to the category record
                categoryRecord = self.categoryRecords[categoryRef][categoryRecordRef]
                categoryRecord.setAttribute(recordAttribKey, recordAttribValue)
            
            # Set parent references
            # No parent references if parent type and parent record are both root
            if parentTypeRef == "root" and parentRecordRef == "root":
                continue
                
            parentCategory = curDataCategory.getParentModule()
            if type(parentCategory) == str:
                print("Error: Invalid parent module reference for module: ", categoryRef)
            
            parentCategoryRecord = self.categoryRecords[parentCategory.getCategoryRef()][parentRecordRef]
            if parentCategoryRecord:
                # check if parentCategoryRecord has the child record
                dataCategoryRecord = self.categoryRecords[categoryRef][categoryRecordRef]
                if not parentCategoryRecord.hasChild(categoryRef, dataCategoryRecord.getRecordId()):
                    parentCategoryRecord.addChildRecord(categoryRef, newDataCategoryRecord)
            else:
                print("Error: No Reference found for parent record '" + parentRecordRef + "'.")
                sys.exit()
        
        print("Rows Read from Datafile: ", rowCount)
        recCount = 0
        for k, v in self.categoryRecords.items():
            recCount += len(v)
            print("Loaded " + str(len(v)) + " records for topic: " + k + ".")
            
        print("Total number of Records loaded: ", recCount)
    

    # passing listobject by reference!
    def setUIParameters(self, listObject, reqTopicRef):
        listObject["list_title"] = ModuleTopicsUIConfig.get(reqTopicRef).get("name")
        listColumns = ModuleTopicsUIConfig.get(reqTopicRef).get("list_cols")
        listLabels = ModuleTopicsUIConfig.get(reqTopicRef).get("list_labels")
        listGridTmpl = ModuleTopicsUIConfig.get(reqTopicRef).get("grid_tmpl_cols")
        
        listObject["list"] = []
        listObject["record_count"] = 0
        listObject["cols"] = listColumns
        listObject["labels"] = listLabels
        listObject["grid_tmpl"] = listGridTmpl
    
    def getCategoryItem(self, reqTopicRef, criteria):
        # criteria is the record id
        requestedTopic = self.categoryRecords.get(reqTopicRef)
        return requestedTopic.get(criteria)
            
    # check if the topic is registered
    def hasTopic(self, aTopicRef):
        return aTopicRef in self.categoryRecords
        
        
    # this method returns a dictionary that is passed to the corresponding Template file.
    def getCategoryItemsList(self, curTopicRef, reqTopicRef, criteria):
        listObject = {}
        
        if not curTopicRef == "None":
            curTopicLevelNum = self.dataCategories.get(curTopicRef).getLevelNumber()
        else:
            curTopicLevelNum = 0

        # set UI parameters for requested topic
        self.setUIParameters(listObject, reqTopicRef)
        
        reqDataCategory = self.dataCategories.get(reqTopicRef)
        reqTopicLevelNum = reqDataCategory.getLevelNumber()

        print("Current:", curTopicLevelNum)
        print("Requested:",reqTopicLevelNum)
        
        assocModulesDict = reqDataCategory.getAssocModules() # returns parent and children
        listObject["assoc_modules"] = " ".join(assocModulesDict.keys())
        
        # collect topic records
        if criteria == "*": # curTopic Level should be 0
            print("*******", curTopicLevelNum)
            # get unique records based on the level number and designation
            if int(reqTopicLevelNum) == 1:
                for aRecord in self.categoryRecords.get(reqTopicRef).values():
                    recData = aRecord.getRecordData(listObject["cols"])
                    listObject["list"].append(recData)
            else: # collect unique records at the zeroth index
                uniqueRecords = {}
                for aRecord in self.categoryRecords.get(reqTopicRef).values():
                    recData = aRecord.getRecordData(listObject["cols"])
                    #Extract required id and designation
                    recDesig = recData.get("rec_desig")
                    reqRecDesig = recDesig.split(".")[0] 
                    
                    recId = recData.get("rec_id")
                    reqRecId = recId.split(":")[0]
                    if not reqRecDesig in uniqueRecords:
                        uniqueRecords[reqRecDesig] = 1
                        # update the record before adding it to the list
                        recData.update({"rec_id":reqRecId})
                        recData.update({"rec_desig":reqRecDesig})
                        listObject["list"].append(recData)
                    
        elif ":" in criteria: # : in criteria indicates request is at a level greater than 1
            print("elif.....")
            if int(curTopicLevelNum) < int(reqTopicLevelNum):
                print("down the hierarchy....")
                if int(curTopicLevelNum) == 2:
                    #{'cur_topic': 'installed-operating-system', 'reqd_topic': 'installed-application', 'criteria': '2:17', 'format': 'list'}
                    criteriaString = ":" + criteria
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if recId.endswith(criteriaString):
                            listObject["list"].append(recData)
                if int(curTopicLevelNum) == 3:
                    #{'cur_topic': 'panel', 'reqd_topic': 'bom', 'criteria': 'pa13:st5:pr18', 'format': 'list'}
                    criteriaString = ":" + criteria
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if recId.endswith(criteriaString):
                            listObject["list"].append(recData)
                if int(curTopicLevelNum) == 4:
                    #{'cur_topic': 'bom', 'reqd_topic': 'datasheet', 'criteria': 'bi1:pa13:st5:pr18', 'format': 'list'}
                    criteriaString = ":" + criteria
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if recId.endswith(criteriaString):
                            listObject["list"].append(recData)
                            
            else:
                print("up the hierarchy....")
                if int(curTopicLevelNum) == 2:
                    # {'cur_topic': 'installed-operating-system', 'reqd_topic': 'cii-owned-hardware', 'criteria': '2:17', 'format': 'list'}
                    matchList = []
                    curTopicId = criteria.split(":")[0]
                    for curTopicRecord in self.categoryRecords.get(curTopicRef).values():
                        curTopicRecordId = curTopicRecord.getRecordKeyValue()
                        if curTopicRecordId.startswith(str(curTopicId) + ":"):
                            matchList.append(curTopicRecordId.split(":")[1]) # collect the required topic records
                    
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        aRecordId = aRecord.getRecordKeyValue()
                        if aRecordId in matchList:
                            recData = aRecord.getRecordData(listObject["cols"])
                            listObject["list"].append(recData)
                if int(curTopicLevelNum) == 3:
                    # {'cur_topic': 'installed-application', 'reqd_topic': 'installed-operating-system', 'criteria': '1:2:31', 'format': 'list'}
                    matchList = []
                    curTopicId = criteria.split(":",1)[0]
                    for curTopicRecord in self.categoryRecords.get(curTopicRef).values():
                        curTopicRecordId = curTopicRecord.getRecordKeyValue()
                        if curTopicRecordId.startswith(str(curTopicId) + ":"):
                            matchList.append(curTopicRecordId.split(":",1)[1]) # collect the required topic records
                    
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        aRecordId = aRecord.getRecordKeyValue()
                        if aRecordId in matchList:
                            recData = aRecord.getRecordData(listObject["cols"])
                            listObject["list"].append(recData)                
        else:
            if int(curTopicLevelNum) < int(reqTopicLevelNum):
                if int(curTopicLevelNum) == 1:
                    #{'cur_topic': 'cii-owned-hardware', 'reqd_topic': 'installed-operating-system', 'criteria': '17', 'format': 'list'}
                    # get required topic records that end with criteria
                    criteriaString = ":" + criteria
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if recId.endswith(criteriaString):
                            listObject["list"].append(recData)
                if int(curTopicLevelNum) == 2:
                    #{'cur_topic': 'installed-operating-system', 'reqd_topic': 'installed-application', 'criteria': '1', 'format': 'list'}
                    # get required topic records that have the criteria in between
                    criteriaString = ":" + criteria + ":"
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if criteriaString in recId: 
                            listObject["list"].append(recData)
                        
            else:
                # curTopic level > reqTopic Level
                #{'cur_topic': 'installed-operating-system', 'reqd_topic': 'cii-owned-hardware', 'criteria': '2', 'format': 'list'}
                # get required topic records that start with criteria
                if int(curTopicLevelNum) == 2:
                    matchList = []
                    curTopicId = criteria.split(":")[0]
                    for curTopicRecord in self.categoryRecords.get(curTopicRef).values():
                        curTopicRecordId = curTopicRecord.getRecordKeyValue()
                        if curTopicRecordId.startswith(str(curTopicId) + ":"):
                            matchList.append(curTopicRecordId.split(":")[1]) # collect the required topic records
                            
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if recId in matchList:
                            listObject["list"].append(recData)
                if int(curTopicLevelNum) == 3:
                    matchList = []
                    curTopicId = criteria.split(":")[0]
                    for curTopicRecord in self.categoryRecords.get(curTopicRef).values():
                        curTopicRecordId = curTopicRecord.getRecordKeyValue()
                        if curTopicRecordId.startswith(str(curTopicId) + ":"):
                            matchList.append(curTopicRecordId.split(":",1)[1]) # collect the required topic records
                    for aRecord in self.categoryRecords.get(reqTopicRef).values():
                        recData = aRecord.getRecordData(listObject["cols"])
                        recId = recData.get("rec_id")
                        if recId in matchList:
                            listObject["list"].append(recData)                
        
        # sort list on designation if designation is in the choosen columns.
        # check the first record to find out
        if len(listObject["list"]) > 0 and "rec_desig" in listObject["list"][0]:
            listObject["list"] = sorted(listObject["list"], key=lambda x: x["rec_desig"])
        # end if
        
        listObject["record_count_str"] = str(len(listObject["list"])) + (" Record" if len(listObject["list"]) == 1 else " Records")
        
        return listObject
        
class AppUser:
    # assign each user object a unique token
    loginToken = 1
    def __init__(self, userName):
        self.name = userName
        AppUser.loginToken += 1
        self.token = AppUser.loginToken
        
    def getUserName(self):
        return self.name
        
    def getNetwork(self, networkName):
        nw = self.app.getNetwork(networkName)
        return nw
    
    # Important the list returned should be based on what is assigned to the user
    def getNetworkList(self):
        return self.app.getNetworkList()
        
    # not in use
    def getToken(self):
        return self.token

    # not in use
    def allowedActions(self):
        return ["browse"]

class AppActionHandler:
    def initUser(self, **params):
        userList = ["balu", "tester"]
        if params["username"] in userList:
            usr = AppUser(params["username"])
            params.get("userList",None)[usr.getUserName()] = usr
            return {"status": "OK", "message": "User Initialized"}
        else:
            return {"status":"DATA_NOT_FOUND", "message":"User does not exist!"}
            
    def termUser(self, **params):
        result = params.get("userList",None).pop(params["username"], None)
        # no check for success of action ???
        return {"status": "OK", "message": "User Session closed."}

        
class ModuleApp:
    def __init__(self):
        self._initLogger()
        self.actionHandler = AppActionHandler()
        self.loggedInUsers = {}
        
        # initialize the manager and load the data
        self.moduleMgr = ModuleManager()
        #print("Initializing Module...")
        self.moduleMgr.initModuleTopics()
        
        # load the data
        self.moduleMgr.initModuleData()
        #print("Module Initialization...Done.")
    
    # convert actions into strings and delegate to handlers
    # helps provide a uniform call interface - doAction
    def doAction(self, actionRef, **actionInputs):
        #try:
        # enrich based on the actionRef
        if actionRef == "initUser":
            actionInputs.update({"userList": self.loggedInUsers})
            result = getattr(self.actionHandler, actionRef)(**actionInputs)
            return result
        if actionRef == "termUser":
            actionInputs.update({"userList": self.loggedInUsers})
            result = getattr(self.actionHandler, actionRef)(**actionInputs)
            return result
        else:
            return {"status":"ERROR", "message":"No Action handler available for " + actionRef}
        #except AttributeError:
        #    return {"status":"ERROR", "message":"Call Error: Invalid action " + actionRef}

    def _initLogger(self):
        # create logger
        self.logger = logging.getLogger('app_logger')
        
        # note that the logger's events are not propagated!
        self.logger.propagate = False
        self.logger.setLevel(logging.INFO)

        # create File handler and set level to INFO other params are default
        fh = logging.FileHandler(os.path.join(os.getcwd(), "logs", "app_records.txt"))
        fh.setLevel(logging.INFO)

        # create formatter
        formatter = logging.Formatter('%(asctime)s - %(name)s - %(message)s')

        # add formatter to fh
        fh.setFormatter(formatter)

        # add fh to logger
        self.logger.addHandler(fh)

    def logEvent(self, eventName, eventData):
        self.logger.info('Event: %s related to resource %s occurred.', eventName, eventData)
        
    def getUser(self, userName):
        return self.loggedInUsers.get(userName, None)
        
    def fetchTopicRecords(self, curTopic, requestedTopic, criteria):
        return self.moduleMgr.getCategoryItemsList(curTopic, requestedTopic, criteria)
    
    def hasTopic(self, topicRef):
        return self.moduleMgr.hasTopic(topicRef)
        

    def fetchRecord(self, requestedTopic, criteria):
        return self.moduleMgr.getCategoryItem(requestedTopic, criteria)
        
class AppLoader:
    ##
    # initialize the app by loading the configuration data
    ##
    def initApp(self, flaskApp):
        self._initErrorLog()
        self.app = ModuleApp()
        flaskApp.curInstance = self.app
	
    def _initErrorLog(self):
        logPath = os.path.join(os.getcwd(), "logs", "error.log")
        logging.basicConfig(filename=logPath,level=logging.DEBUG,format='[%(asctime)s] %(levelname)s in %(module)s: %(message)s')
        

# the local flask app instance
serviceApp = Flask(__name__)
serviceApp.secret_key = os.urandom(24)

loader = AppLoader()
loader.initApp(serviceApp) # connect the app instance to the flask app


@serviceApp.route('/', methods=['GET'])
@serviceApp.route('/home', methods=['GET'])
def home(message=None):
    pageToRender = "swift-3010-home.html"
    return render_template(pageToRender, msg=message)
        

@serviceApp.route('/listitems', methods=['POST'])
def listTopicRecords(message=None):
    curApp = serviceApp.curInstance
    hasErrors = False
    qFields = ["cur_topic","reqd_topic","criteria","format"] # mandatory fields list
    tempList = qFields.copy()
    
    queryFields = dict([item for item in request.form.items()])
    print(queryFields)
    #check for mandatory fields. Remove fields found from the tempList
    for fld in queryFields.keys():
        try:
            tempList.remove(fld)
        except ValueError as ve:
            hasErrors = True

    # if fields were not present the list would be non-zero
    if len(tempList) > 0:
        hasErrors = True
    
    if hasErrors:
        pageToRender = "/error.html"
        return render_template(pageToRender, msg="Error: Mandatory Attributes not present!")
    
    # verify query fields - may require further validation
    curTopicRef = queryFields.get("cur_topic")
    requestedTopicRef = queryFields.get("reqd_topic")
    criteria = queryFields.get("criteria")
    responseFormat = queryFields.get("format")

    resultSet = curApp.fetchTopicRecords(curTopicRef, requestedTopicRef, criteria)
    if len(resultSet) == 0:
        pageToRender = "/error.html"
        return render_template(pageToRender, msg="Warning: No Records Found for Topic reference: " + requestedTopicRef +".")
    else:
        pageToRender = requestedTopicRef + "-list.html"
        return render_template(pageToRender, msg=None, name="Asset Manager", data=resultSet)


@serviceApp.route('/upload', methods=['POST'])
def upload_file():
    curApp = serviceApp.curInstance
    hasErrors = False
    qFields = ["reqd_topic","criteria"] # mandatory fields list
    tempList = qFields.copy()
    
    queryFields = dict([item for item in request.form.items()])
    print(queryFields)
    #check for mandatory fields. Remove fields found from the tempList
    for fld in queryFields.keys():
        try:
            tempList.remove(fld)
        except ValueError as ve:
            hasErrors = True

    # if fields were not present the list would be non-zero
    if len(tempList) > 0:
        hasErrors = True
    
    if hasErrors:
        pageToRender = "/error.html"
        return render_template(pageToRender, msg="Error: Mandatory Attributes not present!")

    # verify query fields - may require further validation
    requestedTopicRef = queryFields.get("reqd_topic")
    criteria = queryFields.get("criteria")
   
    errorMessage = None
    if 'file' not in request.files:
        errorMessage = "No file part"
        pageToRender = "/error.html"
        return render_template(pageToRender, msg=errorMessage)
        

    file = request.files['file']

    if file.filename == '':
        errorMessage = "No selected file"
        pageToRender = "/error.html"
        return render_template(pageToRender, msg=errorMessage)        


    curRecord = curApp.fetchRecord(requestedTopicRef, criteria)
    if curRecord:
        recordFields = curRecord.getRecordData(["ds_file_name","ds_folder_path"])
        fileName = recordFields.get("ds_file_name")
        filePath = recordFields.get("ds_folder_path")
        
        folderPath = os.path.join(os.getcwd(), filePath)
        print(folderPath)
        os.makedirs(folderPath, exist_ok=True)
        file.save(os.path.join(folderPath, fileName))

        successMessage = f"File '{file.filename}' uploaded successfully!"
        pageToRender = "/success.html"
        return render_template(pageToRender, msg=successMessage)
    else:
        errorMessage = "Unable to locate record for topic: " + requestedTopicRef
        pageToRender = "/error.html"
        return render_template(pageToRender, msg=errorMessage)        
        
    

@serviceApp.route('/addnew', methods=['POST'])
def newRecordForm(message=None):
    curApp = serviceApp.curInstance
    hasErrors = False
    qFields = ["topic_ref"] # mandatory fields list
    tempList = qFields.copy()
    
    queryFields = dict([item for item in request.form.items()])
    
    #check for mandatory fields. Remove fields found from the tempList
    for fld in queryFields.keys():
        try:
            tempList.remove(fld)
        except ValueError as ve:
            hasErrors = True

    # if fields were not present the list would be non-zero
    if len(tempList) > 0:
        hasErrors = True
    
    if hasErrors:
        pageToRender = "/error.html"
        return render_template(pageToRender, msg="Error: Mandatory Attributes not present!")
    
    # verify query fields - may require further validation
    requestedTopicRef = queryFields.get("topic_ref")
    # return the add new form for the requested topic
    if curApp.hasTopic(requestedTopicRef):
        pageToRender = requestedTopicRef + "-addnew.html"
        return render_template(pageToRender, msg=None, data={})
    else:
        pageToRender = "/error.html"
        return render_template(pageToRender, msg="Warning: The requested topic is not available in this module.")
        



# This method returns json and saves data posted to the log
# no session required for calls to this method
@serviceApp.route('/collect', methods=['POST'])
def collectRecord():
    appCode = "amps"
    curApp = app.manager.getApp(appCode)

    #try:
    formItems = [item for item in request.form.items()] # convert to list
    # collect the required values
    record = {"network_name":"NO_DATA", "network_status":"NO_DATA", "status_timestamp":"NO_DATA"}
    record.update(dict(formItems))
    formatError = False

    print(record)

    if record.get("network_name") == "NO_DATA":
        formatError = True
    if record.get("network_status") == "NO_DATA":
        formatError = True
    if record.get("status_timestamp") == "NO_DATA":
        formatError = True
        
    if formatError:
        result = {"status":"ERROR", "message":"The format of the record is incorrect. Record was not saved."}
    else:
        result = curApp.saveRecord(record)
    #except:
    #	result = {"status":"ERROR", "message":"Record was not saved. An Error occurred."}

    return jsonify(result)

# This method should return json and not html - except on login and logout
# each actionRef will map to an action handler!!
@serviceApp.route('/action/<action_ref>', methods=['POST'])
def userAction(action_ref=None, message=None):
	actionRef = action_ref
	curApp = isms.instance01
	currentUser = None
	s_username = None # user name in the session key
	
	if not curApp:
		errMessage = "The application with code does not exist on this platform."
		return home(errMessage)
		
	# actions login and logout are handled by the application object
	if actionRef.lower() == "login":
		uname = request.form['username']
		actionResult = curApp.doAction('initUser',**{"username":uname})
		if actionResult['status'] == "OK":
			session['user'] = "instance01" + "-" + uname
			curApp.logEvent("userLogin", uname) # event name, event data
			return redirect(url_for('workspace'))
		else:
			pageToRender = "/home-g_audit.html"
			return render_template(pageToRender, msg=actionResult["message"])

	# all other actions requires that the user have a session
	if 'user' in session:
		sessionInfo = session['user']
		s_appCode, s_username = sessionInfo.split('-')
		currentUser = curApp.getUser(s_username)
	else: # user not in session
		#msg = "Please login to access application functionality."
		return redirect(url_for('home'))
	
	if actionRef.lower() == "logout":
		if currentUser:
			actionResult = curApp.doAction('termUser',**{"username":s_username})
			session.clear()
			return redirect(url_for('home'))
		else:
			errMessage = "Error: Logout Request out of context. Unable to handle request."
			return home(errMessage)
	
	
	# all other request are handled by the user object
	if actionRef.lower() in currentUser.allowedActions():
		actionInputs = request.forms.items()
		
		print(actionInputs)
		currentUser.doAction(actionRef.lower(), **actionInputs)
	else:
		responseData = {"status":"ERROR", "message":"The action requested was not found within the scope of the current User's actions."}
		# return json
		print(responseData)
		return jsonify(responseData) 

if __name__ == '__main__':
	app.debug = False
	#app.run(host == '172.30.40.102', port = 5000)

