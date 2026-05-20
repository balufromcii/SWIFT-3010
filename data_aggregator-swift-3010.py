# Filename: data_aggregator-asset-inventory.py
# created on: 2026-05-13
# Description: collects/aggregates data for asset inventory utils.


import argparse
import json
import os
import sys
from string import Template
import re
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment
from openpyxl.styles import Font
import datetime

# generates a blank Record updated on 2026-02-09.
def getBlankRecord(parentTypeRef, parentRecordRef, infoType):
    newRecord = {
        "parent_type_ref":parentTypeRef, 
        "parent_record_ref": parentRecordRef, # "root" if no parent record ref
        "info_type_ref": infoType, 
        "info_type_record_ref": None,
        "attrib_key":None,
        "attrib_value":None
    }
    return newRecord
    
# a function to provide sequential numbers for sku
class NumberSequence:
    def __init__(self):
        self.num = 0
        
    def getNextNumber(self):
        self.num+=1
        return self.num
    
    def getNumber(self):
        return self.num
        
    def reset(self):
        self.num = 0
    

class ExcelWriter:
    def __init__(self, notebookRef):
        self.fileName = notebookRef + ".xlsx"

        # Create the excel workbook
        self.wkBook = openpyxl.Workbook()

        # format = (Column Name, Column Tag, Width)
        # Columns are ordered left to right
        self.config = {
            "columns" : [
                ('Parent Ref.','parent_type_ref',15),
                ('Parent Record Ref.','parent_record_ref',15),
                ('Info Type Ref.','info_type_ref',15),
                ('Info Type Record Ref','info_type_record_ref',15),
                ('Attribute Key','attrib_key',15),
                ('Attribute Value','attrib_value',15)
            ]
        }
    
    def addRecords(self, recordsList):
        wkSheet = self.wkBook.active # default sheet
        
        #set the headers - column title and width start with the third row
        rowNum = 2
        colList = []
        for colIndex, colConfig in enumerate(self.config.get("columns")):
            colList.append(colConfig[1])
            if colConfig[0] == "blank":
                continue        
            wkSheet.cell(column=colIndex+1, row=rowNum, value=colConfig[0])
            wkSheet.column_dimensions[get_column_letter(colIndex+1)].width = colConfig[2]
            wkSheet.cell(rowNum, colIndex+1).alignment = Alignment(horizontal='left')

        nextRowNum = rowNum + 2 # leave a blank line between header and data
        # The data rows
        for recordData in recordsList:
            for colIdx, colRef in enumerate(colList):
                if colRef == "blank":
                    continue
                wkSheet.cell(nextRowNum, colIdx + 1, recordData.get(colRef, "NO_DATA")) # row, col, value
                wkSheet.cell(nextRowNum, colIdx + 1).alignment = Alignment(horizontal='left')
                
            nextRowNum += 1

    def addDocRecord(self, recordsList):
        # format = (Column Name, Column Tag, Width)
        # Columns are ordered left to right
        docTrackerConfig = {
            "columns" : [
                ('Module Name','module_name',15),
                ('Module Refer','module_ref',5),
                ('Module Topic','module_topic',25),
                ('File Name','file_name',20),
                ('File Date','file_date',10)
            ]
        }        
        wkSheet = self.wkBook.active # default sheet
        
        #set the headers - column title and width start with the third row
        rowNum = 2
        colList = []
        for colIndex, colConfig in enumerate(docTrackerConfig.get("columns")):
            colList.append(colConfig[1])
            if colConfig[0] == "blank":
                continue        
            wkSheet.cell(column=colIndex+1, row=rowNum, value=colConfig[0])
            wkSheet.column_dimensions[get_column_letter(colIndex+1)].width = colConfig[2]
            wkSheet.cell(rowNum, colIndex+1).alignment = Alignment(horizontal='left')

        nextRowNum = rowNum + 2 # leave a blank line between header and data
        # The data rows
        for recordData in recordsList:
            for colIdx, colRef in enumerate(colList):
                if colRef == "blank":
                    continue
                wkSheet.cell(nextRowNum, colIdx + 1, recordData.get(colRef, "NO_DATA")) # row, col, value
                wkSheet.cell(nextRowNum, colIdx + 1).alignment = Alignment(horizontal='left')
                
            nextRowNum += 1

        
    def save(self):
        # Save workbook to output path
        outputDir = os.path.join(os.getcwd(), "data-in")
        if not os.path.exists(outputDir):
            os.makedirs(outputDir)
            
        excelFilePath = os.path.join(outputDir, self.fileName)
        self.wkBook.save(excelFilePath)
    
    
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

# all topic classes inherit from this class
class BaseTopic:
    def __init__(self):
        self.topicAttribs = {}
        
    def setAttrib(self, attrib_key, attrib_value):
        self.topicAttribs[attrib_key] = attrib_value
        
    def getAttrib(self, attrib_key):
        return self.topicAttribs.get(attrib_key)

class Hardware(BaseTopic):
    pass

class Profile(BaseTopic):
    pass

class ProfileSection(BaseTopic):
    pass

class SectionItems(BaseTopic):
    pass
    
def getHardwareRecords():
    xlFilePath = os.path.join(os.getcwd(),"data-in","List of Hardware.xlsx")
    if not os.path.exists(xlFilePath):
        print("Error: File not found." + xlFilePath +" does not exist.")
        return [] # return blank list

    sheetsConfig = [
        {"sheet_name":"Sheet1", "start_row": 4, "end_row":None, 
            "columns":{
                "rec_desig":0,
                "hw_mftr":1,
                "hw_model":2,
                "hw_geo_location":3,
                "hw_sp_desig":4
            }
        }
    ]
    
    xlReader = ExcelReader(xlFilePath, sheetsConfig)
    recordsDict = {}    
    
    for row in xlReader.getRows("Sheet1"):
        rowNum = row.get("row_num")
        recDesig = row.get("rec_desig")
        hwMftr = row.get("hw_mftr")
        hwModel = row.get("hw_model")
        hwGeoLocation = row.get("hw_geo_location")
        hwProfileDesig = row.get("hw_sp_desig")
        
        if not recDesig in recordsDict:
            recordsDict[recDesig] = Hardware()
        else:
            print("Warning: Duplicate Record for Hardware Designation: " + recDesig)
            continue
            
        curRecord = recordsDict.get(recDesig)
        curRecord.setAttrib("rec_desig", recDesig)
        curRecord.setAttrib("hw_mftr", hwMftr)
        curRecord.setAttrib("hw_model", hwModel)
        curRecord.setAttrib("hw_geo_location", hwGeoLocation)
        curRecord.setAttrib("hw_sp_desig", hwProfileDesig)
        
    return recordsDict

def getProfileRecords():
    xlFilePath = os.path.join(os.getcwd(),"data-in","List of Profiles.xlsx")
    if not os.path.exists(xlFilePath):
        print("Error: File not found." + xlFilePath +" does not exist.")
        return [] # return blank list

    sheetsConfig = [
        {"sheet_name":"Sheet1", "start_row": 4, "end_row":None, 
            "columns":{
                "rec_desig":0,
                "sp_name":1,
                "sp_desc":2,
                "sp_impact":3
            }
        }
    ]
    
    xlReader = ExcelReader(xlFilePath, sheetsConfig)
    recordsDict = {}    
    
    for row in xlReader.getRows("Sheet1"):
        rowNum = row.get("row_num")
        recDesig = row.get("rec_desig")
        profileName = row.get("sp_name")
        profileDesc = row.get("sp_desc")
        profileImpact = row.get("sp_impact")
        
        if not recDesig in recordsDict:
            recordsDict[recDesig] = Profile()
        else:
            print("Warning: Duplicate Record for Profile Designation: " + recDesig)
            continue
            
        curRecord = recordsDict.get(recDesig)
        curRecord.setAttrib("rec_desig", recDesig)
        curRecord.setAttrib("sp_name", profileName)
        curRecord.setAttrib("sp_desc", profileDesc)
        curRecord.setAttrib("sp_impact", profileImpact)
        
    return recordsDict

def getProfileSectionRecords():
    xlFilePath = os.path.join(os.getcwd(),"data-in","List of Profile Sections.xlsx")
    if not os.path.exists(xlFilePath):
        print("Error: File not found." + xlFilePath +" does not exist.")
        return [] # return blank list

    sheetsConfig = [
        {"sheet_name":"Sheet1", "start_row": 4, "end_row":None, 
            "columns":{
                "rec_desig":0,
                "section_name":1,
                "section_desc":2,
                "parent_profiles":3
            }
        }
    ]
    
    xlReader = ExcelReader(xlFilePath, sheetsConfig)
    recordsDict = {}    
    
    for row in xlReader.getRows("Sheet1"):
        rowNum = row.get("row_num")
        recDesig = row.get("rec_desig")
        sectionName = row.get("section_name")
        sectionDesc = row.get("section_desc")
        parentProfiles = row.get("parent_profiles")
        
        if not recDesig in recordsDict:
            recordsDict[recDesig] = ProfileSection()
        else:
            print("Warning: Duplicate Record for Section Designation: " + recDesig)
            continue
            
        curRecord = recordsDict.get(recDesig)
        curRecord.setAttrib("rec_desig", recDesig)
        curRecord.setAttrib("section_name", sectionName)
        curRecord.setAttrib("section_desc", sectionDesc)
        curRecord.setAttrib("parent_profiles", parentProfiles)
        
    return recordsDict

def getSectionItemRecords():
    xlFilePath = os.path.join(os.getcwd(),"data-in","List of Section Items.xlsx")
    if not os.path.exists(xlFilePath):
        print("Error: File not found." + xlFilePath +" does not exist.")
        return [] # return blank list

    sheetsConfig = [
        {"sheet_name":"Sheet1", "start_row": 4, "end_row":None, 
            "columns":{
                "rec_desig":0,
                "item_heading":1,
                "item_particulars":2,
                "parent_section":3
            }
        }
    ]
    
    xlReader = ExcelReader(xlFilePath, sheetsConfig)
    recordsDict = {}    
    
    for row in xlReader.getRows("Sheet1"):
        rowNum = row.get("row_num")
        recDesig = row.get("rec_desig")
        itemHeading = row.get("item_heading")
        itemParticulars = row.get("item_particulars")
        parentSection = row.get("parent_section")
        
        if not recDesig in recordsDict:
            recordsDict[recDesig] = ProfileSection()
        else:
            print("Warning: Duplicate Record for Section Designation: " + recDesig)
            continue
            
        curRecord = recordsDict.get(recDesig)
        curRecord.setAttrib("rec_desig", recDesig)
        curRecord.setAttrib("item_heading", itemHeading)
        curRecord.setAttrib("item_particulars", itemParticulars)
        curRecord.setAttrib("parent_section", parentSection)
        
    return recordsDict
    
# Class that takes all dictionaries and combines them to produce a single data file
# The data file produced in the format required by the SWIFT Util Web App.
class RecordAggregator():
    def __init__(self):
        self.recordsList = [] # variable into which all records are aggregated
    
        self.hardwareDict = getHardwareRecords()
        self.profileDict = getProfileRecords()
        self.profileSectionDict = getProfileSectionRecords()
        self.sectionItemsDict = getSectionItemRecords()
        
        self.hardwareSeqNumber = NumberSequence()
        self.profileSeqNumber = NumberSequence()
        self.profileSectionSeqNumber = NumberSequence()
        self.sectionItemSeqNumber = NumberSequence()
        
        self.collectHardwareRecords()
        self.saveRecordsList()
        
    def collectHardwareRecords(self):
        infoTypeRef = "hardware"
        parentTypeRef = "root" # default can be modified prior to record creation
        parentRecordRef = "root" # default can be modified prior to record creation

        for rec in self.hardwareDict.values():
            hardwareRecId = "hw" + str(self.hardwareSeqNumber.getNextNumber())
            infoTypeRef = "hardware" # set it for each record
            parentTypeRef = "root" # set it for each record
            parentRecordRef = "root" # set it for each record

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = hardwareRecId
            aRecord["attrib_key"] = "rec_id"
            aRecord["attrib_value"] = hardwareRecId
            self.recordsList.append(aRecord)
            
            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = hardwareRecId
            aRecord["attrib_key"] = "rec_desig"
            aRecord["attrib_value"] = rec.getAttrib("rec_desig")
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = hardwareRecId
            aRecord["attrib_key"] = "hw_mftr"
            aRecord["attrib_value"] = rec.getAttrib("hw_mftr")
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = hardwareRecId
            aRecord["attrib_key"] = "hw_model"
            aRecord["attrib_value"] = rec.getAttrib("hw_model")
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = hardwareRecId
            aRecord["attrib_key"] = "hw_geo_location"
            aRecord["attrib_value"] = rec.getAttrib("hw_geo_location")
            self.recordsList.append(aRecord)
            
            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = hardwareRecId
            aRecord["attrib_key"] = "hw_sp_desig"
            aRecord["attrib_value"] = rec.getAttrib("hw_sp_desig")
            self.recordsList.append(aRecord)            
            
            self.collectProfileRecord(hardwareRecId, rec.getAttrib("rec_desig"), rec.getAttrib("hw_sp_desig"))

    # 1 item of hardware can have only one profile mapped to it. 1:1 mapping
    def collectProfileRecord(self, hardwareRecId, hardwareDesignation, profileDesignation):
        # check if profile exists
        if not profileDesignation in self.profileDict:
            return
        
        # single record
        profileObject = self.profileDict.get(profileDesignation)
        infoTypeRef = "profile"
        parentTypeRef = "hardware"
        parentRecordRef = hardwareRecId
        
        profileId = "sp" + str(self.profileSeqNumber.getNextNumber())
        profileRecId = profileId + ":" + hardwareRecId # bottom to top
        
        # the rec_desig is created at this time
        recDesignation = profileObject.getAttrib("rec_desig") + "." + hardwareDesignation
        
        aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
        aRecord["info_type_record_ref"] = profileRecId
        aRecord["attrib_key"] = "rec_id"
        aRecord["attrib_value"] = profileRecId
        self.recordsList.append(aRecord)

        aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
        aRecord["info_type_record_ref"] = profileRecId
        aRecord["attrib_key"] = "rec_desig"
        aRecord["attrib_value"] = recDesignation
        self.recordsList.append(aRecord)

        aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
        aRecord["info_type_record_ref"] = profileRecId
        aRecord["attrib_key"] = "sp_name"
        aRecord["attrib_value"] = profileObject.getAttrib("sp_name")
        self.recordsList.append(aRecord)

        aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
        aRecord["info_type_record_ref"] = profileRecId
        aRecord["attrib_key"] = "sp_desc"
        aRecord["attrib_value"] = profileObject.getAttrib("sp_desc")
        self.recordsList.append(aRecord)

        aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
        aRecord["info_type_record_ref"] = profileRecId
        aRecord["attrib_key"] = "sp_impact"
        aRecord["attrib_value"] = profileObject.getAttrib("sp_impact")
        self.recordsList.append(aRecord)

        self.collectProfileSectionRecord(profileRecId, profileObject.getAttrib("rec_desig"), recDesignation)

    def collectProfileSectionRecord(self, profileRecId, profileDesignation, profileRecDesignation):
        # loop through the profile sections
        # if the parent profile field contains profileDesig or ALL add profile section
        # else return

        for rec in self.profileSectionDict.values():
            addSection = False
            parentProfiles = rec.getAttrib("parent_profiles")
            if parentProfiles == "ALL":
                addSection = True
            if profileDesignation in parentProfiles.split(","):
                addSection = True
            
            if not addSection:
                continue
            
            infoTypeRef = "profile-section"
            parentTypeRef = "profile"
            parentRecordRef = profileRecId
            
            sectionId = "sps" + str(self.profileSectionSeqNumber.getNextNumber())
            sectionRecId = sectionId + ":" + profileRecId # bottom to top
            
            # the rec_desig is created at this time
            recDesignation = rec.getAttrib("rec_desig") + "." + profileRecDesignation
            
            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionRecId
            aRecord["attrib_key"] = "rec_id"
            aRecord["attrib_value"] = sectionRecId
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionRecId
            aRecord["attrib_key"] = "rec_desig"
            aRecord["attrib_value"] = recDesignation
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionRecId
            aRecord["attrib_key"] = "section_name"
            aRecord["attrib_value"] = rec.getAttrib("section_name")
            self.recordsList.append(aRecord)            

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionRecId
            aRecord["attrib_key"] = "section_desc"
            aRecord["attrib_value"] = rec.getAttrib("section_desc")
            self.recordsList.append(aRecord)
            
            self.collectSectionItemRecord(sectionRecId, rec.getAttrib("rec_desig"), recDesignation)

    def collectSectionItemRecord(self, sectionRecId, sectionDesignation, sectionRecDesignation):
        # loop through the section items
        # if the parent section field contains section designation add the section item
        # else return

        for rec in self.sectionItemsDict.values():
            addItem = False
            parentSection = rec.getAttrib("parent_section")
            if parentSection == sectionDesignation:
                addItem = True
            
            if not addItem:
                continue
            
            infoTypeRef = "section-item"
            parentTypeRef = "profile-section"
            parentRecordRef = sectionRecId
            
            sectionItemId = "si" + str(self.sectionItemSeqNumber.getNextNumber())
            sectionItemRecId = sectionItemId + ":" + sectionRecId # bottom to top
            
            # the rec_desig is created at this time
            recDesignation = rec.getAttrib("rec_desig") + "." + sectionRecDesignation
            
            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionItemRecId
            aRecord["attrib_key"] = "rec_id"
            aRecord["attrib_value"] = sectionItemRecId
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionItemRecId
            aRecord["attrib_key"] = "rec_desig"
            aRecord["attrib_value"] = recDesignation
            self.recordsList.append(aRecord)            

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionItemRecId
            aRecord["attrib_key"] = "item_heading"
            aRecord["attrib_value"] = rec.getAttrib("item_heading")
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionItemRecId
            aRecord["attrib_key"] = "item_particulars"
            aRecord["attrib_value"] = rec.getAttrib("item_particulars")
            self.recordsList.append(aRecord)

            aRecord = getBlankRecord(parentTypeRef, parentRecordRef, infoTypeRef)
            aRecord["info_type_record_ref"] = sectionItemRecId
            aRecord["attrib_key"] = "parent_section"
            aRecord["attrib_value"] = rec.getAttrib("parent_section")
            self.recordsList.append(aRecord)            

    def saveRecordsList(self):
        outputExcel = ExcelWriter("module_data")
        outputExcel.addRecords(self.recordsList)
        outputExcel.save()


def getEvidenceFileName(itemNum, partNum, mftr):
    componentRef = ((partNum.strip() + " " + mftr.strip()).replace(" ","-")).lower()
    componentRef = componentRef.replace("&","and")
    componentRef = componentRef.replace("/","-")
    componentRef = componentRef.replace(".","-")
    componentRef = str(itemNum).zfill(2) + "-" + componentRef
    return componentRef + ".pdf"
    
def main(args):
    ra = RecordAggregator()
    
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Collects/aggregates data for datasheets upload utils")
    main(parser.parse_args())