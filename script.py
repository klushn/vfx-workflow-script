import csv
import argparse
import pymongo
import pandas
import ffmpeg
import csv
import math
import statistics
import vimeo
import os
import xlsxwriter

try:
    os.mkdir("vids")
except FileExistsError:
    print("vids already exists")
try:
    os.mkdir("thumbnails")
except FileExistsError:
    print("thumbnails already exists")

myclient = pymongo.MongoClient("<insert client>")
mydb = myclient["Database"]

parser = argparse.ArgumentParser(description='Parser')

parser.add_argument("--baselight", dest="baseFile", help="input baselight file")
parser.add_argument("--xytech", dest="xyFile", help="input xytech file")
parser.add_argument("--process", dest="vidFile", help="input video file")
parser.add_argument("--output", action='store_true', help="output xls")

args = parser.parse_args()

def bLight():
    baselight = open(args.baseFile, "r")

    #go through baselight lines, split into chunks
    bigList = [["Folder", "Frames"]]
    for line in baselight:
        start = -1
        end = -1
        path = ""
        for chunk in line.strip().split(" "):
            #find which ones are numeric
            if chunk.isnumeric():
                num = int(chunk)
                #check if we have no start value
                if start == -1:
                    start = num
                    end = num
                #check if current num is an increment of end
                elif end+1==num:
                    end = num
                #otherwise prepare to add the number or range to list
                else:
                    #if there were no increments by one, we just add start
                    if start==end:
                        bigList.append([path, start])
                    #otherwise we add both start and end for the range
                    else:
                        bigList.append([path, str(start)+"-"+str(end)])
                    #reset
                    start = num
                    end = num
            else:
                path = chunk
        #add the last values
        if start!=-1:
            if end==start:
                bigList.append([path, start])
            else:
                bigList.append([path, str(start)+"-"+str(end)])
        #bigList.append(list)
    baselight.close()

    csvFile = open("baseOutput.csv", 'w', newline='')

    #write each num to a row in the csv file
    writer = csv.writer(csvFile)
    for row in bigList:
        writer.writerow(row)
    csvFile.close()

workOrder = 0
producer = 0
operator = 0
job = 0
def xTech():
    global workOrder, producer, operator, job
    #get file
    xytech = open(args.xyFile, "r")
    text = xytech.read()
    workOrder = text.strip().split("Workorder")[1].split("Producer:")[0]
    producer = text.strip().split("Producer:")[1].split("Operator:")[0]
    operator = text.strip().split("Operator:")[1].split("Job:")[0]
    job = text.strip().split("Job:")[1].split("Location:")[0]

    xytech_trimmed = text.split("Location:")[1].split("\nNotes:")[0].strip()
    xytech.close()
    list = [["Location"]]
    for line in xytech_trimmed.split("\n"):
        list.append([line])

    csvFile = open("xyOutput.csv", 'w', newline='')

    #write each num to a row in the csv file
    writer = csv.writer(csvFile)
    for row in list:
        writer.writerow(row)
    csvFile.close()

def setUpDB():
    baseCol = mydb["baselight"]
    xyCol = mydb["xytech"]

    baseCol.delete_many({})
    xyCol.delete_many({})

    df = pandas.read_csv("baseOutput.csv")
    entries = df.to_dict(orient='records')
    baseCol.insert_many(entries)

    df = pandas.read_csv("xyOutput.csv")
    entries = df.to_dict(orient='records')
    xyCol.insert_many(entries)

def getTimecode(frames, fps):
    totalSeconds  = frames/fps
    minutes = 0
    while totalSeconds>=60:
        totalSeconds-=60
        minutes+=1
    hours = 0
    while minutes>=60:
        minutes-=60
        hours+=1
    if hours>99:
        hours = 99

    seconds = totalSeconds
        
    output = f"{hours:02}:{minutes:02}:{seconds:06.3f}"
    return output

inVid = []
inLoc = []
notVid = []
notLoc = []
fps = 0
duration = 0
numFrames = 0
def processVid():
    global inVid, fps, duration, numFrames, inLoc, notVid, notLoc
    content = ffmpeg.probe(args.vidFile)
    format = content.get("format", {})
    video_stream = next((s for s in content.get("streams", []) if s.get("codec_type") == "video"), {})

    fps = video_stream.get("r_frame_rate", "Unknown")
    frameSec = fps.strip().split("/")

    fps = int(frameSec[0])/int(frameSec[1])

    print(f"FPS: {fps}")

    duration = float(format.get("duration"))

    print(f"Duration: {duration}")

    numFrames = math.floor(duration*fps)

    print(f"Num Frames: {numFrames}")

    results = mydb["baselight"].find()

    for r in results:
        inRange = False
        if "-" in r["Frames"]:
            end = r["Frames"].strip().split("-")[1]
            #print(f"{end}<{numFrames}")
            if int(end) < numFrames:
                #print(True)
                inRange = True
        else:
            end = r["Frames"]
        if inRange:
            inVid.append(r)
        else:
            notVid.append(r)

        xyResults = mydb["xytech"].find()
        for x in xyResults:
            #cutting request down to relevant path string to match
            loc = r["Folder"].split("/",1)
            
            if len(loc)>1:
                loc = loc[1].split("baselightfilesystem1/")[1]
            else:
                loc = ""
            #print(f"Loc: {loc}")
            xy = x["Location"].strip().split("/",3)
            if len(xy)>3:
                xy = xy[3]
            else:
                xy=""
            #print(f"XY: {xy}")
            #print(f"X: {x['Location']}")
            if loc == xy:
                if inRange:
                    inLoc.append(x["Location"])
                else:
                    notLoc.append(x["Location"])
                break


def output():
    workbook = xlsxwriter.Workbook("output.xlsx")
    worksheet = workbook.add_worksheet()

    worksheet.write("A1", "Workorder")
    worksheet.write("A2", str(workOrder))

    worksheet.write("B1", "Producer")
    worksheet.write("B2", producer)

    worksheet.write("C1", "Operator")
    worksheet.write("C2", operator)

    worksheet.write("D1", "Job")
    worksheet.write("D2", job)

    worksheet.write("A4", "Location")
    worksheet.write("B4", "Frame Range")
    worksheet.write("C4", "Timecode Range")
    worksheet.write("D4", "Thumbnail")

    print(f"Invid length: {len(inVid)}")
    print(f"Inloc length: {len(inLoc)}")
    for k, i in enumerate(inVid):
        if "-" in i["Frames"]:
            j = i["Frames"].strip().split("-")
            mid = int(statistics.mean([int(j[0]),int(j[1])]))
            frameRange = i["Frames"]
            timeStart = getTimecode(int(j[0]), fps)
            timeStop = getTimecode(int(j[1]), fps)
            timeRange = timeStart+"-"+timeStop
        else:
            mid = int(i["Frames"])
            frameRange = i["Frames"]
            timeRange = getTimecode(i["Frames"], fps)
            timeStart = timeRange
            timeStop = timeRange
        timecode = getTimecode(mid, fps)
        shot(timeStart, timeStop)
        ffmpeg.input(args.vidFile, ss=timecode).output(f"thumbnails/{i['Frames']}.jpg", vframes=1, vf='scale=96:74').run()
        
        worksheet.write(f"A{k+5}", inLoc[k])
        worksheet.write(f"B{k+5}", frameRange)
        worksheet.write(f"C{k+5}", timeRange)
        worksheet.insert_image(f"D{k+5}", f"thumbnails/{i['Frames']}.jpg")
    
    workbook.close()

    # unused frames
    list = [["Location", "Frame Range"]]
    for v, n in enumerate(notVid):
        list.append([notLoc[v], n["Frames"]])
    
    csvFile = open("unusedOutput.csv", 'w', newline='')

    #write each num to a row in the csv file
    writer = csv.writer(csvFile)
    for row in list:
        writer.writerow(row)
    csvFile.close()
    

def shot(start, end):
    startP = start.replace(":","-")
    endP = end.replace(":","-")
    ffmpeg.input(args.vidFile).output(f"vids/shot{startP}-{endP}.mp4", ss=start, to=end).run()
    upload(f"vids/shot{startP}-{endP}.mp4")
def upload(vidFile):
    # Replace with your actual credentials
    client_id = '<insert id>'
    client_secret = '<insert secret>'
    access_token = '<insert token>'
    # Initialize the Vimeo client
    v = vimeo.VimeoClient(
    token=access_token,
    key=client_id,
    secret=client_secret
    )
    # Path to your video file
    video_file_path = vidFile
    # Upload the video
    uri = v.upload(video_file_path)
    # Optional: Set the video's title and description
    v.patch(uri, data={
    'name': vidFile,
    'description': 'This video was uploaded via Python!'
    })
    print(f"Video uploaded successfully: {uri}")

if args.baseFile:
    bLight()
if args.xyFile:
    xTech()
if args.baseFile and args.xyFile:
    setUpDB()
if args.vidFile:
    processVid()
if args.output:
    output()