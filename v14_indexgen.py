
#############################################################################
#### FILE PATH INFORMATION - CHANGE THIS IF YOU WANT TO RUN THIS PROGRAM ####
#############################################################################

#masterpath = r"C:\Users\k\Dropbox\Projects\Cambridge Project KpV\Indexer Output\"

masterpath = r"/home/michael/Documents/Florida_State/Spring_2024/kantCPR/"


myfilepathger =   masterpath + r"pages.pdf" # input pdf, german only
allpagesfile =    masterpath + r"pagesfrompython_v14.txt" # this is an output file that contains the organized, tagged data from each page
hyphenlinesfile = masterpath + r"hyphenlinesfrompython_v14.txt" # this is an output file that contains lines that contain a split word (i.e. split over two lines)
outputfile =      masterpath + r"index_v14_gersort.docx"
output_engsort =  masterpath + r"index_v14_engsort.docx"
inputcsv =        masterpath + r"German English for CpV(Sheet1).csv"

###############################
#### DEPENDENCIES/PACKAGES ####
###############################
# docx (USE "pip3 install python-docx" NOT "pip3 install docx")
# pdftotext
import re
import docx
import pdftotext
import pandas as pd

#########################
#### NOTES AND TO-DO ####
#########################
# when a footnote is split over two pages, we don't capture the second part of the footnote. (There's no marker at the start of the second page of footnote.) This can create at least one kind of mistake.
# potential problem when we have a family of terms with: (A) at least one multi-word search phrase and (B) more than one item total


def multiwordsearch(searchphrase, mylist, punctuation):
    dictentry = []
    pagecount = -1
    for page in mylist:
        pagecount += 1
        linecount = -1
        for line in page:
            linecount += 1
            curline = line[2].strip(punctuation).lower().split()

            if searchphrase[0] in curline:                                                          # if line contains first word of searchphrase

                if linecount >= len(page)-1:                                                            # if end of page
                    if pagecount<len(mylist):                                                               # if not end of document
                        if line[1]==1:                                                                          # if is footnote
                            for templines in mylist[pagecount+1]:                                                   # go thru lines on next page
                                if templines[1]==1:                                                                     # if footnote on next
                                    nextline = templines[2].strip(punctuation).lower().split()
                                    break
                            nextline = [""]
                        else:                                                                                   # not footnote
                            nextline = mylist[pagecount+1][0][2].strip(punctuation).lower().split()
                    else:                                                                                   # end of document
                        nextline = [""]

                elif line[1]==0 and page[linecount+1][1]==1:                                            # last line before footnote starts
                    if pagecount < len(mylist):
                        nextline = mylist[pagecount+1][0][2].strip(punctuation).lower().split()
                    else:
                        nextline = [""]

                else:
                    nextline = page[linecount+1][2].strip(punctuation).lower().split()

                #print([pagecount+2,linecount+1],curline + nextline,"\n")
                if ' '.join(searchphrase).lower() in ' '.join(curline+nextline):
                    dictentry.append([pagecount+2,linecount+1])
    return dictentry

def gengerdict(mywords, mylist):
    punctuation = ',.?!*-)(}{][;:\''
    mydict = {}
    count = 0
    for searchterm in mywords:
        count += 1
        if count%250 == 0:
            print("search term", count, "/", len(mywords))
        searchlist = searchterm.lower().split()
        if len(searchlist)==1:
            mydict[searchterm] = []
            pagecount = -1
            for page in mylist:
                pagecount += 1
                linecount = -1
                for line in page:
                    linecount += 1
                    if searchterm.lower().strip(punctuation) in [words.strip(punctuation) for words in line[2].lower().split()]:
                        mydict[searchterm].append([pagecount+2,linecount+1])
        else:
            #print("LONGER THAN ONE-WORD SEARCH PHRASE!", searchterm)
            mydict[searchterm] = multiwordsearch(searchlist, mylist, punctuation)

    return mydict

def removestart(mylist):
    newlist = []
    for x in mylist:
        curpage = []
        firstflag=0
        for y in x:
            y = re.sub('V *\d+|v *\d+|AB *\d+-*\d+|AB *\d+','',y)
            count = 0
            if len(y)>1:
                while (count<len(y) and ((not y[count].isalpha()) and not (y[count]=='*') and not (y[count]=='§') )  ):
                    count += 1
            curpage.append(y[count:])
        newlist.append(curpage)
    return newlist

def dealwithhyphens(mylist):
    writefile = open(hyphenlinesfile,"w")
    xcount = -1
    for x in mylist:
        xcount += 1
        ycount = -1
        for y in x:
            ycount += 1
            if len(y) > 0:
                if y[-1] == "-":
                    if ycount < len(x)-1:       # THIS IS THE HANDLER FOR
                        if mylist[xcount][ycount+1] != '':
                            if mylist[xcount][ycount+1][0]=="*":
                                #print("page ", xcount+2, ", line ", ycount+1, "\n", mylist[xcount][ycount], "\n", mylist[xcount+1][0], "\n\n")
                                writefile.writelines(["page ", str(xcount+2), ", line ", str(ycount+1), "\n", str(mylist[xcount][ycount]), "\n", str(mylist[xcount+1][0]), "\n\n"])
                                mylist[xcount][ycount] = mylist[xcount][ycount][:-1]
                                mylist[xcount][ycount] = mylist[xcount][ycount] + mylist[xcount+1][0].split(' ', 1)[0]
                                mylist[xcount+1][0] = ' '.join(mylist[xcount+1][0].split(' ')[1:])
                            else:
                                #print("page ", xcount+2, ", line ", ycount+1, "\n", mylist[xcount][ycount], "\n", mylist[xcount][ycount+1], "\n\n")
                                writefile.writelines(["page ", str(xcount+2), ", line ", str(ycount+1), "\n", str(mylist[xcount][ycount]), "\n", str(mylist[xcount][ycount+1]), "\n\n"])
                                mylist[xcount][ycount] = mylist[xcount][ycount][:-1]
                                mylist[xcount][ycount] = mylist[xcount][ycount] + mylist[xcount][ycount+1].split(' ', 1)[0]
                                mylist[xcount][ycount+1] = ' '.join(mylist[xcount][ycount+1].split(' ')[1:])

                        else:                       #THIS IS THE HANDLER FOR WORDS SPLIT OVER TWO PAGES, BUT PAGES WITH FOOTNOTES CREATE A PROBLEM HERE.
                            #print("page ", xcount+2, ", line ", ycount+1, "\n", mylist[xcount][ycount], "\n", mylist[xcount+1][0], "\n\n")
                            writefile.writelines(["page ", str(xcount+2), ", line ", str(ycount+1), "\n", str(mylist[xcount][ycount]), "\n", str(mylist[xcount+1][0]), "\n\n"])
                            mylist[xcount][ycount] = mylist[xcount][ycount][:-1]
                            mylist[xcount][ycount] = mylist[xcount][ycount] + mylist[xcount+1][0].split(' ', 1)[0]
                            mylist[xcount+1][0] = ' '.join(mylist[xcount+1][0].split(' ')[1:])
    writefile.close()
    return mylist

def removeemptylines(mylist):
    newlist = []
    for x in mylist:
        newpage = []
        for y in x:
            count=0
            emptyflag=1
            while emptyflag==1 and count < len(y):
                if (y[count].isalpha() or y[count]=='§'):
                    emptyflag=0
                count+=1
            if emptyflag==0:
                newpage.append(y)
            count+=1
        newlist.append(newpage)
    return newlist

def cleanger(mylist):
    for x in mylist:
        if len(x) > 0: x.pop()
        if len(x) > 0: x.pop(0)
    mylist = removestart(mylist)
    mylist = dealwithhyphens(mylist)
    mylist = removeemptylines(mylist)
    return mylist

def parselines(text):
    pagelist = []
    for x in range(len(text)):
        pagelist.append(text[x].splitlines())
    return pagelist

def findfootnotes(mylist):
    mylist2 = []
    for x in mylist:
        curlist = []
        footnote_flag = 0
        linenum=0
        for y in x:
            linenum+=1
            if len(y)>0:
                if(y[0]=='*'):
                    footnote_flag=1
            curlist.append([linenum,footnote_flag, y])
        mylist2.append(curlist)
    return mylist2


def writepagestofile(list, file):
    count = 1
    writefile = open(file,"w",encoding='UTF-8')
    for x in list:
        count+=1
        writefile.writelines(["page", str(count), "\n"])
        for y in x:
            writefile.writelines([str(y), "\n"])
        writefile.write("\n\n")
    writefile.close()

def writeindextofile(index,file):
    writefile = open(file,"w")
    #print(index)
    for i in index:
        #print(i,": ",index[i])
        writefile.writelines([i, ": ", str(index[i]), "\n"])
    writefile.close()


#def writeindextofile_sortandclean_docx(index,translations,file):
def writeindextofile_sortandclean_docx(dict,file,sortkey):

    sortindex = 0
    if sortkey=="sortbyenglish":
        sortindex = 2

    mainlist = []
    for key, value in dict.items():
        mainlist.append ( [key]+value )

    sortedlist = sorted(mainlist, key= lambda x: x[sortindex].casefold()  )
    mainlist = sortedlist

    #for xx in mainlist:
    #    print(xx)

    doc = docx.Document()
    p = doc.add_paragraph()

    emptyterms = []
    for value in mainlist:
        if len(value[3]) < 1:
           emptyterms.append(value[0])
        else:
           #print(i, ": ", str(sortedindex[i]))
           count = 0
           while count < len(value[3]):
              if count == 0:
                 if value[2] != '':
                     p.add_run([ str( value[2] ), " " ])

                 p.add_run([ "(" ])
                 runner = p.add_run( [ str( value[0]  ) ] )
                 runner.italic = True
                 p.add_run([")", " V ", str( value[3][count][0]), ".", str(value[3][count][1]) ])
              else:
                 if value[3][count-1][0] == value[3][count][0]:

                    p.add_run([ "·",str(value[3][count][1]) ])
                 else:

                    p.add_run([", ", str(value[3][count][0]), ".", str(value[3][count][1]) ])
              count+=1

           p.add_run(["\n"])
    for j in emptyterms:
        #print(j, "\n")
        p.add_run([str(j), "\n"])
    doc.save(file)


def readmypdf(filepath):
    text = []
    with open(filepath, "rb") as f:
        pdf = pdftotext.PDF(f)
    for x in range(1,len(pdf)):
        text.append(pdf[x])
    return text

def readcsv(filepath, cols):
    data = pd.read_csv(filepath, encoding='latin-1', names=cols)
    #data.sort_values(by=cols[0], ascending=True)
    data.loc[data["gerwordfamily"].isnull(), "gerwordfamily" ] = data["gerwords"]
    data.loc[data["engwords"].isnull(), "engwords" ] = ""

    return data


def condensebyfamily(gerdict, indexdata):
    familydict = indexdata.groupby(by="gerwordfamily").groups
    masterdict = {}
    for key, value in familydict.items():
        curlist = []
        for xx in indexdata["gerwords"][value].tolist():
            curlist += gerdict[xx]
        sorted_curlist = sorted(curlist, key=lambda x: (x[0], x[1]))
        masterdict[key] = [indexdata["gerwords"][value].tolist(), ''.join(indexdata["engwords"][value].tolist()), sorted_curlist]

    return masterdict


def main():
    print("starting program...\n")
    ger = readmypdf(myfilepathger)
    ger = parselines(ger)
    ger = cleanger(ger)
    ger = findfootnotes(ger)

    writepagestofile(ger, allpagesfile)
    indexdata = readcsv(inputcsv, ["gerwords","engwords","gerwordfamily","notes"])
    gerdict = gengerdict(indexdata["gerwords"].tolist(), ger)
    gerdictbyfamily = condensebyfamily(gerdict, indexdata)

    #for key,value in gerdictbyfamily.items():
    #    print(key, value)

    writeindextofile_sortandclean_docx(gerdictbyfamily,outputfile,"sortbygerman")
    writeindextofile_sortandclean_docx(gerdictbyfamily,output_engsort,"sortbyenglish")
    print("\nending program...")


if __name__ == '__main__':
    main()
