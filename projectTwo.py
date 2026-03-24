import argparse
import sys
import re
from typing import List, Dict, Any, Iterable, Tuple, Optional

import pandas as pd
from pymongo import MongoClient, errors

EXCEL_PATH = "EG4-DBDump_Fall2025.xlsx"
EXCEL_PATHTWO = "EG4-DBDump_Spring2025.xlsx"
DEFAULT_COLLECTION = "projectTwoSheets"
MONGO_URI = None
BAKED_CAKE_PATH = "bakedCake.txt"

DATE_COL_NORM = "build_num"
DATE_COL_ORIG = "Build #"

QUADRUPLET_COLS = ["category", "test_case", "expected_result", "actual_result"]

def normColumn(name: str) -> str:
    return (
        str(name).strip().lower()
        .replace(" ", "_").replace("#", "num").replace("/", "_").replace("-", "_").replace("?", "")
    )

def loadSpreadsheet(path: str) -> pd.DataFrame:
    df = pd.read_excel(path)
    df.columns = [normColumn(c) for c in df.columns]
    return df

def connectDatabase(uri: str = MONGO_URI) -> MongoClient:
    client = MongoClient(uri, serverSelectionTimeoutMS=3000)
    return client

def buildYesRegex() -> str:
    return r"^\s*(y|yes)\s*$"

def stripOrdinalSuffixes(s: str) -> str:
    return re.sub(r'(\d{1,2})(st|nd|rd|th)\b', r'\1', s, flags=re.IGNORECASE)

MON_MAP = {"jan":1,"feb":2,"mar":3,"apr":4,"may":5,"jun":6,"jul":7,"aug":8,"sep":9,"sept":9,"oct":10,"nov":11,"dec":12}

def cleanCommonTypos(s: str) -> str:
    s = re.sub(r"/{2,}", "/", s)
    s = re.sub(r"^(\d{1,2})/(\d{1,2})(\d{4})$", r"\1/\2/\3", s)
    return s

def padYear(y: str) -> int:
    return 2000 + int(y) if len(y) == 2 else int(y)

def extractDateToken(text: str) -> Optional[Tuple[int,int,Optional[int]]]:
    if not text:
        return None
    s = cleanCommonTypos(stripOrdinalSuffixes(str(text).strip()))
    m = re.search(r"\b(20\d{2})-(\d{1,2})-(\d{1,2})\b", s)
    if m:
        y, mo, d = m.groups()
        return (int(mo), int(d), int(y))
    m = re.search(r"\b(\d{1,2})/(\d{1,2})/(\d{2,4})\b", s)
    if m:
        mo, d, y = m.groups()
        return (int(mo), int(d), padYear(y))
    m = re.search(r"\b(\d{1,2})/(\d{1,2})/(\d{2,4})\b", s)
    if m:
        d, mo, y = m.groups()
        if int(d) > 12 and int(mo) <= 12:
            return (int(mo), int(d), padYear(y))
    m = re.search(r"\b([A-Za-z]{3,9})\s+(\d{1,2})(?:,?\s*(\d{2,4}))?\b", s)
    if m:
        monName, d, y = m.groups()
        mon = MON_MAP.get(monName[:3].lower())
        if mon:
            return (mon, int(d), padYear(y) if y else None)
    m = re.search(r"\b(\d{1,2})-([A-Za-z]{3,9})(?:-(\d{2,4}))?\b", s)
    if m:
        d, monName, y = m.groups()
        mon = MON_MAP.get(monName[:3].lower())
        if mon:
            return (mon, int(d), padYear(y) if y else None)
    m = re.search(r"\b([A-Za-z]{3,9})-(\d{1,2})(?:-(\d{2,4}))?\b", s)
    if m:
        monName, d, y = m.groups()
        mon = MON_MAP.get(monName[:3].lower())
        if mon:
            return (mon, int(d), padYear(y) if y else None)
    m = re.search(r"\b(\d{1,2})/(\d{1,2})\b", s)
    if m:
        mo, d = m.groups()
        return (int(mo), int(d), None)
    return None

def normalizeBuildDate(value, defaultYear: Optional[int] = None) -> str:
    token = extractDateToken("" if value is None else str(value))
    if not token:
        return ""
    mo, d, y = token
    if y is None:
        if defaultYear is None:
            return ""
        y = defaultYear
    try:
        return pd.Timestamp(year=y, month=mo, day=d).date().isoformat()
    except Exception:
        return ""

def applyBuildnumNormalization(df: pd.DataFrame, defaultYear: Optional[int] = None) -> pd.DataFrame:
    out = df.copy()
    if DATE_COL_NORM in out.columns:
        out[DATE_COL_NORM] = out[DATE_COL_NORM].map(lambda v: normalizeBuildDate(v, defaultYear))
    return out

# Duplicates are defined as rows where (category, test_case, expected_result, actual_result) are exactly the same; 3/4 matches are not duplicates. If any of the values in a row are missing / blank, the entire row is thrown away and not considered for any argparse calls.
def exactQuadrupletDedup(df: pd.DataFrame) -> pd.DataFrame:
    for col in QUADRUPLET_COLS:
        if col not in df.columns:
            df[col] = ""
    temp = df.copy()
    for col in QUADRUPLET_COLS:
        temp[col] = temp[col].fillna("").astype(str)
    keptMask = ~temp.duplicated(subset=QUADRUPLET_COLS, keep="first")
    return df.loc[keptMask].reset_index(drop=True)

def dfToPrettyString(df: pd.DataFrame, defaultYear: Optional[int] = None) -> str:
    df2 = applyBuildnumNormalization(df, defaultYear)
    with pd.option_context("display.max_rows", None, "display.max_colwidth", 200, "display.width", 200):
        return df2.to_string(index=False)

def bakingTheCake(sectionTitle: str, df: pd.DataFrame, argv: Iterable[str], defaultYear: Optional[int] = None):
    cmdline = " ".join(argv)
    df2 = applyBuildnumNormalization(df, defaultYear)
    lines = [",".join(map(str, df2.columns))] if not df2.empty else []
    for _, row in df2.iterrows():
        vals = []
        for v in row.tolist():
            s = "" if v is None else str(v)
            s = s.replace("\n", " ").replace("\r", " ")
            vals.append(s)
        lines.append(",".join(vals))
    with open(BAKED_CAKE_PATH, "a", encoding="utf-8") as f:
        f.write(f"Command: {cmdline}\n")
        f.write(f"Exported rows: {len(df2)}\n")
        if lines:
            f.write("\n".join(lines) + "\n")
        f.write("\n")
    print(dfToPrettyString(df, defaultYear))

def insertRowsAll(df: pd.DataFrame, client: MongoClient, databaseName: str, collectionName: str = DEFAULT_COLLECTION) -> int:
    db = client[databaseName]
    coll = db[collectionName]
    records: List[Dict[str, Any]] = df.where(pd.notnull(df), None).to_dict(orient="records")
    if not records:
        return 0
    inserted = 0
    try:
        res = coll.insert_many(records, ordered=False)
        inserted = len(res.inserted_ids)
    except errors.BulkWriteError as bwe:
        writeErrors = bwe.details.get("writeErrors", [])
        success = len(records) - len(writeErrors)
        inserted = max(0, success)
    except Exception as e:
        print("Failed to insert into MongoDB:", e)
    return inserted

def getOriginalSchema() -> Tuple[List[str], Dict[str, str]]:
    def readHeaders(path: str) -> List[str]:
        try:
            df = pd.read_excel(path, nrows=0)
            return list(df.columns)
        except Exception:
            return []
    fallHeaders = readHeaders(EXCEL_PATH)
    springHeaders = readHeaders(EXCEL_PATHTWO)
    ordered = list(fallHeaders)
    for h in springHeaders:
        if h not in ordered:
            ordered.append(h)
    normToOrig: Dict[str, str] = {}
    for h in ordered:
        nh = normColumn(h)
        if nh not in normToOrig:
            normToOrig[nh] = h
    return ordered, normToOrig

def restoreHeadersAndOrderForCsv(df: pd.DataFrame) -> pd.DataFrame:
    ordered, normToOrig = getOriginalSchema()
    renameMap = {c: normToOrig[c] for c in df.columns if c in normToOrig}
    normOrderInDf = [c for c in [normColumn(h) for h in ordered] if c in df.columns]
    extras = [c for c in df.columns if c not in normOrderInDf]
    df2 = df.copy()
    df2 = df2.loc[:, normOrderInDf + extras]
    df2 = df2.rename(columns=renameMap)
    return df2

def dropRowsWithMissing(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    def rowIsComplete(row):
        for v in row:
            if pd.isna(v):
                return False
            s = str(v).strip()
            if s == "":
                return False
        return True
    mask = df.apply(rowIsComplete, axis=1)
    return df.loc[mask].reset_index(drop=True)

def main():
    parser = argparse.ArgumentParser(description="Project Two: MongoDB Test Case Management")
    parser.add_argument("database", help="Name of the MongoDB database to use")
    parser.add_argument("--create", action="store_true", help="Create database and meta collection")
    parser.add_argument("--insert", action="store_true", help="Insert all rows from both Excel files")
    parser.add_argument("--testOwner", "-o", help="Export test cases by owner name")
    parser.add_argument("--repeatable", "-r", action="store_true", help="Export repeatable test cases (y/yes)")
    parser.add_argument("--blocker", "-b", action="store_true", help="Export blocker test cases (y/yes)")
    parser.add_argument("--date", "-d", help="Export test cases for a specific Build # date")
    args = parser.parse_args()

    try:
        client = connectDatabase()
        client.admin.command("ping")
    except Exception as e:
        print(f"Error: Could not connect to MongoDB: {e}")
        return

    db = client[args.database]

    if args.create:
        try:
            if "meta" not in db.list_collection_names():
                db.create_collection("meta")
            db.meta.update_one({"_kind": "db_meta"}, {"$setOnInsert": {"_kind": "db_meta"}}, upsert=True)
            print(f"Database '{args.database}' ready.")
        except Exception as e:
            print(f"Failed creating database '{args.database}': {e}")
            return

    if args.insert:
        totalInserted = 0
        for path in (EXCEL_PATH, EXCEL_PATHTWO):
            print(f"\nProcessing {path} ...")
            df = loadSpreadsheet(path)
            inserted = insertRowsAll(df, client, args.database, DEFAULT_COLLECTION)
            totalInserted += inserted
            print(f"Inserted {inserted} rows from {path}.")
        print(f"Total inserted: {totalInserted}")

    if not any([args.testOwner, args.repeatable, args.blocker, args.date]):
        print("No query flags provided.")
        return

    coll = db[DEFAULT_COLLECTION]
    query: Dict[str, Any] = {}
    andTerms: List[Dict[str, Any]] = []

    if args.testOwner:
        owner = args.testOwner.strip()
        andTerms.append({
            "$or": [
                {"test_owner": {"$regex": f"^{owner}$", "$options": "i"}},
                {"owner": {"$regex": f"^{owner}$", "$options": "i"}},
                {"testowner": {"$regex": f"^{owner}$", "$options": "i"}},
            ]
        })
    if args.repeatable:
        yesRe = buildYesRegex()
        andTerms.append({
            "$or": [
                {"repeatable": {"$regex": yesRe, "$options": "i"}},
                {"repeatable?": {"$regex": yesRe, "$options": "i"}},
                {"is_repeatable": {"$regex": yesRe, "$options": "i"}},
            ]
        })
    if args.blocker:
        yesRe = buildYesRegex()
        andTerms.append({
            "$or": [
                {"blocker": {"$regex": yesRe, "$options": "i"}},
                {"is_blocker": {"$regex": yesRe, "$options": "i"}},
            ]
        })
    if andTerms:
        query["$and"] = andTerms

    docs = list(coll.find(query))
    df = pd.DataFrame(docs)
    if "_id" in df.columns:
        df = df.drop(columns=["_id"])

    targetYear = None
    if args.date:
        targetNorm = normalizeBuildDate(args.date, None)
        if targetNorm:
            targetYear = int(targetNorm.split("-")[0])
        if DATE_COL_NORM in df.columns and targetNorm:
            df = df[df[DATE_COL_NORM].map(lambda v: normalizeBuildDate(v, targetYear)) == targetNorm]

    df = dropRowsWithMissing(df)
    df = exactQuadrupletDedup(df)

    sectionTitle = " & ".join([
        x for x in [
            f'--testOwner "{args.testOwner}"' if args.testOwner else None,
            "--repeatable" if args.repeatable else None,
            "--blocker" if args.blocker else None,
            f'--date "{args.date}"' if args.date else None,
        ] if x
    ]) or "QUERY"
    bakingTheCake(sectionTitle, df, sys.argv, targetYear)

    dfCsv = applyBuildnumNormalization(df, targetYear)
    dfCsv = restoreHeadersAndOrderForCsv(dfCsv)

    if args.testOwner:
        base = args.testOwner.strip().lower().replace(" ", "_")
        csvName = f"{base}_testowner.csv"
    else:
        nameParts = []
        if args.repeatable:
            nameParts.append("repeatable")
        if args.blocker:
            nameParts.append("blocker")
        if args.date:
            nameParts.append(str(args.date).replace("/", "-").replace(" ", "_"))
        csvName = ("_".join(nameParts) or "results") + ".csv"

    dfCsv.to_csv(csvName, index=False)
    print(f"Exported {len(dfCsv)} rows to: {csvName}")

if __name__ == "__main__":
    main()
