/* WritingTool, a LibreOffice Extension based on LanguageTool 
 * Copyright (C) 2024 Fred Kruse (https://writingtool.org)
 * 
 * This library is free software; you can redistribute it and/or
 * modify it under the terms of the GNU Lesser General Public
 * License as published by the Free Software Foundation; either
 * version 2.1 of the License, or (at your option) any later version.
 *
 * This library is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
 * Lesser General Public License for more details.
 *
 * You should have received a copy of the GNU Lesser General Public
 * License along with this library; if not, write to the Free Software
 * Foundation, Inc., 51 Franklin St, Fifth Floor, Boston, MA  02110-1301
 * USA
 */

package org.writingtool;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InvalidClassException;
import java.io.ObjectInputStream;
import java.io.ObjectOutputStream;
import java.io.Serializable;
import java.net.URI;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.zip.GZIPInputStream;
import java.util.zip.GZIPOutputStream;

import org.writingtool.WtDocumentCache.SerialLocale;
import org.writingtool.WtIgnoredMatches.LocaleEntry;
import org.writingtool.config.WtConfiguration;
import org.writingtool.config.WtConfiguration.RenewCache;
import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeTools;
import org.writingtool.tools.WtOfficeTools.LoErrorType;
import org.writingtool.tools.WtVersionInfo;

import com.sun.star.frame.XModel;
import com.sun.star.lang.Locale;
import com.sun.star.lang.XComponent;
import com.sun.star.uno.UnoRuntime;

/**
 * Class to read and write LT-Office-Extension-Cache
 * @since 1.0
 * @author Fred Kruse
 */
public class WtCacheIO implements Serializable {

  private static final long serialVersionUID = 1L;
  private static final boolean debugMode = WtOfficeTools.DEBUG_MODE_IO;

  private static final long MAX_CACHE_TIME = 365 * 24 * 3600000;      //  Save cache files maximal one year
  private static final String CACHEFILE_MAP = "WtCacheMap";           //  Name of cache map file
  private static final String CACHEFILE_PREFIX = "WtCache";           //  Prefix for cache files (simply a number is added for file name)
  private static final String CACHEFILE_EXTENSION = "lcz";            //  extension of the files name (Note: cache files are in zip format)
  private static final int MIN_CHARACTERS_TO_SAVE_CACHE = 25000;      //  Minimum characters of document for saving cache

  private static final String SPELL_CACHEFILE = "WtSpellCache." + CACHEFILE_EXTENSION;  //  Spell cache name
  
  private String documentPath = null;
  //  Lock for all access to the cache directory (cache files, cache map, spell cache):
  //  documents are opened (check threads) and closed (event thread) at the same time
  private static final Object IO_LOCK = new Object();
  private volatile AllCaches allCaches;
  private boolean isSameVersion = false;
  private boolean isSameAi = false;
  
  WtCacheIO(XComponent xComponent) {
    setDocumentPath(xComponent);
  }
  
  WtCacheIO() {}
  
  public boolean isSameVersion() {
    return isSameVersion;
  }
  
  public boolean isSameAi() {
    return isSameAi;
  }
  
  void setDocumentPath(XComponent xComponent) {
    if (xComponent != null) {
      documentPath = getDocumentPath(xComponent);
    }
  }
  
  /** 
   * returns the text cursor (if any)
   * returns null if it fails
   */
  private static String getDocumentPath(XComponent xComponent) {
    try {
      XModel xModel = UnoRuntime.queryInterface(XModel.class, xComponent);
      if (xModel == null) {
        WtMessageHandler.printToLogFile("CacheIO: getDocumentPath: XModel not found!");
        return null;
      }
      String url = xModel.getURL();
      if (url == null || !url.startsWith("file://")) {
        if (url != null && !url.isEmpty()) {
          WtMessageHandler.printToLogFile("Not a file URL: " + (url == null ? "null" : url));
        }
        return null;
      }
      if (debugMode) {
        WtMessageHandler.printToLogFile("CacheIO: getDocumentPath: file URL: " + url);
      }
      URI uri = new URI(url);
      return uri.getPath();
    } catch (Throwable t) {
      WtMessageHandler.printException(t);     // all Exceptions thrown are printed
      return null;           // Return null as method failed
    }
  }

  /**
   * get the path to the cache file
   * if create == true: a new file is created if the file does not exist
   * if create == false: null is returned if the file does not exist
   */
  private String getCachePath(boolean create) throws Throwable {
    if (documentPath == null) {
      WtMessageHandler.printToLogFile("CacheIO: getCachePath: documentPath == null!");
      return null;
    }
    File cacheDir = WtOfficeTools.getCacheDir();
    if (cacheDir == null) {
      WtMessageHandler.printToLogFile("CacheIO: getCachePath: cacheDir == null!");
      return null;
    }
    if (debugMode) {
      WtMessageHandler.printToLogFile("CacheIO: getCachePath: cacheDir: " + cacheDir.getAbsolutePath());
    }
    CacheFile cacheFile = new CacheFile(cacheDir);
    String cacheFileName = cacheFile.getCacheFileName(documentPath, create);
    if (cacheFileName == null) {
      WtMessageHandler.printToLogFile("CacheIO: getCachePath: cacheFileName == null!");
      return null;
    }
    File cacheFilePath = new File(cacheDir, cacheFileName);
    if (!create) {
      cacheFile.cleanUp(cacheFileName);
    }
    if (debugMode) {
      WtMessageHandler.printToLogFile("CacheIO: getCachePath: cacheFilePath: " + cacheFilePath.getAbsolutePath());
    }
    return cacheFilePath.getAbsolutePath();
  }
  
  /**
   * make a temporary path for a given cache file
   */
  private String getTmpCachePath(String cachePath) throws Throwable {
    String tmpPath = cachePath.substring(0, cachePath.length() - 4) + ".tmp";
    return tmpPath;
  }

  /**
   * replace the cache file by the temporary file
   * a reader never sees a missing or incomplete cache file
   */
  private String changeTmpToCachePath(String cachePath) throws Throwable {
    String tmpPath = cachePath.substring(0, cachePath.length() - 4) + ".tmp";
    moveReplace(new File(tmpPath), new File(cachePath));
    if (debugMode) {
      WtMessageHandler.printToLogFile("CacheIO: changeTmpToCachePath: changed to: cachePath: " + cachePath + ", tmpPath: " + tmpPath);
    }
    return tmpPath;
  }

  /**
   * move a file and replace the target (atomic if the file system supports it)
   */
  private static void moveReplace(File source, File target) throws Throwable {
    try {
      Files.move(source.toPath(), target.toPath(), StandardCopyOption.REPLACE_EXISTING, StandardCopyOption.ATOMIC_MOVE);
    } catch (AtomicMoveNotSupportedException e) {
      Files.move(source.toPath(), target.toPath(), StandardCopyOption.REPLACE_EXISTING);
    }
  }

  /**
   * save all caches (document cache, all result caches) to cache file
   */
  private boolean saveAllCaches(String cachePath, AllCaches caches) throws Throwable {
    try (FileOutputStream fileStream = new FileOutputStream(cachePath);
        GZIPOutputStream fileOut = new GZIPOutputStream(fileStream);
        ObjectOutputStream out = new ObjectOutputStream(fileOut)) {
      out.writeObject(caches);
    } catch (Throwable t) {
      WtMessageHandler.printException(t);     // all Exceptions thrown are printed
      new File(cachePath).delete();           // never replace a valid cache by an incomplete one
      return false;
    }
    WtMessageHandler.printToLogFile("Caches saved to: " + cachePath);
    return true;
  }
  
  /**
   * returns true if the number of characters of a document exceeds 
   * the minimal number of characters to save the cache
   */
  private boolean exceedsSaveSize(WtDocumentCache docCache) throws Throwable {
    int nChars = 0;
    for (int i = 0; i < docCache.size(); i++) {
      nChars += docCache.getFlatParagraph(i).length();
      if (nChars > MIN_CHARACTERS_TO_SAVE_CACHE) {
        return true;
      }
    }
    return false;
  }
  
  /**
   * save all caches if the document exceeds the defined minimum of paragraphs
   */
  public void saveCaches(WtDocumentCache docCache, List<WtResultCache> paragraphsCache, WtResultCache aiSuggestionCache,
      WtIgnoredMatches ignoredMatches, WtConfiguration config, WtDocumentsHandler mDocHandler) {
    try {
      //  The caches are collected before the lock is taken (the handler has its own locks)
      //  and kept in a local variable: the field allCaches is reset by the reading of caches (resetAllCache)
      boolean doSave = !ignoredMatches.isEmpty() || exceedsSaveSize(docCache);
      AllCaches caches = null;
      if (doSave) {
        caches = new AllCaches(docCache, paragraphsCache, aiSuggestionCache, 
            mDocHandler.getAllDisabledRules(), config.getDisabledRuleIds(), config.getDisabledCategoryNames(), 
            config.getEnabledRuleIds(), ignoredMatches, WtVersionInfo.ltVersion(), WtVersionInfo.ltBuildDate(),
            config.aiUrl(), config.aiModel(), config.aiShowStylisticChanges());
      }
      synchronized (IO_LOCK) {
        String cachePath = getCachePath(true);
        if (cachePath != null) {
          if (doSave) {
            String tmpCachePath = getTmpCachePath(cachePath);
            if (saveAllCaches(tmpCachePath, caches)) {
              changeTmpToCachePath(cachePath);
            }
          } else {
            File file = new File( cachePath );
            if (file.exists() && !file.isDirectory()) {
              file.delete();
            }
          }
        }
      }
    } catch (Throwable t) {
      WtMessageHandler.printToLogFile("CacheIO: saveCaches: " + t.getMessage());
      if (debugMode) {
        WtMessageHandler.printException(t);     // all Exceptions thrown are printed
      }
    }
  }
  
  /**
   * read all caches (document cache, all result caches) from cache file if it exists
   */
  public boolean readAllCaches(WtConfiguration config, WtDocumentsHandler mDocHandler) {
    try {
      String cachePath;
      boolean fileExists = false;
      synchronized (IO_LOCK) {
        cachePath = getCachePath(false);
        if (cachePath == null) {
          return false;
        }
        File file = new File( cachePath );
        if (file.exists() && !file.isDirectory()) {
          fileExists = true;
          try (FileInputStream fileStream = new FileInputStream(file);
              GZIPInputStream fileIn = new GZIPInputStream(fileStream);
              ObjectInputStream in = new ObjectInputStream(fileIn)) {
            allCaches = (AllCaches) in.readObject();
          }
        }
      }
      if (fileExists) {
        WtMessageHandler.printToLogFile("Caches read from: " + cachePath);
/*
        if (debugMode) {
          printCacheInfo();
        }
*/
        isSameVersion = runSameRules(config, mDocHandler);
        if (!isSameVersion) {
          WtMessageHandler.printToLogFile("WtCacheIO: readAllCaches: Version or active rules have changed: Text Cache rejected (Cache Version: " 
                + allCaches.ltVersion + ", actual LT Version: " + WtVersionInfo.ltVersion() + ")");
        }
        setIsSameAI(config);
        if (!isSameAi) {
          WtMessageHandler.printToLogFile("WtCacheIO: readAllCaches: Other AI configuration: AI Cache rejected (Cache AI-Url: " 
                + allCaches.aiUrl + ", actual AI-Url: " + config.aiUrl() 
                + "; Cache AI-Model: " + allCaches.aiModel + ", actual AI-Model: " + config.aiModel()
                + "; Cache AI-ShowStylisticChanges: " + allCaches.aiShowStylisticChanges + ", actual AI-ShowStylisticChanges: " + config.aiShowStylisticChanges()
                + ")");
        }
      }
      return true;
    } catch (InvalidClassException e) {
      WtMessageHandler.printToLogFile("Old cache Version: Cache not read");
      return false;
    } catch (Throwable t) {
      WtMessageHandler.printException(t);     // all Exceptions thrown are printed
    }
    return false;
  }
  
  /**
   *  Test if cache was created by same AI
   *  Set flag
   */
  private void setIsSameAI(WtConfiguration config) {
    if (allCaches == null || allCaches.docCache == null || allCaches.docCache.toParaMapping.size() != WtDocumentCache.NUMBER_CURSOR_TYPES ) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: No valid cache found: "
          + "allCaches == null: " + (allCaches == null) + "; allCaches.docCache == null: " + (allCaches.docCache == null)
          + "; allCaches.docCache.toTextMapping.size(): " + (allCaches.docCache.toParaMapping.size()));
      isSameAi = false;
      return;
    }
    if (!allCaches.aiUrl.equals(config.aiUrl()) || !allCaches.aiModel.equals(config.aiModel()) 
        || allCaches.aiShowStylisticChanges != config.aiShowStylisticChanges()) {
      isSameAi = false;
    } else {
      isSameAi = true;
    }
  }
  
  /**
   * Test if cache was created with same rules
   */
  private boolean runSameRules(WtConfiguration config, WtDocumentsHandler mDocHandler) throws Throwable {
    if (config == null || mDocHandler == null) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: config == null: " + (config == null) + "; mDocHandler == null: " + (mDocHandler == null));
      return false;
    }
    if (config.renewCache() == RenewCache.NEVER) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: RenewCache.NEVER: Cache not renewed");
      return true;
    }
    if (allCaches == null || allCaches.docCache == null || allCaches.docCache.toParaMapping.size() != WtDocumentCache.NUMBER_CURSOR_TYPES ) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: No valid cache found: Cache renewed: "
          + "allCaches == null: " + (allCaches == null) + "; allCaches.docCache == null: " + (allCaches.docCache == null)
          + "; allCaches.docCache.toTextMapping.size(): " + (allCaches.docCache.toParaMapping.size()));
      return false;
    }
    if (!allCaches.ltVersion.equals(WtVersionInfo.ltVersion())) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: Version has changed: Cache renewed (Cache Version: " 
          + allCaches.ltVersion + ", actual LT Version: " + WtVersionInfo.ltVersion() + ")");
      return false;
    }
    if (config.renewCache() == RenewCache.NEW_SNAPSHOT && !allCaches.ltBuildDate.equals(WtVersionInfo.ltBuildDate())) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: RenewCache.NEW_SNAPSHOT: Build date has changed: Cache renewed (Cache Build Date: " 
          + allCaches.ltBuildDate + ", actual LT Build Date: " + WtVersionInfo.ltBuildDate() + ")");
      return false;
    }
    if (config.getEnabledRuleIds().size() != allCaches.enabledRuleIds.size() || config.getDisabledRuleIds().size() != allCaches.disabledRuleIds.size() 
          || config.getDisabledCategoryNames().size() != allCaches.disabledCategories.size()) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: Not the same rules: "
          + "config.getEnabledRuleIds().size(): " + config.getEnabledRuleIds().size() 
          + "; allCaches.enabledRuleIds.size(): " + allCaches.enabledRuleIds.size() 
          + "\n config.getDisabledRuleIds().size(): " + config.getDisabledRuleIds().size()
          + "; allCaches.disabledRuleIds.size(): " + allCaches.disabledRuleIds.size() 
          + "\n config.getDisabledCategoryNames().size(): " + config.getDisabledCategoryNames().size()
          + "; allCaches.disabledCategories.size(): " + allCaches.disabledCategories.size()); 
      return false;
    }
    for (String ruleId : config.getEnabledRuleIds()) {
      if (!allCaches.enabledRuleIds.contains(ruleId)) {
        WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: Enabled rule Id missing: " + ruleId);
        return false;
      }
    }
    for (String category : config.getDisabledCategoryNames()) {
      if (!allCaches.disabledCategories.contains(category)) {
        WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: Disabled category missing: " + category);
        return false;
      }
    }
    Set<String> disabledRuleIds = new HashSet<String>(config.getDisabledRuleIds());
    String langCode = WtOfficeTools.localeToString(mDocHandler.getLocale());
    for (String ruleId : WtDocumentsHandler.getDisabledRules(langCode)) {
      disabledRuleIds.add(ruleId);
    }
    if (disabledRuleIds.size() != allCaches.disabledRuleIds.size()) {
      WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: Wrong disabledRuleIds.size(): (" + disabledRuleIds.size() + "/" 
          + allCaches.disabledRuleIds.size() + "), langCode: " + langCode);
      return false;
    }
    for (String ruleId : disabledRuleIds) {
      if (!allCaches.disabledRuleIds.contains(ruleId)) {
        WtMessageHandler.printToLogFile("WtCacheIO: runSameRules: Disabled rule Id missing: " + ruleId);
        return false;
      }
    }
    Map<String, Set<String>> disabledRulesUI = new HashMap<String, Set<String>>();
    for (String lang : allCaches.disabledRulesUI.keySet()) {
      Set<String > ruleIDs = new HashSet<String>();
      for (String ruleID : allCaches.disabledRulesUI.get(lang)) {
        ruleIDs.add(ruleID);
      }
      disabledRulesUI.put(langCode, ruleIDs);
    }
    mDocHandler.setAllDisabledRules(disabledRulesUI);
    return true;
  }
  
  /**
   * get document cache
   */
  public WtDocumentCache getDocumentCache() throws Throwable {
    return allCaches.docCache;
  }
  
  /**
   * get paragraph caches (results for check of paragraphes)
   */
  public List<WtResultCache> getParagraphsCache() throws Throwable {
    return allCaches.paragraphsCache;
  }
  
  /**
   * get paragraph caches (results for check of paragraphes)
   */
  public WtResultCache getAiSuggestionCache() throws Throwable {
    return allCaches.aiSuggestionCache;
  }
  
  /**
   * get ignored matches
   */
  public WtIgnoredMatches getIgnoredMatches() throws Throwable {
    Map<Integer, Map<String, Set<Integer>>> ignoredMatches = new HashMap<>();
    for (int y : allCaches.ignoredMatches.keySet()) {
      Map<String, Set<Integer>> newIdMap = new HashMap<>();
      Map<String, Set<Integer>> idMap = new HashMap<>(allCaches.ignoredMatches.get(y));
      for (String id : idMap.keySet()) {
        Set<Integer> xSet = new HashSet<>(idMap.get(id));
        newIdMap.put(id, xSet);
      }
      ignoredMatches.put(y, newIdMap);
    }
    Map<Integer, List<LocaleEntry>> sLocales = new HashMap<>();
    WtMessageHandler.printToLogFile("CacheIO: getIgnoredMatches: spellLocales: size: " + allCaches.spellLocales.size());
    for (int y : allCaches.spellLocales.keySet()) {
      List<LocaleEntry> newEntryList = new ArrayList<>();
      List<LocaleSerialEntry> locEntries = new ArrayList<>(allCaches.spellLocales.get(y));
      WtMessageHandler.printToLogFile("CacheIO: getIgnoredMatches: spellLocales: size: " + locEntries.size() + " at y: " + y);
      for (LocaleSerialEntry entry : locEntries) {
        newEntryList.add(new LocaleEntry(entry.start, entry.length, entry.locale.toLocale(), entry.ruleId));
      }
      sLocales.put(y, newEntryList);
    }
    return new WtIgnoredMatches(ignoredMatches, sLocales);
  }
  
  /**
   * set all caches to null
   */
  public void resetAllCache() {
    allCaches = null;
  }
  
  /**
   * print debug information of caches to log file
   */
  void printCacheInfo() throws Throwable {
    WtMessageHandler.printToLogFile("CacheIO: read/save caches:");
    WtMessageHandler.printToLogFile("Document Cache: Number of paragraphs: " + allCaches.docCache.size());
    if (allCaches.paragraphsCache.size() > 0 && allCaches.paragraphsCache.get(0) != null) {
      WtMessageHandler.printToLogFile("Paragraph Cache(0): Number of paragraphs: " + allCaches.paragraphsCache.get(0).getNumberOfParas() 
        + ", Number of matches: " + allCaches.paragraphsCache.get(0).getNumberOfMatches());
    }
    if (allCaches.paragraphsCache.size() > 1 && allCaches.paragraphsCache.get(1) != null) {
      WtMessageHandler.printToLogFile("Paragraph Cache(1): Number of paragraphs: " + allCaches.paragraphsCache.get(1).getNumberOfParas() 
        + ", Number of matches: " + allCaches.paragraphsCache.get(1).getNumberOfMatches());
    }
    for (int n = 0; n < allCaches.docCache.size(); n++) {
      WtMessageHandler.printToLogFile("allCaches.docCache.getFlatParagraphLocale(" + n + "): " 
            + (allCaches.docCache.getFlatParagraphLocale(n) == null ? "null" : WtOfficeTools.localeToString(allCaches.docCache.getFlatParagraphLocale(n))));
    }
    if (allCaches.paragraphsCache.get(0) == null) {
      WtMessageHandler.printToLogFile("paragraphsCache(0) == null");
    } else {
      if (allCaches.paragraphsCache.get(0).getNumberOfMatches() > 0) {
        for (int n = 0; n < allCaches.paragraphsCache.get(0).getNumberOfParas(); n++) {
          if (allCaches.paragraphsCache.get(0).getMatches(n, LoErrorType.BOTH) == null) {
            WtMessageHandler.printToLogFile("allCaches.sentencesCache.getMatches(" + n + ") == null");
          } else {
            if (allCaches.paragraphsCache.get(0).getMatches(n, LoErrorType.BOTH).length > 0) {
              WtMessageHandler.printToLogFile("Paragraph " + n + " sentence match[0]: " 
                  + "nStart = " + allCaches.paragraphsCache.get(0).getMatches(n, LoErrorType.BOTH)[0].nErrorStart 
                  + ", nLength = " + allCaches.paragraphsCache.get(0).getMatches(n, LoErrorType.BOTH)[0].nErrorLength
                  + ", errorID = " 
                  + (allCaches.paragraphsCache.get(0).getMatches(n, LoErrorType.BOTH)[0].aRuleIdentifier == null ? "null" 
                      : allCaches.paragraphsCache.get(0).getMatches(n, LoErrorType.BOTH)[0].aRuleIdentifier));
            }
          }
        }
      }
    }
  }

  class AllCaches implements Serializable {

    private static final long serialVersionUID = 7L;

    private final WtDocumentCache docCache;                               //  cache of paragraphs
    private final List<WtResultCache> paragraphsCache;                    //  Cache for matches of text rules
    private final WtResultCache aiSuggestionCache;                        //  Cache for AI results for other formulation of paragraph
    private final Map<String, List<String>> disabledRulesUI;              //  Disabled rules (per language)  
    private final List<String> disabledRuleIds;                           //  Disabled rules by configuration
    private final List<String> disabledCategories;                        //  Disabled categories
    private final List<String> enabledRuleIds;                            //  enabled rules by configuration
    private final Map<Integer, Map<String, Set<Integer>>> ignoredMatches; //  Map of matches (number of paragraph, number of character) that should be ignored after ignoreOnce was called
    private final Map<Integer, List<LocaleSerialEntry>> spellLocales;     //  Map of locales for ignored matches
    private final String ltVersion;                                       //  LT version
    private final String ltBuildDate;                                     //  LT build date
    private final String aiUrl;
    private final String aiModel;
    private final int aiShowStylisticChanges;
    
    AllCaches(WtDocumentCache docCache, List<WtResultCache> paragraphsCache, WtResultCache aiSuggestionCache,
        Map<String, Set<String>> disabledRulesUI, Set<String> disabledRuleIds, 
        Set<String> disabledCategories, Set<String> enabledRuleIds, WtIgnoredMatches ignoredMatches, String ltVersion, String ltBuildDate,
        String aiUrl, String aiModel, int aiShowStylisticChanges) {
      this.docCache = docCache;
      this.paragraphsCache = paragraphsCache;
      this.aiSuggestionCache = aiSuggestionCache;
      this.disabledRulesUI = new HashMap<String, List<String>>();
      for (String langCode : disabledRulesUI.keySet()) {
        List <String >ruleIDs = new ArrayList<String>();
        for (String ruleID : disabledRulesUI.get(langCode)) {
          ruleIDs.add(ruleID);
        }
        this.disabledRulesUI.put(langCode, ruleIDs);
      }
      this.disabledRuleIds = new ArrayList<String>();
      for (String ruleID : disabledRuleIds) {
        this.disabledRuleIds.add(ruleID);
      }
      this.disabledCategories = new ArrayList<String>();
      for (String category : disabledCategories) {
        this.disabledCategories.add(category);
      }
      this.enabledRuleIds = new ArrayList<String>();
      for (String ruleID : enabledRuleIds) {
        this.enabledRuleIds.add(ruleID);
      }
      if (debugMode) {
        WtMessageHandler.printToLogFile("WtCacheIO: AllCaches: Set: "
            + "enabledRuleIds.size: " + enabledRuleIds.size() 
            + "; this.enabledRuleIds.size(): " + this.enabledRuleIds.size() 
            + "\n disabledRuleIds.size(): " + disabledRuleIds.size()
            + "; this.disabledRuleIds.size(): " + this.disabledRuleIds.size() 
            + "\n disabledCategories.size(): " + disabledCategories.size()
            + "; this.disabledCategories.size(): " + this.disabledCategories.size()); 
      }
      this.ltVersion = ltVersion;
      this.ltBuildDate = ltBuildDate;
      Map<Integer, Map<String, Set<Integer>>> clone = new HashMap<>();
      for (int y : ignoredMatches.getFullIMMap().keySet()) {
        Map<String, Set<Integer>> newIdMap = new HashMap<>();
        Map<String, Set<Integer>> idMap = new HashMap<>(ignoredMatches.get(y));
        for (String id : idMap.keySet()) {
          Set<Integer> xSet = new HashSet<>(idMap.get(id));
          newIdMap.put(id, xSet);
        }
        clone.put(y, newIdMap);
      }
      this.ignoredMatches = clone;
      Map<Integer, List<LocaleSerialEntry>> sLocales = new HashMap<>();
      for (int y : ignoredMatches.getFullSLMap().keySet()) {
        List<LocaleSerialEntry> newEntryList = new ArrayList<>();
        List<LocaleEntry> locEntries = new ArrayList<>(ignoredMatches.getLocaleEntries(y));
        WtMessageHandler.printToLogFile("CacheIO: AllCaches: spellLocales: size: " + locEntries.size() + " at y: " + y);
        for (LocaleEntry entry : locEntries) {
          newEntryList.add(new LocaleSerialEntry(entry.start, entry.length, entry.locale, entry.ruleId));
        }
        sLocales.put(y, newEntryList);
      }
      this.spellLocales = sLocales;
      this.aiUrl = aiUrl;
      this.aiModel = aiModel;
      this.aiShowStylisticChanges = aiShowStylisticChanges;
    }
    
  }
  
  public class LocaleSerialEntry  implements Serializable {

    private static final long serialVersionUID = 1L;

    int start;
    int length;
    SerialLocale locale;
    String ruleId;
    
    LocaleSerialEntry(int start, int length, Locale locale, String ruleId) {
      this.start = start;
      this.length = length;
      this.locale = new SerialLocale(locale);
      this.ruleId = new String(ruleId);
    }
  }

  /**
   * Class to to handle the cache files
   * cache files are stored in the LT configuration directory subdirectory 'cache'
   * the paths of documents are mapped to cache files and stored in the cache map
   */
  private class CacheFile implements Serializable {

    private static final long serialVersionUID = 1L;
    private CacheMap cacheMap;
    private File cacheMapFile;
/*
    @SuppressWarnings("unused")
    CacheFile() {
      try {
        File cacheDir = WtOfficeTools.getCacheDir();
        this(cacheDir);
      } catch (Throwable t) {
        WtMessageHandler.showError(t);
      }
    }
*/
    CacheFile(File cacheDir) {
      cacheMapFile = new File(cacheDir, CACHEFILE_MAP);
      synchronized (IO_LOCK) {
        if (cacheMapFile.exists() && !cacheMapFile.isDirectory()) {
          if (read()) {
            return;
          }
        }
        cacheMap = new CacheMap();
        if (debugMode) {
          WtMessageHandler.printToLogFile("CacheIO: CacheFile: create cacheMap file");
        }
        write(cacheMap);
      }
    }

    /**
     * read the cache map from file
     */
    public boolean read() {
      CacheMap map = readMap();
      if (map == null) {
        return false;
      }
      cacheMap = map;
      return true;
    }

    /**
     * read the cache map from file; returns null if the file can not be read
     */
    private CacheMap readMap() {
      synchronized (IO_LOCK) {
        try (FileInputStream fileIn = new FileInputStream(cacheMapFile);
            ObjectInputStream in = new ObjectInputStream(fileIn)) {
          CacheMap map = (CacheMap) in.readObject();
          if (debugMode) {
            WtMessageHandler.printToLogFile("CacheIO: CacheFile: read cacheMap file: size=" + map.size());
          }
          return map;
        } catch (Throwable t) {
          WtMessageHandler.printException(t);     // all Exceptions thrown are printed
          return null;
        }
      }
    }

    /**
     * write the cache map to file
     * the map is written to a temporary file which replaces the map file: no reader sees an incomplete map
     */
    public void write(CacheMap cacheMap) {
      synchronized (IO_LOCK) {
        File tmpFile = new File(cacheMapFile.getPath() + ".tmp");
        try {
          try (FileOutputStream fileOut = new FileOutputStream(tmpFile);
              ObjectOutputStream out = new ObjectOutputStream(fileOut)) {
            if (debugMode) {
              WtMessageHandler.printToLogFile("CacheIO: CacheFile: write cacheMap file: size=" + cacheMap.size());
            }
            out.writeObject(cacheMap);
          }
          moveReplace(tmpFile, cacheMapFile);
        } catch (Throwable t) {
          WtMessageHandler.printException(t);     // all Exceptions thrown are printed
          tmpFile.delete();
        }
      }
    }
    
    /**
     * get the cache file name for a given document path
     * if create == true: create a cache file if it not exists 
     */
    public String getCacheFileName(String docPath, boolean create) throws Throwable {
      synchronized (IO_LOCK) {
        if (cacheMap == null) {
          return null;
        }
        int orgSize = cacheMap.size();
        String cacheFileName = cacheMap.getOrCreateCacheFile(docPath, create);
        if (cacheMap.size() != orgSize) {
          write(cacheMap);
        }
        return cacheFileName;
      }
    }
    
   /**
    * remove unused files from cache directory
    */
    public void cleanUp(String curCacheFile) {
      CacheCleanUp cacheCleanUp = new CacheCleanUp(curCacheFile);
      cacheCleanUp.setDaemon(true);   // must not keep LibreOffice from terminating
      cacheCleanUp.start();
    }
    
    /**
     * Class to create and handle the cache map
     * the clean up process is run in a separate parallel thread
     */
    private class CacheMap implements Serializable {
      private static final long serialVersionUID = 1L;
      private final Map<String, String> cacheNames;     //  contains the mapping from document paths to cache file names
      
      CacheMap() {
        cacheNames = new HashMap<>();
      }
/*      
      CacheMap(CacheMap in) {
        cacheNames = new HashMap<>();
        cacheNames.putAll(in.getCacheNames());
      }
*/
      /**
       * get the cache map that contains the mapping from document paths to cache file names 
       *//*
      private Map<String, String> getCacheNames() {
        return cacheNames;
      }
*/
      /**
       * get the size of the cache map
       */
      public int size() {
        return cacheNames.keySet().size();
      }
      
      /**
       * return true if the map contains the cache file name
       */
      public boolean containsValue(String value) {
        return cacheNames.containsValue(value);
      }
      
      /**
       * get all document paths contained in the map
       */
      public Set<String> keySet() {
        return cacheNames.keySet();
      }
      
      /**
       * get the cache file name from a document path
       */
      public String get(String key) {
        return cacheNames.get(key);
      }
      
      /**
       * remove a document paths from the map (inclusive the mapped cache file name)
       */
      public String remove(String key) {
        return cacheNames.remove(key);
      }
      
      /**
       * get the cache file name for a document paths
       * if create == true:  create the file if not exist
       * if create == false: return null if not exist
       */
      public String getOrCreateCacheFile(String docPath, boolean create) throws Throwable {
        if (debugMode) {
          WtMessageHandler.printToLogFile("CacheIO: getOrCreateCacheFile: docPath=" + docPath);
          for (String file : cacheNames.keySet()) {
            WtMessageHandler.printToLogFile("cacheNames: docPath=" + file + ", cache=" + cacheNames.get(file));
          }
        }
        if (cacheNames.containsKey(docPath)) {
          return cacheNames.get(docPath);
        }
        if (!create) {
          return null;
        }
        int i = 1;
        String cacheName = CACHEFILE_PREFIX + i + "." + CACHEFILE_EXTENSION;
        while (cacheNames.containsValue(cacheName)) {
          i++;
          cacheName = CACHEFILE_PREFIX + i + "." + CACHEFILE_EXTENSION;
        }
        cacheNames.put(docPath, cacheName);
        return cacheName;
      }
    }
    
    /**
     * class to clean up cache
     * delete cache files for not existent document paths
     * remove not existent document paths and cache files from map
     * the clean up process is ran in a separate thread 
     */
    private class CacheCleanUp extends Thread implements Serializable {
      private static final long serialVersionUID = 1L;
      private final String currentFile;
      
      CacheCleanUp(String curFile) {
        currentFile = curFile;
      }
      
      /**
       * run clean up process
       * the whole process is done under IO_LOCK with the actual cache map (not with a copy made when the thread was started):
       * so no file of a document that is saved in the meantime is deleted and no entry of the map is lost
       */
      @Override
      public void run() {
        try {
          synchronized (IO_LOCK) {
            CacheMap cacheMap = readMap();
            if (cacheMap == null) {
              return;
            }
            long systemTime = System.currentTimeMillis();
            boolean mapChanged = false;
            File cacheDir = WtOfficeTools.getCacheDir();
            List<String> mapedDocs = new ArrayList<String>();
            for (String doc : cacheMap.keySet()) {
              mapedDocs.add(doc);
            }
            for (String doc : mapedDocs) {
              File docFile = new File(doc);
              String cacheFileName = cacheMap.get(doc);
              File cacheFile = new File(cacheDir, cacheFileName);
              if (debugMode) {
                WtMessageHandler.printToLogFile("CacheIO: CacheCleanUp: CacheMap: docPath=" + doc + ", docFile exist: " + docFile.exists() + 
                    ", cacheFile exist: " + cacheFile.exists());
              }
              if (!docFile.exists() || !cacheFile.exists() 
                  || (systemTime - cacheFile.lastModified() > MAX_CACHE_TIME && !cacheFileName.equals(currentFile))) {
                cacheMap.remove(doc);
                mapChanged = true;
                WtMessageHandler.printToLogFile("CacheIO: CacheCleanUp: Remove Path from CacheMap: " + doc);
                if (cacheFile.exists()) {
                  cacheFile.delete();
                  WtMessageHandler.printToLogFile("CacheIO: CacheCleanUp: Delete cache file: " + cacheFile.getAbsolutePath());
                }
              }
            }
            if (mapChanged) {
              if (debugMode) {
                WtMessageHandler.printToLogFile("CacheIO: CacheCleanUp: Write CacheMap");
              }
              write(cacheMap);
            }
            //  Nobody writes a cache file while the lock is held: all remaining temporary files are leftovers
            File[] cacheFiles = cacheDir.listFiles();
            if (cacheFiles != null) {
              for (File cacheFile : cacheFiles) {
                if (!cacheMap.containsValue(cacheFile.getName()) && !cacheFile.getName().equals(CACHEFILE_MAP)
                    && !cacheFile.getName().equals(SPELL_CACHEFILE)) {
                  cacheFile.delete();
                  WtMessageHandler.printToLogFile("CacheIO: CacheCleanUp: Delete cache file: " + cacheFile.getAbsolutePath());
                }
              }
            }
          }
        } catch (Throwable t) {
          WtMessageHandler.printException(t);     // all Exceptions thrown are printed
        }
      }
    }
  }

  public class SpellCache implements Serializable {
    private static final long serialVersionUID = 2L;
    private final Map<String, List<String>> lastWrongWords = new HashMap<>();
    private final Map<String, List<String[]>> lastSuggestions = new HashMap<>();
    private String version = WtVersionInfo.ltVersion();
    private String buildDate = WtVersionInfo.ltBuildDate();
    private int statVersion = 1;
    
    private boolean putAll (SpellCache sc, RenewCache renewCache) throws Throwable {
      version = sc.version;
      if (renewCache != RenewCache.NEVER && 
          (renewCache == RenewCache.ALWAYS || sc.statVersion != statVersion || !version.equals(WtVersionInfo.ltVersion())) ||
          (renewCache == RenewCache.NEW_SNAPSHOT && !buildDate.equals(WtVersionInfo.ltBuildDate()))) {
        return false;
      }
      lastWrongWords.clear();
      lastWrongWords.putAll(sc.lastWrongWords);
      lastSuggestions.clear();
      lastSuggestions.putAll(sc.lastSuggestions);
      return true;
    }
    
    public void write(Map<String, List<String>> lastWrongWords, Map<String, List<String[]>> lastSuggestions) {
      File tmpFile = null;
      try {
        this.lastWrongWords.clear();
        this.lastSuggestions.clear();
        this.lastWrongWords.putAll(lastWrongWords);
        this.lastSuggestions.putAll(lastSuggestions);
        synchronized (IO_LOCK) {
          File cacheDir = WtOfficeTools.getCacheDir();
          File cacheFilePath = new File(cacheDir, SPELL_CACHEFILE);
          tmpFile = new File(cacheDir, SPELL_CACHEFILE + ".tmp");
          try (FileOutputStream fileStream = new FileOutputStream(tmpFile);
              GZIPOutputStream fileOut = new GZIPOutputStream(fileStream);
              ObjectOutputStream out = new ObjectOutputStream(fileOut)) {
            out.writeObject(this);
          }
          moveReplace(tmpFile, cacheFilePath);
          WtMessageHandler.printToLogFile("Spell Cache saved to: " + cacheFilePath.getAbsolutePath());
        }
      } catch (Throwable t) {
        WtMessageHandler.printException(t);     // all Exceptions thrown are printed
        if (tmpFile != null) {
          tmpFile.delete();
        }
      }
    }
    
    public boolean read(RenewCache renewCache) {
      try {
        SpellCache sc;
        File cacheFilePath;
        synchronized (IO_LOCK) {
          File cacheDir = WtOfficeTools.getCacheDir();
          cacheFilePath = new File(cacheDir, SPELL_CACHEFILE);
          if (!cacheFilePath.exists() || cacheFilePath.isDirectory()) {
            return false;
          }
          try (FileInputStream fileStream = new FileInputStream(cacheFilePath);
              GZIPInputStream fileIn = new GZIPInputStream(fileStream);
              ObjectInputStream in = new ObjectInputStream(fileIn)) {
            sc = (SpellCache) in.readObject();
          }
        }
        boolean out = putAll(sc, renewCache);
        WtMessageHandler.printToLogFile("Spell Cache read from: " + cacheFilePath.getAbsolutePath());
        if (out) {
          return true;
        } else {
          WtMessageHandler.printToLogFile("Version has changed: Spell Cache rejected (Cache Version: " 
                + version + ", actual LT Version: " + WtVersionInfo.ltVersion() + ")");
          return false;
        }
      } catch (InvalidClassException e) {
        WtMessageHandler.printToLogFile("Old cache Version: Spell Cache not read");
        return false;
      } catch (Throwable t) {
        WtMessageHandler.printException(t);     // all Exceptions thrown are printed
      }
      return false;
    }
    
    public Map<String, List<String>> getWrongWords() {
      return lastWrongWords;
    }
    
    public Map<String, List<String[]>> getSuggestions() {
      return lastSuggestions;
    }
    
  }

  
}
