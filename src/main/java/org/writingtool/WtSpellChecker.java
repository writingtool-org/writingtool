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

import java.io.IOException;
import java.util.Arrays;
import java.util.List;
import java.util.Map;

import org.languagetool.AnalyzedSentence;
import org.languagetool.AnalyzedToken;
import org.languagetool.AnalyzedTokenReadings;
import org.languagetool.JLanguageTool;
import org.languagetool.JLanguageTool.ParagraphHandling;
import org.languagetool.Language;
import org.languagetool.rules.Rule;
import org.languagetool.rules.RuleMatch;
import org.languagetool.rules.spelling.SpellingCheckRule;
import org.languagetool.rules.spelling.hunspell.HunspellRule;
import org.languagetool.rules.spelling.morfologik.MorfologikSpellerRule;
import org.writingtool.WtCacheIO.SpellCache;
import org.writingtool.config.WtConfiguration;
import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeTools;
import org.writingtool.tools.WtVersionInfo;

import com.sun.star.beans.PropertyValue;
import com.sun.star.lang.IllegalArgumentException;
import com.sun.star.lang.Locale;
import com.sun.star.lang.XServiceDisplayName;
import com.sun.star.lang.XServiceInfo;
import com.sun.star.lib.uno.helper.WeakBase;
import com.sun.star.linguistic2.XSpellAlternatives;
import com.sun.star.linguistic2.XSpellChecker;
import com.sun.star.uno.XComponentContext;

/**
 * Class for spell checking by LanguageTool
 * @since 1.0
 * @author Fred Kruse
 */
public class WtSpellChecker extends WeakBase implements XServiceInfo, 
  XServiceDisplayName, XSpellChecker {

  private static boolean DEBUG_MODE = true;  // set to true for debug output
  
  private static final int MAX_WRONG = 10000;
  private static final String PROB_CHARS = ".*[~<>].*";
  
  // Service name required by the OOo API && our own name.
  private static final String[] SERVICE_NAMES = {
          "com.sun.star.linguistic2.SpellChecker",
          WtOfficeTools.WT_SPELL_SERVICE_NAME };
  
  public static final String IMPLEMENTATION_NAME = WtSpellChecker.class.getName();
  
  private static JLanguageTool lt = null;
  private static Locale lastLocale = null;                //  locale for spell check
  private Language lang;
  private static Language fixedLanguage;
  private static SpellingCheckRule spellingCheckRule = null;
  private static MorfologikSpellerRule mSpellRule = null;
  private static HunspellRule hSpellRule = null;
  private static final WtSuggestionStore lastWrongWords = new WtSuggestionStore(MAX_WRONG);
  private static String last1 = new String();
  private static String last2 = new String();
  private static XComponentContext xContext = null;
  private static boolean noLtSpeller = false;
  private static WtConfiguration config = null;
  
  public WtSpellChecker(XComponentContext xContxt) {
    if (xContext == null) {
      try {
        xContext = xContxt;
        WtOfficeTools.renameOldLtFiles();     // This has to be deleted in later versions 
        WtMessageHandler.init(xContext, true);
        WtVersionInfo.init(xContext);
        try {
          config = new WtConfiguration(WtOfficeTools.getWtConfigDir(xContext), 
              WtOfficeTools.CONFIG_FILE, null, true);
        } catch (Throwable e) {
          WtMessageHandler.printToSpellLogFile("Can't read configuration: LT spell checker not used!");
        }
        if (WtVersionInfo.osArch == null || WtVersionInfo.osArch.equals("x86")
            || !isEnoughHeap() || !runLTSpellChecker(config)) {
          noLtSpeller = true;
        } else {
          fixedLanguage = config.getDefaultLanguage();
          WtOfficeTools.setLogLevel(config.getlogLevel());
          DEBUG_MODE = WtOfficeTools.DEBUG_MODE_SP;
          WtCacheIO c = new WtCacheIO();
          SpellCache sc = c.new SpellCache();
          if (sc.read(config.renewCache())) {
            lastWrongWords.setFullStore(sc.getWrongWords(), sc.getSuggestions());
          }
        }
      } catch (Throwable e) {
        WtMessageHandler.showSpellError(e);
      }
    }
  }

  @Override
  public Locale[] getLocales() {
    if (noLtSpeller) {
      return new Locale[0];
    }
    return WtDocumentsHandler.getLocales();
  }

  @Override
  public boolean hasLocale(Locale locale) {
    return WtDocumentsHandler.hasLocale(locale);
  }

  @Override
  public String getImplementationName() {
    return IMPLEMENTATION_NAME;
  }

  /**
   * Get the names of supported services
   * interface: XServiceInfo
   */
  @Override
  public String[] getSupportedServiceNames() {
    return getServiceNames();
  }

  /**
   * Get the LT service names
   */
  static String[] getServiceNames() {
    return SERVICE_NAMES;
  }

  /**
   * Test if the service is supported by LT
   * interface: XServiceInfo
   */
  @Override
  public boolean supportsService(String sServiceName) {
    for (String sName : SERVICE_NAMES) {
      if (sServiceName.equals(sName)) {
        return true;
      }
    }
    return false;
  }

  /**
   * is a correct spelled word
   */
  @Override
  public boolean isValid(String word, Locale locale, PropertyValue[] properties) throws IllegalArgumentException {
    if (DEBUG_MODE) {
      WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: test word: " + (word == null ? "null" : word)
          + ", DEBUG_MODE: " + DEBUG_MODE);
      if (properties == null || properties.length == 0) {
        WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: properties: " + (properties == null ? "null" : "isEmpty"));
      } else {
        for (PropertyValue prop : properties) {
          WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: property: " + prop.Name + ": " + prop.Value.toString());
        }
      }
    }
    try {
      if (fixedLanguage != null) {
        locale = WtOfficeTools.getLocalFromLanguage(fixedLanguage);
      }
      if (noLtSpeller || locale == null || !hasLocale(locale)) {
        if (DEBUG_MODE) {
          WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: noLtSpeller || locale == null || !hasLocale(locale): return false");
        }
        return false;
      }
      if (word == null || word.trim().isEmpty()) {
        if (DEBUG_MODE) {
          WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: word id empty: " + (word == null ? "null" : word));
        }
        return true;
      }
      if (DEBUG_MODE) {
        WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: test word/string: '" + (word == null ? "null" : word) + "'");
      }
      if (word.matches(PROB_CHARS)) {
        if (DEBUG_MODE) {
          WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: Problematic word found: " + (word == null ? "null" : word));
        }
        return false;
      }
      String[] words = word.split(" ");
      if (words.length == 2 && words[0].equals(words[1])) {  //  this a workaround for a possible problem in LO
        if (last2.endsWith(".") || words[0].equals(last1)) {
          word = words[0] + " " + last2;
          if (DEBUG_MODE) {
            WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: repeated word changed to: " + (word == null ? "null" : word));
          }
        } else {
          if (DEBUG_MODE) {
            WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: repeated word found: " + (word == null ? "null" : word));
          }
          return false;
        }
      }
      last1 = last2;
      last2 = word;
      if (lastWrongWords.hasWord(word, locale)) {
        if (DEBUG_MODE) {
          WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: invalid word found in list: " + (word == null ? "null" : word));
        }
        return false;
      }
      initSpellChecker(locale);
      if (DEBUG_MODE) {
        WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: spellingCheckRule is " + (spellingCheckRule == null ? "null" : "NOT null"));
      }
      if (spellingCheckRule != null) {
        if (words.length == 1 && !spellingCheckRule.isMisspelled(word)) {
          if (DEBUG_MODE) {
            WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: valid word found: " + (word == null ? "null" : word));
          }
          return true;
        }

        List<RuleMatch> matches = lt.check(word,true, ParagraphHandling.ONLYNONPARA);
//        RuleMatch matches[] = spellingCheckRule.match(getAnalyzedSentence(word));

//        if (matches == null || matches.length == 0) {
        if (matches == null || matches.isEmpty()) {
          if (DEBUG_MODE) {
            WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: valid word found (matches == 0): " + (word == null ? "null" : word));
          }
          return true;
        }
        lastWrongWords.addSuggestions(word, locale, suggestionsToArray(matches.get(0).getSuggestedReplacements()));
        if (DEBUG_MODE) {
          WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: invalid word found: " + (word == null ? "null" : word));
        }
        return false;
      }
    } catch (Throwable e) {
      WtMessageHandler.showSpellError(e);
    }
    WtMessageHandler.printToSpellLogFile("LtSpellChecker: isValid: Problem with spelling rule: word: " + (word == null ? "null" : word));
    return false;
  }

  /**
   * get alternatives for a non correct spelled word
   */
  @Override
  public XSpellAlternatives spell(String word, Locale locale, PropertyValue[] properties) throws IllegalArgumentException {
    try {
      if (fixedLanguage != null) {
        locale = WtOfficeTools.getLocalFromLanguage(fixedLanguage);
      }
      LTSpellAlternatives alternatives = new LTSpellAlternatives(word, locale);
      return alternatives;
    } catch (Throwable e) {
      WtMessageHandler.showSpellError(e);
    }
    return null;
  }

  /**
   * Init spell checker for locale
   */
  private void initSpellChecker(Locale locale) {
    try {
      if (lastLocale == null || lang == null || !WtOfficeTools.isEqualLocale(lastLocale, locale)) {
        lastLocale = locale;
//        WtMessageHandler.printToSpellLogFile("LtSpellChecker: initSpellChecker: fixed language: " + (fixedLanguage == null ? "null" : fixedLanguage.getShortCodeWithCountryAndVariant()));
        if(fixedLanguage != null) {
          lang = fixedLanguage;
        } else {
          lang = WtDocumentsHandler.getLanguage(locale);
        }
        lt = new JLanguageTool(lang);
        for (Rule rule : lt.getAllRules()) {
          if (rule.isDictionaryBasedSpellingRule()) {
            spellingCheckRule = (SpellingCheckRule) rule;
            if (spellingCheckRule instanceof MorfologikSpellerRule) {
              mSpellRule = (MorfologikSpellerRule) spellingCheckRule;
              hSpellRule = null;
            } else if (spellingCheckRule instanceof HunspellRule) {
              hSpellRule = (HunspellRule) spellingCheckRule;
              mSpellRule = null;
            }
          } else {
            lt.disableRule(rule.getId());
          }
        }
/*
        spellingCheckRule = lang.getDefaultSpellingRule();
        if (spellingCheckRule instanceof MorfologikSpellerRule) {
          mSpellRule = (MorfologikSpellerRule) spellingCheckRule;
          hSpellRule = null;
        } else if (spellingCheckRule instanceof HunspellRule) {
          hSpellRule = (HunspellRule) spellingCheckRule;
          mSpellRule = null;
        }
*/        
      }
    } catch (Throwable e) {
      WtMessageHandler.showSpellError(e);
    }
  }
  
  /**
   * get an analysed sentences from string
   * @throws IOException 
   */
  public AnalyzedSentence getAnalyzedSentence(String sentence) throws Throwable {
    List<String> tokens = lang.getWordTokenizer().tokenize(sentence);

    List<AnalyzedTokenReadings> aTokens = lang.getTagger().tag(tokens);

    if (DEBUG_MODE) {
      WtMessageHandler.printToSpellLogFile("LtSpellChecker: getAnalyzedSentence: sentence: " + sentence + ", num tokens: " + tokens.size());
    }
    AnalyzedTokenReadings[] tokenArray = new AnalyzedTokenReadings[tokens.size() + 1];
    AnalyzedToken[] startTokenArray = new AnalyzedToken[1];
    int toArrayCount = 0;
    AnalyzedToken sentenceStartToken = new AnalyzedToken("", JLanguageTool.SENTENCE_START_TAGNAME, null);
    startTokenArray[0] = sentenceStartToken;
    tokenArray[toArrayCount++] = new AnalyzedTokenReadings(startTokenArray, 0);
    int startPos = 0;
    for (AnalyzedTokenReadings posTag : aTokens) {
      posTag.setStartPos(startPos);
      tokenArray[toArrayCount++] = posTag;
      startPos += posTag.getToken().length();
    }

    int numTokens = aTokens.size();
    int posFix = 0;
    for (int i = 0; i < numTokens; i++) {
      if (i > 0) {
        aTokens.get(i).setWhitespaceBefore(aTokens.get(i - 1).getToken());
        aTokens.get(i).setStartPos(aTokens.get(i).getStartPos() + posFix);
        aTokens.get(i).setPosFix(posFix);
      }
    }
    if (DEBUG_MODE) {
      WtMessageHandler.printToSpellLogFile("LtSpellChecker: getAnalyzedSentence: tokenArray length: " + tokenArray.length);
    }
    return new AnalyzedSentence(tokenArray);
  }

  /**
   * Convert list of suggestions to array and reduce it size
   */
  private String[] suggestionsToArray(List<String> suggestions) throws Throwable {
    int numSuggestions = suggestions.size();
    String[] allSuggestions = suggestions.toArray(new String[numSuggestions]);
    if (allSuggestions.length > WtOfficeTools.MAX_SUGGESTIONS) {
      allSuggestions = Arrays.copyOfRange(allSuggestions, 0, WtOfficeTools.MAX_SUGGESTIONS);
    }
    return allSuggestions;
  }
  
  /**
   * class for getting spelling alternatives
   */
  class LTSpellAlternatives implements XSpellAlternatives {
    
    Locale locale;
    String word;
    String[] alternatives = null;
    
    LTSpellAlternatives(String word, Locale locale) {
      try {
        this.word = word;
        this.locale = locale;
        if (noLtSpeller) {
          alternatives = new String[0];
          return;
        }
        if (word == null || word.isBlank() || locale.Language == null || locale.Language.isBlank()) {
          alternatives = new String[0];
          return;
        }
        if (word.endsWith(".")) {
          word = word.substring(0, word.length() - 1);
//          this.word = word;
        }
        if (lastWrongWords.hasWord(word, locale)) {
          alternatives = lastWrongWords.getSuggestions(word, locale);
          if (alternatives == null) {
            alternatives = new String[0];
          }
          return;
        }
        if (word.matches(PROB_CHARS)) {
          if (DEBUG_MODE) {
            WtMessageHandler.printToSpellLogFile("LtSpellChecker: LTSpellAlternatives: Problematic word found: " + (word == null ? "null" : word));
          }
          alternatives = new String[0];
          return;
        }
        if (mSpellRule != null) {
          alternatives = mSpellRule.getSpellingSuggestions(word).toArray(new String[0]);
        }
        if (hSpellRule != null) {
          alternatives = hSpellRule.getSuggestions(word).toArray(new String[0]);
        }
      } catch (Throwable t) {
        WtMessageHandler.showSpellError(t);
      }
      if (alternatives == null) {
        alternatives = new String[0];
      }
    }

    @Override
    public String[] getAlternatives() {
      if (DEBUG_MODE) {
        WtMessageHandler.printToSpellLogFile("LtSpellChecker: LTSpellAlternatives for word \"" + word + "\":");
        for (String alternativ : alternatives) {
          WtMessageHandler.printToSpellLogFile(alternativ);
        }
      }
      return alternatives;
    }

    @Override
    public short getAlternativesCount() {
      return (short) alternatives.length;
    }

    @Override
    public short getFailureType() {
      // ??? unclear
      return 0;
    }

    @Override
    public Locale getLocale() {
      if (locale == null) {
        return lastLocale;
      }
      return locale;
    }

    @Override
    public String getWord() {
      if (word == null) {
        return "";
      }
      return word;
    }
    
  }

  @Override
  public String getServiceDisplayName(Locale locale) {
    return WtDocumentsHandler.getServiceDisplayName(locale);
  }
  
  /**
   * get a consistent copy of the stored wrong words and their suggestions
   */
  public static void getStoreCopy(Map<String, List<String>> words, Map<String, List<String[]>> suggestions) throws Throwable {
    lastWrongWords.copyStore(words, suggestions);
  }

  public static Map<String, List<String>> getWrongWords() throws Throwable {
    return lastWrongWords.getLastWords();
  }
   
  public static Map<String, List<String[]>> getSuggestions() throws Throwable {
    return lastWrongWords.getLastSuggestions();
  }
  
  public static boolean runLTSpellChecker(WtConfiguration confg) {
    if( confg == null) {
      return false;
    }
    return confg.useLtSpellChecker();
  }

  public static boolean isEnoughHeap() throws Throwable {
    int maxHeapSpace = (int) (WtOfficeTools.getMaxHeapSpace()/1048576);
    boolean ret = maxHeapSpace >= WtOfficeTools.SPELL_CHECK_MIN_HEAP;
    if (!ret) {
      WtMessageHandler.printToSpellLogFile("Heap Space (" + maxHeapSpace + ") is too small: LT spell checker not used!\n"
          + "Set heap space greater than " +  WtOfficeTools.SPELL_CHECK_MIN_HEAP);
    }
    return ret;
  }

  public static void resetSpellCache() {
    lastWrongWords.clear();
  }
   
}
