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

import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.Set;
import java.util.regex.Pattern;

import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeTools;

import com.sun.star.beans.PropertyValue;
import com.sun.star.beans.XPropertySet;
import com.sun.star.i18n.LocaleDataItem;
import com.sun.star.i18n.XLocaleData;
import com.sun.star.lang.Locale;
import com.sun.star.lang.XMultiServiceFactory;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;

public class WtQuotesDetection {
  
  public static List<String> startSymbols = new ArrayList<>(Arrays.asList("“", "„", "»", "«", "\""));
  public static List<String> endSymbols   = new ArrayList<>(Arrays.asList("”", "“", "«", "»", "\""));
  public static List<String> singleStartSymbols = new ArrayList<>(Arrays.asList("‘", "‚", "›", "‹", "'"));
  public static List<String> singleEndSymbols   = new ArrayList<>(Arrays.asList("’", "‘", "‹", "›", "'"));
  private static final Pattern PUNCTUATION = Pattern.compile("[\\p{Punct}…–—&&[^\"'_]]");
  private static final Pattern PUNCT_MARKS = Pattern.compile("[\\?\\.!,]");
/*  TODO: Delete after tests
  // Apostrophes at the start of a word, which look like an opening single quote:
  // decades ('80s, '90er) and common elisions ('n Bier, 's Morgens, 'tis, 'cause)
  private static final Pattern APOSTROPHE_AT_START = Pattern.compile(
      "(?:\\d{2}(?=\\p{L})|(?:n|ne|nen|nem|ner|s|em|tis|twas|cause|til)(?![\\p{L}\\d]))",
      Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);
*/
  private int nQuote = -1;
  private int nSingleQuote = -1;
  private int nDQChanges = 0;
  private int nSQChanges = 0;
  
  private List<Integer> openingQuotes;
  private List<Integer> closingQuotes;
  
  public WtQuotesDetection() {}
/*
  public WtQuotesDetection(XComponentContext xContext) {
    this(xContext, null);
  }
*/
  public WtQuotesDetection(XComponentContext xContext, Locale locale) {
    try {
      setConfiguredQuotes(xContext, locale);
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
    try {
      setConfiguredSingleQuotes(xContext, locale);
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }
  
  /**
   * Defines exceptions from quotes
   */
  private boolean isNotQuote (String txt, int i, int j) throws Throwable {
    if ((i == 0 || Character.isWhitespace(txt.charAt(i - 1)))
        && (i >= txt.length() - 1 || Character.isWhitespace(txt.charAt(i + 1)))) {
      return true;
    }
    if (endSymbols.get(j).equals(startSymbols.get(j))) {
      if (i > 0 && i < txt.length() - 1 
          && !Character.isWhitespace(txt.charAt(i - 1))
          && !Character.isWhitespace(txt.charAt(i + 1))) {
        String pChar = txt.substring(i - 1, i);
        String nChar = txt.substring(i + 1, i + 2);
        if(PUNCTUATION.matcher(pChar).matches()
          && !".".equals(nChar)
          && PUNCTUATION.matcher(nChar).matches()) {
          return true;
        }
      }
    }
    return false;
  }
  
  /**
   * returns the index of the opening quote
   * -1 else
   */
  private int isOpeningQuote(String txt, int i) throws Throwable {
    String tChar = txt.substring(i, i + 1);
    for (int j = 0; j < startSymbols.size(); j++) {
      if (startSymbols.get(j).equals(tChar)) {
        if (isNotQuote (txt, i, j)) {
          return -1;
        }
        if (endSymbols.contains(startSymbols.get(j))) {
          return (i == 0
              || Character.isWhitespace(txt.charAt(i - 1))
              || (i < txt.length() - 1 && !Character.isWhitespace(txt.charAt(i + 1))
                  && ((!PUNCT_MARKS.matcher(txt.substring(i + 1, i + 2)).matches()
                      && PUNCTUATION.matcher(txt.substring(i - 1, i)).matches())
                      || (txt.charAt(i + 1) == '-')))) ? j : -1;
        }
        return j;
      }
    }
    return -1;
  }

  /**
   * returns the index of the closing quote
   * -1 else
   */
  private int isClosingQuote(String txt, int i) throws Throwable {
    String tChar = txt.substring(i, i + 1);
    for (int j = 0; j < endSymbols.size(); j++) {
      if (endSymbols.get(j).equals(tChar)) {
        if (isNotQuote(txt, i, j) || nQuote != j) {
          return -1;
        }
        return j;
      }
    }
    return -1;
  }
  
  /**
   * True, if the quotation mark is a potential inch mark.
   */
  boolean isPotentialInchMark(String txt, int i) throws Throwable {
    if(!txt.substring(i, i + 1).equals("\"") || i < 1 || !Character.isDigit(txt.charAt(i - 1))) {
      return false;
    }
    int j;
    for (j = i - 1; j >= 0 && Character.isDigit(txt.charAt(j)); j--);
    if(j < 0 || Character.isWhitespace(txt.charAt(j))) {
      if(i + 1 < txt.length() && !txt.substring(i + 1, i + 2).equals(",")) {
        return true;
      }
    }
    return false;
  }

  /**
   * returns the index of the closing quote
   * -1 else
   */
  private int isPotentialClosingQuote(String txt, int i) throws Throwable {
    String tChar = txt.substring(i, i + 1);
    for (int j = 0; j < endSymbols.size(); j++) {
      if (endSymbols.get(j).equals(tChar)) {
        if (isNotQuote(txt, i, j) || isPotentialInchMark(txt, i)) {
          return -1;
        }
        return j;
      }
    }
    return -1;
  }
  
  /**
   * analyse one paragraph
   */
  private boolean analyzeOneParagraph(String txt, boolean isQuoteBefore) throws Throwable {
    openingQuotes = new ArrayList<>();
    closingQuotes = new ArrayList<>();
    if (isQuoteBefore) {
      openingQuotes.add(-1);
    }
    for (int i = 0; i < txt.length(); i++) {
      int tQuote = isOpeningQuote(txt, i);
      if (tQuote >= 0) {
        if (i == 0 && openingQuotes.size() > 0) {
          openingQuotes.set(0, i);
        } else {
          openingQuotes.add(i);
        }
        nQuote = tQuote;
        isQuoteBefore = true;
      } else {
        tQuote = isClosingQuote(txt, i);
        if (tQuote >= 0) {
          closingQuotes.add(i);
          nQuote = -1;
          isQuoteBefore = false;
        }
      }
    }
    return isQuoteBefore;
  }
  
  /**
   * analyse all paragraphs
   * NOTE: only text paragraphs will be analyzed (no footnotes, tables, etc.)
   * NOTE: Quotes lists have to initialized
   */
  public void analyzeTextParagraphs(List<String> paragraphs, List<List<Integer>> oQuotes, List<List<Integer>> cQuotes) {
    try {
      oQuotes.clear();
      cQuotes.clear();
      boolean isQuoteBefore = false;
      for (int i = 0; i < paragraphs.size(); i++) {
        isQuoteBefore = analyzeOneParagraph(paragraphs.get(i), isQuoteBefore);
        oQuotes.add(openingQuotes);
        cQuotes.add(closingQuotes);
      }
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
    }
  }

  /**
   * update a following paragraph
   * returns true, if the following paragraph has to be changed
   */
  private boolean updateFollowingParagraph(List<List<Integer>> oQuotes, List<List<Integer>> cQuotes, int nPara, 
      boolean isQuoteBefore) throws Throwable {
    if (isQuoteBefore) {
      if (oQuotes.get(nPara) != null && oQuotes.get(nPara).size() > 0 && oQuotes.get(nPara).get(0) <= 0) {
        return false;
      }
      if (oQuotes.get(nPara) == null) {
        oQuotes.set(nPara, new ArrayList<Integer>());
      }
      oQuotes.get(nPara).add(0, -1);
      if (cQuotes.get(nPara) != null && cQuotes.get(nPara).size() > 0) {
        return false;
      } else {
        return true;
      }
    } else {
      if (oQuotes.get(nPara) == null || oQuotes.get(nPara).size() == 0 || oQuotes.get(nPara).get(0) >= 0) {
        return false;
      }
      oQuotes.get(nPara).remove(0);
      if (cQuotes.get(nPara) == null || cQuotes.get(nPara).size() == 0) {
        return true;
      } else {
        return false;
      }
    }
    
  }
  
  private void updateTextParagraphs(List<List<Integer>> oQuotes, List<List<Integer>> cQuotes, int nPara, 
      boolean isQuoteBefore) throws Throwable {
    boolean hasChanged = true;
    for (int i = nPara + 1; hasChanged && i < oQuotes.size(); i++) {
      hasChanged = updateFollowingParagraph(oQuotes, cQuotes, i, isQuoteBefore);
    }
  }
  
  public void updateTextParagraph(String txt, int nPara, List<List<Integer>> oQuotes, 
      List<List<Integer>> cQuotes) throws Throwable {
    if (nPara < 0 || nPara >= oQuotes.size()) {
      return;
    }
    boolean isQuoteBefore = oQuotes.get(nPara) != null && oQuotes.get(nPara).size() > 0 && oQuotes.get(nPara).get(0) < 0; 
    isQuoteBefore = analyzeOneParagraph(txt, isQuoteBefore);
    oQuotes.set(nPara, openingQuotes);
    cQuotes.set(nPara, closingQuotes);
    updateTextParagraphs(oQuotes, cQuotes, nPara, isQuoteBefore);
  }
  
  /**
   * Function to detect wrong double quotes
   * @throws Throwable 
   */
  public int numNotCorrectQuotes(String txt, int nQuote) throws Throwable {
    this.nQuote = nQuote;
    int num = 0;
    for (int i = 0; i < txt.length(); i++) {
      int tQuote = isOpeningQuote(txt, i);
      if (tQuote >= 0) {
        if ("\"".equals(startSymbols.get(tQuote))) {
          num++;
        } else if (nQuote < 0) {
          nQuote = tQuote;
        } else if (nQuote != tQuote) {
          num++;
        }
      } else {
        tQuote = isPotentialClosingQuote(txt, i);
        if (tQuote >= 0) {
          if ("\"".equals(endSymbols.get(tQuote))) {
            num++;
          } else if (nQuote != tQuote) {
            num++;
          }
        }
      }
    }
    return num;
  }

  /**
   * Function change wrong double quotes to correct quotes
   * gives back the corrected String
   * @throws Throwable 
   */
  public String changeToCorrectQuote(String txt) throws Throwable {
    return changeToCorrectQuote(txt, 0);
  }
  
  public String changeToCorrectQuote(String txt, int iCorrectQuote) throws Throwable {
    nDQChanges = 0;
    if (iCorrectQuote < 0 || iCorrectQuote >= startSymbols.size()) {
      return txt;
    }
    String out = new String(txt);
    for (int i = 0; i < txt.length(); i++) {
      int tQuote = isOpeningQuote(txt, i);
      if (tQuote >= 0) {
        if (tQuote != iCorrectQuote) {
          out = out.substring(0, i) + startSymbols.get(iCorrectQuote);
          if (i < txt.length() - 1) {
            out += txt.substring(i + 1);
          }
          nDQChanges++;
        }
      } else {
        tQuote = isPotentialClosingQuote(txt, i);
        if (tQuote >= 0) {
          if (tQuote != iCorrectQuote) {
            out = out.substring(0, i) + endSymbols.get(iCorrectQuote);
            if (i < txt.length() - 1) {
              out += txt.substring(i + 1);
            }
            nDQChanges++;
          }
        }
      }
    }
    return out;
  }

  /**
   * get the first possible correct Quote
   * @throws Throwable 
   */
  public int getFirstQuote(String txt) throws Throwable {
    for (int i = 0; i < txt.length(); i++) {
      int tQuote = isOpeningQuote(txt, i);
      if (tQuote >= 0) {
        if (tQuote < startSymbols.size() - 1) {
          return tQuote;
        }
      } else {
        tQuote = isPotentialClosingQuote(txt, i);
        if (tQuote >= 0) {
          if (tQuote < startSymbols.size() - 1) {
            return tQuote;
          }
        }
      }
    }
    return -1;
  }

  /* ------------------------------------------------------------------
   * Single quotes
   *
   * Single quotes are only recognized as a pair (opening and closing
   * quote in the same paragraph). A single quote character without a
   * partner is an apostrophe (e.g. "Hans' Auto", "geht's", "'n Bier",
   * "'80s") and is never treated as a quote.
   * ------------------------------------------------------------------ */

  /**
   * A pair of single quotes found in one paragraph
   */
  private static class SingleQuotePair {
    final int open;       // position of the opening quote
    final int close;      // position of the closing quote
    final int openType;   // index in singleStartSymbols
    final int closeType;  // index in singleEndSymbols

    SingleQuotePair(int open, int close, int openType, int closeType) {
      this.open = open;
      this.close = close;
      this.openType = openType;
      this.closeType = closeType;
    }
  }

  /**
   * Elisions for different languages (e.g. "geht's", "'n Bier", "'80s")
   */
  record Profile(Set<String> elisions) {
    static Profile of(String l) {
      return switch (l) {
        case "de" -> new Profile(Set.of("n", "ne", "nen", "s"));
        case "en" -> new Profile(Set.of("em", "tis", "twas", "til", "n"));
        case "es" -> new Profile(Set.of("ta", "tá", "tamos", "toy", "taba"));
        case "pt" -> new Profile(Set.of("tá", "tou", "tava", "bora"));
        default -> new Profile(Set.of());
      };
    }
  }

  private static boolean isStraightSingle(List<String> symbols, int j) {
    return j >= 0 && j < symbols.size() && "'".equals(symbols.get(j));
  }

  /**
   * True if the character at position i is a word character (letter or digit)
   */
  private boolean wordChar(String s, int i) {
    if (i < 0 || i >= s.length()) return false;
    char c = s.charAt(i);
    return Character.isLetterOrDigit(c) || Character.getType(c) == Character.NON_SPACING_MARK;
  }

  /**
   * True, if the text after the apostrophe at position i is a typical word that 
   * starts with an apostrophe ('80s, 'n, 'ne, 's, 'tis, ...)
   */
  private boolean isApostropheAtStart(String s, int start, Profile p) {
    int end = start;
    while (wordChar(s, end)) end++;
    String word = s.substring(start, end).toLowerCase();
    return word.matches("\\d\\ds?") || p.elisions().contains(word);
  }

  /**
   * True, if the character at position i could be an opening single quote:
   * it is not part of a word, it is followed by text and it is no apostrophe
   */
  private boolean isPotentialSingleOpening(String txt, int i, Profile p) {
    char c = txt.charAt(i);
    if (!singleStartSymbols.contains(String.valueOf(c)) || i >= txt.length() - 1) {
      return false;
    }
    char next = txt.charAt(i + 1);
    if (Character.isWhitespace(next) || next == c || ")]},.;:!?".indexOf(next) >= 0) {
      return false;
    }
    if (i > 0) {
      char prev = txt.charAt(i - 1);
      if (Character.isLetterOrDigit(prev) || prev == c) {
        return false;
      }
    }
    return !isApostropheAtStart(txt, i, p);
  }

  /**
   * True, if the character at position i could be a closing single quote:
   * it follows text and it is not followed by a letter or digit (like in "don't")
   */
  private boolean isPotentialSingleClosing(String txt, int i) {
    char c = txt.charAt(i);
    if (!singleEndSymbols.contains(String.valueOf(c)) || i == 0) {
      return false;
    }
    char prev = txt.charAt(i - 1);
    if (Character.isWhitespace(prev) || prev == c) {
      return false;
    }
    if (i < txt.length() - 1) {
      char next = txt.charAt(i + 1);
      if (Character.isLetterOrDigit(next) || next == c) {
        return false;
      }
    }
    return true;
  }

  /**
   * Find all pairs of single quotes in one paragraph
   * A closing quote with the same type as the opening quote is preferred. 
   * If there is none, the first closing quote of another type is taken 
   * (wrong quote style, e.g. ‚text’)
   */
  private List<SingleQuotePair> findSingleQuotePairs(String txt, Profile p) {
    List<SingleQuotePair> pairs = new ArrayList<>();
    int open = -1;
    int openType = -1;
    int fallback = -1;
    int fallbackType = -1;
    for (int i = 0; i < txt.length(); i++) {
      String tChar = txt.substring(i, i + 1);
      boolean isStart = singleStartSymbols.contains(tChar);
      boolean isEnd = singleEndSymbols.contains(tChar);
      if (!isStart && !isEnd) {
        continue;
      }
      if (open < 0) {
        if (isStart && isPotentialSingleOpening(txt, i, p)) {
          open = i;
          openType = singleStartSymbols.indexOf(tChar);
          fallback = -1;
        }
      } else if (isEnd && isPotentialSingleClosing(txt, i)) {
        int closeType = singleEndSymbols.indexOf(tChar);
        if (closeType == openType) {
          pairs.add(new SingleQuotePair(open, i, openType, closeType));
          open = -1;
          fallback = -1;
        } else if (fallback < 0) {
          fallback = i;
          fallbackType = closeType;
        }
      } else if (isStart && fallback >= 0 && isPotentialSingleOpening(txt, i, p)) {
        // a new quote starts: the pending one ends at the closing quote of the other type 
        pairs.add(new SingleQuotePair(open, fallback, openType, fallbackType));
        open = i;
        openType = singleStartSymbols.indexOf(tChar);
        fallback = -1;
      }
    }
    if (open >= 0 && fallback >= 0) {
      pairs.add(new SingleQuotePair(open, fallback, openType, fallbackType));
    }
    return pairs;
  }

  /**
   * Function to detect wrong single quotes
   * nExpectedQuote: index of the expected quote style (-1: style of the first quote)
   * Straight quotes (') always count as wrong
   * Apostrophes are not counted
   */
  public int numNotCorrectSingleQuotes(String txt, int nExpectedQuote, Locale locale) throws Throwable {
    nSingleQuote = nExpectedQuote;
    Profile p = Profile.of(locale.Language);
    int num = 0;
    for (SingleQuotePair pair : findSingleQuotePairs(txt, p)) {
      if (isStraightSingle(singleStartSymbols, pair.openType)) {
        num++;
      } else if (nSingleQuote < 0) {
        nSingleQuote = pair.openType;
      } else if (nSingleQuote != pair.openType) {
        num++;
      }
      if (isStraightSingle(singleEndSymbols, pair.closeType)) {
        num++;
      } else if (nSingleQuote < 0) {
        nSingleQuote = pair.closeType;
      } else if (nSingleQuote != pair.closeType) {
        num++;
      }
    }
    return num;
  }

  /**
   * Function change wrong single quotes to correct quotes
   * gives back the corrected String
   * Apostrophes are not changed
   */
  public String changeToCorrectSingleQuote(String txt, Locale locale) throws Throwable {
    return changeToCorrectSingleQuote(txt, 0, locale);
  }

  public String changeToCorrectSingleQuote(String txt, int iCorrectQuote, Locale locale) throws Throwable {
    nSQChanges = 0;
    Profile p = Profile.of(locale.Language);
    if (iCorrectQuote < 0 || iCorrectQuote >= singleStartSymbols.size()) {
      return txt;
    }
    List<SingleQuotePair> pairs = findSingleQuotePairs(txt, p);
    StringBuilder out = new StringBuilder(txt);
    // from the end, so the positions stay valid even if a symbol has more than one character
    for (int k = pairs.size() - 1; k >= 0; k--) {
      SingleQuotePair pair = pairs.get(k);
      if (pair.closeType != iCorrectQuote) {
        out.replace(pair.close, pair.close + 1, singleEndSymbols.get(iCorrectQuote));
        nSQChanges++;
      }
      if (pair.openType != iCorrectQuote) {
        out.replace(pair.open, pair.open + 1, singleStartSymbols.get(iCorrectQuote));
        nSQChanges++;
      }
    }
    return out.toString();
  }

  /**
   * Function change wrong double and single quotes to correct quotes
   * (iCorrectDoubleQuote / iCorrectSingleQuote: index of the quote style)
   * getNumChanges() gives back the sum of both changes
   */
  public String changeToCorrectQuotes(String txt, int iCorrectDoubleQuote, int iCorrectSingleQuote, Locale locale) throws Throwable {
    String out = changeToCorrectQuote(txt, iCorrectDoubleQuote);
//    int nDoubleChanges = nChanges;
    out = changeToCorrectSingleQuote(out, iCorrectSingleQuote, locale);
//    nChanges += nDoubleChanges;
    return out;
  }

  /**
   * get the first possible correct single quote (no straight quote)
   * -1 if there is none
   */
  public int getFirstSingleQuote(String txt, Locale locale) throws Throwable {
    for (SingleQuotePair pair : findSingleQuotePairs(txt, Profile.of(locale.Language))) {
      if (!isStraightSingle(singleStartSymbols, pair.openType)) {
        return pair.openType;
      }
      if (!isStraightSingle(singleEndSymbols, pair.closeType)) {
        return pair.closeType;
      }
    }
    return -1;
  }

  /**
   * get the detected possible correct single quote
   */
  public int getDetectedSingleQuote() {
    return nSingleQuote;
  }

  /**
   * get the detected possible correct Quote
   */
  public int getDetectedQuote_() {
    return nQuote;
  }

  /**
   * get the number of double quotes changes
   */
  public int getNumDoubleQuotesChanges() {
    return nDQChanges;
  }

  /**
   * get the number of single quotes changes
   */
  public int getNumSingleQuotesChanges() {
    return nSQChanges;
  }

  private void setConfiguredQuotes(XComponentContext xContext, Locale locale) throws Throwable {

    XMultiServiceFactory xMSF = UnoRuntime.queryInterface(XMultiServiceFactory.class, xContext.getServiceManager());
    if (xMSF == null) {
      return;
    }
    Object oConfigProvider = xMSF.createInstance("com.sun.star.configuration.ConfigurationProvider");
    if (oConfigProvider == null) {
      WtMessageHandler.printToLogFile("oConfigProvider == null");
      return;
    }
    XMultiServiceFactory confMsf = UnoRuntime.queryInterface(XMultiServiceFactory.class, oConfigProvider);
        
    PropertyValue[] args = new PropertyValue[1];
    args[0] = new com.sun.star.beans.PropertyValue();
    args[0].Name = "nodepath";
    args[0].Value = "/org.openoffice.Office.Common/AutoCorrect";
    
    Object access = confMsf.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationAccess", args);

    String doubleStart = "";
    String doubleEnd = "";
    
    int iDoubleStart = 0;
    int iDoubleEnd = 0;
    
    XPropertySet props = UnoRuntime.queryInterface(XPropertySet.class, access);
    Object o = props.getPropertyValue("DoubleQuoteAtStart");
    if (o != null) {
      if (o instanceof Integer) {
        iDoubleStart = (int) o;
      } else if (o instanceof String) {
        doubleStart = (String) o;
      }
    }
    o = props.getPropertyValue("DoubleQuoteAtEnd");
    if (o != null) {
      if (o instanceof Integer) {
        iDoubleEnd = (int) o;
      } else if (o instanceof String) {
        doubleEnd = (String) o;
      }
    }
//    int iSingleStart = (int) props.getPropertyValue("SingleQuoteAtStart");
//    int iSingleEnd   = (int) props.getPropertyValue("SingleQuoteAtEnd");
    
    if (doubleStart.isEmpty() || !doubleEnd.isEmpty()) {
      if (iDoubleStart == 0 || iDoubleEnd == 0) {
        Object olocaleData = xMSF.createInstance("com.sun.star.i18n.LocaleData");
        if (olocaleData == null) {
          WtMessageHandler.printToLogFile("olocaleData == null");
          return;
        }
        XLocaleData xlocaleData = UnoRuntime.queryInterface(XLocaleData.class, olocaleData);
        if (locale == null) {
          locale = WtOfficeTools.getDefaultLocale(xContext);
        }
        LocaleDataItem localeDataItem = xlocaleData.getLocaleItem(locale);
        if (doubleStart.isEmpty()) {
          doubleStart = localeDataItem.doubleQuotationStart;
        }
        if (doubleEnd.isEmpty()) {
          doubleEnd = localeDataItem.doubleQuotationEnd;
        }
  //      singleStart = localeDataItem.quotationStart.charAt(0);
  //      singleEnd = localeDataItem.quotationEnd.charAt(0);
      }
    }
    if (iDoubleStart != 0) {
      doubleStart = "" + ((char) iDoubleStart);
    }
    if (iDoubleEnd != 0) {
      doubleEnd = "" + ((char) iDoubleEnd);
    }
//    WtMessageHandler.printToLogFile("WtQuotesDetection: readQuotes: doubleStart: " + doubleStart + ", doubleEnd: " + doubleEnd);
//        + ", singleStart: " + singleStart + ", singleEnd: " + singleEnd);
    if (!doubleStart.isEmpty() && !doubleEnd.isEmpty()) {
      for (int i = startSymbols.size() - 1; i >= 0; i--) {
        if (startSymbols.get(i).equals(doubleStart)) {
          if (endSymbols.get(i).equals(doubleEnd)) {
            startSymbols.remove(i);
            endSymbols.remove(i);
          }
          break;
        }
      }
      startSymbols.add(0, doubleStart);
      endSymbols.add(0, doubleEnd);
      nQuote = 0;
    }
  }

  /**
   * Read the single quotes configured in LibreOffice (Tools - AutoCorrect Options - Localized Options)
   * If nothing is configured, the single quotes of the locale are used
   * The configured quotes get index 0 in the symbol lists
   */
  private void setConfiguredSingleQuotes(XComponentContext xContext, Locale locale) throws Throwable {

    XMultiServiceFactory xMSF = UnoRuntime.queryInterface(XMultiServiceFactory.class, xContext.getServiceManager());
    if (xMSF == null) {
      return;
    }
    Object oConfigProvider = xMSF.createInstance("com.sun.star.configuration.ConfigurationProvider");
    if (oConfigProvider == null) {
      WtMessageHandler.printToLogFile("oConfigProvider == null");
      return;
    }
    XMultiServiceFactory confMsf = UnoRuntime.queryInterface(XMultiServiceFactory.class, oConfigProvider);

    PropertyValue[] args = new PropertyValue[1];
    args[0] = new com.sun.star.beans.PropertyValue();
    args[0].Name = "nodepath";
    args[0].Value = "/org.openoffice.Office.Common/AutoCorrect";

    Object access = confMsf.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationAccess", args);
    XPropertySet props = UnoRuntime.queryInterface(XPropertySet.class, access);

    String singleStart = getQuoteSetting(props, "SingleQuoteAtStart");
    String singleEnd = getQuoteSetting(props, "SingleQuoteAtEnd");

    if (singleStart.isEmpty() || singleEnd.isEmpty()) {
      Object olocaleData = xMSF.createInstance("com.sun.star.i18n.LocaleData");
      if (olocaleData == null) {
        WtMessageHandler.printToLogFile("olocaleData == null");
        return;
      }
      XLocaleData xlocaleData = UnoRuntime.queryInterface(XLocaleData.class, olocaleData);
      if (locale == null) {
        locale = WtOfficeTools.getDefaultLocale(xContext);
      }
      LocaleDataItem localeDataItem = xlocaleData.getLocaleItem(locale);
      if (singleStart.isEmpty()) {
        singleStart = localeDataItem.quotationStart;
      }
      if (singleEnd.isEmpty()) {
        singleEnd = localeDataItem.quotationEnd;
      }
    }
    if (singleStart != null && !singleStart.isEmpty() && singleEnd != null && !singleEnd.isEmpty()) {
      for (int i = singleStartSymbols.size() - 1; i >= 0; i--) {
        if (singleStartSymbols.get(i).equals(singleStart)) {
          if (singleEndSymbols.get(i).equals(singleEnd)) {
            singleStartSymbols.remove(i);
            singleEndSymbols.remove(i);
          }
          break;
        }
      }
      singleStartSymbols.add(0, singleStart);
      singleEndSymbols.add(0, singleEnd);
      nSingleQuote = 0;
    }
  }

  /**
   * Get a quote setting (character code or string) from the configuration
   * returns an empty string if nothing is configured
   */
  private static String getQuoteSetting(XPropertySet props, String name) throws Throwable {
    Object o = props.getPropertyValue(name);
    if (o instanceof Integer) {
      int code = (Integer) o;
      return code != 0 ? String.valueOf((char) code) : "";
    } else if (o instanceof String) {
      return (String) o;
    }
    return "";
  }

}
