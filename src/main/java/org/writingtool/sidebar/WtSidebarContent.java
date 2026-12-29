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
package org.writingtool.sidebar;

import java.awt.Color;
import java.awt.Dimension;
import java.awt.SystemColor;
import java.awt.Toolkit;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.ResourceBundle;
import java.util.SortedMap;
import java.util.TreeMap;

import com.sun.star.accessibility.XAccessible;
import com.sun.star.awt.ActionEvent;
import com.sun.star.awt.FontDescriptor;
import com.sun.star.awt.FontWeight;
import com.sun.star.awt.ImagePosition;
import com.sun.star.awt.ItemEvent;
import com.sun.star.awt.PosSize;
import com.sun.star.awt.Rectangle;
import com.sun.star.awt.WindowEvent;
import com.sun.star.awt.XActionListener;
import com.sun.star.awt.XButton;
import com.sun.star.awt.XComboBox;
import com.sun.star.awt.XControl;
import com.sun.star.awt.XControlContainer;
import com.sun.star.awt.XControlModel;
import com.sun.star.awt.XFixedText;
import com.sun.star.awt.XItemListener;
import com.sun.star.awt.XListBox;
import com.sun.star.awt.XTextComponent;
import com.sun.star.awt.XTextListener;
import com.sun.star.awt.XToolkit;
import com.sun.star.awt.XWindow;
import com.sun.star.awt.XWindowListener;
import com.sun.star.awt.XWindowPeer;
import com.sun.star.beans.XMultiPropertySet;
import com.sun.star.beans.XPropertySet;
import com.sun.star.lang.DisposedException;
import com.sun.star.lang.EventObject;
import com.sun.star.lang.Locale;
import com.sun.star.lang.XComponent;
import com.sun.star.lang.XMultiComponentFactory;
import com.sun.star.lib.uno.helper.ComponentBase;
import com.sun.star.ui.LayoutSize;
import com.sun.star.ui.XSidebarPanel;
import com.sun.star.ui.XToolPanel;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;

import org.writingtool.WritingTool;
import org.writingtool.WtDocumentCache;
import org.writingtool.WtDocumentCache.TextParagraph;
import org.writingtool.aisupport.WtAiParagraphChanging;
import org.writingtool.aisupport.WtAiRemote;
import org.writingtool.config.WtConfiguration;
import org.writingtool.WtDocumentsHandler;
import org.writingtool.WtLanguageTool;
import org.writingtool.WtProofreadingError;
import org.writingtool.WtProtocolHandler;
import org.writingtool.WtSingleCheck;
import org.writingtool.WtSingleDocument;
import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeTools;
import org.writingtool.tools.WtOfficeTools.LoErrorType;
import org.writingtool.tools.WtViewCursorTools;

/**
 * Create the window for the WT sidebar panel
 * 
 * @since 1.3
 * @author Fred Kruse
 */
public class WtSidebarContent extends ComponentBase implements XToolPanel, XSidebarPanel {
  
  private boolean debugMode;                   //  should be false except for testing

  public static final String CSS_AWT_UNO_CONTROL_BUTTON = "com.sun.star.awt.UnoControlButton";
  public static final String CSS_AWT_UNO_CONTROL_COMBO_BOX = "com.sun.star.awt.UnoControlComboBox";
  public static final String CSS_AWT_UNO_CONTROL_LIST_BOX = "com.sun.star.awt.UnoControlListBox";
  public static final String CSS_AWT_UNO_CONTROL_FIXED_TEXT = "com.sun.star.awt.UnoControlFixedText";
  public static final String CSS_AWT_UNO_CONTROL_EDIT = "com.sun.star.awt.UnoControlEdit";
  public static final String CSS_AWT_UNO_CONTROL_CONTAINER = "com.sun.star.awt.UnoControlContainer";

  
  private static final ResourceBundle messages = WtOfficeTools.getMessageBundle();
  
  private static final String TEXT_CACHE_LABEL = messages.getString("allDialogCacheLabel");
  private static final String AI_CACHE_LABEL = messages.getString("allDialogAiCacheLabel");
  private static final String TEXT_QUEUE_LABEL = messages.getString("allDialogQueueLabel");
  private static final String AI_QUEUE_LABEL = messages.getString("allDialogAiQueueLabel");
  private static final Color DEFAULT_BACKGROUND_COLOR = SystemColor.control;
  private static final Color CACHE_INACTIVE_COLOR = Color.gray;
  private static final Color QUEUE_INACTIVE_COLOR = DEFAULT_BACKGROUND_COLOR;
  
  private final static String WAIT_TEXT = ">>> Please wait <<<";
  private final static String OPENING_FORMAT_SIGN = "[";
  private final static String CLOSING_FORMAT_SIGN = "]";
//  private final static String LINE_BREAK = "\n";
  
//  private final static int LINE_MAX_CHAR = 46;
  
  private final static int MINIMAL_WIDTH = 300;

  private final static int BUTTON_MARGIN_TOP = 3;
  private final static int BUTTON_MARGIN_BOTTOM = 3;
  private final static int BUTTON_MARGIN_LEFT = 3;
  private final static int BUTTON_MARGIN_RIGHT = 3;
  private final static int BUTTON_MARGIN_BETWEEN = 3;

  private final static int BUTTON_WIDTH = 28;
  private final static int LIST_BUTTON_WIDTH = (int) (3.5 * BUTTON_WIDTH + 2.5 * BUTTON_MARGIN_BETWEEN);
  
  private final static int BUTTON_CONTAINER_WIDTH = MINIMAL_WIDTH - BUTTON_MARGIN_LEFT - BUTTON_MARGIN_RIGHT;
  private final static int BUTTON_CONTAINER_HEIGHT = BUTTON_WIDTH + BUTTON_MARGIN_TOP + BUTTON_MARGIN_BOTTOM;

  private final static int LABEL_TOP = 2 * BUTTON_MARGIN_TOP + 2 * (BUTTON_CONTAINER_HEIGHT + BUTTON_MARGIN_BETWEEN) + BUTTON_MARGIN_BOTTOM;
  private final static int LABEL_LEFT = BUTTON_MARGIN_LEFT;
  private final static int LABEL_WIDTH = MINIMAL_WIDTH - BUTTON_MARGIN_LEFT - BUTTON_MARGIN_RIGHT;
  private final static int LABEL_HEIGHT = 20;
  private final static int CACHE_STATUS_WIDTH = 15;
  private final static int CACHE_STATUS_HEIGHT = 18;
  private final static int CACHE_STATUS_BETWEEN = 5;
  private final static int CACHE_STATUS_TOP = 2;
  private final static int CACHE_STATUS_BOTTOM = 0;
  private final static int STATUS_CONTAINER_HEIGHT = CACHE_STATUS_HEIGHT + CACHE_STATUS_TOP + CACHE_STATUS_BOTTOM;

  private final static int CONTAINER_MARGIN_TOP = 3;
  private final static int CONTAINER_MARGIN_BOTTOM = 3;
  private final static int CONTAINER_MARGIN_LEFT = 3;
  private final static int CONTAINER_MARGIN_RIGHT = 3;
  private final static int CONTAINER_MARGIN_BETWEEN = 3;
  private final static int CONTAINER_TOP = CONTAINER_MARGIN_TOP + LABEL_TOP + LABEL_HEIGHT;
  private final static int MIN_CONTAINER_HEIGHT = 40;

  private final static int OVERRIDE_BUTTON_WIDTH = 8 * messages.getString("aiDialogOverrideButton").length();

  private int containerHeight = MIN_CONTAINER_HEIGHT;
  private int OverrideButtonTop = CONTAINER_TOP + 2* MIN_CONTAINER_HEIGHT + 
                                                 3 * CONTAINER_MARGIN_BETWEEN + LABEL_HEIGHT + BUTTON_CONTAINER_HEIGHT;

  private XComponentContext xContext;           //  the component context
  private WtDocumentsHandler documents;
  
//  private XWindow parentWindow;                 //  the parent window
  private XWindow contentWindow;                //  the window of the control container
  private XWindow buttonContainer1Window;       //  the window of the first row button container
  private XWindow buttonContainer2Window;       //  the window of the second row button container
  private XWindow buttonContainer3Window;       //  the window of the third row button container
  private XWindow buttonContainerAiWindow;      //  the window of the button container for AI action
  private XWindow cacheStatusContainerWindow;   //  the window of the container for cache status label
  private XWindow paragraphLabelWindow;         //  the window of the paragraph label
  private XWindow paragraphBoxWindow;           //  the window of the paragraph box
  private XWindow aiLabelWindow;                //  the window of the AI label
  private XWindow aiResultBoxWindow = null;     //  the window of the AI result box
  private XWindow overrideButtonWindow;         //  the window of the button to override paragraph with result of AI
  private XWindow buttonAutoOnWindow;           //  the window of button for auto check on
  private XWindow buttonAutoOffWindow;          //  the window of button for auto check off
  private XWindow buttonStatAnWindow;           //  the window of button for statistical Analysis
  private XWindow buttonProfilesWindow;         //  the window of button for profiles
  private XWindow buttonActivateRulesWindow;    //  the window of button for activate disabled rules
  private XWindow buttonAiGeneralWindow;        //  the window of button for AI general
  private XWindow buttonAiSynonymsOfWord;       //  the window of button for AI generate synonyms of word
  private XWindow buttonAiSummary;              //  the window of button for AI create summary
  private XWindow buttonAiTranslateTextWindow;  //  the window of button for AI translate text
  private XWindow buttonAiTextToSpeechWindow;   //  the window of button for AI text to speech
  private XWindow buttonAiDictationWindow;      //  the window of button for AI Dictation
  private XWindow cacheAiStatusWindow;          //  the window of AI cache status
  private XWindow queueAiStatusWindow;          //  the window of AI queue status
  private XWindow aiRecordWindow;               //  the window of AI record status
  private XMultiComponentFactory xMCF;          //  The component factory
  private XControlContainer controlContainer;   //  The container of the controls
  private XTextComponent paragraphBox;          //  Text component of box to show paragraph text
  private XControl xParagraphBox;               //  Box to show paragraph text
  private XControl xAiBox;                      //  Box to show AI result text
  private XTextComponent aiResultBox;           //  Text component of box to show AI result text
  private XFixedText aiLabelText;               //  Text of Label for AI result text
  private XListBox xProfilesBox;
  private XListBox xActivateRulesBox;

  private List<XControl> xCacheSizeLabel;       //  Labels to show status of cache
  
  private String paragraphText;                 //  Text of the current paragraph
  private String aiResultText;                  //  result Text of AI operation
  private TextParagraph tPara;                  //  Number and type of the current paragraph

  private final List<String> profiles = new ArrayList<>();
  private Map<String, String> deactivatedRulesMap = null;
  private String[] rulesList;
  
  private boolean showSuggestions = false;
  private boolean isAnyAiSupport = false;
  private boolean isAiSupport = false;
  private boolean isAiDictationSupport = false;
  private boolean runSetText = false;
  
  public WtSidebarContent(XComponentContext context, XWindow parentWindow) {
    xContext = context;
//    this.parentWindow = parentWindow;
    try {
      if (parentWindow == null) {
        WtMessageHandler.printToLogFile("parent window == null");;
        return;
      }
      if (context == null) {
        WtMessageHandler.printToLogFile("XComponentContext == null");;
        return;
      }
      
      XWindowListener windowAdapter = new XWindowListener() {
        @Override
        public void windowResized(WindowEvent e) {
          try {
            resizeContainer();
          } catch (Throwable t) {
            WtMessageHandler.printException(t);
          }
        }
        @Override
        public void disposing(EventObject e) { }
        @Override
        public void windowHidden(EventObject e) { }
        @Override
        public void windowMoved(WindowEvent e) { }
        @Override
        public void windowShown(EventObject e) { }
      };
      
      parentWindow.addWindowListener(windowAdapter);
  
      xMCF = UnoRuntime.queryInterface(XMultiComponentFactory.class, context.getServiceManager());
      XWindowPeer parentWindowPeer = UnoRuntime.queryInterface(XWindowPeer.class, parentWindow);
  
      if (parentWindowPeer == null) {
        WtMessageHandler.printToLogFile("XWindowPeer == null");;
        return;
      }
  
      XToolkit parentToolkit = parentWindowPeer.getToolkit();
      SortedMap<String, Object> props = new TreeMap<>();
      props.put("BackgroundColor", SystemColor.menu.getRGB() & ~0xFF000000);

      //  Get basic control container
      controlContainer = UnoRuntime.queryInterface(XControlContainer.class, 
          createControlContainer(xMCF, context, new Rectangle(0, 0, 0, 0), props));
      XControl xContainer = UnoRuntime.queryInterface(XControl.class, controlContainer);
      xContainer.createPeer(parentToolkit, parentWindowPeer);
      contentWindow = UnoRuntime.queryInterface(XWindow.class, xContainer);
      
      // Add first row button container
      XControl xButtonContainer = createControlContainer(xMCF, context, 
          new Rectangle(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP, BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT), props);
      XControlContainer buttonContainer = UnoRuntime.queryInterface(XControlContainer.class, xButtonContainer);

      controlContainer.addControl("buttonContainer1", xButtonContainer);
      buttonContainer1Window = UnoRuntime.queryInterface(XWindow.class, xButtonContainer);
      buttonContainer1Window.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP, BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
      
      // Add buttons to container
      int num = 0;
      addButtonToContainer(num, WtProtocolHandler.WT_NEXT_ERROR, "WTNextSmall.png", "loContextMenuNextError", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_PREVIOUS_ERROR, "WTPreviousSmall.png", "loContextMenuPreviousError", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_CHECKDIALOG, "WTCheckSmall.png", "loContextMenuGrammarCheck", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_CHECKAGAINDIALOG, "WTCheckAgainSmall.png", "loContextMenuGrammarCheckAgain", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_REFRESH_CHECK, "WTRefreshResultsSmall.png", "loContextMenuRefreshCheck", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_REFRESH_MARKUPS, "WTRefreshMarkupsSmall.png", "loContextMenuRefreshMarkups", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_OPTIONS, "WTOptionsSmall.png", "loContextMenuOptions", buttonContainer);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_ABOUT, "WTAboutSmall.png", "loContextMenuAbout", buttonContainer);
      num++;
      buttonAutoOnWindow = addButtonToContainer(num, WtProtocolHandler.WT_BACKGROUND_CHECK_ON, "WTBackCheckOnSmall.png", "loMenuEnableBackgroundCheck", buttonContainer);
      buttonAutoOffWindow = addButtonToContainer(num, WtProtocolHandler.WT_BACKGROUND_CHECK_OFF, "WTBackCheckOffSmall.png", "loMenuDisableBackgroundCheck", buttonContainer);
      documents = WritingTool.getDocumentsHandler();
      debugMode = WtOfficeTools.DEBUG_MODE_SB;
      buttonAutoOnWindow.setVisible(documents.isBackgroundCheckOff());
      buttonAutoOffWindow.setVisible(!documents.isBackgroundCheckOff());
      
      WtConfiguration conf = documents.getConfiguration();
      isAiSupport = conf.useAiSupport();
      isAnyAiSupport = conf.useAiSupport() || conf.useAiImgSupport() || conf.useAiTtsSupport() || conf.useAiDictationSupport();
      isAiDictationSupport = conf.useAiDictationSupport();
      showSuggestions = conf.showSuggestionInSidebar();

      // Add second row button container
      xButtonContainer = createControlContainer(xMCF, context, 
          new Rectangle(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP + BUTTON_CONTAINER_HEIGHT + CONTAINER_MARGIN_BETWEEN, 
              BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT), props);
      buttonContainer = UnoRuntime.queryInterface(XControlContainer.class,xButtonContainer);
      controlContainer.addControl("buttonContainer2", xButtonContainer);
      buttonContainer2Window = UnoRuntime.queryInterface(XWindow.class, xButtonContainer);
      buttonContainer2Window.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP + BUTTON_CONTAINER_HEIGHT + CONTAINER_MARGIN_BETWEEN, 
          BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
      
      // Add buttons to container
      num = 0;
      buttonProfilesWindow = addProfileListBoxToContainer(num, buttonContainer);
      buttonProfilesWindow.setEnable(profiles != null && !profiles.isEmpty());
      num++;
      buttonActivateRulesWindow = addActivateRulesListBoxToContainer(num, buttonContainer);
      buttonActivateRulesWindow.setEnable(deactivatedRulesMap != null && !deactivatedRulesMap.isEmpty());
      num = 7;
      buttonStatAnWindow = addButtonToContainer(num, WtProtocolHandler.WT_STATISTICAL_ANALYSES, "WTStatAnSmall.png", "statAnalysisDialog", buttonContainer);
      buttonStatAnWindow.setEnable(hasStatAn());
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_CHANGE_QUOTES, "WTChangeQuotesSmall.png", "loMenuChangeQuotes", buttonContainer);

      // Add third row button container
      xButtonContainer = createControlContainer(xMCF, context, 
          new Rectangle(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP + BUTTON_CONTAINER_HEIGHT + CONTAINER_MARGIN_BETWEEN, 
              BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT), props);
      buttonContainer = UnoRuntime.queryInterface(XControlContainer.class,xButtonContainer);
      controlContainer.addControl("buttonContainer3", xButtonContainer);
      buttonContainer3Window = UnoRuntime.queryInterface(XWindow.class, xButtonContainer);
      buttonContainer3Window.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP + 2 * BUTTON_CONTAINER_HEIGHT + 2 * CONTAINER_MARGIN_BETWEEN, 
          BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
      
      num = 0;
      buttonAiGeneralWindow = addButtonToContainer(num, WtProtocolHandler.WT_AI_GENERAL, "WTAiGeneralSmall.png", "loMenuAiGeneralCommand", buttonContainer);
      buttonAiGeneralWindow.setEnable(isAiSupport || conf.useAiImgSupport());
      num++;
      buttonAiSynonymsOfWord = addButtonToContainer(num, WtProtocolHandler.WT_AI_SYNONYMS_OF_WORD, "WTAiWordSynonymsSmall.png", "loMenuAiSynnomsOfWordCommand", buttonContainer);
      buttonAiSynonymsOfWord.setEnable(isAiSupport);
      num++;
      buttonAiSummary = addButtonToContainer(num, WtProtocolHandler.WT_AI_SUMMARY, "WTAiSummarySmall.png", "loMenuAiSummaryCommand", buttonContainer);
      buttonAiSummary.setEnable(isAiSupport);
      num++;
      buttonAiTranslateTextWindow = addButtonToContainer(num, WtProtocolHandler.WT_AI_TRANSLATE_TEXT, "WTAiTranslateTextSmall.png", "loMenuAiTranslateCommand", buttonContainer);
      buttonAiTranslateTextWindow.setEnable(isAiSupport);
      num++;
      buttonAiTextToSpeechWindow = addButtonToContainer(num, WtProtocolHandler.WT_AI_TEXT_TO_SPEECH, "WTAiTextToSpeechSmall.png", "loMenuAiTextToSpeechCommand", buttonContainer);
      buttonAiTextToSpeechWindow.setEnable(conf.useAiTtsSupport());
      num++;
      buttonAiDictationWindow = addButtonToContainer(num, WtProtocolHandler.WT_AI_DICTATION, "WTAiSpeechToTextSmall.png", "loMenuAiDictationCommand",
          buttonContainer, true, false);
      buttonAiDictationWindow.setEnable(isAiDictationSupport);
      
      // Add Label
      props.put("FontStyleName", "Bold");
      XControl xParagraphLabel = createLabel(xMCF, context, messages.getString("sidebarParagraphLabel") + ":", 
          new Rectangle(LABEL_LEFT, LABEL_TOP, LABEL_WIDTH, LABEL_HEIGHT), props); 
      controlContainer.addControl("paragraphBoxLabel", xParagraphLabel);
      paragraphLabelWindow = UnoRuntime.queryInterface(XWindow.class, xParagraphLabel);
      
      // Add text field
      props = new TreeMap<>();
      props.put("TextColor", SystemColor.textInactiveText.getRGB() & ~0xFF000000);
      props.put("BackgroundColor", DEFAULT_BACKGROUND_COLOR.getRGB() & ~0xFF000000);
      props.put("Autocomplete", false);
      props.put("HideInactiveSelection", true);
      props.put("MultiLine", true);
      props.put("VScroll", true);
      props.put("Border", (short) 1);
      Rectangle containerSize = contentWindow.getPosSize();
      int paraBoxX = CONTAINER_MARGIN_LEFT;
      int paraBoxY = CONTAINER_TOP;
      int paraBoxWidth = containerSize.Width - CONTAINER_MARGIN_LEFT - CONTAINER_MARGIN_RIGHT;
      int paraBoxHeight = isAiSupport ? containerHeight : containerSize.Height - CONTAINER_MARGIN_TOP - CONTAINER_MARGIN_BOTTOM;
      
      xParagraphBox = createTextfield(xMCF, context, "", 
          new Rectangle(paraBoxX, paraBoxY, paraBoxWidth, paraBoxHeight), props, null);
      paragraphBox = UnoRuntime.queryInterface(XTextComponent.class, xParagraphBox);
             
      controlContainer.addControl("paragraphBox", xParagraphBox);
  
      paragraphBoxWindow = UnoRuntime.queryInterface(XWindow.class, xParagraphBox);
      paragraphBoxWindow.setPosSize(paraBoxX, paraBoxY, paraBoxWidth, paraBoxHeight, PosSize.POSSIZE);
      
      // Add AI Button container
      props = new TreeMap<>();
      props.put("BackgroundColor", SystemColor.menu.getRGB() & ~0xFF000000);
      xButtonContainer = createControlContainer(xMCF, context, 
          new Rectangle(CONTAINER_MARGIN_LEFT, CONTAINER_TOP + containerHeight + CONTAINER_MARGIN_BETWEEN, 
              BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT), props);
      buttonContainer = UnoRuntime.queryInterface(XControlContainer.class, xButtonContainer);
      controlContainer.addControl("buttonContainerAi", xButtonContainer);
      buttonContainerAiWindow = UnoRuntime.queryInterface(XWindow.class, xButtonContainer);
      buttonContainerAiWindow.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_TOP + containerHeight + CONTAINER_MARGIN_BETWEEN, 
          BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);

      // Add AI buttons
      num = 0;
      addButtonToContainer(num, WtProtocolHandler.WT_AI_BETTER_STYLE, "WTAiBetterStyleSmall.png", "loMenuAiStyleCommand", buttonContainer, true);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_AI_REFORMULATE_TEXT, "WTAiReformulateSmall.png", "loMenuAiReformulateCommand", buttonContainer, true);
      num++;
      addButtonToContainer(num, WtProtocolHandler.WT_AI_WRITE_PARAGRAPH, "WTAiExpandSmall.png", "loMenuAiExpandCommand", buttonContainer, true);

      // Add AI Label
      props.put("FontStyleName", "Bold");
      int labelTop = CONTAINER_TOP + containerHeight + 2 * CONTAINER_MARGIN_BETWEEN + BUTTON_CONTAINER_HEIGHT;
      XControl xAiLabel = createLabel(xMCF, context, messages.getString("aiDialogResultLabel") + ":", 
          new Rectangle(LABEL_LEFT, labelTop, LABEL_WIDTH, LABEL_HEIGHT), props); 
      controlContainer.addControl("aiLabel", xAiLabel);
      aiLabelWindow = UnoRuntime.queryInterface(XWindow.class, xAiLabel);
      aiLabelText = UnoRuntime.queryInterface(XFixedText.class, xAiLabel);
      
      // Add text field
      props = new TreeMap<>();
      props.put("TextColor", SystemColor.textInactiveText.getRGB() & ~0xFF000000);
      props.put("BackgroundColor", DEFAULT_BACKGROUND_COLOR.getRGB() & ~0xFF000000);
      props.put("Autocomplete", false);
      props.put("HideInactiveSelection", true);
      props.put("MultiLine", true);
      props.put("VScroll", true);
      props.put("Border", (short) 1);
      int aiBoxX = CONTAINER_MARGIN_LEFT;
      int aiBoxY = CONTAINER_TOP + containerHeight + 2 * CONTAINER_MARGIN_BETWEEN + LABEL_HEIGHT + BUTTON_CONTAINER_HEIGHT;
      int aiBoxWidth = containerSize.Width - CONTAINER_MARGIN_LEFT - CONTAINER_MARGIN_RIGHT;
      int aiBoxHeight = containerHeight;
      xAiBox = createTextfield(xMCF, context, "", 
          new Rectangle(aiBoxX, aiBoxY, aiBoxWidth, aiBoxHeight), props, null);
      aiResultBox = UnoRuntime.queryInterface(XTextComponent.class, xAiBox);
      controlContainer.addControl("aiBox", xAiBox);
      aiResultBoxWindow = UnoRuntime.queryInterface(XWindow.class, xAiBox);
      aiResultBoxWindow.setPosSize(aiBoxX, aiBoxY, aiBoxWidth, aiBoxHeight, PosSize.POSSIZE);
      
      // Add override button
      XControl overrideButton = createButton(xMCF, context, messages.getString("aiDialogOverrideButton"), null, 
          new Rectangle(CONTAINER_MARGIN_LEFT, OverrideButtonTop, OVERRIDE_BUTTON_WIDTH, BUTTON_WIDTH), null);
      XButton xOverrideButton = UnoRuntime.queryInterface(XButton.class, overrideButton);
      XActionListener xoverrideButtonAction = new XActionListener() {
        @Override
        public void actionPerformed(ActionEvent event) {
          try {
          WtAiParagraphChanging.insertText(aiResultText, documents.getCurrentDocument().getXComponent(), true);
          } catch (Throwable e1) {
            WtMessageHandler.printException(e1);
          }
        }
        @Override
        public void disposing(EventObject arg0) { }
      };
      xOverrideButton.addActionListener(xoverrideButtonAction);
      controlContainer.addControl("overrideButton", overrideButton);
      overrideButtonWindow = UnoRuntime.queryInterface(XWindow.class, overrideButton);
      overrideButtonWindow.setPosSize(CONTAINER_MARGIN_LEFT, OverrideButtonTop, OVERRIDE_BUTTON_WIDTH, BUTTON_WIDTH, PosSize.POSSIZE);;
      buttonContainerAiWindow.setVisible(isAiSupport);
      aiLabelWindow.setVisible(isAiSupport);
      aiResultBoxWindow.setVisible(isAiSupport);
      overrideButtonWindow.setVisible(isAiSupport);
      documents.setLastSidebarContent(this);
      // Add cache status Button container
      int cacheStatusTop = containerSize.Height - CONTAINER_MARGIN_BOTTOM - STATUS_CONTAINER_HEIGHT;
      props = new TreeMap<>();
      props.put("BackgroundColor", DEFAULT_BACKGROUND_COLOR.getRGB() & ~0xFF000000);
      XControl xStatusContainer = createControlContainer(xMCF, context, 
          new Rectangle(CONTAINER_MARGIN_LEFT, cacheStatusTop, BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT), props);
      XControlContainer statusContainer = UnoRuntime.queryInterface(XControlContainer.class, xStatusContainer);
      controlContainer.addControl("cacheStatusContainer", xStatusContainer);
      cacheStatusContainerWindow = UnoRuntime.queryInterface(XWindow.class, xStatusContainer);
      cacheStatusContainerWindow.setPosSize(CONTAINER_MARGIN_LEFT, cacheStatusTop, BUTTON_CONTAINER_WIDTH, STATUS_CONTAINER_HEIGHT, PosSize.POSSIZE);
      //  Add cache size label
      xCacheSizeLabel = new ArrayList<>(WtOfficeTools.NUMBER_CACHE + 2);
      for (int i = 0; i < WtOfficeTools.NUMBER_CACHE + 2; i++) {
        props = new TreeMap<>();
        if (i == WtOfficeTools.CACHE_AI || i == WtOfficeTools.CACHE_AI + 2) {
          props.put("TextColor", QUEUE_INACTIVE_COLOR.getRGB() & ~0xFF000000);
          props.put("BackgroundColor", QUEUE_INACTIVE_COLOR.getRGB() & ~0xFF000000);
          if (i == WtOfficeTools.CACHE_AI) {
            props.put("HelpText", AI_QUEUE_LABEL + ": 0");
          } else {
            props.put("HelpText", TEXT_QUEUE_LABEL + ": 0");
          }
        } else {
          props.put("TextColor", CACHE_INACTIVE_COLOR.getRGB() & ~0xFF000000);
          props.put("BackgroundColor", CACHE_INACTIVE_COLOR.getRGB() & ~0xFF000000);
          if (i == WtOfficeTools.CACHE_AI) {
            props.put("HelpText", AI_CACHE_LABEL);
          } else {
            props.put("HelpText", TEXT_CACHE_LABEL + "(" + i + ")");
          }
        }
        XControl xControl = createLabel(xMCF, context, "██", 
            new Rectangle(BUTTON_MARGIN_LEFT + i * (CACHE_STATUS_BETWEEN + CACHE_STATUS_WIDTH), 
                CACHE_STATUS_TOP, CACHE_STATUS_WIDTH, LABEL_HEIGHT), props); 
        xCacheSizeLabel.add(xControl);
        statusContainer.addControl("cacheLabel" + i, xCacheSizeLabel.get(i));
      }
      cacheAiStatusWindow = UnoRuntime.queryInterface(XWindow.class, xCacheSizeLabel.get(WtOfficeTools.CACHE_AI + 1));
      cacheAiStatusWindow.setVisible(isAiSupport);
      queueAiStatusWindow = UnoRuntime.queryInterface(XWindow.class, xCacheSizeLabel.get(WtOfficeTools.CACHE_AI + 2));
      queueAiStatusWindow.setVisible(isAiSupport);
      // Record status
      props = new TreeMap<>();
      props.put("TextColor", Color.WHITE.getRGB() & ~0xFF000000);
      props.put("BackgroundColor", Color.RED.getRGB() & ~0xFF000000);
      props.put("Align", (short) 1);  // center
      XControl aiRecord = createLabel(xMCF, context, "Rec",
          new Rectangle(BUTTON_MARGIN_LEFT + (WtOfficeTools.NUMBER_CACHE + 2) * (CACHE_STATUS_BETWEEN + CACHE_STATUS_WIDTH), 
              CACHE_STATUS_TOP, 4 * CACHE_STATUS_WIDTH, LABEL_HEIGHT), props);
      statusContainer.addControl("aiRecord", aiRecord);
      XPropertySet prps = UnoRuntime.queryInterface(XPropertySet.class, aiRecord.getModel());
      FontDescriptor fd = UnoRuntime.queryInterface(FontDescriptor.class, prps.getPropertyValue("FontDescriptor"));
      fd.Weight = FontWeight.BOLD;
      prps.setPropertyValue("FontDescriptor", fd);
      aiRecordWindow = UnoRuntime.queryInterface(XWindow.class, aiRecord);
      aiRecordWindow.setVisible(WtDocumentsHandler.dictationIsRunning());
      
      setTextToBox(null);
//      setCacheStatusColorInactive();
    } catch (Throwable t) {
      WtMessageHandler.printException(t);
    }
      
  }
  
  /**
   * get the WtSidebar
   */
  public WtSidebarContent getWTSidebar() {
    return this;
  }
  
  /**
   * set AI support
   */
  public void setAiSupport() throws Throwable {
    WtConfiguration config = documents.getConfiguration();
    isAiSupport = config.useAiSupport();
    isAnyAiSupport = config.useAiSupport() || config.useAiImgSupport() || config.useAiTtsSupport() || config.useAiDictationSupport();
    isAiDictationSupport = config.useAiDictationSupport();
    showSuggestions = config.showSuggestionInSidebar();
    resizeContainer();
  }
  
  /**
   * reset list of deactivated rules
   */
  public void resetActivateRulesBox() throws Throwable {
    setActivateRulesListToListBox();
  }
  
  /**
   * reset list of profiles
   */
  public void resetProfileListBox() throws Throwable {
    setProfileListToListBox();;
  }
  
  /**
   * Set the paragraph Text under the Cursor to the sidebar text box
   */
  public void setCursorTextToBox(WtSingleDocument document) {
    setCursorTextToBox(document, false);
  }

  public void setCursorTextToBox(WtSingleDocument document, boolean force) {
    if(runSetText) {
      return;
    }
    runSetText = true;
    try {
//      WtOfficeTools.waitForLO();
//      WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: force: " + force);
      XComponent xComponent = WtOfficeTools.getCurrentComponent(xContext);
      WtViewCursorTools vCursor = new WtViewCursorTools(xComponent);
      if (document ==null) {
        document = documents.getCurrentDocument();
      }
      if (document == null) {
        WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: document == null");
        return;
      }
      WtDocumentCache docCache = document.getDocumentCache();
      
      String pText;
      int nFPara = 0;
      int[] footnotePos = null;
      List<Integer> deletedChars = null;
      if (docCache == null || docCache.isResetRunning()) {
        if (debugMode) {
          WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: docCache " + (docCache == null ? "= null" : "is reset"));
        }
        return;
      }
//      WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: get tPara");
      tPara = vCursor.getViewCursorParagraph();
      if (tPara == null) {
        if (debugMode) {
          WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: tPara == null");
        }
        return;
      }
//      WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: tPara: (" + tPara.type + "/" + tPara.number + ")");
      pText = docCache.getTextParagraph(tPara);
      nFPara = docCache.getFlatParagraphNumber(tPara);
      footnotePos = docCache.getTextParagraphFootnotes(tPara);
      deletedChars = docCache.getTextParagraphDeletedCharacters(tPara);
      pText = WtSingleCheck.removeFootnotes(pText, footnotePos, deletedChars, nFPara, docCache.getHiddenCharactersMap());
      if (pText == null || (!force && pText.equals(paragraphText))) {
        if (debugMode) {
          WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: pText " + (pText == null ? "= null" : "equals paragraphText"));
          WtMessageHandler.printToLogFile(docCache.getTextParagraphInfo(tPara));
        }
        return;
      }
//      WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: pText: " + pText);
      boolean isSameText = pText.equals(paragraphText);
      paragraphText = pText;
      WtProofreadingError[] errors = getErrorsOfParagraph(tPara, document);
      String formatedText;
      WtProofreadingError[] rErrors = WtSingleCheck.reconstructRuleMatchesWithFootnotes(errors, footnotePos, deletedChars, 
          nFPara, docCache.getHiddenCharactersMap());
      formatedText = formatText(paragraphText, rErrors, showSuggestions);
      if (formatedText == null) {
        formatedText = "";
      }
//      WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: setText: " + formatedText);
      paragraphBox.setText(formatedText);
      setColorOfTextBox(rErrors);
      if (isAiSupport && aiResultBox != null && !isSameText) {
        String aiResultText = reconstructAiTextFromCache(tPara, document);
//        WtMessageHandler.printToLogFile("WtSidebarContent: setCursorTextToBox: aiResultBox: " + aiResultText);
        aiResultBox.setText(aiResultText);
        setColorOfAiBox(paragraphText, aiResultText);
      }
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    } finally {
      runSetText = false;
    }
  }
  
  /**
   * set a AI result to the AI result box
   */
    public void setTextToAiResultBox(TextParagraph rPara, WtSingleDocument document) {
      try {
        if (tPara != null && rPara !=null && rPara.type == tPara.type && rPara.number == tPara.number) {
          if (isAiSupport && aiResultBox != null) {
 //           setAiLabelText(detectionType);
            String aiResultText = reconstructAiTextFromCache(tPara, document);
            aiResultBox.setText(aiResultText);
            setColorOfAiBox(paragraphText, aiResultText);
          }
        }
      } catch (Throwable e1) {
        WtMessageHandler.showError(e1);
      }
    }
    
    /**
     * set a AI result to the AI result box
     */
      public void setTextToAiResultBox(String paraText, String resultText, String instruction) {
        try {
          if (paraText.equals(paragraphText)) {
            aiResultText = resultText;
            setAiLabelText(instruction);
            setColorOfAiBox(paraText, resultText);
            aiResultBox.setText(aiResultText);
          }
        } catch (Throwable e1) {
          WtMessageHandler.showError(e1);
        }
      }
      
  /**
   * Create a button with label and action listener.
   */
  private static XControl createButton(XMultiComponentFactory xMCF, XComponentContext context, String label,
      XActionListener listener, Rectangle size, SortedMap<String, Object> props) throws Throwable {
    XControl buttonCtrl = createControl(xMCF, context, CSS_AWT_UNO_CONTROL_BUTTON, props, size);
    XButton button = UnoRuntime.queryInterface(XButton.class, buttonCtrl);
    button.setLabel(label);
    if (listener != null) {
      button.addActionListener(listener);
    }
    return buttonCtrl;
  }

  /**
   * Create a combo box with options and item listener.
   */
  public static XControl createCombobox(XMultiComponentFactory xMCF, XComponentContext context, String text,
      XItemListener listener, XTextListener textListener, Rectangle size, SortedMap<String, Object> props)  throws Throwable {
    XControl ctrl = createControl(xMCF, context, CSS_AWT_UNO_CONTROL_COMBO_BOX, props, size);
    XTextComponent txt = UnoRuntime.queryInterface(XTextComponent.class, ctrl);
    txt.setText(text);
    if (textListener != null) {
      txt.addTextListener(textListener);
    }
    XComboBox cmb = UnoRuntime.queryInterface(XComboBox.class, ctrl);
    if (listener != null) {
      cmb.addItemListener(listener);
    }
    cmb.setDropDownLineCount((short) 10);

    return ctrl;
  }

  /**
   * Create a list box with an item listener.
   */
  public static XControl createListBox(XMultiComponentFactory xMCF, XComponentContext context,
      XItemListener listener, Rectangle size, SortedMap<String, Object> props) throws Throwable {
    XControl ctrl = createControl(xMCF, context, CSS_AWT_UNO_CONTROL_LIST_BOX, props, size);
    if (listener != null) {
      UnoRuntime.queryInterface(XComboBox.class, ctrl).addItemListener(listener);
    }
    return ctrl;
  }

  /**
   * Create a label.
   */
  private static XControl createLabel(XMultiComponentFactory xMCF, XComponentContext context, String text,
      Rectangle size, SortedMap<String, Object> props) throws Throwable {
    if (props == null) {
      props = new TreeMap<>();
    }
    XControl buttonCtrl = createControl(xMCF, context, CSS_AWT_UNO_CONTROL_FIXED_TEXT, props, size);
    XFixedText txt = UnoRuntime.queryInterface(XFixedText.class, buttonCtrl);
    txt.setText(text);
    return buttonCtrl;
  }

  /**
   * Create a text field.
   */
  private static XControl createTextfield(XMultiComponentFactory xMCF, XComponentContext context, String text,
      Rectangle size, SortedMap<String, Object> props, XTextListener textListener) throws Throwable {
    if (props == null) {
      props = new TreeMap<>();
    }
//    props.put("VScroll", false);
    XControl buttonCtrl = createControl(xMCF, context, CSS_AWT_UNO_CONTROL_EDIT, props, size);
    XTextComponent txt = UnoRuntime.queryInterface(XTextComponent.class, buttonCtrl);
    if (textListener != null) {
      txt.addTextListener(textListener);
    }
    txt.setText(text);
    return buttonCtrl;
  }

  /**
   * Create a control container.
   */
  private static XControl createControlContainer(XMultiComponentFactory xMCF, XComponentContext context, Rectangle size,
      SortedMap<String, Object> props) throws Throwable {
    return createControl(xMCF, context, CSS_AWT_UNO_CONTROL_CONTAINER, props, size);
  }

  /**
   * Creates any control.
   */
  private static XControl createControl(XMultiComponentFactory xMCF, XComponentContext xContext, String type,
      SortedMap<String, Object> props, Rectangle rectangle) throws Throwable {
    try
    {
      XControl control = UnoRuntime.queryInterface(XControl.class, xMCF.createInstanceWithContext(type, xContext));
      XControlModel controlModel = UnoRuntime.queryInterface(XControlModel.class,
          xMCF.createInstanceWithContext(type + "Model", xContext));
      control.setModel(controlModel);
      XMultiPropertySet properties = UnoRuntime.queryInterface(XMultiPropertySet.class, control.getModel());
      if (props != null && props.size() > 0)
      {
        properties.setPropertyValues(props.keySet().toArray(new String[props.size()]),
            props.values().toArray(new Object[props.size()]));
      }
      XWindow controlWindow = UnoRuntime.queryInterface(XWindow.class, control);
      controlWindow.setPosSize(rectangle.X, rectangle.Y, rectangle.Width, rectangle.Height, PosSize.POSSIZE);
      return control;
    } catch (com.sun.star.uno.Exception ex) {
      WtMessageHandler.printException(ex);
      return null;
    }
  }


  
  private XWindow addButtonToContainer(int num, String cmd, String imageFile, String helpText, 
      XControlContainer buttonContainer) throws Throwable {
    return addButtonToContainer(num, cmd, imageFile, helpText, buttonContainer, false, false);
  }
  
  private XWindow addButtonToContainer(int num, String cmd, String imageFile, String helpText, 
      XControlContainer buttonContainer, boolean isAiCmd) throws Throwable {
    return addButtonToContainer(num, cmd, imageFile, helpText, buttonContainer, false, isAiCmd);
  }

  private XWindow addButtonToContainer(int num, String cmd, String imageFile, String helpText, 
      XControlContainer buttonContainer, boolean toogle, boolean isAiCmd) throws Throwable {
    SortedMap<String, Object> bProps = new TreeMap<>();
    bProps.put("ImageURL", "vnd.sun.star.extension://org.openoffice.writingtool.oxt/images/" + imageFile);
    bProps.put("HelpText", messages.getString(helpText));
    bProps.put("ImagePosition", ImagePosition.Centered);
    if (toogle) {
      bProps.put("Toggle", true);
      bProps.put("State", (short) 0);   // switched off
    }
    XControl button = createButton(xMCF, xContext, "", null, new Rectangle(0, 0, 16, 16), bProps);
    XButton xButton = UnoRuntime.queryInterface(XButton.class, button);
    XActionListener xButtonOptionsAction = new XActionListener() {
      @Override
      public void actionPerformed(ActionEvent event) {
        try {
          if (isAiCmd) {
            runAICommand(cmd);
          } else {
            runGeneralDispatchCmd(cmd);
          }
        } catch (Throwable e1) {
          WtMessageHandler.showError(e1);
        }
      }
      @Override
      public void disposing(EventObject arg0) { }
    };
    xButton.addActionListener(xButtonOptionsAction);
    buttonContainer.addControl(cmd, button);
    XWindow xWindow = UnoRuntime.queryInterface(XWindow.class, button);
    xWindow.setPosSize(BUTTON_MARGIN_LEFT + num * (BUTTON_WIDTH + BUTTON_MARGIN_BETWEEN), 
        BUTTON_MARGIN_TOP, BUTTON_WIDTH, BUTTON_WIDTH, PosSize.POSSIZE);
    return xWindow;
  }
  
  private void setProfileListToListBox() throws Throwable {
    WtConfiguration conf = documents.getConfiguration();
    profiles.clear();
    profiles.addAll(conf.getDefinedProfiles());
    profiles.sort(null);
    profiles.add(0, messages.getString("allDialogDefaultProfile"));
    String currentProfile = conf.getCurrentProfile();
    if (currentProfile != null && !currentProfile.isEmpty()) {
      profiles.remove(currentProfile);
      profiles.add(0, currentProfile);
    }
    short n = xProfilesBox.getItemCount();
    short beg = 0;
    xProfilesBox.removeItems(beg, n);
    xProfilesBox.addItems(profiles.toArray(new String[0]), beg);
    xProfilesBox.selectItemPos(beg, true);
    if (buttonProfilesWindow != null) {
      buttonProfilesWindow.setEnable(profiles != null && !profiles.isEmpty());
    }
  }
  
  private XWindow addProfileListBoxToContainer(int num, XControlContainer buttonContainer) throws Throwable {
    SortedMap<String, Object> bProps = new TreeMap<>();
    bProps.put("ImageURL", "vnd.sun.star.extension://org.openoffice.writingtool.oxt/images/WTProfilesSmall.png");
    bProps.put("HelpText", messages.getString("loMenuChangeProfiles"));
    bProps.put("ImagePosition", ImagePosition.Centered);
    bProps.put("Dropdown", true);
    XControl listBox = createListBox(xMCF, xContext, null, new Rectangle(0, 0, 16, 16), bProps);
    xProfilesBox = UnoRuntime.queryInterface(XListBox.class, listBox);
    setProfileListToListBox();
    XItemListener itemListener = new XItemListener() {
      @Override
      public void itemStateChanged(ItemEvent event) {
        try {
          if(event.Selected > 0) {
            if (profiles.get(event.Selected).equals(messages.getString("allDialogDefaultProfile"))) {
              runGeneralDispatchCmd(WtProtocolHandler.WT_PROFILE);
            } else {
              runGeneralDispatchCmd(WtProtocolHandler.WT_PROFILE + profiles.get(event.Selected));
            }
          }
        } catch (Throwable e1) {
          WtMessageHandler.showError(e1);
        }
      }
      @Override
      public void disposing(EventObject event) { }
    };
    xProfilesBox.addItemListener(itemListener);
    buttonContainer.addControl("profiles", listBox);
    XWindow xWindow = UnoRuntime.queryInterface(XWindow.class, listBox);
    xWindow.setPosSize(BUTTON_MARGIN_LEFT + num * (LIST_BUTTON_WIDTH + BUTTON_MARGIN_BETWEEN), 
        BUTTON_MARGIN_TOP, LIST_BUTTON_WIDTH, BUTTON_WIDTH, PosSize.POSSIZE);
    return xWindow;
  }
  
  private void toggleButtonState(XWindow xWindow, boolean bState) throws Throwable {
    XControl xControl = UnoRuntime.queryInterface(XControl.class, xWindow);
    XPropertySet props = UnoRuntime.queryInterface(XPropertySet.class, xControl.getModel());
    props.setPropertyValue("State", bState ? (short) 1 : (short) 0);
  }
  
  private void setActivateRulesListToListBox() throws Throwable {
    deactivatedRulesMap = documents.getDisabledRulesMap(null);
    rulesList = new String[deactivatedRulesMap.keySet().size() + 1];
    rulesList[0] = new String(messages.getString("loContextMenuActivateRule"));
    int i = 1;
    for (String ruleId : deactivatedRulesMap.keySet()) {
      rulesList[i] = deactivatedRulesMap.get(ruleId);
      i++;
    }
    short n = xActivateRulesBox.getItemCount();
    short beg = 0;
    xActivateRulesBox.removeItems(beg, n);
    xActivateRulesBox.addItems(rulesList, beg);
    xActivateRulesBox.selectItemPos(beg, true);
    if (buttonActivateRulesWindow != null) {
      buttonActivateRulesWindow.setEnable(deactivatedRulesMap != null && !deactivatedRulesMap.isEmpty());
    }
  }
  
  private XWindow addActivateRulesListBoxToContainer(int num, XControlContainer buttonContainer) throws Throwable {
    SortedMap<String, Object> bProps = new TreeMap<>();
    bProps.put("ImageURL", "vnd.sun.star.extension://org.openoffice.writingtool.oxt/images/WTActivateRulesSmall.png");
    bProps.put("HelpText", messages.getString("loContextMenuActivateRule"));
    bProps.put("ImagePosition", ImagePosition.Centered);
    bProps.put("Dropdown", true);
    XControl listBox = createListBox(xMCF, xContext, null, new Rectangle(0, 0, 16, 16), bProps);
    xActivateRulesBox = UnoRuntime.queryInterface(XListBox.class, listBox);
    setActivateRulesListToListBox();
    XItemListener itemListener = new XItemListener() {
      @Override
      public void itemStateChanged(ItemEvent event) {
        try {
          if(event.Selected > 0) {
            String text = rulesList[event.Selected];
            deactivatedRulesMap = WritingTool.getDocumentsHandler().getDisabledRulesMap(null);
            for (String ruleId : deactivatedRulesMap.keySet()) {
              if (text.equals(deactivatedRulesMap.get(ruleId))) {
                runGeneralDispatchCmd(WtProtocolHandler.WT_ACTIVATE_RULE + ruleId);
                return;
              }
            }
          }
        } catch (Throwable e1) {
          WtMessageHandler.showError(e1);
        }
      }
      @Override
      public void disposing(EventObject event) { }
    };
    xActivateRulesBox.addItemListener(itemListener);
    buttonContainer.addControl("profiles", listBox);
    XWindow xWindow = UnoRuntime.queryInterface(XWindow.class, listBox);
    xWindow.setPosSize(BUTTON_MARGIN_LEFT + num * (LIST_BUTTON_WIDTH + BUTTON_MARGIN_BETWEEN), 
        BUTTON_MARGIN_TOP, LIST_BUTTON_WIDTH, BUTTON_WIDTH, PosSize.POSSIZE);
    return xWindow;
  }
  
  private void runAICommand(String cmd) {
    try {
      WtAiRemote aiRemote = new WtAiRemote(documents, documents.getConfiguration());
      WtDocumentCache docCache = documents.getCurrentDocument().getDocumentCache();
      Locale locale = docCache.getTextParagraphLocale(tPara);
      if (locale == null) {
        locale = docCache.getDocumentLocale();
        if (locale == null) {
          locale = WtOfficeTools.getDefaultLocale(xContext);
        }
      }
      String instruction = null;
      boolean onlyPara = false;
      float temp = 0.7f;
      String text = paragraphText;
      if (cmd.equals(WtProtocolHandler.WT_AI_BETTER_STYLE)) {
        instruction = WtAiRemote.getInstruction(WtAiRemote.STYLE_INSTRUCTION, locale);
        onlyPara = true;
        temp = 0.0f;
        setAiLabelText(WtAiRemote.STYLE_INSTRUCTION);
      } else if (cmd.equals(WtProtocolHandler.WT_AI_REFORMULATE_TEXT)) {
        instruction = WtAiRemote.getInstruction(WtAiRemote.REFORMULATE_INSTRUCTION, locale);
        onlyPara = true;
        setAiLabelText(WtAiRemote.REFORMULATE_INSTRUCTION);
      } else if (cmd.equals(WtProtocolHandler.WT_AI_WRITE_PARAGRAPH)) {
        instruction = WtAiRemote.getInstruction(WtAiRemote.NEXT_PARAGRAPH_INSTRUCTION, locale);
        setAiLabelText(WtAiRemote.EXPAND_INSTRUCTION);
        text = WtAiParagraphChanging.getContext(tPara, docCache);
      } else {
        WtMessageHandler.showMessage("Unknown command: " + cmd);
      }
      setColorOfAiBox("", "");
      aiResultBox.setText(WAIT_TEXT);
      aiResultText = aiRemote.runInstruction(instruction, text, temp, 1, locale, onlyPara, true);
      if (aiResultText == null) {
        aiResultText = "";
      }
      setColorOfAiBox(paragraphText, aiResultText);
      aiResultBox.setText(aiResultText);
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    }
  }
  
  private void runGeneralDispatchCmd(String cmd) throws Throwable {
    WtSingleDocument document = documents.getCurrentDocument();
    if (document != null) {
      document.setMenuDocId();
    }
    WtOfficeTools.dispatchCmd(WtProtocolHandler.WT_PROTOCOL + cmd, xContext);
    setTextToBox(document);
  }

  private boolean hasStatAn() throws Throwable {
    return WtOfficeTools.hasStatisticalStyleRules(xContext);
  }
  
  public void resizeContainer() throws Throwable {
    Rectangle rect = contentWindow.getPosSize();
    containerHeight = rect.Height - CONTAINER_TOP - CONTAINER_MARGIN_BETWEEN - STATUS_CONTAINER_HEIGHT - CONTAINER_MARGIN_BOTTOM
        - (isAnyAiSupport ? (BUTTON_CONTAINER_HEIGHT + BUTTON_MARGIN_BETWEEN) : 0);
//    WtMessageHandler.printToLogFile("rect.Height: " + rect.Height + ", containerHeight: " + containerHeight);
    if (isAiSupport) {
      containerHeight = (containerHeight - 2 * BUTTON_CONTAINER_HEIGHT - 4 * CONTAINER_MARGIN_BETWEEN - LABEL_HEIGHT) / 2;
    }
    if (containerHeight < 0) {
      containerHeight = MIN_CONTAINER_HEIGHT;
    }
//    contentWindow.setPosSize(rect.X, rect.Y, rect.Width, rect.Height, PosSize.POSSIZE);
    buttonContainer1Window.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP, 
        BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
    buttonContainer2Window.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP + BUTTON_CONTAINER_HEIGHT + CONTAINER_MARGIN_BETWEEN, 
        BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
    if (isAnyAiSupport) {
      buttonContainer3Window.setPosSize(CONTAINER_MARGIN_LEFT, CONTAINER_MARGIN_TOP + 2 * BUTTON_CONTAINER_HEIGHT + 2 * CONTAINER_MARGIN_BETWEEN, 
          BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
    }
    buttonContainer3Window.setVisible(isAnyAiSupport);
    int labelTop = LABEL_TOP + (isAnyAiSupport ? (BUTTON_CONTAINER_HEIGHT + BUTTON_MARGIN_BETWEEN) : 0);
    paragraphLabelWindow.setPosSize(LABEL_LEFT, labelTop, LABEL_WIDTH, LABEL_HEIGHT, PosSize.POSSIZE);
    int paraBoxX = CONTAINER_MARGIN_LEFT;
    int paraBoxY = CONTAINER_TOP + (isAnyAiSupport ? (BUTTON_CONTAINER_HEIGHT + BUTTON_MARGIN_BETWEEN) : 0);
    int paraBoxWidth = rect.Width - CONTAINER_MARGIN_LEFT - CONTAINER_MARGIN_RIGHT;
    int paraBoxHeight = containerHeight;
    WtConfiguration conf = documents.getConfiguration();
    paragraphBoxWindow.setPosSize(paraBoxX, paraBoxY, paraBoxWidth, paraBoxHeight, PosSize.POSSIZE);
    buttonAutoOnWindow.setVisible(documents.isBackgroundCheckOff());
    buttonAutoOffWindow.setVisible(!documents.isBackgroundCheckOff());
    buttonStatAnWindow.setEnable(hasStatAn());
    buttonAiGeneralWindow.setEnable(isAiSupport || conf.useAiImgSupport());
    buttonAiSynonymsOfWord.setEnable(isAiSupport);
    buttonAiSummary.setEnable(isAiSupport);
    buttonAiTranslateTextWindow.setEnable(isAiSupport);
    buttonAiTextToSpeechWindow.setEnable(conf.useAiTtsSupport());
    buttonAiDictationWindow.setEnable(isAiDictationSupport);
    toggleButtonState(buttonAiDictationWindow, WtDocumentsHandler.dictationIsRunning());
    aiRecordWindow.setVisible(WtDocumentsHandler.dictationIsRunning());
    if (isAiSupport) {
      OverrideButtonTop = CONTAINER_TOP + 2 * containerHeight + 
          4 * CONTAINER_MARGIN_BETWEEN + LABEL_HEIGHT + 2 * BUTTON_CONTAINER_HEIGHT;
      buttonContainerAiWindow.setPosSize(CONTAINER_MARGIN_LEFT, 
          CONTAINER_TOP + containerHeight + 2 * CONTAINER_MARGIN_BETWEEN + BUTTON_CONTAINER_HEIGHT, 
          BUTTON_CONTAINER_WIDTH, BUTTON_CONTAINER_HEIGHT, PosSize.POSSIZE);
      aiLabelWindow.setPosSize(LABEL_LEFT, CONTAINER_TOP + containerHeight + 3 * CONTAINER_MARGIN_BETWEEN + 2 * BUTTON_CONTAINER_HEIGHT, 
          LABEL_WIDTH, LABEL_HEIGHT, PosSize.POSSIZE);
      int aiBoxX = CONTAINER_MARGIN_LEFT;
      int aiBoxY = CONTAINER_TOP + containerHeight + 3 * CONTAINER_MARGIN_BETWEEN + LABEL_HEIGHT + 2 * BUTTON_CONTAINER_HEIGHT;
      int aiBoxWidth = rect.Width - CONTAINER_MARGIN_LEFT - CONTAINER_MARGIN_RIGHT;
      int aiBoxHeight = containerHeight;
      aiResultBoxWindow.setPosSize(aiBoxX, aiBoxY, aiBoxWidth, aiBoxHeight, PosSize.POSSIZE);
      overrideButtonWindow.setPosSize(CONTAINER_MARGIN_LEFT, OverrideButtonTop, OVERRIDE_BUTTON_WIDTH, BUTTON_WIDTH, PosSize.POSSIZE);
    }
    int cacheStatusTop = rect.Height - STATUS_CONTAINER_HEIGHT - CONTAINER_MARGIN_BOTTOM;
    cacheStatusContainerWindow.setPosSize(CONTAINER_MARGIN_LEFT, cacheStatusTop, BUTTON_CONTAINER_WIDTH, STATUS_CONTAINER_HEIGHT, PosSize.POSSIZE);
    buttonContainerAiWindow.setVisible(isAiSupport);
    aiLabelWindow.setVisible(isAiSupport);
    aiResultBoxWindow.setVisible(isAiSupport);
    overrideButtonWindow.setVisible(isAiSupport);
    cacheAiStatusWindow.setVisible(isAiSupport);
    queueAiStatusWindow.setVisible(isAiSupport);
    setProfileListToListBox();
    setActivateRulesListToListBox();
  }
  
  private WtProofreadingError[] getErrorsOfParagraph(TextParagraph tPara, WtSingleDocument document) throws Throwable {
    WtLanguageTool lt = documents.getLanguageTool();
    if (document == null) {
      return new WtProofreadingError[0];
    }
    WtDocumentCache docCache = document.getDocumentCache();
    if (docCache == null) {
      return new WtProofreadingError[0];
    }
    int nFPara = docCache.getFlatParagraphNumber(tPara);
    List<WtProofreadingError[]> errors = new ArrayList<>();
    for (int cacheNum = 0; cacheNum < document.getParagraphsCache().size(); cacheNum++) {
      if (!docCache.isAutomaticGenerated(nFPara, true) && ((cacheNum == WtOfficeTools.CACHE_SINGLE_PARAGRAPH 
              || (lt.isSortedRuleForIndex(cacheNum) && !document.getDocumentCache().isSingleParagraph(nFPara)))
          || (cacheNum == WtOfficeTools.CACHE_AI && documents.useAi()))) {
        WtProofreadingError[] pErrors = document.getParagraphsCache().get(cacheNum).getMatches(nFPara, LoErrorType.GRAMMAR);
        //  Note: unsafe matches are needed to prevent the thread to get into a read lock
        errors.add(pErrors);
      } else {
        errors.add(new WtProofreadingError[0]);
      }
    }
    return document.mergeErrors(errors, nFPara, false);
  }
  
  private String formatText(String orgText, WtProofreadingError[] errors, boolean showSuggestions) throws Throwable {
    if (errors == null || errors.length == 0) {
      return orgText;
    }
    String formatedText = "";
    int lastChar = 0;
    for (WtProofreadingError error : errors) {
      if (lastChar <= error.nErrorStart && error.nErrorStart + error.nErrorLength <= orgText.length()) {
        if (error.nErrorStart > 0 &&  error.nErrorStart <= orgText.length()) {
          formatedText += orgText.substring(lastChar, error.nErrorStart);
        }
        lastChar = error.nErrorStart + error.nErrorLength;
        String suggestions = "";
        if (showSuggestions && error.aSuggestions != null) {
          suggestions += "{";
          for (int i = 0; i < error.aSuggestions.length; i++) {
            if (i > 0) {
              suggestions += "|";
            }
            suggestions += error.aSuggestions[i];
          }
          suggestions += "}";
        }
        formatedText += OPENING_FORMAT_SIGN + orgText.substring(error.nErrorStart, lastChar) + suggestions + CLOSING_FORMAT_SIGN;
      }
    }
    if (lastChar < orgText.length()) {
      formatedText += orgText.substring(lastChar);
    }
    return formatedText;
  }
  
  private void setTextToBox(WtSingleDocument document) {
    try {
      setCursorTextToBox(document);
      resizeContainer();
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    }
  }
  
  private void setColorOfTextBox(WtProofreadingError[] errors) {
    try {
      XPropertySet props = UnoRuntime.queryInterface(XPropertySet.class, xParagraphBox.getModel());
      if (errors == null || errors.length == 0) {
        props.setPropertyValue("TextColor", SystemColor.textInactiveText.getRGB() & ~0xFF000000);
      } else {
        props.setPropertyValue("TextColor", Color.BLUE.getRGB() & ~0xFF000000);
      }
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    }
  }

  private void setColorOfAiBox(String sPara, String sAiResult) {
    try {
      XPropertySet props = UnoRuntime.queryInterface(XPropertySet.class, xAiBox.getModel());
      if (sPara.equals(sAiResult) || WAIT_TEXT.equals(sAiResult)) {
        props.setPropertyValue("TextColor", SystemColor.textInactiveText.getRGB() & ~0xFF000000);
      } else {
        props.setPropertyValue("TextColor", Color.BLUE.getRGB() & ~0xFF000000);
      }
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    }
  }

  private void setAiLabelText(String instruction) {
    try {
      if (instruction == null) {
        instruction = "";
      }
      if (instruction.startsWith(WtAiRemote.CORRECT_INSTRUCTION)) {
        aiLabelText.setText(messages.getString("aiDialogResultLabelGrammar"));
      } else if (instruction.startsWith(WtAiRemote.STYLE_INSTRUCTION)) {
        aiLabelText.setText(messages.getString("aiDialogResultLabelStyle"));
      } else if (instruction.startsWith(WtAiRemote.REFORMULATE_INSTRUCTION)) {
        aiLabelText.setText(messages.getString("aiDialogResultLabelRephrase"));
      } else if (instruction.startsWith(WtAiRemote.EXPAND_INSTRUCTION)) {
        aiLabelText.setText(messages.getString("aiDialogResultLabelExpand"));
      } else {
        aiLabelText.setText(messages.getString("aiDialogResultLabel"));
      }
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    }
  }
  
  private String reconstructAiTextFromCache(TextParagraph tPara, WtSingleDocument document) throws Throwable {
    if (document == null) {
      return "";
    }
    WtDocumentCache docCache = document.getDocumentCache();
    if (docCache == null) {
      return "";
    }
    int nFPara = docCache.getFlatParagraphNumber(tPara);
    String sPara = docCache.getFlatParagraph(nFPara);
    if (sPara == null || sPara.isBlank()) {
      return "";
    }
    WtProofreadingError[] pErrors = document.getAiSuggestionCache().getSafeMatches(nFPara);
    boolean isSuggestion = false;
    if (pErrors == null) {
      pErrors = document.getParagraphsCache().get(WtOfficeTools.CACHE_AI).getSafeMatches(nFPara);
      if (pErrors != null) {
        setAiLabelText(WtAiRemote.CORRECT_INSTRUCTION);
      }
    } else {
      setAiLabelText(WtAiRemote.REFORMULATE_INSTRUCTION);
      isSuggestion = true;
    }
    if(pErrors != null) {
      for (int i = pErrors.length - 1; i >= 0; i--) {
        WtProofreadingError error = pErrors[i];
        String sEnd = error.nErrorStart + error.nErrorLength > sPara.length() - 2 ? "" : sPara.substring(error.nErrorStart + error.nErrorLength);
        if (error.nErrorStart <= sPara.length() && error.aSuggestions.length > 0) {
          sPara = sPara.substring(0, error.nErrorStart) + error.aSuggestions[0] + sEnd;
        }
      }
      int nStart = 0;
      WtProofreadingError[] tmpErrors = new WtProofreadingError[pErrors.length];
      for (int i = 0; i < pErrors.length; i++) {
        WtProofreadingError error = pErrors[i];
        tmpErrors[i] = new WtProofreadingError();
        tmpErrors[i].nErrorStart = error.nErrorStart + nStart;
        tmpErrors[i].nErrorLength = error.aSuggestions[0].length();
        nStart += tmpErrors[i].nErrorLength - error.nErrorLength;
      }
      int[] footnotePos = docCache.getTextParagraphFootnotes(tPara);
      List<Integer> deletedChars = docCache.getTextParagraphDeletedCharacters(tPara);
      sPara = WtSingleCheck.removeFootnotes(sPara, footnotePos, deletedChars, nFPara, docCache.getHiddenCharactersMap());
      if (!isSuggestion && pErrors.length > 0) {
        String formatedText = formatText(sPara, tmpErrors, showSuggestions);
        if (formatedText != null) {
          return formatedText;
        }
      }
      return sPara;
    } else {
      setAiLabelText("");
      return WAIT_TEXT;
    }
  }
  
  public void toggleBackgroundCheckButton() throws Throwable {
    buttonAutoOnWindow.setVisible(documents.isBackgroundCheckOff());
    buttonAutoOffWindow.setVisible(!documents.isBackgroundCheckOff());
  }
  
  /**
   * Set Color of inactive cache 
   * grey
   */
  public void setCacheStatusColorInactive() throws Throwable {
    for (int i = 0; i < WtOfficeTools.NUMBER_CACHE + 2; i++) {
      if (i < WtOfficeTools.CACHE_AI) {
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), CACHE_INACTIVE_COLOR, TEXT_CACHE_LABEL + "(" + i + ")");
      } else if (i == WtOfficeTools.CACHE_AI + 1) {
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), CACHE_INACTIVE_COLOR, AI_CACHE_LABEL);
      } else if (i == WtOfficeTools.CACHE_AI){
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), QUEUE_INACTIVE_COLOR, TEXT_QUEUE_LABEL + ": " + 0);
      } else {
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), QUEUE_INACTIVE_COLOR, AI_QUEUE_LABEL + ": " + 0);
      }
    }
  }
  
  /**
   * Set Color of cache status label
   * * red if cache not filled 
   * * green for full cache
   */
  public void setCacheStatusColor(WtSingleDocument document) throws Throwable {
    if (document == null) {
      WtMessageHandler.printToLogFile("WtSidebarContent: setCacheStatusColor: Error: document is null");
      return;
    }
    WtDocumentCache docCache = document.getDocumentCache();
    if (docCache == null) {
      WtMessageHandler.printToLogFile("WtSidebarContent: setCacheStatusColor: Error: docCache is null");
      return;
    }
    WtLanguageTool lt = documents.getLanguageTool();
    int fullSize = docCache.size();
    int nSingle = 0;
    int nAuto = 0;
    for (int i = 0; i < docCache.size(); i++) {
      if (docCache.isAutomaticGenerated(i, true)) {
        nAuto++;
      } else if (docCache.isSingleParagraph(i)) {
        nSingle++;
      }
    }
    int pSize = 0;
    for (int i = 0; i < WtOfficeTools.NUMBER_CACHE + 2; i++) {
      int size = 100;
      if (i < WtOfficeTools.CACHE_AI || (isAiSupport && i == WtOfficeTools.CACHE_AI + 1)) {
        if (fullSize != 0 && (fullSize != 1 || docCache.getFlatParagraph(0).length() > 0)) {
          if ((i < WtOfficeTools.CACHE_AI && lt.isSortedRuleForIndex(i)) || i == WtOfficeTools.CACHE_AI + 1) {
            if (i == WtOfficeTools.CACHE_AI + 1) {
              pSize = (document.getParagraphsCache().get(i - 1).size() + nAuto);
            } else {
              pSize = (document.getParagraphsCache().get(i).size() + nAuto);
            }
            if (i > 0 && i < WtOfficeTools.CACHE_AI) {
              pSize += nSingle;
            }
            size = getCacheStatusSize(pSize, fullSize);
          }
        }
      } else if (i == WtOfficeTools.CACHE_AI) {
        size = getNumberQueueEntrys(false);
      } else if (isAiSupport && i == WtOfficeTools.CACHE_AI + 2) {
        size = getNumberQueueEntrys(true);
      }
      if (i < WtOfficeTools.CACHE_AI) {
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), getCacheStatusColor(size), 
            TEXT_CACHE_LABEL + "(" + i + "): " + size + "%");
      } else if (isAiSupport && i == WtOfficeTools.CACHE_AI + 1) {
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), getCacheStatusColor(size), 
            AI_CACHE_LABEL + ": " + size + "%");
      } else if (i == WtOfficeTools.CACHE_AI){
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), getQueueStatusColor(size), 
            TEXT_QUEUE_LABEL + ": " + size);
      } else if (isAiSupport && i == WtOfficeTools.CACHE_AI + 2) {
        setCacheStatusColorAndTooltip(xCacheSizeLabel.get(i), getQueueStatusColor(size), 
            AI_QUEUE_LABEL + ": " + size);
      }
    }
  } 
  
  /**
   * get size of cache status in percent
   */
  public static int getCacheStatusSize(int pSize, int fullSize) throws Throwable {
    int size;
    size = (fullSize == 0) ? 0 : (int) (((pSize * 100.) / fullSize) + 0.5);
    if (size < 0) {
      size = 0;
    } else if (size > 100) {
      size = 100;
    }
    return size;
  }

  /**
   * get color (blue to white) of queue status from entry size
   * 0 white
   * 100 blue
   */
  public static Color getQueueStatusColor(int size) throws Throwable {
//    WtMessageHandler.printToLogFile("WtSidebarContent: getQueueStatusColor: size = " + size);
    int rt = 160;
    int gr = 200;
    if (size < 0) {
      size = 0;
    } else if (size > 100) {
      size = 100;
    }
    if (size == 0) {
      return QUEUE_INACTIVE_COLOR;
    } else {
      int r = (int) (rt - (size * rt) / 100.);
      int g = (int) (gr - (size * gr) / 100.);
      int b = 255;
//      WtMessageHandler.printToLogFile("WtSidebarContent: getQueueStatusColor: Color(r/g/b)=" + r + "/" + g + "/" + b);
      return new Color(r, g, b);
    }
  }

  /**
   * get number queue entrys 
   */
  public int getNumberQueueEntrys(boolean isAiQueue) throws Throwable {
    return documents.getNumberOfQueueEntries(isAiQueue);
  }

  /**
   * get color (red to green) of cache status from size (in percent)
   */
  public static Color getCacheStatusColor(int size) throws Throwable {
    if (size < 50) {
      return new Color(120 + (int) (size * 1.6 + 0.5), (int) (size * 4. + 0.5), 0);
    } else {
      return new Color((int) (200 - (size - 50) * 4.), 200 - (int) ((size - 50) * 1.6), 0);
    }
  }

  private void setCacheStatusColorAndTooltip(XControl xCacheSizeLabel, Color color, String tooltipText) throws Throwable {
    try {
      XPropertySet props = UnoRuntime.queryInterface(XPropertySet.class, xCacheSizeLabel.getModel());
      props.setPropertyValue("TextColor", color.getRGB() & ~0xFF000000);
      props.setPropertyValue("BackgroundColor", color.getRGB() & ~0xFF000000);
      props.setPropertyValue("HelpText", tooltipText);
    } catch (Throwable e1) {
      WtMessageHandler.showError(e1);
    }
  }
  
  @Override
  public XAccessible createAccessible(XAccessible a) {
    return UnoRuntime.queryInterface(XAccessible.class, getWindow());
  }

  @Override
  public XWindow getWindow() {
    if (controlContainer == null) {
      throw new DisposedException("", this);
    }
    return UnoRuntime.queryInterface(XWindow.class, controlContainer);
  }

  @Override
  public LayoutSize getHeightForWidth(int width) {
//    int height = parentWindow.getPosSize().Height - CONTAINER_MARGIN_TOP - CONTAINER_MARGIN_BOTTOM;
    Dimension screenSize = Toolkit.getDefaultToolkit().getScreenSize();
    int minHeight = CONTAINER_TOP + 2* MIN_CONTAINER_HEIGHT + 
        3 * CONTAINER_MARGIN_BETWEEN + LABEL_HEIGHT + 2 * BUTTON_CONTAINER_HEIGHT + CONTAINER_MARGIN_BOTTOM ;
    int maxHeight = (int) (0.65 * screenSize.height) - 2 * CONTAINER_MARGIN_BOTTOM;
    return new LayoutSize(minHeight, maxHeight, maxHeight);
//    int height = OverrideButtonTop + BUTTON_WIDTH + CONTAINER_MARGIN_BOTTOM;
//    return new LayoutSize(height, height, height);
  }

  @Override
  public int getMinimalWidth() {
    return MINIMAL_WIDTH;
  }

  
}
