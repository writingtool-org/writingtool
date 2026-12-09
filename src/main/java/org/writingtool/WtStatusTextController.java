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

import org.writingtool.tools.WtMessageHandler;

import com.sun.star.awt.MouseEvent;
import com.sun.star.awt.Point;
import com.sun.star.awt.Rectangle;
import com.sun.star.awt.XGraphics;
import com.sun.star.beans.PropertyValue;
import com.sun.star.frame.FeatureStateEvent;
import com.sun.star.frame.XDispatch;
import com.sun.star.frame.XDispatchProvider;
import com.sun.star.frame.XFrame;
import com.sun.star.frame.XStatusListener;
import com.sun.star.frame.XStatusbarController;
import com.sun.star.lang.EventObject;
import com.sun.star.lang.XComponent;
import com.sun.star.lang.XEventListener;
import com.sun.star.lang.XInitialization;
import com.sun.star.lang.XServiceInfo;
import com.sun.star.lib.uno.helper.WeakBase;
import com.sun.star.ui.XStatusbarItem;
import com.sun.star.uno.AnyConverter;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;
import com.sun.star.util.URL;
import com.sun.star.util.XURLTransformer;
import com.sun.star.util.XUpdatable;

/**
 * Class to set the background color for record text in the status bar via StatusbarController.
 * (trigger paint() method)
 * NOTE: style of item has to be set to: ItemStyle.OWNER_DRAW
 * @since 27.1
 * @author Fred Kruse
 */
public class WtStatusTextController extends WeakBase
    implements XStatusbarController, XStatusListener, XInitialization, XUpdatable, XComponent, XServiceInfo {

  private static final String[] serviceNames = { "com.sun.star.frame.StatusbarController" };
  
  private final XComponentContext ctx;
  private XFrame frame;
  private XStatusbarItem item;      // only in newer LO-Versions
  private String commandURL;
  private XDispatch dispatch;
  private URL url;
  private volatile String text = "";
  
  public WtStatusTextController(XComponentContext ctx) {
    this.ctx = ctx;
  }

  // 1) Read arguments from LibreOffice
  @Override
  public void initialize(Object[] args) {
    for (Object a : args) {
      try {
          PropertyValue pv = (PropertyValue) AnyConverter.toObject(PropertyValue.class, a);
//          WtMessageHandler.printToLogFile("WTStatusTextController: initialize: Name: " + pv.Name);
          switch (pv.Name) {
              case "Frame":         frame = UnoRuntime.queryInterface(XFrame.class, pv.Value); break;
              case "CommandURL":    commandURL = AnyConverter.toString(pv.Value); break;
              case "StatusbarItem": item = UnoRuntime.queryInterface(XStatusbarItem.class, pv.Value); break;
          }
      } catch (Throwable e) { 
        WtMessageHandler.showError(e);
      }
    }
  }

  // 2) At Dispatch registration as Listener
  @Override
  public void update() {
    try {
      XURLTransformer tr = UnoRuntime.queryInterface(XURLTransformer.class,
              ctx.getServiceManager().createInstanceWithContext("com.sun.star.util.URLTransformer", ctx));
      URL[] u = { new URL() };
      u[0].Complete = commandURL;
      tr.parseStrict(u);
      url = u[0];
  
      XDispatchProvider dp = UnoRuntime.queryInterface(XDispatchProvider.class, frame);
      dispatch = dp.queryDispatch(url, "", 0);
      if (dispatch != null) {
        dispatch.addStatusListener(this, url);
      }
//      WtMessageHandler.printToLogFile("WTStatusTextController: update: dispatch " + (dispatch == null ? "==" : "!=") + " null, text = " + text);
    } catch (com.sun.star.uno.Exception e) {
      WtMessageHandler.showError(e);
    }
  }

  // 3) FeatureStateEvent from Dispatch
  @Override
  public void statusChanged(FeatureStateEvent ev) {
    if (ev.FeatureURL.Path.equals(WtProtocolHandler.WT_AI_RECORD) && ev.FeatureURL.Protocol.equals(WtProtocolHandler.WT_PROTOCOL)) {
      text = AnyConverter.isString(ev.State) ? (String) ev.State : "";
//      WtMessageHandler.printToLogFile("WTStatusTextController: statusChanged: item " + (item == null ? "==" : "!=") + " null, text = " + text);
      if (item != null) {
//        WtMessageHandler.printToLogFile("WTStatusTextController: statusChanged: item.style " + item.getStyle());
        item.setText(text);
        item.repaint();   // triggers paint()
      }
    }
  }

  // 4) Paint with own colors
  @Override
  public void paint(XGraphics g, Rectangle r, int style) {
//    WtMessageHandler.printToLogFile("WTStatusTextController: paint: text=" + text);
    g.setFillColor(0xFF0000);
    g.setLineColor(0xFF0000);
    g.drawRect(r.X, r.Y, r.Width, r.Height);
//    g.setTextColor(0xFFFFFF);
//    g.setTextFillColor(0xFF0000);
    g.drawText((short) (r.X + 40), (short) (r.Y + 4), text);
  }
  
  @Override
  public void disposing(EventObject e) { }          // XStatusListener

  @Override
  public void dispose() {                           // XComponent
    if (dispatch != null && url != null) {
      dispatch.removeStatusListener(this, url);
    }
  }
  
  @Override public void addEventListener(XEventListener l) { }

  @Override public void removeEventListener(XEventListener l) { }
  
  // all other XStatusbarController-methods: leave empty or return false
  @Override public boolean mouseButtonDown(MouseEvent e) { return false; }
  @Override public boolean mouseMove(MouseEvent e) { return false; }
  @Override public boolean mouseButtonUp(MouseEvent e) { return false; }
  @Override public void command(Point p, int cmd, boolean mouse, Object data) { }
  @Override public void click(Point p) { }
  @Override public void doubleClick(Point p) { }

  @Override
  public String getImplementationName() {
    return WtStatusTextController.class.getName();
  }
  
  @Override
  public String[] getSupportedServiceNames() {
    return getServiceNames();
  }

  public static String[] getServiceNames() {
    return serviceNames;
  }

  @Override
  public boolean supportsService(String service) {
    for (int i = 0; i < serviceNames.length; i++) {
      if (service.equals(serviceNames[i])) {
        return true;
      }
    }
    return false;
  }

}
