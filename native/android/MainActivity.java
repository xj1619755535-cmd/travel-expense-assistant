package com.yt.travelexpense;

import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.widget.Toast;

import com.getcapacitor.BridgeActivity;

import java.io.OutputStream;

public class MainActivity extends BridgeActivity {
    private static final int SAVE_WORKBOOK_REQUEST = 4817;
    private static final String XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    private final Handler mainHandler = new Handler(Looper.getMainLooper());
    private byte[] pendingWorkbook;
    private volatile boolean isHomePage = true;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getBridge().getWebView().addJavascriptInterface(new WorkbookBridge(), "TravelExpenseAndroid");
    }

    @Override
    public void onBackPressed() {
        if (!isHomePage) {
            getBridge().getWebView().evaluateJavascript(
                "window.dispatchEvent(new Event('nativeback'))", null);
            return;
        }
        super.onBackPressed();
    }

    private final class WorkbookBridge {
        @JavascriptInterface
        public void setCurrentPage(String page) {
            isHomePage = "home".equals(page);
        }

        @JavascriptInterface
        public void saveWorkbook(String fileName, String base64Data) {
            mainHandler.post(() -> {
                try {
                    pendingWorkbook = Base64.decode(base64Data, Base64.DEFAULT);
                    Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
                    intent.addCategory(Intent.CATEGORY_OPENABLE);
                    intent.setType(XLSX_MIME);
                    intent.putExtra(Intent.EXTRA_TITLE, fileName);
                    startActivityForResult(intent, SAVE_WORKBOOK_REQUEST);
                } catch (Exception error) {
                    pendingWorkbook = null;
                    Toast.makeText(MainActivity.this, "无法打开保存位置", Toast.LENGTH_LONG).show();
                }
            });
        }
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode != SAVE_WORKBOOK_REQUEST) return;

        if (resultCode != RESULT_OK || data == null || data.getData() == null || pendingWorkbook == null) {
            pendingWorkbook = null;
            return;
        }

        Uri destination = data.getData();
        byte[] content = pendingWorkbook;
        pendingWorkbook = null;
        new Thread(() -> {
            try (OutputStream output = getContentResolver().openOutputStream(destination)) {
                if (output == null) throw new IllegalStateException("保存位置不可用");
                output.write(content);
                output.flush();
                mainHandler.post(() -> Toast.makeText(MainActivity.this, "报销表已保存", Toast.LENGTH_LONG).show());
            } catch (Exception error) {
                mainHandler.post(() -> Toast.makeText(MainActivity.this, "保存失败，请重新导出", Toast.LENGTH_LONG).show());
            }
        }).start();
    }
}

