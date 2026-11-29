package kr.photoledger;

import android.app.Activity;
import android.content.ClipData;
import android.content.ContentValues;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.content.pm.ResolveInfo;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import androidx.core.content.FileProvider;
import androidx.webkit.WebViewAssetLoader;

import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStream;

/** docs/ 의 웹 화면을 그대로 보여주는 껍데기 앱. 카메라 촬영 + 메일/공유만 안드로이드 기능을 사용한다. */
public class MainActivity extends Activity {
    static final String VERSION = "1.3";
    private static final String XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    private WebView web;
    private ValueCallback<Uri[]> chooserCb;
    private Uri camUri;
    private volatile boolean fresh;

    /** 다운로드 폴더에 사본 저장 (안드로이드 10 이상). 성공 여부 반환 */
    private boolean saveToDownloads(String name, byte[] bytes) {
        if (Build.VERSION.SDK_INT < 29) return false;
        try {
            ContentValues v = new ContentValues();
            v.put(MediaStore.MediaColumns.DISPLAY_NAME, name);
            v.put(MediaStore.MediaColumns.MIME_TYPE, XLSX);
            v.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS);
            Uri u = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
            if (u == null) return false;
            OutputStream os = getContentResolver().openOutputStream(u);
            os.write(bytes);
            os.close();
            return true;
        } catch (Exception e) {
            return false;
        }
    }

    /** 엑셀을 (1) 다운로드 폴더에 저장하고 (2) 메일/공유 화면을 연다. 결과 설명 문자열을 화면에 돌려준다. */
    private String deliver(String base64, String fileName, String email, String subject, String body, boolean mail) {
        try {
            byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
            String koName = fileName.replaceAll("[\\\\/:*?\"<>|]", "_");
            boolean saved = saveToDownloads(koName, bytes);
            // 첨부용 사본은 영문/숫자 파일명으로 (일부 메일 앱이 한글 파일명 첨부를 못 읽는 문제 방지)
            String ascii = fileName.replaceAll("[^A-Za-z0-9._-]+", "_").replaceAll("^_+", "");
            ascii = "PhotoLedger_" + ascii;
            File dir = new File(getCacheDir(), "out");
            dir.mkdirs();
            File f = new File(dir, ascii);
            FileOutputStream o = new FileOutputStream(f);
            o.write(bytes);
            o.close();
            final Uri uri = FileProvider.getUriForFile(this, getPackageName() + ".fileprovider", f);
            final Intent i = new Intent(Intent.ACTION_SEND);
            i.setType(XLSX);
            if (mail) {
                i.putExtra(Intent.EXTRA_EMAIL, new String[]{email});
                i.putExtra(Intent.EXTRA_SUBJECT, subject);
                i.putExtra(Intent.EXTRA_TEXT, body);
            }
            i.putExtra(Intent.EXTRA_STREAM, uri);
            i.setClipData(ClipData.newRawUri(ascii, uri));          // 첨부 파일 읽기 권한 전달에 필수
            i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            for (ResolveInfo ri : getPackageManager().queryIntentActivities(i, PackageManager.MATCH_DEFAULT_ONLY)) {
                grantUriPermission(ri.activityInfo.packageName, uri, Intent.FLAG_GRANT_READ_URI_PERMISSION);
            }
            final String title = mail ? "메일 앱 선택" : "공유할 앱 선택";
            runOnUiThread(() -> startActivity(Intent.createChooser(i, title)));
            return "파일 " + bytes.length / 1024 + "KB, " + (saved ? "다운로드 폴더에 저장됨(" + koName + ")" : "다운로드 폴더 저장 안 됨")
                    + ", 첨부명 " + ascii;
        } catch (Exception e) {
            return "오류: " + e;
        }
    }

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        fresh = (b == null);
        if (fresh) {   // 새로 실행: 이전 작업의 임시 파일 삭제
            File[] old = new File(getCacheDir(), "out").listFiles();
            if (old != null) for (File x : old) x.delete();
        }
        web = new WebView(this);
        setContentView(web);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(true);   // 카메라가 저장한 content:// 사진을 화면에서 읽기 위해 필요

        final WebViewAssetLoader loader = new WebViewAssetLoader.Builder()
                .addPathHandler("/assets/", new WebViewAssetLoader.AssetsPathHandler(this)).build();
        web.setWebViewClient(new WebViewClient() {
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView v, WebResourceRequest r) {
                return loader.shouldInterceptRequest(r.getUrl());
            }
        });
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView w, ValueCallback<Uri[]> cb, FileChooserParams p) {
                if (chooserCb != null) chooserCb.onReceiveValue(null);
                chooserCb = cb;
                try {
                    if (p.isCaptureEnabled()) {               // 📷 사진 촬영
                        File dir = new File(getCacheDir(), "out");
                        dir.mkdirs();
                        File f = File.createTempFile("cap", ".jpg", dir);
                        camUri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + ".fileprovider", f);
                        Intent i = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
                        i.putExtra(MediaStore.EXTRA_OUTPUT, camUri);
                        i.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);
                        startActivityForResult(i, 1);
                    } else {                                   // 🖼 앨범
                        startActivityForResult(p.createIntent(), 2);
                    }
                } catch (Exception e) {
                    chooserCb.onReceiveValue(null);
                    chooserCb = null;
                    Toast.makeText(MainActivity.this, "카메라를 열 수 없습니다", Toast.LENGTH_LONG).show();
                    return false;
                }
                return true;
            }
        });
        web.addJavascriptInterface(new Object() {
            @JavascriptInterface
            public String version() { return VERSION; }

            @JavascriptInterface
            public String sendExcel(String base64, String fileName, String email, String subject, String body) {
                return deliver(base64, fileName, email, subject, body, true);
            }

            /** 앱을 새로 실행했을 때만 true (카메라 등으로 잠시 종료됐다 복귀한 경우는 false) */
            @JavascriptInterface
            public boolean isFresh() { boolean f = fresh; fresh = false; return f; }

            @JavascriptInterface
            public String shareExcel(String base64, String fileName) {
                return deliver(base64, fileName, null, null, null, false);
            }
        }, "AndroidBridge");
        web.loadUrl("https://appassets.androidplatform.net/assets/index.html");
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (chooserCb == null) return;
        Uri[] r = null;
        if (res == RESULT_OK) {
            r = (req == 1) ? new Uri[]{camUri} : WebChromeClient.FileChooserParams.parseResult(res, data);
        }
        chooserCb.onReceiveValue(r);
        chooserCb = null;
    }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) web.goBack(); else super.onBackPressed();
    }
}
