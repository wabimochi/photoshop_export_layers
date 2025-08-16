// Photoshop レイヤー階層PNG出力スクリプト
// 使用方法: Photoshopでファイル > スクリプト > 参照... から実行

#target photoshop

function main() {
    // ドキュメントが開かれているかチェック
    if (app.documents.length === 0) {
        alert("ドキュメントが開かれていません。");
        return;
    }
    
    var doc = app.activeDocument;
    
    // 出力フォルダーを選択
    var outputFolder = Folder.selectDialog("PNG出力フォルダーを選択してください");
    if (!outputFolder) {
        return;
    }
    
    // ドキュメント名でベースフォルダーを作成
    var docName = doc.name.replace(/\.[^\.]+$/, ''); // 拡張子を除去
    var baseFolder = new Folder(outputFolder.fsName + "/" + docName);
    if (!baseFolder.exists) {
        baseFolder.create();
    }
    
    // 現在の状態を保存
    var originalActiveLayer = doc.activeLayer;
    var originalRulerUnits = app.preferences.rulerUnits;
    app.preferences.rulerUnits = Units.PIXELS;
    var originalVisibilityState = getAllLayersVisibility(doc);
    
    try {
        // すべてのレイヤーを非表示にする
        hideAllLayers(doc);
        
        // レイヤー階層を処理
        processLayerSet(doc.layerSets, baseFolder);
        processLayers(doc.artLayers, baseFolder);
        
        alert("PNG出力が完了しました。\n出力先: " + baseFolder.fsName);
        
    } catch (e) {
        alert("エラーが発生しました: " + e.message);
    } finally {
        // 設定を復元
        app.preferences.rulerUnits = originalRulerUnits;
        restoreAllLayersVisibility(doc, originalVisibilityState);
        doc.activeLayer = originalActiveLayer;
    }
}

function processLayerSet(layerSets, parentFolder) {
    for (var i = 0; i < layerSets.length; i++) {
        var layerSet = layerSets[i];
        layerSet.visible = true;
        var setName = makeValidFileName(layerSet.name);
        
        // フォルダーを作成
        var currentFolder = new Folder(parentFolder.fsName + "/" + setName);
        if (!currentFolder.exists) {
            currentFolder.create();
        }

        // 子レイヤーセットを再帰的に処理
        if (layerSet.layerSets.length > 0) {
            processLayerSet(layerSet.layerSets, currentFolder);
        }
        // 子レイヤーを処理（currentFolderに出力）
        if (layerSet.artLayers.length > 0) {
            processLayers(layerSet.artLayers, currentFolder);
        }
    }
}

function processLayers(artLayers, parentFolder) {
    for (var i = 0; i < artLayers.length; i++) {
        var layer = artLayers[i];
        var layerName = makeValidFileName(layer.name);
        
        // レイヤーをPNGとして出力
        exportLayerAsPNG(layer, parentFolder, layerName);
    }
}

function exportLayerAsPNG(layer, folder, fileName) {
    var doc = app.activeDocument;
    
    try {
        // 指定されたレイヤーのみを表示
        layer.visible = true;
        doc.activeLayer = layer;
        
        // PNG出力
        var file = new File(folder.fsName + "/" + fileName + ".png");
        exportToPNG(file);
        
    } catch (e) {
        alert("エラーが発生しました: " + e.message);
    } finally {
        // レイヤーを非表示に戻す
        layer.visible = false;
    }
}

function exportToPNG(file) {
    // 「Web用に保存」のためのオプション Web保存
    var options = new ExportOptionsSaveForWeb();
    // PNGで保存
    options.format = SaveDocumentType.PNG;
    options.includeProfile = true;
    options.optimized = true;
    options.interlaced = false;
    options.PNG8 = false;

    app.activeDocument.exportDocument(file, ExportType.SAVEFORWEB, options);
}

function hideAllLayers(doc) {
    hideLayerSets(doc.layerSets);
    hideArtLayers(doc.artLayers);
}

function hideLayerSets(layerSets) {
    for (var i = 0; i < layerSets.length; i++) {
        layerSets[i].visible = false;
        hideLayerSets(layerSets[i].layerSets);
        hideArtLayers(layerSets[i].artLayers);
    }
}

function hideArtLayers(artLayers) {
    for (var i = 0; i < artLayers.length; i++) {
        artLayers[i].visible = false;
    }
}

function showAllLayers(doc) {
    showLayerSets(doc.layerSets);
    showArtLayers(doc.artLayers);
}

function showLayerSets(layerSets) {
    for (var i = 0; i < layerSets.length; i++) {
        layerSets[i].visible = true;
        showLayerSets(layerSets[i].layerSets);
        showArtLayers(layerSets[i].artLayers);
    }
}

function showArtLayers(artLayers) {
    for (var i = 0; i < artLayers.length; i++) {
        artLayers[i].visible = true;
    }
}

function getAllLayersVisibility(doc) {
    var visibilityState = {
        layerSets: [],
        artLayers: []
    };
    
    // レイヤーセットの表示状態を取得
    getLayerSetsVisibility(doc.layerSets, visibilityState.layerSets);
    
    // アートレイヤーの表示状態を取得
    getArtLayersVisibility(doc.artLayers, visibilityState.artLayers);
    
    return visibilityState;
}

function getLayerSetsVisibility(layerSets, visibilityArray) {
    for (var i = 0; i < layerSets.length; i++) {
        var layerSet = layerSets[i];
        var layerSetState = {
            index: i,
            name: layerSet.name,
            visible: layerSet.visible,
            layerSets: [],
            artLayers: []
        };
        
        // 子レイヤーセットを再帰的に処理
        if (layerSet.layerSets.length > 0) {
            getLayerSetsVisibility(layerSet.layerSets, layerSetState.layerSets);
        }
        
        // 子アートレイヤーを処理
        if (layerSet.artLayers.length > 0) {
            getArtLayersVisibility(layerSet.artLayers, layerSetState.artLayers);
        }
        
        visibilityArray.push(layerSetState);
    }
}

function getArtLayersVisibility(artLayers, visibilityArray) {
    for (var i = 0; i < artLayers.length; i++) {
        var layer = artLayers[i];
        visibilityArray.push({
            index: i,
            name: layer.name,
            visible: layer.visible
        });
    }
}

function restoreAllLayersVisibility(doc, visibilityState) {
    // レイヤーセットの表示状態を復元
    restoreLayerSetsVisibility(doc.layerSets, visibilityState.layerSets);
    
    // アートレイヤーの表示状態を復元
    restoreArtLayersVisibility(doc.artLayers, visibilityState.artLayers);
}

function restoreLayerSetsVisibility(layerSets, visibilityArray) {
    for (var i = 0; i < layerSets.length && i < visibilityArray.length; i++) {
        var layerSet = layerSets[i];
        var layerSetState = visibilityArray[i];
        
        if (layerSetState.index === i && layerSet.name === layerSetState.name) {
            layerSet.visible = layerSetState.visible;
            
            // 子レイヤーセットを再帰的に復元
            if (layerSet.layerSets.length > 0 && layerSetState.layerSets.length > 0) {
                restoreLayerSetsVisibility(layerSet.layerSets, layerSetState.layerSets);
            }
            
            // 子アートレイヤーを復元
            if (layerSet.artLayers.length > 0 && layerSetState.artLayers.length > 0) {
                restoreArtLayersVisibility(layerSet.artLayers, layerSetState.artLayers);
            }
        }
    }
}

function restoreArtLayersVisibility(artLayers, visibilityArray) {
    for (var i = 0; i < artLayers.length && i < visibilityArray.length; i++) {
        var layer = artLayers[i];
        var layerState = visibilityArray[i];
        
        if (layerState.index === i && layer.name === layerState.name) {
            layer.visible = layerState.visible;
        }
    }
}

function makeValidFileName(name) {
    // ファイル名として使用できない文字を置換
    return name.replace(/[\/\\:*?"<>|]/g, "_").replace(/\s+/g, "_");
}

// スクリプト実行
main();