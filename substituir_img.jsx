// =============================================================
//  substituir_img.jsx  —  Compre+ / Simulador de Rebaixa
//  Funções utilitárias chamadas via app.DoJavaScript() do Python
// =============================================================

var layerMap = {};

// ── Indexação de camadas ──────────────────────────────────────
function mapLayers(layers) {
    for (var i = 0; i < layers.length; i++) {
        var l = layers[i];
        layerMap[l.name.toUpperCase()] = l;
        if (l.typename == "LayerSet") {
            mapLayers(l.layers);
        }
    }
}

function initLayerMap() {
    layerMap = {};
    mapLayers(app.activeDocument.layers);
}

function getLayerByAliases(names) {
    for (var i = 0; i < names.length; i++) {
        var key = String(names[i]).toUpperCase();
        if (layerMap[key]) return layerMap[key];
    }
    return null;
}

// ── Geometria ─────────────────────────────────────────────────
function getBoundsPx(layer) {
    var b = layer.bounds;
    return {
        left:   b[0].as("px"),
        top:    b[1].as("px"),
        right:  b[2].as("px"),
        bottom: b[3].as("px")
    };
}

function getWidth(bounds)  { return bounds.right  - bounds.left; }
function getHeight(bounds) { return bounds.bottom - bounds.top;  }

// ── Centralizar e redimensionar layer dentro de uma área ──────
function centerLayerToBounds(layer, targetBounds) {
    var b = getBoundsPx(layer);
    var lw = getWidth(b),  lh = getHeight(b);
    var tw = getWidth(targetBounds), th = getHeight(targetBounds);

    if (lw <= 0 || lh <= 0 || tw <= 0 || th <= 0) return;

    var scale = Math.min((tw / lw) * 100, (th / lh) * 100);
    layer.resize(scale, scale, AnchorPosition.MIDDLECENTER);

    b  = getBoundsPx(layer);
    lw = getWidth(b); lh = getHeight(b);

    var dx = (targetBounds.left + tw / 2) - (b.left + lw / 2);
    var dy = (targetBounds.top  + th / 2) - (b.top  + lh / 2);
    layer.translate(dx, dy);
}

// ── Substituição de conteúdo do Smart Object ──────────────────
function replaceSmartObjectContents(filePath) {
    var idReplace = stringIDToTypeID("placedLayerReplaceContents");
    var desc = new ActionDescriptor();
    desc.putPath(charIDToTypeID("null"), new File(filePath));
    executeAction(idReplace, desc, DialogModes.NO);
}

// ── API pública: trocar imagem em Smart Object ────────────────
function substituirImagemSmartObject(nome_camada, caminho_imagem) {
    try {
        var doc   = app.activeDocument;
        var layer = getLayerByAliases([nome_camada]);

        if (!layer) {
            $.writeln("Camada não encontrada: " + nome_camada);
            return;
        }
        if (layer.kind != LayerKind.SMARTOBJECT) {
            $.writeln("Camada não é Smart Object: " + nome_camada);
            return;
        }

        var arquivo = new File(caminho_imagem);
        if (!arquivo.exists) {
            $.writeln("Arquivo não encontrado: " + caminho_imagem);
            return;
        }

        doc.activeLayer = layer;
        var originalBounds = getBoundsPx(layer);

        replaceSmartObjectContents(caminho_imagem);

        // Após o replace, activeLayer aponta para o layer atualizado
        layer = doc.activeLayer;
        centerLayerToBounds(layer, originalBounds);

    } catch (e) {
        $.writeln("Erro em substituirImagemSmartObject(" + nome_camada + "): " + e.message);
    }
}

// ── API pública: setar texto ──────────────────────────────────
function setTextLayerByAliases(names, text, hideIfEmpty) {
    try {
        var layer = getLayerByAliases(names);
        if (!layer) {
            $.writeln("Camada de texto não encontrada: " + names.join(", "));
            return;
        }
        if (layer.kind != LayerKind.TEXT) {
            $.writeln("Camada não é texto: " + layer.name);
            return;
        }

        layer.textItem.contents = text;

        try {
            layer.visible = hideIfEmpty
                ? String(text).replace(/\s/g, "") !== ""
                : true;
        } catch (e1) {}

    } catch (e) {
        $.writeln("Erro em setTextLayerByAliases: " + e.message);
    }
}

// ── Limpar slots antes de preencher ──────────────────────────
function limparSlots(total) {
    var suffixes = [
        "desc1", "desc2",
        "valor", "preco",
        "ate",   "limite"
    ];

    for (var i = 1; i <= total; i++) {
        for (var j = 0; j < suffixes.length; j++) {
            setTextLayerByAliases(["prod" + i + "_" + suffixes[j]], "", false);
        }
    }
}

// ── Wrapper de histórico ──────────────────────────────────────
function suspenderHistorico(nome, fn) {
    try {
        app.activeDocument.suspendHistory(nome, "fn()");
    } catch (e) {
        fn();
    }
}
