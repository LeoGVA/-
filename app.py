from flask import Flask, render_template, request, redirect, url_for, Response # type: ignore
from werkzeug.utils import secure_filename # type: ignore
from docx import Document # type: ignore
from docx.shared import RGBColor # type: ignore
import os
import html
import json
import urllib.parse

app = Flask(__name__)
# UPLOAD_FOLDERはファイル保存場所、ALLOWED_EXTENSIONSは許可する拡張子
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['ALLOWED_EXTENSIONS'] = {'docx'}

# --- [変更点] Arch LinuxロゴのSVG Data URIに更新 ---
# Arch Linuxのロゴ (青い斜線とArchテキスト)
ARCH_LINUX_LOGO_SVG = """
<svg xmlns="https://cdn.icon-icons.com/icons2/2108/PNG/512/archlinux_icon_130988.png" viewBox="0 0 100 100">
    <!-- 背景は透明 -->
    <rect width="100" height="100" fill="none"/> 
    <!-- Archの青 #1793d1 の斜線 -->
    <rect x="15" y="30" width="70" height="10" fill="#1793d1" transform="rotate(-15 50 50)"/>
    <rect x="15" y="60" width="70" height="10" fill="#1793d1" transform="rotate(-15 50 50)"/>
    <!-- Archテキスト -->
    <text x="50" y="58" font-family="sans-serif" font-size="25" font-weight="bold" fill="#1793d1" text-anchor="middle">Arch</text>
</svg>
"""
FAVICON_SVG_DATA_URI = "data:image/svg+xml," + urllib.parse.quote(ARCH_LINUX_LOGO_SVG)
# --------------------------------------------------

def allowed_file(filename):
    """ファイル名が許可された拡張子(.docx)を持つかチェックする"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

def extract_quiz_structure(file_path):
    """
    Wordファイルから赤字のテキストを抽出し、問題の構造化データ（JSON形式）を生成する。
    """
    doc = Document(file_path)
    quiz_structure = [] # 問題の構造を保持するリスト (例: [[{type: 'text', value: '...'}, {type: 'blank', correct: '...'}], [...]])
    answers = [] # 正解リスト (空欄の数と一致)
    
    for para in doc.paragraphs:
        para_parts = []
        red_buffer = ''
        is_red = False
        
        # 1. パラグラフ内のテキストを処理し、赤字部分を分離
        for run in para.runs:
            text = run.text
            color = run.font.color.rgb if run.font.color else None

            if color == RGBColor(255, 0, 0):
                # 赤字の場合、バッファに追加
                red_buffer += text
                is_red = True
            else:
                if is_red and red_buffer:
                    # 赤字バッファが溜まっている場合、それを空欄として構造に追加
                    para_parts.append({'type': 'blank', 'correct': red_buffer})
                    answers.append(red_buffer)
                    red_buffer = ''
                    is_red = False
                
                # 赤字でないテキストを構造に追加
                if text:
                    para_parts.append({'type': 'text', 'value': text})

        # 2. パラグラフの末尾に赤字バッファが残っている場合
        if is_red and red_buffer:
            para_parts.append({'type': 'blank', 'correct': red_buffer})
            answers.append(red_buffer)

        # 3. パラグラフ全体を quiz_structure に追加 (テキスト部分が空でなければ)
        if para_parts:
            quiz_structure.append(para_parts)

    return quiz_structure, answers

def render_quiz_html_from_structure(quiz_data_structure):
    """構造化データから空欄補充用のHTMLを生成する"""
    full_content = []
    blank_index = 0
    
    for para_parts in quiz_data_structure:
        para_html = []
        for part in para_parts:
            if part['type'] == 'text':
                para_html.append(html.escape(part['value']))
            elif part['type'] == 'blank':
                correct_answer = html.escape(part['correct'])
                # data-correct属性に正解を保持
                # Python f-stringを使用
                input_html = f'''
                    <input type="text" id="input-{blank_index}"
                           data-correct="{correct_answer}"
                           oninput="checkAnswer({blank_index}, '{correct_answer}')">
                    <span class="blank-number">({blank_index + 1})</span>
                '''
                para_html.append(input_html)
                blank_index += 1
        full_content.append(''.join(para_html))
        
    return full_content

# HTMLページ全体の生成
def generate_quiz_html(quiz_data_structure, answers, filename):
    """抽出されたコンテンツから、視認性の高いクイズ画面HTMLを生成する"""
    
    content_blocks = render_quiz_html_from_structure(quiz_data_structure)
    
    # 構造化データと正解リストをJSONとしてJavaScript変数に埋め込む
    quiz_structure_json = json.dumps(quiz_data_structure, ensure_ascii=False)
    
    html_content = """
    <!DOCTYPE html>
    <html lang="ja">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>空欄補充問題 - """ + html.escape(filename) + """</title>
        <style>
            /* CSSスタイル */
            body { 
                font-family: 'Inter', sans-serif; 
                padding: 40px 20px; 
                background-color: #f4f7f9;
                color: #333;
                line-height: 1.8;
                max-width: 900px; 
                margin: 0 auto; 
            }
            h1 { 
                font-size: 2em; 
                color: #1a202c; 
                border-bottom: 3px solid #007bff; 
                padding-bottom: 10px;
                margin-bottom: 10px;
            }
            .filename-display {
                color: #555;
                font-size: 1em;
                margin-bottom: 30px;
                display: block;
                font-weight: 500;
            }
            p {
                margin-bottom: 25px;
                font-size: 1.1em;
                text-align: justify;
                padding-left: 10px;
            }
            
            input[type="text"] {
                padding: 6px 10px;
                margin: 0 4px;
                min-width: 200px;
                max-width: 600px;
                height: 35px; 
                box-sizing: border-box; 
                font-size: 1em;
                border: 1px solid #ccc;
                border-radius: 4px;
                /* --- アニメーション追加: 色変化をスムーズに --- */
                transition: background-color 0.3s ease-out, border-color 0.3s ease-out, box-shadow 0.3s ease-out;
                /* ------------------------------------------ */
                font-weight: 500;
                box-shadow: 0 1px 2px rgba(0,0,0,0.05) inset;
                display: inline-block;
            }
            
            input[type="text"]:focus {
                border-color: #007bff;
                outline: none;
                box-shadow: 0 0 0 3px rgba(0, 123, 255, 0.2);
            }

            .correct { 
                background-color: #e6ffed !important; 
                border-color: #38a169 !important; 
            }
            .incorrect { 
                background-color: #ffebeb !important; 
                border-color: #e53e3e !important; 
            }

            .answer-mode {
                background-color: #fff8e1 !important; 
                border-color: #ff9800 !important; 
                color: #d97706 !important; 
                pointer-events: none; 
            }

            .blank-number {
                font-size: 0.8em;
                color: #007bff;
                margin-left: 4px;
                font-weight: bold;
                vertical-align: top;
            }

            .button-container {
                display: flex;
                justify-content: center;
                gap: 20px;
                margin-top: 30px;
                margin-bottom: 50px;
            }

            .action-button {
                display: inline-block;
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                cursor: pointer;
                font-size: 1.1em;
                font-weight: 700;
                /* --- アニメーション追加: ボタンにスムーズな動き --- */
                transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
                /* ------------------------------------------ */
                min-width: 180px;
            }
            /* 統合された終了ボタン */
            #exit-quiz-button {
                background-color: #10b981; 
            }
            #exit-quiz-button:hover {
                background-color: #0c8a60;
                transform: translateY(-2px);
                box-shadow: 0 6px 12px rgba(16, 185, 129, 0.4);
            }
            #exit-quiz-button:active {
                transform: translateY(0);
                box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1);
            }
            
            /* --- モーダルのアニメーション用CSS --- */
            @keyframes scaleUp {
                from { transform: scale(0.95); opacity: 0; }
                to { transform: scale(1); opacity: 1; }
            }

            .modal-overlay {
                position: fixed;
                top: 0;
                left: 0;
                width: 100%;
                height: 100%;
                background: rgba(0, 0, 0, 0.6);
                display: flex;
                justify-content: center;
                align-items: center;
                z-index: 1000;
                opacity: 0;
                visibility: hidden;
                transition: opacity 0.3s ease-out, visibility 0.3s ease-out;
            }
            .modal-overlay.visible {
                opacity: 1;
                visibility: visible;
            }
            .modal-content {
                background: white;
                padding: 30px;
                border-radius: 10px;
                box-shadow: 0 10px 30px rgba(0, 0, 0, 0.4);
                text-align: center;
                max-width: 450px;
                width: 90%;
                /* アニメーション適用 */
                animation: scaleUp 0.3s ease-out forwards;
            }
            /* ------------------------------------ */
            
            .modal-content h2 {
                color: #007bff;
                margin-top: 0;
                border-bottom: 2px solid #007bff;
                padding-bottom: 10px;
                margin-bottom: 20px;
            }
            .modal-content p {
                font-size: 1.1em;
                margin-bottom: 15px;
            }
            /* 新しいモーダルボタンのスタイル */
            #modal-buttons {
                display: flex;
                flex-direction: column;
                gap: 10px;
                margin-top: 20px;
            }
            .modal-action-button {
                border: none;
                padding: 10px 25px;
                border-radius: 5px;
                cursor: pointer;
                font-weight: bold;
                transition: all 0.2s ease; /* モーダルボタンにもトランジション */
                font-size: 1em;
            }
            #save-button {
                background-color: #007bff;
                color: white;
            }
            #save-button:hover {
                background-color: #0056b3;
                transform: scale(1.02);
            }
            #discard-button {
                background-color: #f8f9fa;
                color: #dc3545;
                border: 2px solid #dc3545;
            }
            #discard-button:hover {
                background-color: #e9ecef;
                transform: scale(1.02);
            }
            #cancel-button {
                background-color: #6c757d;
                color: white;
            }
            #cancel-button:hover {
                background-color: #5a6268;
                transform: scale(1.02);
            }
        </style>
        <script>
            // localStorageキーを定義
            const HISTORY_KEY = 'quiz_history';
            
            // 新規追加: サーバーから渡された問題の構造データ (JSON形式)
            const QUIZ_STRUCTURE = """ + quiz_structure_json + """; 
            
            // 採点結果を一時的に保持する変数
            let currentQuizResult = null; 

            /**
             * 入力内容をチェックし、正誤に応じて入力欄の色を変更する。
             */
            function checkAnswer(index, correct) {
                const input = document.getElementById('input-' + index);
                const value = input.value.trim();
                
                // answer-modeで上書きされていないかチェック
                if (input.classList.contains('answer-mode')) {
                    // ヒント表示モードなら何もしない
                    return; 
                }

                input.className = '';

                if (value === '') {
                    
                } else if (value === correct) {
                    input.className = 'correct';
                } else {
                    input.className = 'incorrect';
                }
            }
            
            /**
             * 採点結果を計算し、グローバル変数に保存する
             * 未回答の問題があっても、ここで採点し、結果を返します。
             */
            function calculateResult() {
                const inputs = document.querySelectorAll('input[type="text"]');
                const totalCount = inputs.length;
                let correctCount = 0;
                let unansweredCount = 0;
                let hintUsedCount = 0; 
                const errors = [];
                const filename = document.getElementById('quiz-data').getAttribute('data-filename');

                let userInputs = [];
                
                inputs.forEach((input, index) => {
                    const correct = input.getAttribute('data-correct');
                    const valueTrimmed = input.value.trim();
                    const questionNumber = index + 1;

                    userInputs.push(input.value); 
                    
                    const isAnswerMode = input.classList.contains('answer-mode');

                    if (isAnswerMode) {
                        // ヒント表示モードの場合、不正解（ヒント利用）としてカウント
                        hintUsedCount++;
                        errors.push({
                            index: questionNumber, 
                            userAnswer: 'ヒント表示', // 'ヒント表示'を特殊な解答として記録
                            correct: correct
                        });
                    } else if (valueTrimmed === '') {
                        // 未回答の場合
                        unansweredCount++;
                        errors.push({
                            index: questionNumber, 
                            userAnswer: '', // 空白を解答として記録
                            correct: correct
                        });
                    } else if (valueTrimmed === correct) {
                        // 正解の場合
                        correctCount++;
                    } else {
                        // 不正解の場合
                        errors.push({
                            index: questionNumber, 
                            userAnswer: valueTrimmed,
                            correct: correct
                        });
                    }
                });
                
                // 結果をグローバル変数に保存
                currentQuizResult = {
                    filename: filename,
                    timestamp: new Date().toISOString(),
                    totalCount: totalCount,
                    correctCount: correctCount,
                    unansweredCount: unansweredCount,
                    hintUsedCount: hintUsedCount, 
                    // errorsリストには、不正解、未回答、ヒント利用の全てが含まれる
                    errors: errors, 
                    quizStructure: QUIZ_STRUCTURE, 
                    userInputs: userInputs
                };

                return currentQuizResult;
            }

            /**
             * 履歴をlocalStorageに保存する (記録ボタン機能)
             */
            function saveHistory(record) {
                try {
                    let history = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]');
                    history.push(record);
                    if (history.length > 20) {
                        history = history.slice(history.length - 20); // 古いものを削除
                    }
                    localStorage.setItem(HISTORY_KEY, JSON.stringify(history));
                    return true;
                } catch (e) {
                    console.error("Failed to save history to localStorage:", e);
                    return false;
                }
            }
            
            /**
             * 統合された「終了」ボタンのクリックハンドラ
             * 未回答があっても、常に採点し、結果表示モーダルを表示します。
             */
            function handleExitQuiz() {
                const result = calculateResult();
                // 未回答の有無に関わらずモーダルを表示
                showScoreModal(result);
            }

            /**
             * スコアを表示し、保存選択ボタンを持つモーダルを表示する
             */
            function showScoreModal(result) {
                const modal = document.getElementById('result-modal-overlay');
                const { correctCount, totalCount, unansweredCount, hintUsedCount } = result;

                // スコア表示部分
                const message = 
                    '<p style="font-size: 1.2em; font-weight: bold; color: #1a202c;">正解問題数 / 合計問題数</p>' +
                    '<p style="font-size: 1.5em; font-weight: bold; color: #10b981;">' + correctCount + ' / ' + totalCount + '</p>' +
                    // 未回答の問題数を明確に表示
                    '<p style="color: #ff9800;">未回答: ' + unansweredCount + ' 問</p>' +
                    '<p style="color: #e53e3e; font-weight: 500;">ヒント利用 (不正解): ' + hintUsedCount + ' 問</p>';
                
                document.getElementById('modal-message').innerHTML = message;
                
                // ボタンのイベントリスナーを設定
                const saveButton = document.getElementById('save-button');
                const discardButton = document.getElementById('discard-button');
                const cancelButton = document.getElementById('cancel-button');
                
                // **重要なポイント: イベントリスナーの重複を防ぐため、一度削除してから再設定**
                const oldSave = saveButton.cloneNode(true);
                const oldDiscard = discardButton.cloneNode(true);
                const oldCancel = cancelButton.cloneNode(true);

                saveButton.parentNode.replaceChild(oldSave, saveButton);
                discardButton.parentNode.replaceChild(oldDiscard, discardButton);
                cancelButton.parentNode.replaceChild(oldCancel, cancelButton);
                
                const newSaveButton = document.getElementById('save-button');
                const newDiscardButton = document.getElementById('discard-button');
                const newCancelButton = document.getElementById('cancel-button');

                // 「保存（履歴に加える）」
                newSaveButton.addEventListener('click', () => {
                    const success = saveHistory(currentQuizResult);
                    if (success) {
                        window.location.href = '/'; // ファイル選択画面に戻る
                    } else {
                        // モーダルを使っているため、alertは避けるべきだが、ここではエラー通知として一時的に使用
                        alert("履歴の保存に失敗しました。ファイル選択画面に戻ります。"); 
                        window.location.href = '/'; 
                    }
                });

                // 「保存しない（ファイル選択に戻る）」
                newDiscardButton.addEventListener('click', () => {
                    window.location.href = '/'; // ファイル選択画面に戻る
                });

                // 「キャンセル」（モーダルを閉じる）
                newCancelButton.addEventListener('click', () => {
                    closeResultModal();
                });

                modal.classList.add('visible');
            }

            /**
             * モーダルを閉じる
             */
            function closeResultModal() {
                document.getElementById('result-modal-overlay').classList.remove('visible');
            }

            document.addEventListener('DOMContentLoaded', () => {
                let i = 0;
                while (true) {
                    const input = document.getElementById('input-' + i);
                    
                    if (!input) break;
                    
                    const correct = input.getAttribute('data-correct');
                    
                    // Enterキーで正解を表示するロジック
                    input.addEventListener('keydown', function (event) {
                        if (event.key === 'Enter' && this.value.trim() === '' && !this.classList.contains('answer-mode')) {
                            this.value = correct;
                            this.className = 'answer-mode'; 
                            // 幅を正解の文字数に応じて調整
                            const correctLength = correct.length;
                            const widthEstimate = correctLength * 1.1 + 2; 
                            this.style.width = Math.min(Math.max(widthEstimate * 15, 200), 600) + 'px';
                            event.preventDefault();
                        }
                    });
                    
                    // 初期幅の調整
                    const correctLength = correct.length;
                    const widthEstimate = correctLength * 1.1 + 2; 
                    input.style.width = Math.min(Math.max(widthEstimate * 15, 200), 600) + 'px';
                    
                    i++; 
                }

                const exitButton = document.getElementById('exit-quiz-button');
                if (exitButton) {
                    exitButton.addEventListener('click', handleExitQuiz);
                }
            });
        </script>
    </head>
    <body>
        <div id="quiz-data" data-filename=\"""" + html.escape(filename) + """\"></div> <!-- ファイル名をJSに渡すための隠し要素 -->
        <h1>空欄補充問題</h1>
        <span class="filename-display">ファイル名: """ + html.escape(filename) + """</span>
        <p style="font-size: 0.9em; color: #555; background-color: #eef2f7; padding: 10px; border-radius: 8px; border-left: 4px solid #007bff;">
            **ヒント:** 入力欄が空の状態で**Enterキー**を押すと、正解が薄いオレンジ色で表示されます。**ヒント利用は不正解として記録されます。**
        </p>
        <div id="quiz-content"> <!-- 問題文全体をこのDIVで囲む -->
    """

    for block in content_blocks:
        html_content += f"<p>{block}</p>"

    html_content += """
        </div> <!-- /div#quiz-content -->

        <p style="margin-top: 50px; font-size: 0.9em; color: #777; text-align: center;">
            — クイズの終わり —
        </p>
        <div class="button-container">
            <!-- 統合された終了ボタン -->
            <button id="exit-quiz-button" class="action-button">終了</button>
        </div>
        
        <!-- 結果表示＆保存選択モーダル -->
        <div id="result-modal-overlay" class="modal-overlay">
            <div class="modal-content">
                <h2>クイズの結果</h2>
                <div id="modal-message">
                    <!-- スコアがここに入る -->
                </div>
                <div id="modal-buttons">
                    <button id="save-button" class="modal-action-button">保存（履歴に加える）</button>
                    <button id="discard-button" class="modal-action-button">保存しない（ファイル選択に戻る）</button>
                    <button id="cancel-button" class="modal-action-button" style="background-color: #f4f7f9; color: #333; border: 1px solid #ccc;">キャンセル</button>
                </div>
            </div>
        </div>

    </body></html>
    """
    return html_content

# 新規追加: 復習画面のHTMLを生成する
def generate_review_html(filename, structure_json, user_inputs_json, timestamp):
    """構造化データとユーザー解答を埋め込んだ復習用HTMLを生成する"""
    
    # 構造化データとユーザー解答のJSON文字列をURLエンコード
    structure_encoded = urllib.parse.quote_plus(structure_json)
    user_inputs_encoded = urllib.parse.quote_plus(user_inputs_json)
    
    # HTMLのテンプレートリテラル (JSで再構築)
    return f"""
    <!DOCTYPE html>
    <html lang="ja">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>復習 - {html.escape(filename)}</title>
        <style>
            /* CSSスタイルをここにコピー（復習画面専用） */
            body {{ 
                font-family: 'Inter', sans-serif; 
                padding: 40px 20px; 
                background-color: #f4f7f9;
                color: #333;
                line-height: 1.8;
                max-width: 900px; 
                margin: 0 auto; 
            }}
            h1 {{ 
                font-size: 2em; 
                color: #1a202c; 
                border-bottom: 3px solid #10b981; 
                padding-bottom: 10px;
                margin-bottom: 10px;
            }}
            .filename-display {{
                color: #555;
                font-size: 1em;
                margin-bottom: 10px;
                display: block;
                font-weight: 500;
            }}
            .review-info {{
                font-size: 0.9em;
                color: #777;
                margin-bottom: 30px;
            }}
            p {{
                margin-bottom: 25px;
                font-size: 1.1em;
                text-align: justify;
                padding-left: 10px;
            }}
            
            /* 復習用の解答表示スタイル - トランジションは不要 */
            .review-answer-correct {{
                background-color: #e6ffed; /* Light Green */
                border: 1px solid #38a169;
                padding: 3px 6px;
                border-radius: 4px;
                color: #0c8a60; /* Darker Green Text */
                font-weight: bold;
                display: inline-block;
            }}
            /* 不正解とヒント利用 */
            .review-answer-incorrect {{
                background-color: #ffebeb; /* Light Red */
                border: 1px solid #e53e3e;
                padding: 3px 6px;
                border-radius: 4px;
                color: #c53030; /* Darker Red Text */
                font-weight: bold;
                display: inline-block;
            }}
            /* 未回答 */
            .review-answer-unanswered {{
                background-color: #f7fafc; /* Light Gray */
                border: 1px dashed #a0aec0; /* 点線で空欄であることを強調 */
                padding: 3px 6px;
                border-radius: 4px;
                color: #4a5568; /* Gray Text */
                font-weight: bold;
                display: inline-block;
            }}
            .blank-number {{
                font-size: 0.8em;
                color: #007bff;
                margin-left: 4px;
                font-weight: bold;
                vertical-align: top;
            }}
            /* 元のinputタグは復習画面では生成されない */

            .button-container {{
                display: flex;
                justify-content: center;
                gap: 20px;
                margin-top: 30px;
                margin-bottom: 50px;
            }}
            .action-button {{
                display: inline-block;
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                cursor: pointer;
                font-size: 1.1em;
                font-weight: 700;
                /* --- アニメーション追加: ボタンにスムーズな動き --- */
                transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
                /* ------------------------------------------ */
                min-width: 180px;
                background-color: #6c757d; 
            }}
            .action-button:hover {{
                transform: translateY(-2px);
                box-shadow: 0 6px 12px rgba(0, 0, 0, 0.1);
                background-color: #5a6268;
            }}
            .action-button:active {{
                transform: translateY(0);
                box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1);
            }}
        </style>
        <script>
            // Pythonから渡されたJSONデータ (URLエンコードされた文字列)
            const STRUCTURE_JSON = '{structure_encoded}';
            const USER_INPUTS_JSON = '{user_inputs_encoded}';
            
            // HTMLエスケープされた文字列をアンエスケープするヘルパー関数
            function htmlUnescape(str) {{
                return str.replace(/&amp;/g, '&')
                          .replace(/&lt;/g, '<')
                          .replace(/&gt;/g, '>')
                          .replace(/&quot;/g, '"')
                          .replace(/&#39;/g, "'");
            }}
            
            // html.escape のポリフィル
            function htmlEscape(str) {{
                if (typeof str !== 'string') return str;
                return str.replace(/&/g, '&amp;')
                          .replace(/</g, '&lt;')
                          .replace(/>/g, '&gt;')
                          .replace(/"/g, '&quot;')
                          .replace(/'/g, '&#39;');
            }}


            document.addEventListener('DOMContentLoaded', () => {{
                let quizStructure;
                let userInputs;
                
                try {{
                    // 1. POSTデータに含まれるURLエンコードされたJSON文字列をデコードし、パース
                    const decodedStructure = decodeURIComponent(STRUCTURE_JSON.replace(/\\+/g, ' '));
                    quizStructure = JSON.parse(decodedStructure);

                    const decodedInputs = decodeURIComponent(USER_INPUTS_JSON.replace(/\\+/g, ' '));
                    userInputs = JSON.parse(decodedInputs);
                }} catch (e) {{
                    document.getElementById('review-content').innerHTML = 
                        '<p style="color: red; font-weight: bold;">復習データの解析に失敗しました。データが破損している可能性があります。</p>';
                    console.error("Failed to parse review data:", e);
                    return; 
                }}
                
                const reviewContentDiv = document.getElementById('review-content');
                let blankIndex = 0;
                
                // 2. 構造化データに基づいて問題文を再構築
                quizStructure.forEach((para_parts) => {{
                    let paraHtml = '';
                    
                    para_parts.forEach((part) => {{
                        if (part.type === 'text') {{
                            // テキストはそのまま挿入
                            paraHtml += htmlEscape(part.value); 
                        }} else if (part.type === 'blank') {{
                            // 空欄部分を復習表示用の span タグに置き換え
                            const correctDecoded = part.correct; 
                            const userAnswer = userInputs[blankIndex] || ""; 
                            const isCorrect = userAnswer.trim() === correctDecoded.trim();
                            
                            let replacementHtml;
                            
                            // 記録されたuserAnswerの値に基づいて表示を分岐
                            if (userAnswer.trim() === "") {{
                                // 純粋な未回答
                                replacementHtml = 
                                    '<span class="review-answer-unanswered">' +
                                    '未回答 [正解: ' + htmlEscape(correctDecoded) + ']' +
                                    '</span>';
                            }} else if (userAnswer === 'ヒント表示') {{
                                // ヒント表示を利用（不正解扱い）
                                replacementHtml = 
                                    '<span class="review-answer-incorrect">' +
                                    'ヒント利用 (不正解) [正解: ' + htmlEscape(correctDecoded) + ']' +
                                    '</span>';
                            }} else {{
                                // 回答済み
                                if (isCorrect) {{
                                    // 正解
                                    replacementHtml = 
                                        '<span class="review-answer-correct">' +
                                        htmlEscape(userAnswer) + 
                                        '</span>';
                                }} else {{
                                    // 不正解 (ユーザー解答と正解を併記)
                                    replacementHtml = 
                                        '<span class="review-answer-incorrect">' +
                                        'あなたの解答: ' + htmlEscape(userAnswer) + ' [正解: ' + htmlEscape(correctDecoded) + ']' +
                                        '</span>';
                                }}
                            }}
                            
                            paraHtml += replacementHtml;
                            paraHtml += `<span class="blank-number">(${{blankIndex + 1}})</span>`;
                            blankIndex++;
                        }}
                    }});
                    
                    // パラグラフをDOMに追加
                    reviewContentDiv.innerHTML += `<p>${{paraHtml}}</p>`;
                }});
            }});
        </script>
    </head>
    <body>
        <h1>クイズ復習 ({html.escape(filename)})</h1>
        <span class="filename-display">日時: {html.escape(timestamp)}</span>
        <div id="review-content">
            <!-- JSによって問題文が再構築されて挿入される -->
        </div>

        <p style="margin-top: 50px; font-size: 0.9em; color: #777; text-align: center;">
            — 復習の終わり —
        </p>
        <div class="button-container">
            <a href="/" class="action-button">ファイル選択画面に戻る</a>
        </div>
    </body>
    </html>
    """


@app.route('/')
def index():
    # index.html (アップロードUIと履歴表示) を表示
    # f-stringではなく通常のマルチライン文字列を使用し、JSの波括弧のエスケープ問題を回避
    return '''
    <!DOCTYPE html>
    <html lang="ja">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>空欄補充問題作成</title>
        <style>
            /* --- 全体とアップロードUIのスタイル --- */
            body {
                font-family: 'Inter', 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                background: linear-gradient(135deg, #f0f4f9 0%, #d9e2ec 100%);
                margin: 0;
                display: flex;
                justify-content: center;
                align-items: center;
                min-height: 100vh; /* 画面全体で中央揃え */
                padding: 20px;
            }
            .upload-box {
                background-color: white;
                padding: 40px;
                border-radius: 12px;
                box-shadow: 0 4px 12px rgba(0, 0, 0, 0.08), 0 1px 4px rgba(0, 0, 0, 0.05);
                max-width: 650px; 
                width: 100%;
                text-align: center;
            }
            h1 {
                color: #1a202c;
                margin-bottom: 30px;
                font-size: 1.8em;
                font-weight: 700;
            }
            
            input[type="file"] { display: none; }

            .custom-file-upload {
                display: inline-block;
                background-color: #007bff; 
                color: white;
                padding: 12px 25px;
                border-radius: 25px; 
                cursor: pointer;
                font-size: 1em;
                font-weight: 600;
                /* --- アニメーション追加: ファイル選択ボタンの動き --- */
                transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1); 
                /* ------------------------------------------ */
                margin-bottom: 25px;
                border: 2px solid #007bff;
            }
            .custom-file-upload:hover {
                background-color: #0056b3;
                transform: translateY(-3px); /* 強く浮き上がらせる */
                box-shadow: 0 8px 15px rgba(0, 123, 255, 0.3);
            }
            .custom-file-upload:active {
                transform: translateY(0);
                box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1);
            }
            
            #file-name-display {
                margin-top: -10px;
                margin-bottom: 20px;
                font-size: 0.9em;
                color: #555;
                min-height: 20px;
                display: block;
            }

            button[type="submit"] {
                background-color: #007bff; 
                color: white;
                padding: 12px 25px;
                border: none;
                border-radius: 8px;
                cursor: pointer;
                font-size: 1.1em;
                font-weight: 700;
                /* --- アニメーション追加: 送信ボタンの動き --- */
                transition: all 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
                /* ------------------------------------------ */
                width: 100%; 
            }
            button[type="submit"]:hover {
                background-color: #0056b3;
                transform: translateY(-2px); 
                box-shadow: 0 4px 10px rgba(0, 123, 255, 0.4);
            }
            button[type="submit"]:active {
                transform: translateY(0);
                box-shadow: 0 2px 4px rgba(0, 0, 0, 0.1);
            }
            
            label {
                display: block;
                margin-bottom: 15px;
                font-weight: 500;
                color: #333;
                text-align: left;
            }
            
            /* --- 履歴エリアのスタイルとアニメーション --- */
            #history-area {
                margin-top: 30px;
                padding: 0 20px; /* 閉じている時はパディングは縦方向には適用しない */
                border: 1px solid #d9e2ec;
                border-radius: 8px;
                background-color: #f8fbfc;
                text-align: left;
                
                /* --- アニメーション追加: 展開/格納アニメーション --- */
                max-height: 0; /* 閉じている状態 */
                overflow: hidden;
                opacity: 0;
                transition: max-height 0.5s ease-in-out, opacity 0.4s ease-in-out; 
            }
            #history-area.expanded {
                max-height: 500px; /* 展開時の最大値 (コンテンツの高さより大きく設定) */
                padding: 20px; /* 展開時にパディングを適用 */
                opacity: 1;
            }
            #history-area h2 {
                color: #1a202c;
                font-size: 1.5em;
                margin-top: 0;
                border-bottom: 2px solid #d9e2ec;
                padding-bottom: 10px;
                margin-bottom: 15px;
            }
            .history-item {
                padding: 15px;
                margin-bottom: 10px;
                border-radius: 6px;
                background-color: white;
                box-shadow: 0 1px 5px rgba(0,0,0,0.07);
                display: flex; 
                justify-content: space-between;
                align-items: center;
                transition: transform 0.2s ease; /* ホバーで少し持ち上げる */
            }
            .history-item:hover {
                transform: translateY(-2px);
            }
            .history-details {
                flex-grow: 1;
            }
            
            /* 履歴アクションボタンのコンテナ (縦並び) */
            .history-actions {
                display: flex;
                flex-direction: column; 
                gap: 8px; 
                margin-left: 15px;
            }

            /* アクションボタンの共通スタイル */
            .history-button-action {
                padding: 8px 15px;
                border: none;
                border-radius: 6px;
                color: white;
                font-weight: 600;
                cursor: pointer;
                /* --- アニメーション追加: 履歴ボタンの動き --- */
                transition: all 0.2s ease; 
                /* ------------------------------------------ */
                width: auto; 
                text-align: center; 
            }
            
            /* 削除ボタン (赤) */
            .history-button-delete {
                background-color: #e53e3e;
            }
            .history-button-delete:hover {
                background-color: #c53030;
                transform: scale(1.05);
            }
            /* 開くボタン (緑) */
            .history-button-open {
                background-color: #10b981; 
                width: auto; 
            }
            .history-button-open:hover {
                background-color: #0c8a60;
                transform: scale(1.05);
            }

            .history-title {
                font-weight: bold;
                color: #007bff;
                font-size: 1.1em;
                margin-bottom: 5px;
            }
            .history-stats {
                font-size: 0.9em;
                color: #555;
            }
            .error-details {
                margin-top: 10px;
                padding-left: 10px;
                font-size: 0.9em;
                border-left: 3px solid #ff9800;
                max-height: 150px;
                overflow-y: auto;
            }
            .error-details p {
                margin: 5px 0;
            }
            .no-history {
                color: #777;
                font-style: italic;
            }
            .history-toggle-button {
                background-color: #6c757d; 
                border-color: #6c757d;
                margin-bottom: 0 !important;
                margin-top: 20px;
            }
        </style>
    </head>
    <body>
        <div class="upload-box">
            <h1>Word文書から空欄補充問題を作成</h1>
            <form action="/upload" method="post" enctype="multipart/form-data">
                <label>
                    赤字部分を解答とするWordファイル (.docx) を選択してください
                </label>
                <p>
                    <input type="file" id="file-upload" name="file" accept=".docx" required onchange="displayFileName(this)">
                    <label for="file-upload" class="custom-file-upload">ファイルの選択</label>
                    <span id="file-name-display">ファイルが選択されていません</span>
                </p>
                <button type="submit">クイズ作成</button>
            </form>
            <p style="margin-top: 25px; font-size: 0.85em; color: #777;">
                ※ ファイル内の赤字部分が空欄に置き換えられます。
            </p>
            
            <!-- 履歴ボタン -->
            <div style="margin-top: 20px;">
                <button onclick="toggleHistory()" class="custom-file-upload history-toggle-button">履歴を表示/非表示</button>
            </div>

            <!-- 履歴エリア -->
            <div id="history-area">
                <h2>過去のクイズ履歴</h2>
                <div id="history-list">
                    <!-- 履歴アイテムがJSで挿入されます -->
                </div>
            </div>

        </div>

        <script>
            const HISTORY_KEY = 'quiz_history';

            /**
             * ファイル名を表示するJavaScript関数
             * @param {HTMLInputElement} input - ファイル入力要素
             */
            function displayFileName(input) {
                const display = document.getElementById('file-name-display');
                if (input.files && input.files.length > 0) {
                    display.textContent = '選択されたファイル: ' + input.files[0].name;
                    display.style.color = '#10b981'; 
                } else {
                    display.textContent = 'ファイルが選択されていません';
                    display.style.color = '#555';
                }
            }
            
            // HTMLエスケープヘルパー (JavaScript側で実行される)
            function htmlEscape(str) {
                if (typeof str !== 'string') return str;
                return str.replace(/&/g, '&amp;')
                          .replace(/</g, '&lt;')
                          .replace(/>/g, '&gt;')
                          .replace(/"/g, '&quot;')
                          .replace(/'/g, '&#39;');
            }

            /**
             * 履歴から特定のタイムスタンプを持つアイテムを削除する
             * @param {string} encodedTimestamp - URLエンコードされたタイムスタンプ文字列
             */
            function deleteHistoryItem(encodedTimestamp) {
                // 安全のためカスタムモーダルを使用することを推奨しますが、ここでは簡略化
                if (!window.confirm('この履歴を削除してもよろしいですか？')) { 
                    return;
                }
                // 【重要】受け取った引数をデコード
                const timestamp = decodeURIComponent(encodedTimestamp);
                
                try {
                    let history = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]');
                    // タイムスタンプが一致しないものだけを残す
                    history = history.filter(record => record.timestamp !== timestamp);
                    localStorage.setItem(HISTORY_KEY, JSON.stringify(history));
                    loadHistory(); // 履歴を再読み込みして表示を更新
                } catch (e) {
                    console.error("Failed to delete history item:", e);
                }
            }

            /**
             * 履歴をlocalStorageから読み込み、表示する
             */
            function loadHistory() {
                const list = document.getElementById('history-list');
                list.innerHTML = '';
                
                try {
                    const history = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]');
                    
                    if (history.length === 0) {
                        list.innerHTML = '<p class="no-history">まだ履歴がありません。</p>';
                        return;
                    }
                    
                    // 新しいものを上に表示するため、配列を反転させる
                    [...history].reverse().forEach((record, index) => {
                        let errorDetailsHtml = '';
                        const errorOrUnanswered = record.errors; 
                        
                        // 不正解数 (ヒント利用含む) を計算
                        const totalIncorrect = (record.totalCount - record.correctCount);
                        
                        if (totalIncorrect > 0) {
                            // 不正解/未回答がある場合の詳細HTMLを構築
                            errorDetailsHtml = '<div class="error-details">';
                            // errors配列には、不正解、未回答、ヒント利用の全てが含まれている
                            errorOrUnanswered.forEach(err => {
                                let userAnswerDisplay;
                                let userAnwerColor = '#e53e3e'; // デフォルトは赤
                                
                                // 記録されたuserAnswerの値に基づいて表示を分岐
                                if (err.userAnswer === '') {
                                    userAnswerDisplay = '未回答';
                                    userAnwerColor = '#ff9800'; // 未回答はオレンジ
                                } else if (err.userAnswer === 'ヒント表示') {
                                    userAnswerDisplay = 'ヒント表示を利用 (不正解)';
                                    userAnwerColor = '#e53e3e'; // ヒント利用は赤
                                } else if (err.userAnswer !== err.correct) {
                                    userAnswerDisplay = htmlEscape(err.userAnswer);
                                    userAnwerColor = '#e53e3e'; // 不正解は赤
                                } else {
                                    // 正解は詳細に表示しない
                                    return;
                                }
                                
                                errorDetailsHtml += 
                                    '<p>' +
                                    '<span style="font-weight: 600;">問題 ' + err.index + '</span>:' +
                                    '<span style="color: ' + userAnwerColor + ';">あなたの解答: ' + userAnswerDisplay + '</span> /' +
                                    '<span style="color: #007bff;">正解: ' + htmlEscape(err.correct) + '</span>' +
                                    '</p>';
                            });
                            errorDetailsHtml += '</div>';
                        } else {
                            errorDetailsHtml = '<div class="error-details" style="color: #10b981; border-color: #10b981;">全問正解でした！</div>';
                        }
                        
                        // 構造データとユーザー入力をURLエンコードした文字列（隠しフィールド用）
                        const encodedStructure = encodeURIComponent(JSON.stringify(record.quizStructure));
                        const encodedInputs = encodeURIComponent(JSON.stringify(record.userInputs));
                        
                        // 表示用タイムスタンプもJSでエスケープ
                        const displayTimestamp = htmlEscape(new Date(record.timestamp).toLocaleString());
                        
                        // 【重要】削除ボタンのタイムスタンプもURLエンコード
                        const encodedTimestampForDelete = encodeURIComponent(record.timestamp);
                        
                        // 履歴アイテム全体: **テンプレートリテラル (`) を使用して安全に構築**
                        const itemHtml = `
                            <div class="history-item">
                                <div class="history-details">
                                    <div class="history-title">ファイル: ${htmlEscape(record.filename)}</div>
                                    <div class="history-stats">
                                    日時: ${displayTimestamp}
                                    </div>
                                    <div class="history-stats">
                                    <span style="font-weight: bold; color: #10b981;">正解: ${record.correctCount} / ${record.totalCount}</span>
                                    <span style="color: #e53e3e;"> (不正解/ヒント利用: ${totalIncorrect - record.unansweredCount})</span>
                                    <span style="color: #ff9800;"> (未回答: ${record.unansweredCount})</span>
                                    </div>
                                    ${errorDetailsHtml}
                                </div>
                                <div class="history-actions">
                                    <form action="/review" method="POST" target="_blank" style="display:inline-block;">
                                        <input type="hidden" name="filename" value="${htmlEscape(record.filename)}">
                                        <input type="hidden" name="timestamp" value="${displayTimestamp}">
                                        <input type="hidden" name="structure" value="${encodedStructure}">
                                        <input type="hidden" name="inputs" value="${encodedInputs}">
                                        <button type="submit" class="history-button-action history-button-open">開く</button>
                                    </form>
                                    <button class="history-button-action history-button-delete" onclick="deleteHistoryItem('${encodedTimestampForDelete}')">削除</button>
                                </div>
                            </div>
                        `;
                                     
                        list.innerHTML += itemHtml;
                    });
                } catch (e) {
                    list.innerHTML = '<p class="error-message" style="color: red;">履歴データの読み込み中にエラーが発生しました。</p>';
                    console.error("Error loading history:", e);
                }
            }

            /**
             * 履歴エリアの表示/非表示を切り替える (アニメーション対応)
             */
            function toggleHistory() {
                const area = document.getElementById('history-area');
                if (area.classList.contains('expanded')) {
                    area.classList.remove('expanded');
                } else {
                    loadHistory();
                    area.classList.add('expanded');
                }
            }
            
            // ページロード時に履歴を読み込む (非表示状態だが、データは取得しておく)
            document.addEventListener('DOMContentLoaded', loadHistory); 
        </script>
    </body>
    </html>
    '''

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return redirect(request.url)
    file = request.files['file']
    if file.filename == '':
        return redirect(request.url)
    
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        original_filename = file.filename 
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        if not os.path.exists(app.config['UPLOAD_FOLDER']):
            os.makedirs(app.config['UPLOAD_FOLDER'])
            
        file.save(file_path)

        try:
            # 問題文の構造化データと正解リストを取得
            quiz_data_structure, answers = extract_quiz_structure(file_path)
            
            # HTMLを生成し、構造化データと正解を埋め込む
            html_output = generate_quiz_html(quiz_data_structure, answers, original_filename) 
        except Exception as e:
            html_output = f'<h1>ファイル処理エラー</h1><p>Wordファイルの解析中に問題が発生しました: {html.escape(str(e))}</p><a href="/">戻る</a>'
        finally:
            if os.path.exists(file_path):
                os.remove(file_path) 
        
        return html_output

    return 'ファイルのアップロードに失敗しました。ファイル形式がdocxであることを確認してください。'

# 復習画面エンドポイントをPOSTに対応させる
@app.route('/review', methods=['POST'])
def review_quiz():
    # URLパラメータではなく、POSTフォームデータから値を取得
    filename = request.form.get('filename', '復習クイズ')
    structure_encoded = request.form.get('structure', '[]')
    user_inputs_encoded = request.form.get('inputs', '[]')
    timestamp = request.form.get('timestamp', '')

    # URLエンコードされた文字列をデコード
    try:
        # POSTデータから取得した場合も、安全のためunquote_plusを使用
        structure_json = urllib.parse.unquote_plus(structure_encoded)
        user_inputs_json = urllib.parse.unquote_plus(user_inputs_encoded)
        timestamp_decoded = urllib.parse.unquote_plus(timestamp)
        filename_decoded = urllib.parse.unquote_plus(filename)
    except Exception as e:
        return f'<h1>復習データエラー</h1><p>データのデコード中に問題が発生しました: {html.escape(str(e))}</p><a href="/">戻る</a>', 400

    # 復習画面のHTMLを生成し、JS内で再構築させるためのJSON文字列を渡す
    return generate_review_html(
        filename_decoded, 
        structure_json,
        user_inputs_json,
        timestamp_decoded
    )

if __name__ == '__main__':
    if not os.path.exists(app.config['UPLOAD_FOLDER']):
        os.makedirs(app.config['UPLOAD_FOLDER'])
    app.run(debug=True)
