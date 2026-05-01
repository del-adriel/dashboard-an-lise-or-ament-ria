import os
import pandas as pd
from dotenv import load_dotenv
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

DATA_DIR = "data"
load_dotenv(".env")

# Certifica-se de que a pasta data existe
if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

# -------------------------------------------------
# NOVA FUNÇÃO – LISTAR VÍDEOS DO CANAL
# -------------------------------------------------
def get_channel_name(youtube, channel_id):
    """
    Retorna o nome do canal a partir do CHANNEL_ID
    """
    response = youtube.channels().list(
        part="snippet",
        id=channel_id
    ).execute()

    return response["items"][0]["snippet"]["title"]


def list_channel_videos(youtube, channel_id, filename=None):
    """
    Lista todos os vídeos de um canal com Título, ID e Link.
    Opcionalmente salva em Excel.
    """
    videos = []
    next_page_token = None

    try:
        while True:
            request = youtube.search().list(
                part="snippet",
                channelId=channel_id,
                maxResults=50,
                order="date",
                type="video",
                pageToken=next_page_token
            )
            response = request.execute()

            for item in response["items"]:
                video_id = item["id"]["videoId"]
                title = item["snippet"]["title"]
                link = f"https://www.youtube.com/watch?v={video_id}"

                videos.append({
                    "Título": title,
                    "Video ID": video_id,
                    "Link": link
                })

            next_page_token = response.get("nextPageToken")
            if not next_page_token:
                break

        df = pd.DataFrame(videos)

        if filename:
            full_path = os.path.join(DATA_DIR, filename)
            df.to_excel(full_path, index=False, engine="openpyxl")
            print(f"Lista de vídeos salva em: {full_path}")

        return df

    except HttpError as e:
        print(f"Erro ao listar vídeos do canal: {e}")
        return pd.DataFrame()

# -------------------------------------------------
# FUNÇÕES EXISTENTES
# -------------------------------------------------
def get_comment_replies(youtube, parent_id):
    """
    Retorna lista de respostas a um comentário contendo Data, Usuário e Texto.
    """
    replies = []
    try:
        response = youtube.comments().list(
            part="snippet",
            parentId=parent_id,
            maxResults=100,
            textFormat="plainText"
        ).execute()
        
        for element in response["items"]:
            snippet = element["snippet"]
            replies.append({
                "Data": snippet["publishedAt"],
                "Usuário": snippet["authorDisplayName"],
                "Comentário": snippet["textDisplay"]
            })

    except HttpError as e:
        print(f"Erro ao buscar respostas: {e}")
    
    return replies

def save_video_comments(youtube, video_id, filename):
    """
    Busca comentários e salva em arquivo Excel com colunas Data, Usuário e Comentário.
    """
    all_comments_data = []

    request = youtube.commentThreads().list(
        part="snippet",
        videoId=video_id,
        maxResults=100,
        textFormat="plainText"
    )

    try:
        has_next = True
        
        while has_next:
            response = request.execute()
            
            for item in response["items"]:
                snippet = item["snippet"]
                top_comment = snippet["topLevelComment"]["snippet"]
                
                all_comments_data.append({
                    "Data": top_comment["publishedAt"],
                    "Usuário": top_comment["authorDisplayName"],
                    "Comentário": top_comment["textDisplay"]
                })
                
                if snippet["totalReplyCount"] > 0:
                    replies = get_comment_replies(
                        youtube,
                        snippet["topLevelComment"]["id"]
                    )
                    all_comments_data.extend(replies)
            
            if "nextPageToken" in response:
                request = youtube.commentThreads().list(
                    part="snippet",
                    videoId=video_id,
                    maxResults=100,
                    textFormat="plainText",
                    pageToken=response["nextPageToken"]
                )
            else:
                has_next = False
        
        df = pd.DataFrame(all_comments_data)
        full_path = os.path.join(DATA_DIR, filename)
        df.to_excel(full_path, index=False, engine='openpyxl')
        print(f"Comentários salvos em: {full_path}")

    except HttpError as e:
        print(f"Erro na API: {e}")

def count_hashtag(dataframe, hashtag):
    """
    Conta hashtags usando o DataFrame do Pandas
    """
    if 'Comentário' in dataframe.columns:
        return dataframe['Comentário'].str.lower().str.count(hashtag.lower()).sum()
    return 0

# -------------------------------------------------
# EXECUÇÃO
# -------------------------------------------------
def save_all_channel_comments_single_file(youtube, channel_id, filename):
    """
    Salva todos os comentários de todos os vídeos do canal
    em um único arquivo Excel.
    """
    all_data = []

    print("Obtendo nome do canal...")
    channel_name = get_channel_name(youtube, channel_id)

    print("Listando vídeos do canal...")
    videos_df = list_channel_videos(youtube, channel_id)

    print(f"Total de vídeos encontrados: {len(videos_df)}")

    for idx, row in videos_df.iterrows():
        video_id = row["Video ID"]
        video_title = row["Título"]
        video_link = row["Link"]

        print(f"[{idx + 1}/{len(videos_df)}] Processando vídeo: {video_title}")

        request = youtube.commentThreads().list(
            part="snippet",
            videoId=video_id,
            maxResults=100,
            textFormat="plainText"
        )

        try:
            has_next = True
            while has_next:
                response = request.execute()

                for item in response["items"]:
                    snippet = item["snippet"]
                    top = snippet["topLevelComment"]
                    top_snippet = top["snippet"]

                    comment_id = top["id"]
                    comment_link = (
                        f"https://www.youtube.com/watch?v={video_id}&lc={comment_id}"
                    )

                    # Comentário principal
                    all_data.append({
                        "Nome do Canal": channel_name,
                        "Nome do Vídeo": video_title,
                        "ID do Vídeo": video_id,
                        "Link do Vídeo": video_link,
                        "Link do Comentário": comment_link,
                        "Nome do Comentador": top_snippet["authorDisplayName"],
                        "Comentário": top_snippet["textDisplay"],
                        "Data do Comentário": top_snippet["publishedAt"],
                    })

                    # Respostas
                    if snippet["totalReplyCount"] > 0:
                        replies = get_comment_replies(youtube, comment_id)
                        for reply in replies:
                            all_data.append({
                                "Nome do Canal": channel_name,
                                "Nome do Vídeo": video_title,
                                "ID do Vídeo": video_id,
                                "Link do Vídeo": video_link,
                                "Link do Comentário": "",
                                "Nome do Comentador": reply["Usuário"],
                                "Comentário": reply["Comentário"],
                                "Data do Comentário": reply["Data"],
                            })

                if "nextPageToken" in response:
                    request = youtube.commentThreads().list(
                        part="snippet",
                        videoId=video_id,
                        maxResults=100,
                        textFormat="plainText",
                        pageToken=response["nextPageToken"]
                    )
                else:
                    has_next = False

        except HttpError as e:
            print(f"Erro ao processar vídeo {video_id}: {e}")

    # ---- GERAÇÃO DO EXCEL ÚNICO ----
    df = pd.DataFrame(all_data)
    full_path = os.path.join(DATA_DIR, filename)
    df.to_excel(full_path, index=False, engine="openpyxl")

    print("\nArquivo consolidado gerado com sucesso:")
    print(full_path)



if __name__ == '__main__':
    YOUTUBE_API_KEY = os.getenv("YOUTUBE_API_KEY")
    CHANNEL_ID = os.getenv("CHANNEL_ID")

    youtube = build("youtube", "v3", developerKey=YOUTUBE_API_KEY)

    save_all_channel_comments_single_file(
        youtube,
        CHANNEL_ID,
        filename="comentarios_todos_videos.xlsx"
    )