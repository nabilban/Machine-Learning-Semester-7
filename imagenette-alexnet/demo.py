"""Prediksi satu gambar menggunakan checkpoint AlexNet Imagenette."""
import argparse
from pathlib import Path

import torch
from PIL import Image
from torch import nn
from torchvision import models, transforms


def main():
    parser = argparse.ArgumentParser(description="Klasifikasi gambar Imagenette dengan AlexNet")
    parser.add_argument("image", help="Path gambar yang ingin diklasifikasikan")
    parser.add_argument("--model", default="outputs/alexnet_imagenette.pth", help="Path checkpoint hasil training")
    args = parser.parse_args()

    device = torch.device("cuda" if torch.cuda.is_available() else "cpu")
    checkpoint = torch.load(args.model, map_location=device, weights_only=True)
    class_names = checkpoint["class_names"]
    model = models.alexnet(weights=None)
    model.classifier[6] = nn.Linear(model.classifier[6].in_features, len(class_names))
    model.load_state_dict(checkpoint["model_state_dict"])
    model.to(device).eval()

    preprocess = transforms.Compose([
        transforms.Resize(256), transforms.CenterCrop(224), transforms.ToTensor(),
        transforms.Normalize((0.485, 0.456, 0.406), (0.229, 0.224, 0.225)),
    ])
    image = Image.open(args.image).convert("RGB")
    with torch.no_grad():
        probabilities = model(preprocess(image).unsqueeze(0).to(device)).softmax(1)[0]
    scores, indices = probabilities.topk(3)
    print(f"Device: {device}")
    for score, index in zip(scores.cpu(), indices.cpu()):
        print(f"{class_names[index]}: {score:.1%}")


if __name__ == "__main__":
    main()
